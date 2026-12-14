import os
import sys
import json
import pandas as pd
from helpers import safe_int, safe_str, fmt_int, fmt_float, mes_nombre
from supabaseClient import upload_to_supabase

ROOT        = os.path.abspath(os.path.dirname(__file__))
JSON_OUTPUT = os.path.join(ROOT, "clientes.json")
CASTROL     = os.path.join(os.path.expanduser("~"), "Desktop", "CASTROL")

# Planilla de puntos de cada año. Para procesar un año nuevo, agregarlo aca.
YEARS: dict[int, str] = {
    # 2023: os.path.join(CASTROL, "2023", "CARGA DE PUNTOS 2023.xlsx"),
    # 2024: os.path.join(CASTROL, "2024", "CARGA DE PUNTOS 2024.xlsx"),
    # 2025: os.path.join(CASTROL, "2025", "CARGA DE PUNTOS 2025.xlsm"),
    2026: os.path.join(CASTROL, "2026", "CARGA DE PUNTOS 2026.xlsm"),
}

# Este registro trae los datos del local y las visitas de 2023 a 2026, sirve para todos los años.
REGISTRO_PATH = os.path.join(CASTROL, "2026", "REGISTRO 2026.xlsx")

COL_ID            = "CODIGO SOMOS"
PUNTOS_POR_CHEQUE = 250_000

# Columnas del registro que se usan, renombradas para escribirlas facil despues.
REGISTRO_COLS = {
    "CODIGO SOMOS":           "id",
    "NOMBRE DEL LOCAL":       "ndl",
    "NOMBRE DEL PROPIETARIO": "ndp",
    "RUC":                    "ruc",
    "DEPARTAMENTO":           "departamento",
    "CIUDAD":                 "ciudad",
    "DIRECCIÓN":              "direccion",
    "TELEFONO":               "telefono",
    "VENDEDOR":               "proveedor",
    "GPS":                    "gps",
    "FACTURA":                "factura_registro",
    "OBJETIVO":               "objetivo",
    "FECHA":                  "fecha_inscripcion",
}

BASE_COLS = [
    "id", "ndl", "ndp", "ruc", "departamento", "ciudad", "direccion", "telefono",
    "proveedor", "gps", "objetivo", "factura_registro", "fecha_inscripcion",
]

# Metricas que se generan por cada año. En el JSON, los años mas recientes van primero.
METRICAS_ANUALES = [
    "puntos_totales", "puntos_disponibles", "litros_totales", "cantidad_de_facturas",
    "visitas", "conteo_de_cheques_canjeados", "codigos_del_cliente",
    "puntos_por_mes", "litros_por_mes", "facturas_por_mes",
]

def normalizar_id(valor) -> str:
    """Pasa el codigo a texto sin decimales (81.0 -> "81"), porque Excel guarda algunos como float."""
    if pd.isna(valor):
        return ""
    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor))
    return str(valor).strip()

def leer_hoja(path: str, hoja, header: int) -> pd.DataFrame:
    df = pd.read_excel(path, sheet_name=hoja, header=header)
    df[COL_ID] = df[COL_ID].map(normalizar_id)
    return df

# Por cliente, listas mes a mes de puntos, litros y facturas.
def meses_por_cliente(puntos: pd.DataFrame, year: int) -> pd.DataFrame:
    df = puntos.dropna(subset=["FECHA FACTURA"]).copy()
    df["periodo"] = df["FECHA FACTURA"].dt.to_period("M").astype(str)

    mensual = (
        df.groupby([COL_ID, "periodo"], as_index=False)
        .agg(puntos=("PUNTOS TOTALES", "sum"), litros=("LT Total", "sum"), facturas=("NRO FACTURA", "count"))
        .sort_values("periodo")
    )
    mensual["mes"] = mensual["periodo"].map(mes_nombre)
    mensual["puntos_por_mes"]   = [{"mes": m, "valor": fmt_int(v)}   for m, v in zip(mensual["mes"], mensual["puntos"])]
    mensual["litros_por_mes"]   = [{"mes": m, "valor": fmt_float(v)} for m, v in zip(mensual["mes"], mensual["litros"])]
    mensual["facturas_por_mes"] = [{"mes": m, "valor": safe_int(v)}  for m, v in zip(mensual["mes"], mensual["facturas"])]

    return (
        mensual.groupby(COL_ID)[["puntos_por_mes", "litros_por_mes", "facturas_por_mes"]]
        .agg(list)
        .add_suffix(f"_{year}")
    )

# Metricas de un año, una fila por cliente.
def resumen_anual(year: int) -> pd.DataFrame:
    puntos = leer_hoja(YEARS[year], 0, header=1)
    canjes = leer_hoja(YEARS[year], "CANJE", header=0)
    puntos["FECHA FACTURA"] = pd.to_datetime(puntos["FECHA FACTURA"], dayfirst=True, errors="coerce")

    anual = puntos.groupby(COL_ID).agg(
        **{
            f"puntos_totales_{year}":       ("PUNTOS TOTALES", "sum"),
            f"litros_totales_{year}":       ("LT Total", "sum"),
            f"cantidad_de_facturas_{year}": ("NRO FACTURA", "count"),
        }
    )
    canje = canjes.groupby(COL_ID).agg(
        **{
            f"conteo_de_cheques_canjeados_{year}": ("CODIGO", "count"),
            f"codigos_del_cliente_{year}":         ("CODIGO", lambda c: ", ".join(c.dropna().astype(str).str.strip())),
        }
    )
    return pd.concat([anual, canje, meses_por_cliente(puntos, year)], axis=1)

# Une el registro con las metricas de todos los años.
def build_dataframe() -> pd.DataFrame:
    registro = leer_hoja(REGISTRO_PATH, 0, header=0)
    fechas = pd.to_datetime(registro["FECHA"], dayfirst=True, errors="coerce")
    registro["FECHA"] = fechas.dt.strftime("%d/%m/%Y").fillna("")

    for i, year in enumerate(YEARS, 1):
        print(f"[{i}/{len(YEARS)}] Procesando {year}...")
        registro = registro.merge(resumen_anual(year), left_on=COL_ID, right_index=True, how="left")
        registro[f"visitas_{year}"] = registro[f"{year} VISITAS"]
        registro[f"puntos_disponibles_{year}"] = (
            registro[f"puntos_totales_{year}"].apply(safe_int)
            - registro[f"conteo_de_cheques_canjeados_{year}"].apply(safe_int) * PUNTOS_POR_CHEQUE
        )

    registro = registro.rename(columns=REGISTRO_COLS)
    columnas = BASE_COLS + [f"{m}_{y}" for y in sorted(YEARS, reverse=True) for m in METRICAS_ANUALES]
    return registro[columnas]

# Convierte cada valor al formato que espera el JSON.
def formatear(columna: str, valor):
    if columna.startswith(("puntos_totales", "puntos_disponibles", "objetivo")):
        return fmt_int(valor)
    if columna.startswith("litros_totales"):
        return fmt_float(valor)
    if columna.startswith(("cantidad_de_facturas", "conteo_de_cheques", "visitas_")) or columna == "factura_registro":
        n = safe_int(valor)
        return str(n) if n > 0 else 0
    if columna.startswith(("puntos_por_mes", "litros_por_mes", "facturas_por_mes")):
        return valor if isinstance(valor, list) else []
    return safe_str(valor)

# Funcion principal
def main():
    print("Generando clientes.json...")
    df      = build_dataframe()
    records = [{col: formatear(col, val) for col, val in fila.items()} for fila in df.to_dict("records")]

    with open(JSON_OUTPUT, "w", encoding="utf-8") as f:
        json.dump(records, f, indent=2, ensure_ascii=False)

    print("Subiendo a Supabase...")
    try:
        upload_to_supabase(JSON_OUTPUT)
    except Exception as e:
        print(f"Error al subir a Supabase: {e}", file=sys.stderr)

    print("Proceso completado --- ")

if __name__ == "__main__":
    main()
