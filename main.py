import os
import json
import pandas as pd
from helpers import safe_int, safe_float, safe_str, fmt_int, fmt_float, mes_nombre
from supabaseClient import upload_to_supabase

DESKTOP     = os.path.join(os.path.expanduser("~"), "Desktop")
ROOT        = os.path.abspath(os.path.dirname(__file__))
JSON_OUTPUT = os.path.join(ROOT, "clientes.json")

# Años para procesar se agregan aca
YEARS: dict[int, dict] = {
    2024: {
        "puntos":   os.path.join(DESKTOP, "CASTROL", "2024", "CARGA DE PUNTOS 2024.xlsx"),
        "registro": os.path.join(DESKTOP, "CASTROL", "2026", "REGISTRO 2026.xlsx"),
    },
    2025: {
        "puntos":   os.path.join(DESKTOP, "CASTROL", "2025", "CARGA DE PUNTOS 2025.xlsm"),
        "registro": os.path.join(DESKTOP, "CASTROL", "2026", "REGISTRO 2026.xlsx"),
    },
    2026: {
        "puntos":   os.path.join(DESKTOP, "CASTROL", "2026", "CARGA DE PUNTOS 2026.xlsm"),
        "registro": os.path.join(DESKTOP, "CASTROL", "2026", "REGISTRO 2026.xlsx"),
    },
}

BASE_YEAR = max(YEARS)

# Estos son las cabeceras de las columnas que se pueden modificar.
COL_ID       = "CODIGO SOMOS"
COL_PUNTOS   = "PUNTOS TOTALES"
COL_LITROS   = "LT Total"
COL_FACTURA  = "NRO FACTURA"
COL_FECHA    = "FECHA FACTURA"
COL_CANJE_ID = "CODIGO"
COL_VISITAS  = "{year} VISITAS"
COL_OBJETIVO  = "OBJETIVO"

# Columnas de registro se renombran al final para no tratar con espacios y que sea facil de escribir despues
REGISTRO_RENAME = {
    "CODIGO SOMOS":           "id",
    "NOMBRE DEL LOCAL":       "ndl",
    "NOMBRE DEL PROPIETARIO": "ndp",
    "RUC":                    "ruc",
    "DEPARTAMENTO":           "departamento",
    "CIUDAD":                 "ciudad",
    "DIRECCIÓN":              "direccion",
    "DIRECCION":              "direccion",
    "TELEFONO":               "telefono",
    "VENDEDOR":               "proveedor",
    "GPS":                    "gps",
    "FACTURA":                "factura_registro",
    "OBJETIVO":                "objetivo"
}

# Carga de los excels por año.
def load_year(year: int) -> dict:
    paths = YEARS[year]
    xls   = pd.ExcelFile(paths["puntos"])

    df_puntos   = xls.parse(sheet_name=0,      header=1)
    df_canje    = xls.parse(sheet_name="CANJE", header=0)
    df_registro = pd.read_excel(paths["registro"])

    for df in (df_puntos, df_canje, df_registro):
        df[COL_ID] = df[COL_ID].astype(str)

    df_puntos[COL_FECHA] = pd.to_datetime(df_puntos[COL_FECHA], dayfirst=True, errors="coerce")

    return {"puntos": df_puntos, "canje": df_canje, "registro": df_registro}

# Metricas Mensuales
def compute_monthly(df_puntos: pd.DataFrame, year: int) -> pd.DataFrame:
    df = df_puntos.dropna(subset=[COL_FECHA]).copy()
    df["_mes"] = df[COL_FECHA].dt.to_period("M").astype(str)

    monthly = (
        df.groupby([COL_ID, "_mes"])
        .agg(
            puntos=(COL_PUNTOS,  "sum"),
            litros=(COL_LITROS,  "sum"),
            facturas=(COL_FACTURA, "count"),
        )
        .reset_index()
        .sort_values("_mes")
    )

    def to_arrays(group):
        return pd.Series({
            f"puntos_por_mes_{year}": [
                {"mes": mes_nombre(r["_mes"]), "valor": fmt_int(r["puntos"])}
                for _, r in group.iterrows()
            ],
            f"litros_por_mes_{year}": [
                {"mes": mes_nombre(r["_mes"]), "valor": fmt_float(r["litros"])}
                for _, r in group.iterrows()
            ],
            f"facturas_por_mes_{year}": [
                {"mes": mes_nombre(r["_mes"]), "valor": safe_int(r["facturas"])}
                for _, r in group.iterrows()
            ],
        })

    return monthly.groupby(COL_ID).apply(to_arrays).reset_index()

# Metricas Anuales
def compute_metrics(data: dict, year: int) -> pd.DataFrame:
    df_p = data["puntos"]
    df_c = data["canje"]
    df_r = data["registro"]
    y    = year

    metrics = df_p.groupby(COL_ID).agg(
        **{
            f"puntos_totales_{y}":       (COL_PUNTOS,  "sum"),
            f"litros_totales_{y}":       (COL_LITROS,  "sum"),
            f"cantidad_de_facturas_{y}": (COL_FACTURA, "count"),
        }
    ).reset_index()

    canjes = df_c.groupby(COL_ID).agg(
        **{
            f"conteo_de_cheques_canjeados_{y}": (COL_CANJE_ID, "count"),
            f"codigos_del_cliente_{y}":         (COL_CANJE_ID, lambda x: [str(c).strip() for c in x if pd.notna(c)]),
        }
    ).reset_index()

    col_visitas = COL_VISITAS.format(year=y)
    visitas = df_r[[COL_ID, col_visitas]].rename(columns={col_visitas: f"visitas_{y}"})
    df_objetivos = df_r[[COL_ID, COL_OBJETIVO]].groupby(COL_ID).apply(fmt_int).reset_index()

    mensual = compute_monthly(df_p, y)

    return (
        metrics
        .merge(canjes,  on=COL_ID, how="left")
        .merge(visitas, on=COL_ID, how="left")
        .merge(mensual, on=COL_ID, how="left")
        .merge(df_objetivos, on=COL_ID, how="left")
    )

# Build DataFrame
def build_dataframe(data_by_year: dict) -> pd.DataFrame:
    df = data_by_year[BASE_YEAR]["registro"].copy()
    df[COL_ID] = df[COL_ID].astype(str)

    for year in sorted(data_by_year):
        df = df.merge(compute_metrics(data_by_year[year], year), on=COL_ID, how="left")

    for year in sorted(data_by_year):
        df[f"puntos_disponibles_{year}"] = (
            df[f"puntos_totales_{year}"].apply(safe_int)
            - df[f"conteo_de_cheques_canjeados_{year}"].apply(safe_int) * 250_000
        )

    df = df.rename(columns=REGISTRO_RENAME)

    base_cols = [
        "id", "ndl", "ndp", "ruc", "departamento", "ciudad",
        "direccion", "telefono", "proveedor", "gps", "objetivo", "factura_registro",
    ]

    year_cols = []
    for year in sorted(data_by_year, reverse=True):
        year_cols += [
            f"puntos_totales_{year}",
            f"puntos_disponibles_{year}",
            f"litros_totales_{year}",
            f"cantidad_de_facturas_{year}",
            f"visitas_{year}",
            f"conteo_de_cheques_canjeados_{year}",
            f"codigos_del_cliente_{year}",
            f"puntos_por_mes_{year}",
            f"litros_por_mes_{year}",
            f"facturas_por_mes_{year}",
        ]

    ordered = base_cols + year_cols
    return df[[c for c in ordered if c in df.columns]]

# Columnas para modificar formatos especificos
TEXT_COLS  = {"id", "ndl", "ndp", "ruc", "departamento", "ciudad",
              "direccion", "proveedor", "gps", "telefono"}
POINT_COLS = {f"puntos_totales_{y}"      for y in YEARS} | {f"puntos_disponibles_{y}" for y in YEARS}
LITER_COLS = {f"litros_totales_{y}"      for y in YEARS}
COUNT_COLS = {f"cantidad_de_facturas_{y}" for y in YEARS} | \
             {f"conteo_de_cheques_canjeados_{y}" for y in YEARS} | \
             {f"visitas_{y}" for y in YEARS} | {"factura_registro"}
CODE_COLS  = {f"codigos_del_cliente_{y}" for y in YEARS}
MONTH_COLS = {f"puntos_por_mes_{y}"   for y in YEARS} | \
             {f"litros_por_mes_{y}"   for y in YEARS} | \
             {f"facturas_por_mes_{y}" for y in YEARS}
OBJETIVO_COLS = {"objetivo"}

def serialize_row(row) -> dict:
    record = {}
    for col, val in row.items():
        if   col in TEXT_COLS:   record[col] = safe_str(val)
        elif col in POINT_COLS:  record[col] = fmt_int(val)
        elif col in OBJETIVO_COLS:  record[col] = fmt_int(val)
        elif col in LITER_COLS:  record[col] = fmt_float(val)
        elif col in COUNT_COLS:  n = safe_int(val); record[col] = str(n) if n > 0 else 0
        elif col in CODE_COLS:   record[col] = ", ".join(val) if isinstance(val, list) and val else ""
        elif col in MONTH_COLS:  record[col] = val if isinstance(val, list) else []
        else:                    record[col] = safe_str(val)
    return record

# Funcion principal
def main():

    data_by_year = {year: load_year(year) for year in YEARS}
    df           = build_dataframe(data_by_year)
    records      = [serialize_row(row) for _, row in df.iterrows()]

    with open(JSON_OUTPUT, "w", encoding="utf-8") as f:
        json.dump(records, f, indent=2, ensure_ascii=False)

    try:
        upload_to_supabase(JSON_OUTPUT)
    except Exception as e:
        print(f" Error al subir a Supabase: {e}")

    print("Proceso completado --- ")

if __name__ == "__main__":
    main()