import pandas as pd

MESES = {
    "01": "Enero", "02": "Febrero", "03": "Marzo",    "04": "Abril",
    "05": "Mayo",  "06": "Junio",   "07": "Julio",    "08": "Agosto",
    "09": "Septiembre", "10": "Octubre", "11": "Noviembre", "12": "Diciembre",
}

# ── Helpers ───────────────────────────────────────────────────────────────────
def safe_int(v, default=0):
    try:
        return default if pd.isna(v) or v in ("", None) else int(float(v))
    except Exception:
        return default

def safe_float(v, default=0.0):
    try:
        return default if pd.isna(v) or v in ("", None) else float(v)
    except Exception:
        return default

def safe_str(v):
    return "" if pd.isna(v) or v is None else str(v).strip()

def fmt_int(v):
    n = safe_int(v)
    return f"{n:,}".replace(",", ".") if n > 0 else 0

def fmt_float(v, decimals=3):
    n = safe_float(v)
    return f"{n:,.{decimals}f}".replace(",", "X").replace(".", ",").replace("X", ".") if n > 0 else 0

def mes_nombre(periodo: str) -> str:
    # Convierte 2026-04  -> Abril
    return MESES.get(periodo.split("-")[1], periodo)