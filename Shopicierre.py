# streamlit_app.py
# -*- coding: utf-8 -*-
"""
Streamlit: Limpieza + normalización + mapeo de productos (packs) + gramaje
- Sube CSV o Excel
- Columna AN: MAYÚSCULAS sin acentos + corrige mojibake (ej. LeÃ³n -> LEON)
- Columna AP: estados (abreviados) -> nombre completo, MAYÚSCULAS sin acentos
- Columnas Q (cantidad vendida) y R (título producto):
    -> crea 3 columnas nuevas: Cantidad (unidades), UPC, Descripcion
    -> Cantidad = Q * factor_pack
- Crea columna Gramaje (en gramos) a partir de la descripción/título

Ejecuta:
  streamlit run streamlit_app.py
"""

import io
import re
import unicodedata
from dataclasses import dataclass

import pandas as pd
import streamlit as st


# -----------------------------
# Utilidades texto
# -----------------------------
def fix_mojibake(s: str) -> str:
    """
    Corrige textos tipo 'LeÃ³n' que vienen por doble-encoding (utf-8 interpretado como latin-1).
    Si no aplica, regresa el original.
    """
    if s is None:
        return s
    if not isinstance(s, str):
        s = str(s)

    # intentamos varias veces (por si hay doble capa)
    out = s
    for _ in range(2):
        try:
            # si contiene patrones típicos, intentamos reparar
            if any(x in out for x in ["Ã", "Â", "â", "€", "™", "œ", "�"]):
                out2 = out.encode("latin1", errors="ignore").decode("utf-8", errors="ignore")
                # si empeora o queda vacío, detenemos
                if out2 and out2 != out:
                    out = out2
                else:
                    break
            else:
                break
        except Exception:
            break
    return out


def strip_accents_upper(s: str) -> str:
    """Quita acentos/diacríticos y convierte a MAYÚSCULAS."""
    if s is None:
        return s
    if not isinstance(s, str):
        s = str(s)
    s = fix_mojibake(s)
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return s.upper().strip()


# -----------------------------
# Columnas por letra Excel (AN, AP, Q, R)
# -----------------------------
def excel_col_to_index(col_letters: str) -> int:
    """A -> 0, Z -> 25, AA -> 26, AN -> 39, etc."""
    col_letters = col_letters.strip().upper()
    n = 0
    for ch in col_letters:
        if not ("A" <= ch <= "Z"):
            raise ValueError(f"Columna inválida: {col_letters}")
        n = n * 26 + (ord(ch) - ord("A") + 1)
    return n - 1  # 0-based


def get_col_name_by_letter_or_name(df: pd.DataFrame, col_letter: str):
    """
    Devuelve el nombre de la columna a usar:
    - Si existe una columna llamada exactamente 'AN'/'AP'/'Q'/'R' (o variantes), úsala.
    - Si no, usa la posición por letra de Excel (AN/AP/Q/R).
    """
    # 1) por nombre exacto
    candidates = {str(c).strip().upper(): c for c in df.columns}
    if col_letter.upper() in candidates:
        return candidates[col_letter.upper()]

    # 2) por índice (posición)
    idx = excel_col_to_index(col_letter)
    if idx < len(df.columns):
        return df.columns[idx]

    return None


# -----------------------------
# Estados de México (abreviaturas -> nombre completo)
# -----------------------------
STATE_MAP = {
    # 3 letras comunes (puedes agregar más si tu archivo usa otras)
    "AGS": "AGUASCALIENTES",
    "BCN": "BAJA CALIFORNIA",
    "BCS": "BAJA CALIFORNIA SUR",
    "CAM": "CAMPECHE",
    "CHP": "CHIAPAS",
    "CHH": "CHIHUAHUA",
    "CMX": "CIUDAD DE MEXICO",
    "COA": "COAHUILA",
    "COL": "COLIMA",
    "DGO": "DURANGO",
    "GRO": "GUERRERO",
    "GTO": "GUANAJUATO",
    "HGO": "HIDALGO",
    "JAL": "JALISCO",
    "MEX": "ESTADO DE MEXICO",
    "MIC": "MICHOACAN",
    "MOR": "MORELOS",
    "NAY": "NAYARIT",
    "NLE": "NUEVO LEON",
    "OAX": "OAXACA",
    "PUE": "PUEBLA",
    "QRO": "QUERETARO",
    "ROO": "QUINTANA ROO",
    "SLP": "SAN LUIS POTOSI",
    "SIN": "SINALOA",
    "SON": "SONORA",
    "TAB": "TABASCO",
    "TAM": "TAMAULIPAS",
    "TLX": "TLAXCALA",
    "VER": "VERACRUZ",
    "YUC": "YUCATAN",
    "ZAC": "ZACATECAS",
"DF": "CIUDAD DE MEXICO",          # antes del cambio a CDMX
    "MICH": "MICHOACAN", 
}


def normalize_state(value: str) -> str:
    v = strip_accents_upper(value)
    v = re.sub(r"\s+", " ", v).strip()
    # Si ya viene completo, lo dejamos (pero sin acentos y en mayúsculas)
    # Si viene abreviado, lo convertimos.
    return STATE_MAP.get(v, v)


# -----------------------------
# Productos (R) -> factor, UPC, descripción estándar
# -----------------------------
@dataclass(frozen=True)
class ProductRule:
    factor: int
    upc: str
    desc: str


RAW_RULES = {
    # IMPORTANTE: estos textos se normalizan con strip_accents_upper() antes de comparar.
    "FORMULA CRECELAC BEBE 0-12 MESES 1.5 KG": ProductRule(
        factor=1, upc="7501468141043", desc="CRECELAC 0-12 M 1.5 KG"
    ),
    "LECHELAK LECHE ENTERA DE CABRA EN POLVO 340GR": ProductRule(
        factor=1, upc="7501468144501", desc="LECHELAK LECHE DE CABRA 340 G"
    ),
    "6 PACK FORMULA CRECELAC BEBE 0-12 MESES 800GR": ProductRule(
        factor=6, upc="7501468140442", desc="CRECELAC 0-12 M 800 GR"
    ),
    "6 PACK FORMULA CRECELAC FIRSTEP 1-3 ANOS 1.5 KG": ProductRule(
        factor=6, upc="7501468140947", desc="CRECELAC FIRSTEP 1-3 AÑOS 1.5 KG"
    ),
    "6 PACK FORMULA CRECELAC FIRSTEP 1-3 ANOS 800GR": ProductRule(
        factor=6, upc="7501468148301", desc="CRECELAC FIRSTEP 1-3 AÑOS 800 GR"
    ),
    "12 PACK LECHELAK - LECHE ENTERA DE CABRA - 340GR": ProductRule(
        factor=12, upc="7501468144501", desc="LECHELAK LECHE DE CABRA 340 G"
    ),
    "FORMULA CRECELAC FIRSTEP 1-3 ANOS 360GR": ProductRule(
        factor=1, upc="7501468148103", desc="CRECELAC FIRSTEP 1-3 AÑOS 360 GR"
    ),
    # Nota: tu lista venía con esta equivalencia tal cual (aunque suena raro). La respeto.
    "FORMULA CRECELAC FIRSTEP 1-3 ANOS 800GR": ProductRule(
        factor=1, upc="7501468140442", desc="CRECELAC 0-12 M 800 GR"
    ),
    "FORMULA CRECELAC BEBE 0-12 MESES 400GR": ProductRule(
        factor=1, upc="7501468145508", desc="CRECELAC 0-12 M 400 GR"
    ),
    "12 PACK CRECELAC BEBE 0-12 MESES 400GR": ProductRule(
        factor=12, upc="7501468145508", desc="CRECELAC 0-12 M 400 GR"
    ),
}

# Precompilamos reglas normalizadas para matchear rápido
RULES_NORM = {strip_accents_upper(k): v for k, v in RAW_RULES.items()}


def match_product_rule(title: str) -> ProductRule | None:
    """
    Intenta matchear el título (R) contra las reglas dadas.
    - Normaliza (corrige mojibake, quita acentos, mayúsculas).
    - Colapsa espacios.
    """
    t = strip_accents_upper(title)
    t = re.sub(r"\s+", " ", t).strip()

    # match exacto
    if t in RULES_NORM:
        return RULES_NORM[t]

    # match por inclusión (por si el título trae extras)
    for key_norm, rule in RULES_NORM.items():
        if key_norm in t:
            return rule

    return None


def parse_grams(text: str) -> int | None:
    """
    Extrae gramaje en gramos desde texto o descripción estándar.
    - 1.5 KG -> 1500
    - 800 GR / 800G -> 800
    - 340 GR / 340G -> 340
    """
    if text is None:
        return None
    s = strip_accents_upper(text)

    # 1) KG (con decimales)
    m = re.search(r"(\d+(?:[.,]\d+)?)\s*KG\b", s)
    if m:
        val = float(m.group(1).replace(",", "."))
        return int(round(val * 1000))

    # 2) GR / G
    m = re.search(r"\b(\d+)\s*(GR|G)\b", s)
    if m:
        return int(m.group(1))

    return None


# -----------------------------
# Procesamiento principal
# -----------------------------
def process_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    df_out = df.copy()

    col_AN = get_col_name_by_letter_or_name(df_out, "AN")
    col_AP = get_col_name_by_letter_or_name(df_out, "AP")
    col_Q = get_col_name_by_letter_or_name(df_out, "Q")
    col_R = get_col_name_by_letter_or_name(df_out, "R")

    # AN -> mayúsculas sin acentos + corrige mojibake
    if col_AN is not None:
        df_out[col_AN] = df_out[col_AN].apply(strip_accents_upper)

    # AP -> estado completo, mayúsculas sin acentos
    if col_AP is not None:
        df_out[col_AP] = df_out[col_AP].apply(normalize_state)

    # Q y R -> nuevas columnas
    qty_units = []
    upcs = []
    descs = []
    grams = []

    # Si falta Q o R, igual creamos columnas vacías
    if col_Q is None or col_R is None:
        df_out["Cantidad"] = None
        df_out["UPC"] = None
        df_out["Descripcion"] = None
        df_out["Gramaje"] = None
        return df_out

    # Asegurar Q numérica (si viene como texto)
    q_series = pd.to_numeric(df_out[col_Q], errors="coerce").fillna(0).astype(int)

    for q, title in zip(q_series.tolist(), df_out[col_R].tolist()):
        rule = match_product_rule(title)
        if rule is None:
            qty_units.append(q if q != 0 else None)
            upcs.append(None)
            # guardamos el título limpio como fallback
            desc_clean = strip_accents_upper(title) if title is not None else None
            descs.append(desc_clean)
            grams.append(parse_grams(desc_clean))
        else:
            qty_units.append(int(q) * int(rule.factor))
            upcs.append(rule.upc)
            descs.append(rule.desc)
            grams.append(parse_grams(rule.desc) or parse_grams(title))

    df_out["Cantidad"] = qty_units
    df_out["UPC"] = upcs
    df_out["Descripcion"] = descs
    df_out["Gramaje"] = grams

    return df_out


# -----------------------------
# Streamlit UI
# -----------------------------
st.set_page_config(page_title="Limpieza Excel/CSV Crecelac", layout="wide")
st.title("Procesador de Excel/CSV (AN/AP + Productos packs + Gramaje)")

st.markdown(
    """
Sube tu **Excel (.xlsx)** o **CSV** y el sistema:
- Limpia **AN** (MAYÚSCULAS sin acentos + corrige textos raros tipo *LeÃ³n*).
- Normaliza **AP** (abreviatura → estado completo en MAYÚSCULAS).
- A partir de **Q (cantidad vendida)** y **R (título producto)** crea:
  **Cantidad**, **UPC**, **Descripcion**
- Crea **Gramaje** (en gramos).
"""
)

uploaded = st.file_uploader("Sube tu archivo", type=["xlsx", "csv"])

if uploaded is not None:
    # Cargar
    file_name = uploaded.name.lower()
    df = None

    if file_name.endswith(".csv"):
        # intenta utf-8, si falla usa latin-1
        raw = uploaded.getvalue()
        try:
            df = pd.read_csv(io.BytesIO(raw), dtype=str)
        except UnicodeDecodeError:
            df = pd.read_csv(io.BytesIO(raw), dtype=str, encoding="latin1")
        # Convertir números donde se pueda sin romper textos
        # (en process_dataframe se fuerza Q a numérica)
    else:
        # Excel: permitir elegir hoja
        xls = pd.ExcelFile(uploaded)
        sheet = st.selectbox("Hoja a procesar", xls.sheet_names)
        df = pd.read_excel(uploaded, sheet_name=sheet, dtype=str)

    st.subheader("Vista previa (original)")
    st.dataframe(df.head(50), use_container_width=True)

    df_processed = process_dataframe(df)

    st.subheader("Vista previa (procesado)")
    st.dataframe(df_processed.head(50), use_container_width=True)

    # Descargas
    # CSV
    csv_bytes = df_processed.to_csv(index=False).encode("utf-8-sig")
    st.download_button(
        "Descargar CSV procesado",
        data=csv_bytes,
        file_name="procesado.csv",
        mime="text/csv",
        use_container_width=True,
    )

    # Excel
    out_xlsx = io.BytesIO()
    with pd.ExcelWriter(out_xlsx, engine="openpyxl") as writer:
        df_processed.to_excel(writer, index=False, sheet_name="Procesado")
    st.download_button(
        "Descargar Excel procesado",
        data=out_xlsx.getvalue(),
        file_name="procesado.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

    # Reporte rápido de columnas detectadas
    st.markdown("### Diagnóstico de columnas detectadas (por AN/AP/Q/R)")
    col_AN = get_col_name_by_letter_or_name(df, "AN")
    col_AP = get_col_name_by_letter_or_name(df, "AP")
    col_Q = get_col_name_by_letter_or_name(df, "Q")
    col_R = get_col_name_by_letter_or_name(df, "R")
    st.write(
        {
            "AN (detectada)": str(col_AN),
            "AP (detectada)": str(col_AP),
            "Q (detectada)": str(col_Q),
            "R (detectada)": str(col_R),
            "Total columnas": len(df.columns),
        }
    )

else:
    st.info("Sube un archivo para comenzar.")
