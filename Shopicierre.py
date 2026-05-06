# streamlit_app.py
# -*- coding: utf-8 -*-
"""
Streamlit: Limpieza + normalización + mapeo de productos (packs) + gramaje
- Sube CSV o Excel
- Columna AN: MAYÚSCULAS sin acentos + corrige mojibake (ej. LeÃ³n -> LEON)
- Columna AP: estados (abreviados) -> nombre completo, MAYÚSCULAS sin acentos
- Columnas Q (cantidad vendida) y R (título producto):
    -> crea 4 columnas nuevas: Cantidad (unidades), UPC, Descripcion, Gramaje
"""

import io
import re
import unicodedata
from dataclasses import dataclass

import pandas as pd
import streamlit as st


# -----------------------------
# Utilidades de texto
# -----------------------------
def fix_mojibake(s: str) -> str:
    if s is None:
        return s
    if not isinstance(s, str):
        s = str(s)

    out = s
    for _ in range(2):
        try:
            if any(x in out for x in ["Ã", "Â", "â", "€", "™", "œ", "�"]):
                tmp = out.encode("latin1", errors="ignore").decode("utf-8", errors="ignore")
                if tmp and tmp != out:
                    out = tmp
                else:
                    break
            else:
                break
        except Exception:
            break
    return out


def strip_accents_upper(s: str) -> str:
    if s is None:
        return s
    if not isinstance(s, str):
        s = str(s)
    s = fix_mojibake(s)
    s = unicodedata.normalize("NFKD", s)
    s = "".join(c for c in s if not unicodedata.combining(c))
    return s.upper().strip()


# -----------------------------
# Columnas tipo Excel (AN, AP…)
# -----------------------------
def excel_col_to_index(col: str) -> int:
    col = col.upper().strip()
    n = 0
    for c in col:
        n = n * 26 + (ord(c) - ord("A") + 1)
    return n - 1


def get_col_name_by_letter_or_name(df: pd.DataFrame, letter: str):
    candidates = {str(c).upper(): c for c in df.columns}
    if letter.upper() in candidates:
        return candidates[letter.upper()]

    idx = excel_col_to_index(letter)
    if idx < len(df.columns):
        return df.columns[idx]

    return None


# -----------------------------
# Estados de México (AP)
# -----------------------------
STATE_MAP = {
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
    "MICH": "MICHOACAN",
    "MOR": "MORELOS",
    "NAY": "NAYARIT",
    "NLE": "NUEVO LEON",
    "NL": "NUEVO LEON",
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
    "TLAX": "TLAXCALA",
    "VER": "VERACRUZ",
    "YUC": "YUCATAN",
    "ZAC": "ZACATECAS",

    # equivalencias solicitadas
    "CHIH": "CHIHUAHUA",
    "CHIS": "CHIAPAS",
    "BC": "BAJA CALIFORNIA",
    "COAH": "COAHUILA",
    "DF": "CDMX",
}


def normalize_state(value: str) -> str:
    if value is None:
        return None
    v = strip_accents_upper(value)
    v = re.sub(r"\s+", " ", v)
    return STATE_MAP.get(v, v)


# -----------------------------
# Productos / packs
# -----------------------------
@dataclass(frozen=True)
class ProductRule:
    factor: int
    upc: str
    desc: str


RAW_RULES = {
    "FORMULA CRECELAC BEBE 0-12 MESES 1.5 KG":
        ProductRule(1, "7501468141043", "CRECELAC 0-12 M 1.5 KG"),

    "LECHELAK LECHE ENTERA DE CABRA EN POLVO 340GR":
        ProductRule(1, "7501468144501", "LECHELAK LECHE DE CABRA 340 G"),

    "6 PACK FORMULA CRECELAC BEBE 0-12 MESES 800GR":
        ProductRule(6, "7501468140442", "CRECELAC 0-12 M 800 GR"),

    "6 PACK FORMULA CRECELAC FIRSTEP 1-3 ANOS 1.5 KG":
        ProductRule(6, "7501468140947", "CRECELAC FIRSTEP 1-3 AÑOS 1.5 KG"),

    "6 PACK FORMULA CRECELAC FIRSTEP 1-3 ANOS 800GR":
        ProductRule(6, "7501468148301", "CRECELAC FIRSTEP 1-3 AÑOS 800 GR"),

    "12 PACK LECHELAK - LECHE ENTERA DE CABRA - 340GR":
        ProductRule(12, "7501468144501", "LECHELAK LECHE DE CABRA 340 G"),

    "FORMULA CRECELAC FIRSTEP 1-3 ANOS 360GR":
        ProductRule(1, "7501468148103", "CRECELAC FIRSTEP 1-3 AÑOS 360 GR"),

    "FORMULA CRECELAC BEBE 0-12 MESES 400GR":
        ProductRule(1, "7501468145508", "CRECELAC 0-12 M 400 GR"),

    "12 PACK CRECELAC BEBE 0-12 MESES 400GR":
        ProductRule(12, "7501468145508", "CRECELAC 0-12 M 400 GR"),

 "FORMULA CRECELAC FIRSTEP 1-3 ANOS 1.5 KG":
        ProductRule(1, "7501468140947", "CRECELAC FIRSTEP 1-3 AÑOS 1.5 KG"),

     "FORMULA CRECELAC BEBE 0-12 MESES 800GR":
        ProductRule(1, "7501468140442", "CRECELAC 0-12 M 800 GR"),

     "FORMULA CRECELAC FIRSTEP 1-3 ANOS 800GR":
        ProductRule(1, "7501468148301", "CRECELAC FIRSTEP 1-3 AÑOS 800 GR"),
    
}

RULES_NORM = {strip_accents_upper(k): v for k, v in RAW_RULES.items()}


def match_product_rule(title: str):
    if title is None:
        return None
    t = strip_accents_upper(title)
    t = re.sub(r"\s+", " ", t)

    if t in RULES_NORM:
        return RULES_NORM[t]

    for k, v in RULES_NORM.items():
        if k in t:
            return v
    return None


def parse_grams(text: str):
    if text is None:
        return None
    s = strip_accents_upper(text)

    m = re.search(r"(\d+(?:[.,]\d+)?)\s*KG", s)
    if m:
        return int(float(m.group(1).replace(",", ".")) * 1000)

    m = re.search(r"\b(\d+)\s*(G|GR)\b", s)
    if m:
        return int(m.group(1))

    return None


# -----------------------------
# Procesamiento principal
# -----------------------------
def process_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()

    col_AN = get_col_name_by_letter_or_name(out, "AN")
    col_AP = get_col_name_by_letter_or_name(out, "AP")
    col_Q = get_col_name_by_letter_or_name(out, "Q")
    col_R = get_col_name_by_letter_or_name(out, "R")

    if col_AN:
        out[col_AN] = out[col_AN].apply(strip_accents_upper)

    if col_AP:
        out[col_AP] = out[col_AP].apply(normalize_state)

    cantidades, upcs, descs, grams = [], [], [], []

    if not col_Q or not col_R:
        out["Cantidad"] = None
        out["UPC"] = None
        out["Descripcion"] = None
        out["Gramaje"] = None
        return out

    q_vals = pd.to_numeric(out[col_Q], errors="coerce").fillna(0).astype(int)

    for q, title in zip(q_vals, out[col_R]):
        rule = match_product_rule(title)
        if rule:
            cantidades.append(q * rule.factor)
            upcs.append(rule.upc)
            descs.append(rule.desc)
            grams.append(parse_grams(rule.desc))
        else:
            cantidades.append(q)
            upcs.append(None)
            clean = strip_accents_upper(title) if title else None
            descs.append(clean)
            grams.append(parse_grams(clean))

    out["Cantidad"] = cantidades
    out["UPC"] = upcs
    out["Descripcion"] = descs
    out["Gramaje"] = grams

    return out


# -----------------------------
# Streamlit UI
# -----------------------------
st.set_page_config(page_title="Procesador Crecelac", layout="wide")
st.title("Procesador Excel / CSV – Crecelac")

uploaded = st.file_uploader("Sube tu archivo", type=["xlsx", "csv"])

if uploaded:
    if uploaded.name.lower().endswith(".csv"):
        raw = uploaded.getvalue()
        try:
            df = pd.read_csv(io.BytesIO(raw), dtype=str)
        except UnicodeDecodeError:
            df = pd.read_csv(io.BytesIO(raw), dtype=str, encoding="latin1")
    else:
        xls = pd.ExcelFile(uploaded)
        sheet = st.selectbox("Hoja", xls.sheet_names)
        df = pd.read_excel(uploaded, sheet_name=sheet, dtype=str)

    st.subheader("Original")
    st.dataframe(df.head(50), use_container_width=True)

    dfp = process_dataframe(df)

    st.subheader("Procesado")
    st.dataframe(dfp.head(50), use_container_width=True)

    st.download_button(
        "Descargar CSV",
        dfp.to_csv(index=False).encode("utf-8-sig"),
        "procesado.csv",
        "text/csv",
        use_container_width=True,
    )

    out_xlsx = io.BytesIO()
    with pd.ExcelWriter(out_xlsx, engine="openpyxl") as writer:
        dfp.to_excel(writer, index=False)
    st.download_button(
        "Descargar Excel",
        out_xlsx.getvalue(),
        "procesado.xlsx",
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )
else:
    st.info("Sube un archivo para comenzar.")
