import unicodedata
import re

def normalize_text(value):
    if value is None:
        return ""
    return str(value).strip().upper()

def normalize_code(value):
    if value is None:
        return ""
    text = str(value).strip()
    if text.endswith(".0"):
        text = text[:-2]
    return text

def normalize_rut(value):
    """
    Normaliza RUT para comparación:
    76.123.456-7 -> 761234567
    """
    if value is None:
        return ""
    text = str(value).strip().upper()
    if text.endswith(".0"):
        text = text[:-2]
    for ch in [".", "-", " ", "\t", "\n"]:
        text = text.replace(ch, "")
    return text

def parse_dimensions_cm(text):
    t = normalize_text(text).replace(",", ".").replace("*", "X")
    matches = re.findall(r'(\d+(?:\.\d+)?)\s*[X]\s*(\d+(?:\.\d+)?)', t)
    if not matches:
        return None
    a, b = map(float, matches[0])
    if a <= 3 and b <= 3:
        a *= 100
        b *= 100
    return max(a, b), min(a, b)

def parse_gramaje_gm2(text):
    t = normalize_text(text)
    patterns = [
        r'(\d+(?:\.\d+)?)\s*GR',
        r'(\d+(?:\.\d+)?)\s*G/M',
        r'(\d+(?:\.\d+)?)\s*GSM',
    ]
    for p in patterns:
        m = re.search(p, t)
        if m:
            return float(m.group(1))
    return None

def parse_weight_kg(text):
    t = normalize_text(text).replace(",", ".")
    kg = re.search(r'(\d+(?:\.\d+)?)\s*KG', t)
    if kg:
        return float(kg.group(1))
    gr = re.search(r'(\d+(?:\.\d+)?)\s*G\b', t)
    if gr:
        return float(gr.group(1)) / 1000
    return None

def parse_espesor_mm(text, default_mm=1.0):
    t = normalize_text(text).replace(",", ".")
    m = re.search(r'(\d+(?:\.\d+)?)\s*MM', t)
    if m:
        return float(m.group(1)), "Detectado en material"
    return float(default_mm), "Default por ausencia de espesor explícito"

def infer_material_type(text):
    t = normalize_text(text)
    if (
        "PAPEL BOND" in t
        or "BOND" in t
        or "ADHESIVO" in t
        or "AUTOADHESIVO" in t
        or "AUTO ADHESIVO" in t
        or "ADHESIVADO" in t
        or "STICKER" in t
        or "VINILO" in t
        or "VINIL" in t
    ):
        return "ROLLO BOND ADHESIVO"
    if "PARANTE" in t and "MADERA" in t:
        return "PARANTE MADERA"
    if "ARCO" in t or "ARC" in t:
        return "ARCO"
    if "FOMEX" in t:
        return "FOMEX"
    if "PVC" in t:
        return "PVC"
    if "CART" in t or "DUPLEX" in t or "CARTULINA" in t:
        return "CARTULINA"
    if "BOLSA" in t:
        return "BOLSA"
    return "GENERAL"

def detect_column(df, keywords):
    normalized = {str(c).strip().upper(): c for c in df.columns}
    for nk, original in normalized.items():
        for kw in keywords:
            if kw.upper() in nk:
                return original
    return None


def normalize_location_text(value):
    """
    Normaliza comunas/destinos para cruces robustos:
    - mayúsculas
    - elimina tildes
    - Ñ -> N
    - limpia signos y espacios dobles
    """
    if value is None:
        return ""

    text = str(value).strip().upper()

    # Eliminar tildes
    text = unicodedata.normalize("NFD", text)
    text = "".join(ch for ch in text if unicodedata.category(ch) != "Mn")

    # Normalizaciones comunes
    text = text.replace("Ñ", "N")
    text = text.replace("’", " ").replace("'", " ")
    text = text.replace(".", " ").replace(",", " ")
    text = text.replace("-", " ").replace("_", " ")
    text = text.replace("/", " ")

    # Abreviaciones comunes
    text = text.replace("EST ", "ESTACION ")
    text = text.replace("EST. ", "ESTACION ")

    text = " ".join(text.split())
    return text
