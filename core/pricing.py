import difflib
import unicodedata
from .parsers import normalize_text, normalize_code, normalize_rut, detect_column, normalize_location_text


def _local_normalize_location_fallback(value):
    if value is None:
        return ""
    text = str(value).strip().upper()
    text = unicodedata.normalize("NFD", text)
    text = "".join(ch for ch in text if unicodedata.category(ch) != "Mn")
    text = text.replace("Ñ", "N")
    text = text.replace(".", " ").replace(",", " ").replace("-", " ").replace("_", " ").replace("/", " ")
    text = text.replace("EST ", "ESTACION ").replace("EST. ", "ESTACION ")
    return " ".join(text.split())

try:
    normalize_location_text
except NameError:
    normalize_location_text = _local_normalize_location_fallback

def safe_float(value, default=0.0):
    try:
        if value is None:
            return default
        if isinstance(value, str):
            value = value.replace("$", "").replace(".", "").replace(",", ".").strip()
            if value == "":
                return default
        return float(value)
    except Exception:
        return default

def prepare_dir_lookup(dir_df):
    rut_col = detect_column(dir_df, ["RUT"])
    cod_col = detect_column(dir_df, ["COD", "CODIGO", "CÓDIGO"])
    comuna_col = detect_column(dir_df, ["COMUNA"])
    if cod_col is None:
        raise ValueError("No se encontró columna de código en DIR.xlsx.")
    if comuna_col is None:
        raise ValueError("No se encontró columna de comuna en DIR.xlsx.")
    work = dir_df.copy()
    work["_CODIGO_NORM"] = work[cod_col].apply(normalize_code)
    work["_COMUNA_NORM"] = work[comuna_col].apply(normalize_location_text)
    work["_RUT_NORM"] = work[rut_col].apply(normalize_rut) if rut_col else ""
    return work

def prepare_tariff_lookup(tariff_df):
    destino_col = detect_column(tariff_df, ["DESTINO", "DEST"])
    tipo_col = detect_column(tariff_df, ["TIPO"])
    medio_col = detect_column(tariff_df, ["MEDIO"])
    adicional_col = detect_column(tariff_df, ["ADICIONAL", "ADIC"])
    tramo_0_5 = detect_column(tariff_df, ["0-5", "0 A 5", "0_5"])
    tramo_5_10 = detect_column(tariff_df, ["5-10", "5 A 10"])
    tramo_10_15 = detect_column(tariff_df, ["10-15", "10 A 15"])
    tramo_15_20 = detect_column(tariff_df, ["15-20", "15 A 20"])
    tope_col = detect_column(tariff_df, ["TOPE"])
    exceso_col = detect_column(tariff_df, ["EXCESO", "KILO EXCESO"])
    if destino_col is None:
        raise ValueError("No se encontró columna destino en base de tarifas.")
    work = tariff_df.copy()
    work["_DESTINO_NORM"] = work[destino_col].apply(normalize_location_text)
    cols = {
        "destino_col": destino_col,
        "tipo_col": tipo_col,
        "medio_col": medio_col,
        "adicional_col": adicional_col,
        "tramo_0_5": tramo_0_5,
        "tramo_5_10": tramo_5_10,
        "tramo_10_15": tramo_10_15,
        "tramo_15_20": tramo_15_20,
        "tope_col": tope_col,
        "exceso_col": exceso_col,
    }
    return work, cols

def lookup_comuna(codigo, dir_lookup):
    code = normalize_code(codigo)
    matches = dir_lookup[dir_lookup["_CODIGO_NORM"] == code]
    if len(matches) == 0:
        return None, "Código no encontrado en DIR"
    return matches.iloc[0]["_COMUNA_NORM"], "OK"

def lookup_tariff(comuna, tariff_lookup):
    """
    Busca tarifa por comuna/destino.
    Mejora:
    - normaliza tildes y caracteres especiales.
    - intenta coincidencia exacta.
    - intenta coincidencia parcial.
    - intenta búsqueda aproximada por similitud.
    """
    if not comuna:
        return None, "Sin comuna"

    comuna_norm = normalize_location_text(comuna)

    if "_DESTINO_NORM" not in tariff_lookup.columns:
        return None, "Base tarifa sin destino normalizado"

    # 1. Match exacto
    exact = tariff_lookup[tariff_lookup["_DESTINO_NORM"] == comuna_norm]
    if len(exact) > 0:
        return exact.iloc[0], "OK exacto normalizado"

    # 2. Match parcial destino contiene comuna
    contains = tariff_lookup[
        tariff_lookup["_DESTINO_NORM"].str.contains(comuna_norm, na=False, regex=False)
    ]
    if len(contains) > 0:
        return contains.iloc[0], "OK parcial normalizado"

    # 3. Match inverso comuna contiene destino
    reverse = tariff_lookup[
        tariff_lookup["_DESTINO_NORM"].apply(lambda x: x in comuna_norm if isinstance(x, str) else False)
    ]
    if len(reverse) > 0:
        return reverse.iloc[0], "OK inverso normalizado"

    # 4. Búsqueda aproximada
    destinos = tariff_lookup["_DESTINO_NORM"].dropna().astype(str).unique().tolist()
    matches = difflib.get_close_matches(comuna_norm, destinos, n=1, cutoff=0.82)

    if matches:
        destino_match = matches[0]
        fuzzy = tariff_lookup[tariff_lookup["_DESTINO_NORM"] == destino_match]
        if len(fuzzy) > 0:
            return fuzzy.iloc[0], f"OK aproximado: {comuna_norm} → {destino_match}"

    return None, f"Comuna sin tarifa: {comuna_norm}"

def calculate_tariff_cost(tariff_row, tariff_cols, peso_cobrado, tipo_destino, destino_key, rm_seen, interior_seen, rules):
    """
    Calcula tarifa logística.
    AÉREO: costo = kg a cotizar x valor kg exceso, sin tramos.
    """
    if tariff_row is None:
        return 0, 0, 0, "Sin tarifa: no cobrado"

    tipo = normalize_text(tipo_destino)

    medio = ""
    if tariff_cols.get("medio_col"):
        try:
            medio = normalize_text(tariff_row.get(tariff_cols["medio_col"]))
        except Exception:
            medio = ""

    base_0_5 = safe_float(tariff_row.get(tariff_cols["tramo_0_5"]))
    tramo_5_10 = safe_float(tariff_row.get(tariff_cols["tramo_5_10"]))
    tramo_10_15 = safe_float(tariff_row.get(tariff_cols["tramo_10_15"]))
    tramo_15_20 = safe_float(tariff_row.get(tariff_cols["tramo_15_20"]))
    tope = safe_float(tariff_row.get(tariff_cols["tope_col"]), default=20)
    valor_exceso = safe_float(tariff_row.get(tariff_cols["exceso_col"]), default=0)
    adicional = safe_float(tariff_row.get(tariff_cols["adicional_col"]), default=0)

    es_aereo = (
        "AEREO" in tipo or "AÉREO" in tipo or
        "AEREO" in medio or "AÉREO" in medio or
        "AIR" in tipo or "AIR" in medio
    )

    if es_aereo:
        if valor_exceso <= 0:
            return 0, 0, 0, "Aéreo sin valor kg exceso: no cobrado"

        kg_cotizar = max(0, peso_cobrado)
        costo_aereo = kg_cotizar * valor_exceso
        return costo_aereo, costo_aereo, 0, f"Aéreo: {kg_cotizar:.2f} kg x valor kg exceso {valor_exceso:.0f}"

    if "RM" in tipo and rules.cobrar_rm_una_vez_global:
        if destino_key in rm_seen:
            return 0, 0, 0, "RM duplicado global: envío ya cobrado"
        rm_seen.add(destino_key)
        return base_0_5, base_0_5, 0, "RM: cobro base único"

    if peso_cobrado <= 5:
        base = base_0_5
    elif peso_cobrado <= 10:
        base = tramo_5_10 or base_0_5
    elif peso_cobrado <= 15:
        base = tramo_10_15 or tramo_5_10 or base_0_5
    elif peso_cobrado <= 20:
        base = tramo_15_20 or tramo_10_15 or tramo_5_10 or base_0_5
    else:
        base = tramo_15_20 or tramo_10_15 or tramo_5_10 or base_0_5
        if valor_exceso > 0:
            base += max(0, peso_cobrado - tope) * valor_exceso

    adicional_aplicado = 0
    obs = "Tarifa aplicada"

    if "INTERIOR" in tipo and adicional > 0:
        if rules.cobrar_adicional_interior_una_vez:
            if destino_key not in interior_seen:
                adicional_aplicado = adicional
                interior_seen.add(destino_key)
                obs = "Interior: adicional aplicado una vez"
            else:
                obs = "Interior duplicado: adicional ya aplicado"
        else:
            adicional_aplicado = adicional

    return base + adicional_aplicado, base, adicional_aplicado, obs

def filter_dir_by_rut(dir_df, rut_cliente):
    """
    Filtra la matriz DIR por RUT de cliente.
    Si no se indica RUT, devuelve toda la base.
    """
    rut_norm = normalize_rut(rut_cliente)
    if not rut_norm:
        return dir_df, "Sin filtro RUT"

    if "_RUT_NORM" not in dir_df.columns:
        return dir_df.iloc[0:0].copy(), "La base DIR no tiene columna RUT"

    filtered = dir_df[dir_df["_RUT_NORM"] == rut_norm].copy()
    if filtered.empty:
        return filtered, f"RUT {rut_cliente} no encontrado en DIR"
    return filtered, f"RUT OK: {len(filtered)} direcciones encontradas"
