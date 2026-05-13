import math
import re
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
from .parsers import parse_dimensions_cm, parse_gramaje_gm2, parse_espesor_mm, infer_material_type, normalize_code, normalize_text, normalize_location_text, parse_weight_kg
from .pricing import prepare_dir_lookup, prepare_tariff_lookup, lookup_comuna, lookup_tariff, calculate_tariff_cost, filter_dir_by_rut



def _norm_ref_text(value):
    if value is None:
        return ""
    text = str(value).strip().upper()
    text = text.replace("Á", "A").replace("É", "E").replace("Í", "I").replace("Ó", "O").replace("Ú", "U")
    text = text.replace("Ñ", "N")
    return text

def _safe_ref_float(value):
    try:
        if value is None:
            return None
        if isinstance(value, str):
            value = value.replace("$", "").replace("KG", "").replace("M2", "")
            value = value.replace("M²", "").replace("GR", "").replace("G/M2", "")
            value = value.replace(",", ".").strip()
            if value == "" or value.upper() == "NAN":
                return None
        if str(value).lower() == "nan":
            return None
        return float(value)
    except Exception:
        return None

def _find_ref_col(df, possible_names):
    """
    Busca columna aunque venga con variaciones:
    Gramaje g/m2, gramaje, gr/m2, peso kg/m2, kg m2, espesor, mm, etc.
    """
    norm_cols = {}
    for c in df.columns:
        cn = _norm_ref_text(c).replace(" ", "").replace("/", "").replace("_", "")
        norm_cols[cn] = c

    for name in possible_names:
        nn = _norm_ref_text(name).replace(" ", "").replace("/", "").replace("_", "")
        for cn, original in norm_cols.items():
            if nn in cn or cn in nn:
                return original
    return None

def load_material_reference(rules):
    """
    Carga base referencial de materiales.
    Formato esperado flexible:
    Material | Palabras clave | Gramaje g/m2 | Peso kg/m2 | Espesor mm | Observación
    """
    if not getattr(rules, "usar_base_referencial_materiales", True):
        return None

    path = Path(getattr(rules, "base_referencial_materiales_path", "data/BASE_REFERENCIAL_MATERIALES.xlsx"))

    if not path.exists():
        return None

    try:
        xls = pd.ExcelFile(path)
        sheet = "BASE_REFERENCIAL" if "BASE_REFERENCIAL" in xls.sheet_names else xls.sheet_names[0]
        df = pd.read_excel(path, sheet_name=sheet)
        df.columns = [str(c).strip() for c in df.columns]
        return df
    except Exception:
        return None

def find_material_reference(material_text, ref_df):
    """
    Busca coincidencia por palabras clave.
    Prioriza coincidencias más largas y normalizadas.
    """
    if ref_df is None or ref_df.empty:
        return None

    text = _norm_ref_text(material_text)
    if not text:
        return None

    material_col = _find_ref_col(ref_df, ["Material"])
    keyword_col = _find_ref_col(ref_df, ["Palabras clave", "Keywords", "Clave"])

    candidates = []

    for _, row in ref_df.iterrows():
        material = _norm_ref_text(row.get(material_col, "")) if material_col else ""
        keywords_raw = _norm_ref_text(row.get(keyword_col, "")) if keyword_col else ""

        keywords = []
        if material:
            keywords.append(material)
        if keywords_raw:
            keywords.extend([k.strip().upper() for k in re.split(r"[,;/|]", keywords_raw) if k.strip()])

        # Añade tokens útiles del material como fallback
        if material:
            keywords.extend([k.strip() for k in re.split(r"[\s/_,.;\-]+", material) if len(k.strip()) > 2])

        keywords = sorted(set(keywords), key=len, reverse=True)

        for kw in keywords:
            kw_norm = _norm_ref_text(kw)
            if len(kw_norm) > 2 and kw_norm in text:
                candidates.append((len(kw_norm), row, kw_norm))
                break

    if not candidates:
        return None

    candidates.sort(key=lambda x: x[0], reverse=True)
    return candidates[0][1], candidates[0][2]

def get_ref_values(ref_row, ref_df):
    """
    Extrae peso/gramaje/espesor desde la base referencial usando nombres flexibles.
    """
    if ref_row is None or ref_df is None:
        return None, None, None

    peso_col = _find_ref_col(ref_df, ["Peso kg/m2", "Peso kg m2", "kg/m2", "kg m2", "Peso"])
    gram_col = _find_ref_col(ref_df, ["Gramaje g/m2", "Gramaje", "gr/m2", "g/m2", "gsm"])
    esp_col = _find_ref_col(ref_df, ["Espesor mm", "Espesor", "mm"])

    peso_kg_m2 = _safe_ref_float(ref_row.get(peso_col)) if peso_col else None
    gramaje = _safe_ref_float(ref_row.get(gram_col)) if gram_col else None
    espesor = _safe_ref_float(ref_row.get(esp_col)) if esp_col else None

    return peso_kg_m2, gramaje, espesor


def read_tariffs(file_obj):
    xls = pd.ExcelFile(file_obj)
    sheet = "TARIFAS" if "TARIFAS" in xls.sheet_names else xls.sheet_names[0]
    return pd.read_excel(file_obj, sheet_name=sheet)

def calculate_item_weight_kg(qty, w_cm, h_cm, gramaje, material_text, ref_df=None):
    """
    Calcula peso real usando siempre el área original del material.
    Prioridad:
    1. Peso explícito en texto.
    2. Gramaje indicado en planilla.
    3. Peso kg/m2 desde base referencial.
    4. Gramaje g/m2 desde base referencial.
    """
    peso_decl = parse_weight_kg(material_text)
    if peso_decl is not None:
        return peso_decl * qty, "Peso unitario detectado en material"

    area_m2 = (w_cm / 100) * (h_cm / 100)

    if gramaje is not None:
        peso_unit = area_m2 * (gramaje / 1000)
        return peso_unit * qty, "Peso por gramaje indicado en planilla"

    ref_match = find_material_reference(material_text, ref_df)
    if ref_match is not None:
        ref_row, keyword = ref_match
        peso_kg_m2, gramaje_ref, _ = get_ref_values(ref_row, ref_df)

        if peso_kg_m2 is not None and peso_kg_m2 > 0:
            return area_m2 * peso_kg_m2 * qty, f"Peso referencial kg/m2 desde base materiales | match: {keyword}"

        if gramaje_ref is not None and gramaje_ref > 0:
            return area_m2 * (gramaje_ref / 1000) * qty, f"Gramaje referencial desde base materiales | match: {keyword}"

    return 0.0, "Sin gramaje/peso: no se encontró peso referencial"

def build_bulto(items, bulto_nombre, rules, formato_rollo=False, ref_df=None):
    """
    Construye un bulto normal o rollo/tubo.
    IMPORTANTE:
    - m2_material SIEMPRE usa medida original del material.
    - El rollo/tubo solo modifica dimensiones del bulto para volumétrico.
    """
    if not items:
        return None, []

    detail = []

    if formato_rollo:
        altura_maxima = getattr(rules, "altura_maxima_rollo_cm", 180.0)

        medidas_menores = [min(i["w_cm"], i["h_cm"]) for i in items]
        altura_rollo = max(medidas_menores) if medidas_menores else 0
        altura_rollo = min(altura_rollo, altura_maxima)

        total_real_kg = 0
        total_espesor_area_cm2 = 0

        for item in items:
            largo_item_cm = max(item["w_cm"], item["h_cm"]) * item["qty"]
            espesor_cm = item["espesor_mm"] / 10
            total_espesor_area_cm2 += largo_item_cm * espesor_cm

            peso_real, peso_obs = calculate_item_weight_kg(
                item["qty"], item["w_cm"], item["h_cm"], item["gramaje"], item["material"], ref_df
            )
            total_real_kg += peso_real

            m2_original = item.get("m2_base_material", round((item["w_cm"] / 100) * (item["h_cm"] / 100) * item["qty"], 4))

            detail.append({
                "bulto": bulto_nombre,
                "material": item["material"],
                "tipo_material": item["material_type"],
                "cantidad": item["qty"],
                "medida_original_material_cm": f'{item["w_cm"]:.1f}x{item["h_cm"]:.1f}',
                "m2_base_material": item.get("m2_base_material", 0),
                "medida_cm": f'{item["w_cm"]:.1f}x{item["h_cm"]:.1f}',
                "base_utilizada_cm": f"ROLLO {altura_rollo:.1f} cm alto",
                "piezas_por_capa": "",
                "capas": "",
                "espesor_unit_mm": item["espesor_mm"],
                "fuente_espesor": item["espesor_fuente"],
                "espesor_total_cm": "",
                "gramaje_gm2": item["gramaje"] if item["gramaje"] is not None else "",
                "m2_material": m2_original,
                "peso_real_kg": peso_real,
                "observacion_material": f"{peso_obs} | Rollo/tubo: M² calculado con medida original; tubo solo para volumétrico"
            })

        diametro_estimado_cm = 2 * math.sqrt(max(total_espesor_area_cm2, 0) / math.pi)
        diametro_final_cm = math.ceil(max(8, diametro_estimado_cm))

        peso_vol_kg = (
            (altura_rollo / 100)
            * (diametro_final_cm / 100)
            * (diametro_final_cm / 100)
            * rules.factor_volumetrico
        )

        peso_cobrado = max(total_real_kg, peso_vol_kg)
        bultos_fisicos = max(1, math.ceil(total_real_kg / rules.max_peso_bulto_kg))

        return {
            "bulto": bulto_nombre,
            "base_cm": f"{altura_rollo:.1f}x{diametro_final_cm:.1f}x{diametro_final_cm:.1f} TUBO",
            "espesor_sin_embalaje_cm": diametro_final_cm,
            "embalaje_cm": 0,
            "espesor_final_cm": diametro_final_cm,
            "peso_real_kg": total_real_kg,
            "peso_vol_kg": peso_vol_kg,
            "peso_cobrado_kg": peso_cobrado,
            "bultos_fisicos": bultos_fisicos
        }, detail

    max_w = max(i["w_cm"] for i in items)
    max_h = max(i["h_cm"] for i in items)
    base_area = max_w * max_h

    total_layers_mm = 0
    total_real_kg = 0

    for item in items:
        item_area = item["w_cm"] * item["h_cm"]
        piezas_por_capa = max(1, math.floor(base_area / item_area))
        capas = math.ceil(item["qty"] / piezas_por_capa)
        espesor_total_mm = capas * item["espesor_mm"]

        peso_real, peso_obs = calculate_item_weight_kg(
            item["qty"], item["w_cm"], item["h_cm"], item["gramaje"], item["material"], ref_df
        )

        total_layers_mm += espesor_total_mm
        total_real_kg += peso_real

        m2_original = item.get("m2_base_material", round((item["w_cm"] / 100) * (item["h_cm"] / 100) * item["qty"], 4))

        detail.append({
            "bulto": bulto_nombre,
            "material": item["material"],
            "tipo_material": item["material_type"],
            "cantidad": item["qty"],
            "medida_original_material_cm": f'{item["w_cm"]:.1f}x{item["h_cm"]:.1f}',
                "m2_base_material": item.get("m2_base_material", 0),
            "medida_cm": f'{item["w_cm"]:.1f}x{item["h_cm"]:.1f}',
            "base_utilizada_cm": f"{max_w:.1f}x{max_h:.1f}",
            "piezas_por_capa": piezas_por_capa,
            "capas": capas,
            "espesor_unit_mm": item["espesor_mm"],
            "fuente_espesor": item["espesor_fuente"],
            "espesor_total_cm": espesor_total_mm / 10,
            "gramaje_gm2": item["gramaje"] if item["gramaje"] is not None else "",
            "m2_material": m2_original,
            "peso_real_kg": peso_real,
            "observacion_material": peso_obs
        })

    espesor_sin_embalaje_cm = total_layers_mm / 10
    espesor_final_cm = math.ceil(espesor_sin_embalaje_cm + rules.embalaje_cm)

    peso_vol_kg = (
        (max_w / 100)
        * (max_h / 100)
        * (espesor_final_cm / 100)
        * rules.factor_volumetrico
    )

    peso_cobrado = max(total_real_kg, peso_vol_kg)
    bultos_fisicos = max(1, math.ceil(total_real_kg / rules.max_peso_bulto_kg))

    return {
        "bulto": bulto_nombre,
        "base_cm": f"{max_w:.1f}x{max_h:.1f}",
        "espesor_sin_embalaje_cm": espesor_sin_embalaje_cm,
        "embalaje_cm": rules.embalaje_cm,
        "espesor_final_cm": espesor_final_cm,
        "peso_real_kg": total_real_kg,
        "peso_vol_kg": peso_vol_kg,
        "peso_cobrado_kg": peso_cobrado,
        "bultos_fisicos": bultos_fisicos
    }, detail

def process_campaign(campaign_file, dir_file, tariff_file, rules):
    dir_df = pd.read_excel(dir_file)
    tariff_df = read_tariffs(tariff_file)
    material_ref_df = load_material_reference(rules)
    dir_lookup = prepare_dir_lookup(dir_df)
    dir_lookup, rut_status = filter_dir_by_rut(dir_lookup, getattr(rules, "rut_cliente", ""))
    tariff_lookup, tariff_cols = prepare_tariff_lookup(tariff_df)

    wb = load_workbook(campaign_file, data_only=True)
    rm_seen = set()
    interior_seen = set()
    detail_rows, bundle_rows, alerts = [], [], []
    m2_base_rows = []

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        material_columns = {}
        for c in range(1, ws.max_column + 1):
            header = ws.cell(rules.fila_encabezados_materiales, c).value
            if header:
                material_columns[c] = str(header)

        for r in range(rules.fila_inicio_datos, ws.max_row + 1):
            codigo = ws.cell(r, rules.columna_codigo_default).value
            comuna_directa = ws.cell(r, 1).value if rules.comuna_directa_columna_a else None

            if rules.comuna_directa_columna_a:
                if comuna_directa is None or str(comuna_directa).strip() == "":
                    continue
                codigo_norm = normalize_code(codigo) if codigo is not None else f"{sheet_name}-{r}"
                comuna = normalize_location_text(comuna_directa)
                comuna_status = "Comuna tomada desde columna A"
            else:
                if codigo is None or str(codigo).strip() == "":
                    continue
                codigo_norm = normalize_code(codigo)
                comuna, comuna_status = lookup_comuna(codigo_norm, dir_lookup)

            tariff_row, tariff_status = lookup_tariff(comuna, tariff_lookup)
            if tariff_row is not None:
                tipo_destino = normalize_text(tariff_row.get(tariff_cols["tipo_col"]))
                medio = normalize_text(tariff_row.get(tariff_cols["medio_col"])) if tariff_cols["medio_col"] else ""
            else:
                tipo_destino = "SIN TARIFA"
                medio = ""

            parsed_items = []
            for c, material_text in material_columns.items():
                qty = ws.cell(r, c).value
                if not isinstance(qty, (int, float)) or qty <= 0:
                    continue
                dims = parse_dimensions_cm(material_text)
                if not dims:
                    alerts.append({"pestaña": sheet_name, "codigo": codigo_norm, "tipo": "Material sin medida", "detalle": material_text})
                    continue
                w, h = dims
                espesor_mm, espesor_fuente = parse_espesor_mm(material_text, rules.espesor_default_mm)
                gramaje = parse_gramaje_gm2(material_text)
                material_type = infer_material_type(material_text)

                # Fallback de espesor desde base referencial si no fue detectado en planilla.
                if material_ref_df is not None and "Default" in str(espesor_fuente):
                    ref_match_esp = find_material_reference(material_text, material_ref_df)
                    if ref_match_esp is not None:
                        ref_row_esp, keyword_esp = ref_match_esp
                        _, _, esp_ref = get_ref_values(ref_row_esp, material_ref_df)
                        if esp_ref is not None and esp_ref > 0:
                            espesor_mm = esp_ref
                            espesor_fuente = f"Base referencial materiales | match: {keyword_esp}"


                # Registro independiente de M² base.
                # Se calcula antes de separar en rollo, tubo o bulto plano.
                # Esto asegura que bond/adhesivo separado siga incluido en los M² totales.
                m2_base_rows.append({
                    "pestaña": sheet_name,
                    "codigo": codigo_norm,
                    "comuna": comuna or "NO ENCONTRADA",
                    "material": material_text,
                    "tipo_material": material_type,
                    "cantidad": qty,
                    "medida_original_material_cm": f"{w:.1f}x{h:.1f}",
                    "m2_base_material": round((w / 100) * (h / 100) * qty, 4),
                    "clasificacion_bulto": "ROLLO BOND/ADHESIVO" if material_type == "ROLLO BOND ADHESIVO" else "BULTO PLANO/CONSOLIDADO"
                })

                parsed_items.append({
                    "material": material_text, "material_type": material_type, "qty": qty,
                    "w_cm": w, "h_cm": h, "espesor_mm": espesor_mm,
                    "espesor_fuente": espesor_fuente, "gramaje": gramaje,
                    "m2_base_material": round((w / 100) * (h / 100) * qty, 4)
                })

            if not parsed_items:
                bundle_rows.append({
                    "pestaña": sheet_name, "codigo": codigo_norm, "comuna": comuna or "NO ENCONTRADA",
                    "estado_comuna": comuna_status, "estado_tarifa": tariff_status,
                    "tipo_destino": tipo_destino, "medio": medio, "bulto": "SIN BULTO",
                    "base_cm": "0x0", "espesor_final_cm": 0, "peso_real_kg": 0,
                    "peso_vol_kg": 0, "peso_cobrado_kg": 0, "bultos_fisicos": 0,
                    "tarifa_base": 0, "adicional_interior": 0, "costo_total": 0,
                    "observacion": "NO SE COBRA: sin materiales con medidas válidas"
                })
                continue

            grupos = []

            # Regla especial:
            # Papel bond y adhesivos se separan en formato rollo con altura máxima 180 cm.
            rollos = []
            if rules.separar_bond_adhesivo_rollo:
                rollos = [i for i in parsed_items if i["material_type"] == "ROLLO BOND ADHESIVO"]

            restantes = [i for i in parsed_items if i["material_type"] != "ROLLO BOND ADHESIVO"]

            if rules.separar_parante_madera:
                parantes = [i for i in restantes if i["material_type"] == "PARANTE MADERA"]
                otros = [i for i in restantes if i["material_type"] != "PARANTE MADERA"]

                if parantes:
                    grupos.append(("BULTO 1 - PARANTE DE MADERA", parantes, False))
                if otros:
                    grupos.append(("BULTO 2 - RESTO CONSOLIDADO", otros, False))
            else:
                if restantes:
                    grupos.append(("BULTO CONSOLIDADO", restantes, False))

            if rollos:
                grupos.append(("BULTO ROLLO - PAPEL BOND / ADHESIVO", rollos, True))

            for bulto_nombre, items, formato_rollo in grupos:
                bulto, detalle = build_bulto(items, bulto_nombre, rules, formato_rollo=formato_rollo, ref_df=material_ref_df)
                if not bulto:
                    continue

                destino_key = f"{codigo_norm}|{comuna}|{bulto_nombre if 'RM' not in tipo_destino else ''}"
                costo, tarifa_base, adicional_int, obs_tarifa = calculate_tariff_cost(
                    tariff_row, tariff_cols, bulto["peso_cobrado_kg"], tipo_destino,
                    destino_key if "RM" not in tipo_destino else f"{codigo_norm}|{comuna}",
                    rm_seen, interior_seen, rules
                )

                obs = obs_tarifa
                if bulto["peso_real_kg"] > rules.max_peso_bulto_kg:
                    obs += f" | Dividir en {bulto['bultos_fisicos']} bultos por peso físico máximo"

                bundle_rows.append({
                    "pestaña": sheet_name, "codigo": codigo_norm, "comuna": comuna or "NO ENCONTRADA",
                    "estado_comuna": comuna_status, "estado_tarifa": tariff_status,
                    "tipo_destino": tipo_destino, "medio": medio, "bulto": bulto["bulto"],
                    "base_cm": bulto["base_cm"],
                    "espesor_sin_embalaje_cm": bulto["espesor_sin_embalaje_cm"],
                    "embalaje_cm": bulto["embalaje_cm"],
                    "espesor_final_cm": bulto["espesor_final_cm"],
                    "peso_real_kg": bulto["peso_real_kg"],
                    "peso_vol_kg": bulto["peso_vol_kg"],
                    "peso_cobrado_kg": bulto["peso_cobrado_kg"],
                    "bultos_fisicos": bulto["bultos_fisicos"],
                    "tarifa_base": tarifa_base,
                    "adicional_interior": adicional_int,
                    "costo_total": costo,
                    "observacion": obs
                })

                for d in detalle:
                    d.update({
                        "pestaña": sheet_name, "codigo": codigo_norm, "comuna": comuna or "NO ENCONTRADA",
                        "tipo_destino": tipo_destino, "medio": medio
                    })
                    detail_rows.append(d)

    detail_df = pd.DataFrame(detail_rows)
    bundle_df = pd.DataFrame(bundle_rows)
    alerts_df = pd.DataFrame(alerts)

    # Control M² independiente del despacho.
    # No depende de si el material quedó en rollo o en bulto plano.
    m2_base_df = pd.DataFrame(m2_base_rows)

    if not m2_base_df.empty:
        m2_control_df = m2_base_df.copy()
        m2_control_df["bulto"] = "CONTROL M2 BASE MATERIAL"
        m2_control_df["medio"] = ""
        m2_control_df["tipo_destino"] = ""
        m2_control_df["medida_cm"] = m2_control_df["medida_original_material_cm"]
        m2_control_df["base_utilizada_cm"] = "NO APLICA - M2 BASE"
        m2_control_df["piezas_por_capa"] = ""
        m2_control_df["capas"] = ""
        m2_control_df["espesor_unit_mm"] = ""
        m2_control_df["fuente_espesor"] = ""
        m2_control_df["espesor_total_cm"] = ""
        m2_control_df["gramaje_gm2"] = ""
        m2_control_df["m2_material"] = m2_control_df["m2_base_material"]
        m2_control_df["peso_real_kg"] = ""
        m2_control_df["observacion_material"] = "Control M2: calculado antes de separar rollo/bulto"

        # Evita duplicar en vista operacional si ya hay detalle, pero lo usa como fuente de resumen.
        # Se deja en el detalle para auditoría y para que el Excel siempre tenga base m2 completa.
        detail_df = pd.concat([detail_df, m2_control_df], ignore_index=True) if not detail_df.empty else m2_control_df

    total_base = float(bundle_df["costo_total"].sum()) if not bundle_df.empty else 0.0
    summary = {
        "costo_base": total_base,
        "costo_mas_5": total_base * (1 + rules.recargo_operativo),
        "valor_final": (total_base * (1 + rules.recargo_operativo)) / rules.divisor_margen,
        "destinos": int(bundle_df[["codigo","comuna"]].drop_duplicates().shape[0]) if not bundle_df.empty else 0,
        "bultos": int(bundle_df["bultos_fisicos"].sum()) if not bundle_df.empty else 0,
        "peso_real_total": float(bundle_df["peso_real_kg"].sum()) if not bundle_df.empty else 0,
        "peso_vol_total": float(bundle_df["peso_vol_kg"].sum()) if not bundle_df.empty else 0,
        "alertas": int(len(alerts_df)),
        "estado_rut": rut_status if "rut_status" in locals() else ""
    }
    return summary, bundle_df, detail_df, alerts_df
