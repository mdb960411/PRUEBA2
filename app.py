import tempfile
import zipfile
import random
import shutil
from email.utils import formataddr
from email.message import EmailMessage
import smtplib
import re
import traceback
import json
import uuid
from datetime import datetime
import math
import unicodedata
import difflib
from pathlib import Path
import pandas as pd
import streamlit as st
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak, PageBreak
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.pagesizes import letter, landscape
from reportlab.lib.units import cm

from core.config import RulesConfig
from core.processor import process_campaign
from core.exporter import export_quote_excel


def normalize_manual_text(value):
    if value is None:
        return ""
    return str(value).strip().upper()

def normalize_manual_location_text(value):
    if value is None:
        return ""
    text = str(value).strip().upper()
    text = unicodedata.normalize("NFD", text)
    text = "".join(ch for ch in text if unicodedata.category(ch) != "Mn")
    text = text.replace("Ñ", "N")
    text = text.replace("’", " ").replace("'", " ")
    text = text.replace(".", " ").replace(",", " ")
    text = text.replace("-", " ").replace("_", " ")
    text = text.replace("/", " ")
    text = text.replace("EST ", "ESTACION ")
    text = " ".join(text.split())
    return text

def manual_safe_float(value, default=0.0):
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

def manual_find_col(df, keys):
    for c in df.columns:
        cu = str(c).strip().upper()
        for k in keys:
            if k in cu:
                return c
    return None

def manual_load_tariffs(path):
    xls = pd.ExcelFile(path)
    sheet = "TARIFAS" if "TARIFAS" in xls.sheet_names else xls.sheet_names[0]
    df = pd.read_excel(path, sheet_name=sheet)
    return df

def manual_lookup_tariff(df, comuna):
    comuna_norm = normalize_manual_location_text(comuna)
    dest_col = manual_find_col(df, ["DESTINO", "DEST"])
    if dest_col is None:
        raise ValueError("La base de tarifas no tiene columna DESTINO.")

    work = df.copy()
    work["_DESTINO_NORM"] = work[dest_col].apply(normalize_manual_location_text)

    exact = work[work["_DESTINO_NORM"] == comuna_norm]
    if len(exact) > 0:
        return exact.iloc[0], "OK exacto normalizado"

    contains = work[work["_DESTINO_NORM"].str.contains(comuna_norm, na=False, regex=False)]
    if len(contains) > 0:
        return contains.iloc[0], "OK parcial normalizado"

    reverse = work[work["_DESTINO_NORM"].apply(lambda x: x in comuna_norm if isinstance(x, str) else False)]
    if len(reverse) > 0:
        return reverse.iloc[0], "OK inverso normalizado"

    destinos = work["_DESTINO_NORM"].dropna().astype(str).unique().tolist()
    matches = difflib.get_close_matches(comuna_norm, destinos, n=1, cutoff=0.82)

    if matches:
        match = matches[0]
        fuzzy = work[work["_DESTINO_NORM"] == match]
        if len(fuzzy) > 0:
            return fuzzy.iloc[0], f"OK aproximado: {comuna_norm} → {match}"

    return None, f"Comuna sin tarifa: {comuna_norm}"

def manual_calculate_cost(tariff_row, tariff_df, comuna, peso_cobrado, cantidad_bultos, rm_unico=True, interior_unico=True):
    if tariff_row is None:
        return {"tipo": "SIN TARIFA", "medio": "", "tarifa_base": 0, "adicional": 0, "costo": 0, "observacion": "Sin tarifa: no cobrado"}

    tipo_col = manual_find_col(tariff_df, ["TIPO"])
    medio_col = manual_find_col(tariff_df, ["MEDIO"])
    adicional_col = manual_find_col(tariff_df, ["ADICIONAL", "ADIC"])
    tramo_0_5 = manual_find_col(tariff_df, ["0-5", "0 A 5", "0_5"])
    tramo_5_10 = manual_find_col(tariff_df, ["5-10", "5 A 10"])
    tramo_10_15 = manual_find_col(tariff_df, ["10-15", "10 A 15"])
    tramo_15_20 = manual_find_col(tariff_df, ["15-20", "15 A 20"])
    tope_col = manual_find_col(tariff_df, ["TOPE"])
    exceso_col = manual_find_col(tariff_df, ["EXCESO", "KILO EXCESO"])

    tipo = normalize_manual_text(tariff_row.get(tipo_col)) if tipo_col else ""
    medio = normalize_manual_text(tariff_row.get(medio_col)) if medio_col else ""

    base_0_5 = manual_safe_float(tariff_row.get(tramo_0_5))
    base_5_10 = manual_safe_float(tariff_row.get(tramo_5_10))
    base_10_15 = manual_safe_float(tariff_row.get(tramo_10_15))
    base_15_20 = manual_safe_float(tariff_row.get(tramo_15_20))
    tope = manual_safe_float(tariff_row.get(tope_col), 20)
    exceso = manual_safe_float(tariff_row.get(exceso_col), 0)
    adicional = manual_safe_float(tariff_row.get(adicional_col), 0)

    es_aereo = ("AEREO" in tipo or "AÉREO" in tipo or "AEREO" in medio or "AÉREO" in medio or "AIR" in tipo or "AIR" in medio)

    if es_aereo:
        if exceso <= 0:
            return {"tipo": tipo, "medio": medio, "tarifa_base": 0, "adicional": 0, "costo": 0, "observacion": "Aéreo sin valor kg exceso: no cobrado"}
        costo_aereo = peso_cobrado * exceso
        return {"tipo": tipo, "medio": medio, "tarifa_base": costo_aereo, "adicional": 0, "costo": costo_aereo, "observacion": f"Aéreo: {peso_cobrado:.2f} kg x valor kg exceso {exceso:.0f}"}

    if peso_cobrado <= 5:
        base = base_0_5
    elif peso_cobrado <= 10:
        base = base_5_10 or base_0_5
    elif peso_cobrado <= 15:
        base = base_10_15 or base_5_10 or base_0_5
    elif peso_cobrado <= 20:
        base = base_15_20 or base_10_15 or base_5_10 or base_0_5
    else:
        base = base_15_20 or base_10_15 or base_5_10 or base_0_5
        if exceso > 0:
            base += max(0, peso_cobrado - tope) * exceso

    adicional_aplicado = 0
    obs = "Cotización manual"
    if "RM" in tipo:
        costo = base
        obs += " | RM: cobro base único"
    else:
        costo = base
        if "INTERIOR" in tipo and adicional > 0:
            adicional_aplicado = adicional
            costo += adicional_aplicado
            obs += " | Interior: adicional aplicado una vez"
        if cantidad_bultos > 1:
            costo = (base * cantidad_bultos) + adicional_aplicado
            obs += f" | Región: base multiplicada por {cantidad_bultos} bultos"

    return {"tipo": tipo, "medio": medio, "tarifa_base": base, "adicional": adicional_aplicado, "costo": costo, "observacion": obs}



def generar_resumen_bultos_general(bundle_df, detail_df):
    """
    Genera un resumen ejecutivo de bultos.
    Función global obligatoria para evitar NameError en Streamlit.
    """
    if bundle_df is None or bundle_df.empty:
        return "No hay bultos calculados para resumir."

    partes = []

    if "bulto" in bundle_df.columns:
        for bulto, grupo in bundle_df.groupby("bulto", dropna=False):
            medidas = []
            if "base_cm" in grupo.columns:
                medidas = grupo["base_cm"].dropna().astype(str).value_counts().head(3).index.tolist()

            peso_prom = grupo["peso_cobrado_kg"].mean() if "peso_cobrado_kg" in grupo.columns else 0
            cantidad = len(grupo)

            contenido = ""
            if detail_df is not None and not detail_df.empty and "bulto" in detail_df.columns:
                sub = detail_df[detail_df["bulto"] == bulto]
                if not sub.empty:
                    col = "tipo_material" if "tipo_material" in sub.columns else "material"
                    if col in sub.columns:
                        contenido = ", ".join(sub[col].dropna().astype(str).value_counts().head(4).index.tolist())

            partes.append(
                f"{bulto}: {cantidad} bulto(s), medidas frecuentes {', '.join(medidas) if medidas else 's/i'}, "
                f"peso cobrado prom. {peso_prom:.1f} kg"
                + (f", contenido: {contenido}" if contenido else "")
            )
    else:
        partes.append(f"Total bultos calculados: {len(bundle_df)}")

    return " | ".join(partes)


def generar_resumen_m2_materiales(detail_df):
    """
    Calcula M² por material usando base original/control M2.
    Función global obligatoria para evitar NameError.
    """
    if detail_df is None or detail_df.empty:
        return None, "No hay detalle de materiales para calcular M²."

    df = detail_df.copy()

    if "bulto" in df.columns:
        control = df[df["bulto"].astype(str).str.upper() == "CONTROL M2 BASE MATERIAL"].copy()
        if not control.empty:
            df = control

    if "m2_base_material" in df.columns:
        df["m2_calculo_final"] = pd.to_numeric(df["m2_base_material"], errors="coerce").fillna(0)
    elif "m2_material" in df.columns:
        df["m2_calculo_final"] = pd.to_numeric(df["m2_material"], errors="coerce").fillna(0)
    elif "medida_original_material_cm" in df.columns and "cantidad" in df.columns:
        def calc_m2_base(row):
            try:
                medida = str(row.get("medida_original_material_cm", "")).replace(",", ".").lower()
                if "x" not in medida:
                    return 0
                a, b = medida.split("x")[:2]
                qty = float(row.get("cantidad", 0) or 0)
                return round((float(a.strip()) / 100) * (float(b.strip()) / 100) * qty, 4)
            except Exception:
                return 0
        df["m2_calculo_final"] = df.apply(calc_m2_base, axis=1)
    elif "medida_cm" in df.columns and "cantidad" in df.columns:
        def calc_m2(row):
            try:
                medida = str(row.get("medida_cm", "")).replace(",", ".").lower()
                if "x" not in medida:
                    return 0
                a, b = medida.split("x")[:2]
                qty = float(row.get("cantidad", 0) or 0)
                return round((float(a.strip()) / 100) * (float(b.strip()) / 100) * qty, 4)
            except Exception:
                return 0
        df["m2_calculo_final"] = df.apply(calc_m2, axis=1)
    else:
        return None, "No existen columnas suficientes para calcular M²."

    material_col = "material" if "material" in df.columns else "tipo_material"

    resumen = (
        df.groupby(material_col, dropna=False)["m2_calculo_final"]
        .sum()
        .reset_index()
        .rename(columns={material_col: "Material", "m2_calculo_final": "M2 total"})
        .sort_values("M2 total", ascending=False)
    )

    total_m2 = resumen["M2 total"].sum()
    texto = f"Total general cotizado: {total_m2:.2f} m². " + " | ".join(
        f"{row['Material']}: {row['M2 total']:.2f} m²"
        for _, row in resumen.head(12).iterrows()
    )

    return resumen, texto



def _parse_medida_bulto_camion(base_cm):
    """
    Lee medidas desde textos como:
    - 120.0x80.0
    - 180.0x24.0x24.0 TUBO
    Retorna largo, ancho, alto en cm.
    Para bultos planos sin tercera medida, usa el espesor_final_cm luego.
    """
    try:
        text = str(base_cm).upper().replace("TUBO", "").replace(",", ".").strip()
        parts = [p.strip() for p in text.split("X") if p.strip()]
        nums = []
        for p in parts:
            cleaned = ""
            for ch in p:
                if ch.isdigit() or ch == ".":
                    cleaned += ch
                elif cleaned:
                    break
            if cleaned:
                nums.append(float(cleaned))
        if len(nums) >= 3:
            return nums[0], nums[1], nums[2]
        if len(nums) >= 2:
            return nums[0], nums[1], None
    except Exception:
        pass
    return 0, 0, None


def calcular_cubicacion_camiones(bundle_df, tipo_carga="Granel"):
    """
    Cubica la carga total en camiones cerrados.

    Camiones disponibles:
    S  = 5 m3 / 2 pallets / $30.000
    M  = 15 m3 / 6 pallets / $90.000
    L  = 22 m3 / 9 pallets / $120.000
    XL = 30 m3 / 12 pallets / $150.000

    Reglas:
    - Granel: agrega 1 peoneta por cada camión/viaje.
    - Paletizada: calcula pallets SHEP 100x120 y agrega 1 hora grúa.
    """
    camiones = [
        {"Camión": "S", "M3 capacidad": 5, "Pallet capacidad": 2, "Valor camión": 30000, "Servicio": "Inser"},
        {"Camión": "M", "M3 capacidad": 15, "Pallet capacidad": 6, "Valor camión": 90000, "Servicio": "Externo"},
        {"Camión": "L", "M3 capacidad": 22, "Pallet capacidad": 9, "Valor camión": 120000, "Servicio": "Externo"},
        {"Camión": "XL", "M3 capacidad": 30, "Pallet capacidad": 12, "Valor camión": 150000, "Servicio": "Externo"},
    ]

    valor_peoneta = 30000
    valor_grua = 20000
    pallet_largo = 120
    pallet_ancho = 100
    pallet_area_m2 = (pallet_largo / 100) * (pallet_ancho / 100)

    if bundle_df is None or bundle_df.empty:
        return {
            "resumen": {
                "Tipo carga": tipo_carga,
                "M3 total": 0,
                "Pallets estimados": 0,
                "Camión recomendado": "",
                "Viajes": 0,
                "Costo camiones": 0,
                "Peoneta": 0,
                "Grúa": 0,
                "Costo total camión": 0,
            },
            "detalle_bultos": pd.DataFrame(),
            "alternativas": pd.DataFrame(camiones)
        }

    detalle = []
    total_m3 = 0
    total_area_piso_m2 = 0
    total_bultos_fisicos = 0

    for _, row in bundle_df.iterrows():
        base = row.get("base_cm", "")
        largo, ancho, alto_parseado = _parse_medida_bulto_camion(base)

        alto = alto_parseado
        if alto is None or alto <= 0:
            alto = float(row.get("espesor_final_cm", 0) or 0)

        bultos_fisicos = int(row.get("bultos_fisicos", row.get("bultos", 1)) or 1)

        largo_m = max(largo, 0) / 100
        ancho_m = max(ancho, 0) / 100
        alto_m = max(alto, 0) / 100

        m3_unit = largo_m * ancho_m * alto_m
        m3_total_linea = m3_unit * bultos_fisicos

        area_piso_unit = largo_m * ancho_m
        area_piso_total = area_piso_unit * bultos_fisicos

        pallets_linea = 0
        if tipo_carga.lower().startswith("pal"):
            # Estimación por área de piso sobre pallet SHEP 100x120.
            # Siempre mínimo 1 pallet si existe carga física.
            pallets_linea = max(1, math.ceil(area_piso_total / pallet_area_m2)) if area_piso_total > 0 else 0

        total_m3 += m3_total_linea
        total_area_piso_m2 += area_piso_total
        total_bultos_fisicos += bultos_fisicos

        detalle.append({
            "Bulto": row.get("bulto", ""),
            "Medida base": base,
            "Largo cm": largo,
            "Ancho cm": ancho,
            "Alto/Espesor cm": alto,
            "Bultos físicos": bultos_fisicos,
            "M3 unitario": round(m3_unit, 4),
            "M3 total línea": round(m3_total_linea, 4),
            "Área piso total m2": round(area_piso_total, 4),
            "Pallets estimados línea": pallets_linea,
        })

    if tipo_carga.lower().startswith("pal"):
        pallets_estimados = max(1, math.ceil(total_area_piso_m2 / pallet_area_m2)) if total_area_piso_m2 > 0 else 0
    else:
        pallets_estimados = 0

    alternativas = []

    for cam in camiones:
        viajes_m3 = math.ceil(total_m3 / cam["M3 capacidad"]) if cam["M3 capacidad"] > 0 else 0
        viajes_pallet = 0
        if tipo_carga.lower().startswith("pal"):
            viajes_pallet = math.ceil(pallets_estimados / cam["Pallet capacidad"]) if cam["Pallet capacidad"] > 0 else 0

        viajes = max(1, viajes_m3, viajes_pallet) if total_m3 > 0 else 0
        costo_camiones = viajes * cam["Valor camión"]

        peoneta = valor_peoneta * viajes if tipo_carga.lower().startswith("gra") and viajes > 0 else 0
        grua = valor_grua * viajes if tipo_carga.lower().startswith("pal") and viajes > 0 else 0

        costo_total = costo_camiones + peoneta + grua

        alternativas.append({
            "Camión": cam["Camión"],
            "Servicio": cam["Servicio"],
            "Capacidad m3": cam["M3 capacidad"],
            "Capacidad pallets": cam["Pallet capacidad"],
            "Viajes requeridos": viajes,
            "Costo camiones": costo_camiones,
            "Peoneta": peoneta,
            "Grúa 1 hora": grua,
            "Costo total": costo_total,
        })

    alt_df = pd.DataFrame(alternativas)
    recomendado = alt_df.sort_values(["Costo total", "Viajes requeridos", "Capacidad m3"]).iloc[0].to_dict() if not alt_df.empty else {}

    resumen = {
        "Tipo carga": tipo_carga,
        "M3 total": round(total_m3, 3),
        "Área piso total m2": round(total_area_piso_m2, 3),
        "Bultos físicos": int(total_bultos_fisicos),
        "Pallets estimados": int(pallets_estimados),
        "Camión recomendado": recomendado.get("Camión", ""),
        "Servicio": recomendado.get("Servicio", ""),
        "Viajes": int(recomendado.get("Viajes requeridos", 0)),
        "Costo camiones": int(recomendado.get("Costo camiones", 0)),
        "Peoneta": int(recomendado.get("Peoneta", 0)),
        "Grúa": int(recomendado.get("Grúa 1 hora", 0)),
        "Costo total camión": int(recomendado.get("Costo total", 0)),
    }

    return {
        "resumen": resumen,
        "detalle_bultos": pd.DataFrame(detalle),
        "alternativas": alt_df
    }





def _mejor_base_pallet(largo, ancho, alto, pallet_largo=120, pallet_ancho=100):
    """
    Busca la orientación de base que permite poner más bultos sobre un pallet SHEP 120x100.

    Regla solicitada:
    - Para carga paletizada se considera que la altura del paquete también puede operar como base.
    - Por lo tanto prueba las combinaciones:
        largo x ancho
        largo x alto
        ancho x alto
      y sus rotaciones.
    """
    dimensiones = [
        ("Largo x Ancho", float(largo), float(ancho)),
        ("Largo x Alto", float(largo), float(alto)),
        ("Ancho x Alto", float(ancho), float(alto)),
    ]

    mejor = {
        "Orientación base": "",
        "Base largo cm": 0,
        "Base ancho cm": 0,
        "Unidades por pallet": 0,
        "Ocupación teórica %": 0,
    }

    for nombre, a, b in dimensiones:
        if a <= 0 or b <= 0:
            continue

        opciones = [
            (a, b),
            (b, a),
        ]

        for x, y in opciones:
            unidades = int((pallet_largo // x) * (pallet_ancho // y)) if x > 0 and y > 0 else 0
            unidades_alt = int((pallet_largo // y) * (pallet_ancho // x)) if x > 0 and y > 0 else 0

            if unidades_alt > unidades:
                unidades = unidades_alt
                x, y = y, x

            ocup = ((x * y * unidades) / (pallet_largo * pallet_ancho)) * 100 if unidades > 0 else 0

            if unidades > mejor["Unidades por pallet"]:
                mejor = {
                    "Orientación base": nombre,
                    "Base largo cm": x,
                    "Base ancho cm": y,
                    "Unidades por pallet": unidades,
                    "Ocupación teórica %": round(ocup, 1),
                }

    return mejor


def _crear_unidades_palletizables(bultos_df):
    """
    Expande cada línea de bultos en unidades individuales con su mejor base sobre pallet.
    """
    unidades = []

    for _, row in bultos_df.iterrows():
        nombre = str(row.get("Tipo bulto", "Bulto"))
        cantidad = int(row.get("Cantidad", 0) or 0)
        largo = float(row.get("Largo cm", 0) or 0)
        ancho = float(row.get("Ancho cm", 0) or 0)
        alto = float(row.get("Alto cm", 0) or 0)
        peso_unit = float(row.get("Peso unit kg", 0) or 0)

        if cantidad <= 0 or largo <= 0 or ancho <= 0 or alto <= 0:
            continue

        orient = _mejor_base_pallet(largo, ancho, alto)

        base_l = orient["Base largo cm"]
        base_a = orient["Base ancho cm"]

        if base_l <= 0 or base_a <= 0:
            continue

        for i in range(cantidad):
            unidades.append({
                "Tipo bulto": nombre,
                "Base largo cm": base_l,
                "Base ancho cm": base_a,
                "Orientación base": orient["Orientación base"],
                "Peso kg": peso_unit,
                "Area cm2": base_l * base_a,
                "Medida original cm": f"{largo:.1f}x{ancho:.1f}x{alto:.1f}",
            })

    # First Fit Decreasing por área
    unidades = sorted(unidades, key=lambda x: x["Area cm2"], reverse=True)
    return unidades


def _empacar_pallets_optimo(bultos_df, pallet_largo=120, pallet_ancho=100):
    """
    Empaque aproximado 2D por filas/shelves sobre pallet 120x100.
    Intenta unificar la mayor cantidad de bultos dentro de cada pallet.
    """
    unidades = _crear_unidades_palletizables(bultos_df)
    pallets = []

    def cabe_en_pallet(pallet, item):
        # Intenta poner en fila actual
        for rotar in [False, True]:
            w = item["Base largo cm"] if not rotar else item["Base ancho cm"]
            h = item["Base ancho cm"] if not rotar else item["Base largo cm"]

            if w <= 0 or h <= 0:
                continue

            if pallet["x_cursor"] + w <= pallet_largo and pallet["y_cursor"] + h <= pallet_ancho:
                return {
                    "x": pallet["x_cursor"],
                    "y": pallet["y_cursor"],
                    "w": w,
                    "h": h,
                    "rotado": rotar,
                    "nueva_fila": False,
                }

            # Nueva fila
            nueva_y = pallet["y_cursor"] + pallet["fila_alto"]
            if w <= pallet_largo and nueva_y + h <= pallet_ancho:
                return {
                    "x": 0,
                    "y": nueva_y,
                    "w": w,
                    "h": h,
                    "rotado": rotar,
                    "nueva_fila": True,
                }

        return None

    for item in unidades:
        colocado = False

        for pallet in pallets:
            pos = cabe_en_pallet(pallet, item)

            if pos is not None:
                item_layout = item.copy()
                item_layout.update({
                    "Pallet": pallet["Pallet"],
                    "x": pos["x"],
                    "y": pos["y"],
                    "w": pos["w"],
                    "h": pos["h"],
                    "Rotado": pos["rotado"],
                })

                pallet["items"].append(item_layout)
                pallet["area_usada"] += pos["w"] * pos["h"]
                pallet["peso_total"] += item.get("Peso kg", 0)

                if pos["nueva_fila"]:
                    pallet["x_cursor"] = pos["w"]
                    pallet["y_cursor"] = pos["y"]
                    pallet["fila_alto"] = pos["h"]
                else:
                    pallet["x_cursor"] += pos["w"]
                    pallet["fila_alto"] = max(pallet["fila_alto"], pos["h"])

                colocado = True
                break

        if not colocado:
            pallet = {
                "Pallet": len(pallets) + 1,
                "items": [],
                "x_cursor": 0,
                "y_cursor": 0,
                "fila_alto": 0,
                "area_usada": 0,
                "peso_total": 0,
            }

            pos = cabe_en_pallet(pallet, item)

            if pos is None:
                # Si no cabe ni orientado, se asigna pallet dedicado y se marca como excedido.
                pos = {
                    "x": 0,
                    "y": 0,
                    "w": min(item["Base largo cm"], pallet_largo),
                    "h": min(item["Base ancho cm"], pallet_ancho),
                    "rotado": False,
                    "nueva_fila": False,
                }
                item["Observación pallet"] = "Bulto excede base pallet; requiere manejo especial"
            else:
                item["Observación pallet"] = "OK"

            item_layout = item.copy()
            item_layout.update({
                "Pallet": pallet["Pallet"],
                "x": pos["x"],
                "y": pos["y"],
                "w": pos["w"],
                "h": pos["h"],
                "Rotado": pos["rotado"],
            })

            pallet["items"].append(item_layout)
            pallet["area_usada"] += pos["w"] * pos["h"]
            pallet["peso_total"] += item.get("Peso kg", 0)

            if pos["nueva_fila"]:
                pallet["x_cursor"] = pos["w"]
                pallet["y_cursor"] = pos["y"]
                pallet["fila_alto"] = pos["h"]
            else:
                pallet["x_cursor"] = pos["w"]
                pallet["fila_alto"] = pos["h"]

            pallets.append(pallet)

    resumen_pallets = []
    detalle_items = []

    for pallet in pallets:
        ocup = (pallet["area_usada"] / (pallet_largo * pallet_ancho)) * 100
        tipos = {}
        for item in pallet["items"]:
            tipos[item["Tipo bulto"]] = tipos.get(item["Tipo bulto"], 0) + 1
            detalle_items.append(item)

        resumen_pallets.append({
            "Pallet": pallet["Pallet"],
            "Bultos en pallet": len(pallet["items"]),
            "Composición": " | ".join([f"{k}: {v}" for k, v in tipos.items()]),
            "Ocupación base %": round(ocup, 1),
            "Peso total kg": round(pallet["peso_total"], 2),
        })

    return pd.DataFrame(resumen_pallets), pd.DataFrame(detalle_items)


def calcular_camion_independiente(bultos_df, tipo_carga):
    """
    Cubicación independiente para carga a un solo destino en Santiago.
    Para carga paletizada optimiza cuántos bultos caben en cada pallet SHEP 120x100.
    """
    camiones = [
        {"Camión": "S", "M3 capacidad": 5, "Pallet capacidad": 2, "Valor camión": 30000, "Servicio": "Inser"},
        {"Camión": "M", "M3 capacidad": 15, "Pallet capacidad": 6, "Valor camión": 90000, "Servicio": "Externo"},
        {"Camión": "L", "M3 capacidad": 22, "Pallet capacidad": 9, "Valor camión": 120000, "Servicio": "Externo"},
        {"Camión": "XL", "M3 capacidad": 30, "Pallet capacidad": 12, "Valor camión": 150000, "Servicio": "Externo"},
    ]

    valor_peoneta = 30000
    valor_grua = 20000
    pallet_largo_cm = 120
    pallet_ancho_cm = 100
    pallet_area_m2 = (pallet_largo_cm / 100) * (pallet_ancho_cm / 100)

    detalle = []
    total_m3 = 0
    total_area_piso_m2 = 0
    total_bultos = 0
    total_peso = 0

    orientaciones = []

    for _, row in bultos_df.iterrows():
        nombre = str(row.get("Tipo bulto", "Bulto"))
        cantidad = int(row.get("Cantidad", 0) or 0)
        largo = float(row.get("Largo cm", 0) or 0)
        ancho = float(row.get("Ancho cm", 0) or 0)
        alto = float(row.get("Alto cm", 0) or 0)
        peso_unit = float(row.get("Peso unit kg", 0) or 0)

        if cantidad <= 0 or largo <= 0 or ancho <= 0 or alto <= 0:
            continue

        m3_unit = (largo / 100) * (ancho / 100) * (alto / 100)
        m3_linea = m3_unit * cantidad

        area_piso_unit = (largo / 100) * (ancho / 100)
        area_piso_linea = area_piso_unit * cantidad

        peso_linea = peso_unit * cantidad

        orient = _mejor_base_pallet(largo, ancho, alto)
        unidades_por_pallet = orient["Unidades por pallet"]
        pallets_teoricos_linea = math.ceil(cantidad / unidades_por_pallet) if unidades_por_pallet > 0 else cantidad

        total_m3 += m3_linea
        total_area_piso_m2 += area_piso_linea
        total_bultos += cantidad
        total_peso += peso_linea

        detalle.append({
            "Tipo bulto": nombre,
            "Cantidad": cantidad,
            "Medida cm": f"{largo:.1f}x{ancho:.1f}x{alto:.1f}",
            "M3 unitario": round(m3_unit, 4),
            "M3 total": round(m3_linea, 4),
            "Área piso m2 tradicional": round(area_piso_linea, 4),
            "Peso total kg": round(peso_linea, 2),
            "Mejor orientación pallet": orient["Orientación base"],
            "Base usada pallet cm": f'{orient["Base largo cm"]:.1f}x{orient["Base ancho cm"]:.1f}',
            "Unidades por pallet si fuera solo": unidades_por_pallet,
            "Pallets teóricos línea": pallets_teoricos_linea,
        })

        orientaciones.append({
            "Tipo bulto": nombre,
            "Medida original cm": f"{largo:.1f}x{ancho:.1f}x{alto:.1f}",
            **orient
        })

    detalle_df = pd.DataFrame(detalle)
    orientaciones_df = pd.DataFrame(orientaciones)

    if tipo_carga == "Paletizada":
        resumen_pallets_df, detalle_pallets_df = _empacar_pallets_optimo(
            bultos_df,
            pallet_largo=pallet_largo_cm,
            pallet_ancho=pallet_ancho_cm
        )
        pallets_estimados = len(resumen_pallets_df)
    else:
        resumen_pallets_df = pd.DataFrame()
        detalle_pallets_df = pd.DataFrame()
        pallets_estimados = 0

    alternativas = []
    for cam in camiones:
        viajes_m3 = math.ceil(total_m3 / cam["M3 capacidad"]) if total_m3 > 0 else 0
        viajes_pallet = 0

        if tipo_carga == "Paletizada" and pallets_estimados > 0:
            viajes_pallet = math.ceil(pallets_estimados / cam["Pallet capacidad"])

        viajes = max(viajes_m3, viajes_pallet, 1) if total_m3 > 0 else 0

        costo_camion = viajes * cam["Valor camión"]
        peoneta = valor_peoneta * viajes if tipo_carga == "Granel" and viajes > 0 else 0
        grua = valor_grua * viajes if tipo_carga == "Paletizada" and viajes > 0 else 0
        costo_total = costo_camion + peoneta + grua

        alternativas.append({
            "Camión": cam["Camión"],
            "Servicio": cam["Servicio"],
            "Capacidad m3": cam["M3 capacidad"],
            "Capacidad pallets": cam["Pallet capacidad"],
            "Viajes requeridos": viajes,
            "Costo camión": costo_camion,
            "Peoneta": peoneta,
            "Grúa 1 hora": grua,
            "Costo total": costo_total,
        })

    alt_df = pd.DataFrame(alternativas)
    recomendado = alt_df.sort_values(["Costo total", "Viajes requeridos", "Capacidad m3"]).iloc[0].to_dict() if total_m3 > 0 and not alt_df.empty else {}

    resumen = {
        "Tipo carga": tipo_carga,
        "Destino": "Santiago",
        "Total bultos": int(total_bultos),
        "M3 total": round(total_m3, 3),
        "Área piso total m2": round(total_area_piso_m2, 3),
        "Peso total kg": round(total_peso, 2),
        "Pallets estimados": int(pallets_estimados),
        "Camión recomendado": recomendado.get("Camión", ""),
        "Servicio": recomendado.get("Servicio", ""),
        "Viajes": int(recomendado.get("Viajes requeridos", 0)),
        "Costo camión": int(recomendado.get("Costo camión", 0)),
        "Peoneta": int(recomendado.get("Peoneta", 0)),
        "Grúa 1 hora": int(recomendado.get("Grúa 1 hora", 0)),
        "Costo total": int(recomendado.get("Costo total", 0)),
    }

    return {
        "resumen": resumen,
        "detalle": detalle_df,
        "alternativas": alt_df,
        "orientaciones": orientaciones_df,
        "resumen_pallets": resumen_pallets_df,
        "detalle_pallets": detalle_pallets_df,
    }





def _pdf_money(value):
    try:
        return f"${float(value):,.0f}".replace(",", ".")
    except Exception:
        return str(value)


def _pdf_clean(value, max_len=70):
    text = "" if value is None else str(value)
    text = text.replace("<", " ").replace(">", " ").replace("&", "y")
    if len(text) > max_len:
        text = text[:max_len - 3] + "..."
    return text


def _pdf_prepare_df(df, cols=None, max_rows=35):
    if df is None or getattr(df, "empty", True):
        return None
    work = df.copy()
    if cols:
        existing = [c for c in cols if c in work.columns]
        if existing:
            work = work[existing]
    work = work.head(max_rows).copy()
    return work.astype(str)


def _pdf_add_table(elements, title, df, styles, max_cols=8):
    if df is None or getattr(df, "empty", True):
        return
    if len(df.columns) > max_cols:
        df = df.iloc[:, :max_cols]
    elements.append(Paragraph(f"<b>{_pdf_clean(title)}</b>", styles["Heading2"]))
    data = [[Paragraph(_pdf_clean(c, 40), styles["SmallHeader"]) for c in df.columns]]
    for _, row in df.iterrows():
        data.append([Paragraph(_pdf_clean(v, 65), styles["SmallCell"]) for v in row.tolist()])
    page_width = landscape(letter)[0] - 2.2 * cm
    col_width = page_width / max(1, len(df.columns))
    table = Table(data, colWidths=[col_width] * len(df.columns), repeatRows=1)
    table.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#0B67D1")),
        ("TEXTCOLOR", (0,0), (-1,0), colors.white),
        ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
        ("GRID", (0,0), (-1,-1), 0.35, colors.HexColor("#C7D2E2")),
        ("BACKGROUND", (0,1), (-1,-1), colors.HexColor("#F8FBFF")),
        ("VALIGN", (0,0), (-1,-1), "TOP"),
        ("LEFTPADDING", (0,0), (-1,-1), 5),
        ("RIGHTPADDING", (0,0), (-1,-1), 5),
        ("TOPPADDING", (0,0), (-1,-1), 5),
        ("BOTTOMPADDING", (0,0), (-1,-1), 5),
    ]))
    elements.append(table)
    elements.append(Spacer(1, 12))


def generar_pdf_profesional(tipo, resumen, tablas=None, observaciones=None, filename="cotizacion.pdf"):
    """Genera PDF profesional para los 3 formatos: planilla, manual y camiones."""
    pdf_path = Path(tempfile.gettempdir()) / filename
    doc = SimpleDocTemplate(
        str(pdf_path),
        pagesize=landscape(letter),
        rightMargin=1.1*cm,
        leftMargin=1.1*cm,
        topMargin=1.0*cm,
        bottomMargin=1.0*cm,
    )
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(name="SmallCell", parent=styles["BodyText"], fontSize=7, leading=8))
    styles.add(ParagraphStyle(name="SmallHeader", parent=styles["BodyText"], fontSize=7, leading=8, textColor=colors.white, fontName="Helvetica-Bold"))
    styles.add(ParagraphStyle(name="Muted", parent=styles["BodyText"], fontSize=8, textColor=colors.HexColor("#5B6B7D")))
    elements = []
    title_color = colors.HexColor("#063B6D")
    elements.append(Paragraph(f"<font color='#063B6D'><b>{_pdf_clean(tipo).upper()}</b></font>", styles["Title"]))
    elements.append(Paragraph("Documento profesional de respaldo generado por Cotizador Logistico Inteligente.", styles["Muted"]))
    elements.append(Spacer(1, 12))
    resumen_items = [[Paragraph("Concepto", styles["SmallHeader"]), Paragraph("Valor", styles["SmallHeader"] )]]
    for k, v in (resumen or {}).items():
        resumen_items.append([Paragraph(_pdf_clean(k, 60), styles["SmallCell"]), Paragraph(_pdf_clean(v, 80), styles["SmallCell"])])
    resumen_table = Table(resumen_items, colWidths=[7*cm, 18*cm])
    resumen_table.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#13B981")),
        ("TEXTCOLOR", (0,0), (-1,0), colors.white),
        ("GRID", (0,0), (-1,-1), 0.35, colors.HexColor("#C7D2E2")),
        ("BACKGROUND", (0,1), (-1,-1), colors.HexColor("#F8FBFF")),
        ("VALIGN", (0,0), (-1,-1), "TOP"),
    ]))
    elements.append(Paragraph("<b>Resumen ejecutivo</b>", styles["Heading2"]))
    elements.append(resumen_table)
    elements.append(Spacer(1, 14))
    if tablas:
        for title, df, cols, max_rows in tablas:
            pdf_df = _pdf_prepare_df(df, cols=cols, max_rows=max_rows)
            _pdf_add_table(elements, title, pdf_df, styles)
    obs = observaciones or []
    if obs:
        elements.append(Paragraph("<b>Observaciones</b>", styles["Heading2"]))
        for item in obs:
            elements.append(Paragraph(f"- {_pdf_clean(item, 130)}", styles["BodyText"]))
    elements.append(Spacer(1, 12))
    elements.append(Paragraph("Este documento respalda los datos calculados por el sistema. Sujeto a validacion operacional final.", styles["Muted"]))
    doc.build(elements)
    return pdf_path



def _normalizar_categoria_pdf(valor):
    if valor is None:
        return ""
    texto = str(valor).upper().strip()
    reemplazos = {
        "Á": "A",
        "É": "E",
        "Í": "I",
        "Ó": "O",
        "Ú": "U",
        "Ñ": "N",
    }
    for a, b in reemplazos.items():
        texto = texto.replace(a, b)
    texto = texto.replace(".", " ").replace(",", " ").replace("-", " ").replace("_", " ")
    texto = " ".join(texto.split())
    return texto


def _categoria_destino_pdf(row):
    """
    Categorización corregida para PDF.

    No debe depender de la comuna por sí sola, porque "Santiago" puede aparecer
    como texto operativo y contaminar categorías. Se priorizan campos logísticos:

    1. Medio / tipo aéreo.
    2. Tipo destino RM.
    3. Tipo destino Interior.
    4. Región para el resto.

    Si existen columnas específicas, se usan primero:
    - tipo_destino
    - tipo
    - medio
    - observacion
    """

    tipo_destino = _normalizar_categoria_pdf(row.get("tipo_destino", ""))
    tipo = _normalizar_categoria_pdf(row.get("tipo", ""))
    medio = _normalizar_categoria_pdf(row.get("medio", ""))
    observacion = _normalizar_categoria_pdf(row.get("observacion", ""))
    estado_tarifa = _normalizar_categoria_pdf(row.get("estado_tarifa", ""))

    texto_prioritario = " ".join([tipo_destino, tipo, medio])

    # 1. Aéreo tiene prioridad absoluta.
    if (
        "AEREO" in texto_prioritario
        or "AEREO" in observacion
        or "AEREO" in estado_tarifa
        or "AIR" in texto_prioritario
    ):
        return "Aéreo"

    # 2. RM / Región Metropolitana.
    # Evita clasificar como RM solo por comuna o textos genéricos.
    if (
        tipo_destino in ["RM", "R M"]
        or tipo == "RM"
        or "REGION METROPOLITANA" in texto_prioritario
        or "METROPOLITANA" in texto_prioritario
        or "RM" in texto_prioritario.split()
    ):
        return "RM"

    # 3. Interior.
    if "INTERIOR" in texto_prioritario or "INTERIOR" in observacion:
        return "Interior"

    # 4. Región.
    return "Región"


def resumen_pdf_categorias_destino(bundle_df):
    """
    Resumen acotado para PDF:
    cantidad de destinos por categoría y gasto por categoría.

    Corrección:
    - Se cuenta destino único por comuna/código cuando existe.
    - Se clasifica por tipo/medio logístico, no por comuna.
    - Si un destino tiene varios bultos, se cuenta una vez en destinos.
    """
    if bundle_df is None or bundle_df.empty:
        return pd.DataFrame(columns=["Categoría", "Destinos", "Bultos", "Peso cobrado kg", "Costo total"])

    df = bundle_df.copy()
    df["Categoría"] = df.apply(_categoria_destino_pdf, axis=1)

    # Identificador de destino único.
    if "codigo" in df.columns and "comuna" in df.columns:
        df["_DESTINO_UNICO"] = df["codigo"].astype(str).str.strip() + " | " + df["comuna"].astype(str).str.strip()
    elif "comuna" in df.columns:
        df["_DESTINO_UNICO"] = df["comuna"].astype(str).str.strip()
    elif "destino" in df.columns:
        df["_DESTINO_UNICO"] = df["destino"].astype(str).str.strip()
    else:
        df["_DESTINO_UNICO"] = df.index.astype(str)

    # Columnas numéricas seguras.
    if "peso_cobrado_kg" not in df.columns:
        df["peso_cobrado_kg"] = 0
    if "costo_total" not in df.columns:
        # Fallbacks por nombres posibles.
        for possible in ["costo", "costo_base", "total", "valor"]:
            if possible in df.columns:
                df["costo_total"] = df[possible]
                break
        else:
            df["costo_total"] = 0

    df["peso_cobrado_kg"] = pd.to_numeric(df["peso_cobrado_kg"], errors="coerce").fillna(0)
    df["costo_total"] = pd.to_numeric(df["costo_total"], errors="coerce").fillna(0)

    resumen = (
        df.groupby("Categoría", dropna=False)
        .agg(
            Destinos=("_DESTINO_UNICO", "nunique"),
            Bultos=("Categoría", "count"),
            **{
                "Peso cobrado kg": ("peso_cobrado_kg", "sum"),
                "Costo total": ("costo_total", "sum"),
            }
        )
        .reset_index()
    )

    orden = {"RM": 1, "Región": 2, "Interior": 3, "Aéreo": 4}
    resumen["_orden"] = resumen["Categoría"].map(orden).fillna(99)
    resumen = resumen.sort_values("_orden").drop(columns=["_orden"])

    resumen["Peso cobrado kg"] = resumen["Peso cobrado kg"].round(2)
    resumen["Costo total"] = resumen["Costo total"].apply(lambda x: _pdf_money(x))

    return resumen[["Categoría", "Destinos", "Bultos", "Peso cobrado kg", "Costo total"]]



def resumen_pdf_m2_acotado(detail_df):
    """
    Resumen de M2 para PDF. Usa control M2 base si existe.
    """
    if detail_df is None or detail_df.empty:
        return pd.DataFrame(columns=["Material", "M2 total"])

    df = detail_df.copy()

    if "bulto" in df.columns:
        control = df[df["bulto"].astype(str).str.upper() == "CONTROL M2 BASE MATERIAL"].copy()
        if not control.empty:
            df = control

    if "m2_base_material" in df.columns:
        df["m2_pdf"] = pd.to_numeric(df["m2_base_material"], errors="coerce").fillna(0)
    elif "m2_material" in df.columns:
        df["m2_pdf"] = pd.to_numeric(df["m2_material"], errors="coerce").fillna(0)
    elif "medida_original_material_cm" in df.columns and "cantidad" in df.columns:
        def calc(row):
            try:
                medida = str(row.get("medida_original_material_cm", "")).replace(",", ".").lower()
                if "x" not in medida:
                    return 0
                a, b = medida.split("x")[:2]
                qty = float(row.get("cantidad", 0) or 0)
                return (float(a.strip()) / 100) * (float(b.strip()) / 100) * qty
            except Exception:
                return 0
        df["m2_pdf"] = df.apply(calc, axis=1)
    else:
        return pd.DataFrame(columns=["Material", "M2 total"])

    material_col = "material" if "material" in df.columns else "tipo_material"
    resumen = (
        df.groupby(material_col, dropna=False)["m2_pdf"]
        .sum()
        .reset_index()
        .rename(columns={material_col: "Material", "m2_pdf": "M2 total"})
        .sort_values("M2 total", ascending=False)
    )

    resumen["M2 total"] = resumen["M2 total"].round(2)

    total = resumen["M2 total"].sum()
    resumen = resumen.head(12)
    resumen = pd.concat([
        resumen,
        pd.DataFrame([{"Material": "TOTAL GENERAL", "M2 total": round(total, 2)}])
    ], ignore_index=True)

    return resumen



# ============================================================
# MÓDULO DE SOLICITUDES USUARIO / ADMIN
# ============================================================

SOLICITUDES_DIR = Path("solicitudes")
SOLICITUDES_DIR.mkdir(exist_ok=True)

ADMIN_PASSWORD_DEFAULT = "admin123"


def _solicitudes_metadata_path():
    return SOLICITUDES_DIR / "solicitudes.json"


def cargar_solicitudes():
    path = _solicitudes_metadata_path()
    if not path.exists():
        return []
    try:
        with open(path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return []


def guardar_solicitudes(data):
    path = _solicitudes_metadata_path()
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def cargar_clientes_dir():
    """
    Desplegable de clientes.
    REGLA OBLIGATORIA:
    - Debe mostrar: RUT + NOMBRE
    - No debe usar REGIÓN/RUTA/COMUNA/CÓDIGO como nombre de cliente.
    - Según la DIR definitiva, las columnas correctas son:
      RUT, NOMBRE, CODIGO, COMUNA, REGION
    """
    try:
        path = Path("data") / "DIR_master.xlsx"
        if not path.exists():
            return ["Cliente nuevo / no registrado"]

        df = pd.read_excel(path)

        # Columnas exactas esperadas.
        rut_col = None
        nombre_col = None

        for c in df.columns:
            if str(c).strip().upper() == "RUT":
                rut_col = c
            if str(c).strip().upper() == "NOMBRE":
                nombre_col = c

        # Fallback controlado si cambian nombres, pero sin usar columnas logísticas.
        if rut_col is None:
            for c in df.columns:
                if "RUT" in str(c).strip().upper():
                    rut_col = c
                    break

        if nombre_col is None:
            columnas_prohibidas = ["REGION", "REGIÓN", "RUTA", "COMUNA", "CODIGO", "CÓDIGO", "DESPACHO", "DESTINO"]
            for c in df.columns:
                cu = str(c).strip().upper()
                if any(p in cu for p in columnas_prohibidas):
                    continue
                if cu in ["NOMBRE", "CLIENTE", "RAZON SOCIAL", "RAZÓN SOCIAL", "EMPRESA"] or "NOMBRE" in cu:
                    nombre_col = c
                    break

        if rut_col is None or nombre_col is None:
            return ["Cliente nuevo / no registrado"]

        base = df[[rut_col, nombre_col]].copy()
        base[rut_col] = base[rut_col].astype(str).str.strip()
        base[nombre_col] = base[nombre_col].astype(str).str.strip()

        clientes = []
        for _, row in base.iterrows():
            rut = row[rut_col]
            nombre = row[nombre_col]

            if not rut or rut.upper() == "NAN":
                continue
            if not nombre or nombre.upper() == "NAN":
                continue

            # FORMATO SOLICITADO: RUT + NOMBRE
            clientes.append(f"{rut} | {nombre}")

        clientes = sorted(set(clientes))
        return ["Cliente nuevo / no registrado"] + clientes

    except Exception:
        return ["Cliente nuevo / no registrado"]



def generar_nombre_cotizacion(cliente):
    """
    Genera nombre de cotización por cliente con correlativo único:
    NOMBRECLIENTE_00001

    Entrada esperada del selector:
    RUT | NOMBRE

    Reglas:
    - Si viene RUT | NOMBRE, usa NOMBRE para el nombre de cotización.
    - No usa ruta, región ni comuna.
    - Correlativo independiente por cliente.
    """
    solicitudes = cargar_solicitudes()

    def limpiar_nombre_cliente(valor):
        texto = str(valor or "").strip()

        if "|" in texto:
            partes = [p.strip() for p in texto.split("|") if p.strip()]
            if len(partes) >= 2:
                texto = partes[-1]
            elif partes:
                texto = partes[0]

        texto = texto.upper()

        reemplazos = {
            "Á": "A",
            "É": "E",
            "Í": "I",
            "Ó": "O",
            "Ú": "U",
            "Ñ": "N",
        }
        for a, b in reemplazos.items():
            texto = texto.replace(a, b)

        texto = re.sub(r"[^A-Z0-9]+", "_", texto)
        texto = re.sub(r"_+", "_", texto).strip("_")

        return texto[:40] if texto else "CLIENTE"

    cliente_clean = limpiar_nombre_cliente(cliente)
    prefijo = cliente_clean + "_"
    correlativos = []

    for s in solicitudes:
        nombre = str(s.get("nombre_cotizacion", ""))
        if nombre.startswith(prefijo):
            try:
                correlativos.append(int(nombre.split("_")[-1]))
            except Exception:
                pass

    siguiente = max(correlativos) + 1 if correlativos else 1

    return f"{cliente_clean}_{siguiente:05d}"


def guardar_nueva_solicitud(
    tipo_solicitud,
    archivo,
    nombre,
    correo,
    cliente,
    comentario,
    estructura=None,
    cotizacion_manual=None,
    camion_manual=None
):
    solicitudes = cargar_solicitudes()
    solicitud_id = datetime.now().strftime("%Y%m%d%H%M%S") + "_" + uuid.uuid4().hex[:8]
    carpeta = SOLICITUDES_DIR / solicitud_id
    carpeta.mkdir(parents=True, exist_ok=True)

    archivo_path = ""
    archivo_nombre = ""

    if archivo is not None:
        archivo_nombre = archivo.name
        archivo_path_obj = carpeta / archivo_nombre
        with open(archivo_path_obj, "wb") as f:
            f.write(archivo.getbuffer())
        archivo_path = str(archivo_path_obj)

    nombre_cotizacion = generar_nombre_cotizacion(cliente or "CLIENTE")

    registro = {
        "id": solicitud_id,
        "nombre_cotizacion": nombre_cotizacion,
        "fecha": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "estado": "Pendiente",
        "tipo_solicitud": tipo_solicitud,
        "nombre": nombre,
        "correo": correo,
        "cliente": cliente,
        "comentario": comentario,
        "archivo": archivo_path,
        "archivo_nombre": archivo_nombre,
        "estructura": estructura or {},
        "cotizacion_manual": cotizacion_manual or {},
        "camion_manual": camion_manual or {},
    }

    solicitudes.append(registro)
    guardar_solicitudes(solicitudes)
    return registro


def actualizar_estado_solicitud(solicitud_id, nuevo_estado, nota_admin=""):
    solicitudes = cargar_solicitudes()
    for s in solicitudes:
        if s.get("id") == solicitud_id:
            s["estado"] = nuevo_estado
            s["nota_admin"] = nota_admin
            s["fecha_actualizacion"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            break
    guardar_solicitudes(solicitudes)



def _guardar_archivo_resultado_solicitud(solicitud_id, filename, source_path):
    carpeta = SOLICITUDES_DIR / solicitud_id / "resultados"
    carpeta.mkdir(parents=True, exist_ok=True)
    destino = carpeta / filename
    shutil.copy(source_path, destino)
    return str(destino)



def _fmt_money_pdf(value):
    try:
        return f"${float(value):,.0f}".replace(",", ".")
    except Exception:
        return str(value)


def _crear_pdf_simple_solicitud(titulo, resumen, tablas=None, observaciones=None, filename="cotizacion.pdf"):
    """
    PDF compacto y profesional para adjuntar al correo.
    """
    pdf_path = Path(tempfile.gettempdir()) / filename

    doc = SimpleDocTemplate(
        str(pdf_path),
        pagesize=letter,
        rightMargin=35,
        leftMargin=35,
        topMargin=35,
        bottomMargin=30
    )

    styles = getSampleStyleSheet()
    elements = []

    elements.append(Paragraph(f"<b>{titulo}</b>", styles["Title"]))
    elements.append(Spacer(1, 12))
    elements.append(Paragraph(
        "Documento generado automáticamente por el Cotizador Logístico Inteligente.",
        styles["BodyText"]
    ))
    elements.append(Spacer(1, 16))

    resumen_data = [["Concepto", "Valor"]]
    for k, v in (resumen or {}).items():
        resumen_data.append([str(k), str(v)])

    table = Table(resumen_data, colWidths=[230, 260])
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0B67D1")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("GRID", (0, 0), (-1, -1), 0.45, colors.HexColor("#AAB7C4")),
        ("BACKGROUND", (0, 1), (-1, -1), colors.HexColor("#F7FAFC")),
        ("FONTSIZE", (0, 0), (-1, -1), 9),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ]))
    elements.append(Paragraph("<b>Resumen ejecutivo</b>", styles["Heading2"]))
    elements.append(table)
    elements.append(Spacer(1, 16))

    if tablas:
        for titulo_tabla, df in tablas:
            if df is None or df.empty:
                continue

            view = df.copy()
            if len(view) > 15:
                view = view.head(15)

            data = [view.columns.astype(str).tolist()] + view.astype(str).values.tolist()
            t = Table(data)
            t.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#13B981")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#AAB7C4")),
                ("BACKGROUND", (0, 1), (-1, -1), colors.HexColor("#F8FBFF")),
                ("FONTSIZE", (0, 0), (-1, -1), 7),
            ]))
            elements.append(Paragraph(f"<b>{titulo_tabla}</b>", styles["Heading2"]))
            elements.append(t)
            elements.append(Spacer(1, 14))

    if observaciones:
        elements.append(Paragraph("<b>Observaciones</b>", styles["Heading2"]))
        for obs in observaciones:
            elements.append(Paragraph(f"• {obs}", styles["BodyText"]))

    elements.append(Spacer(1, 12))
    elements.append(Paragraph(
        "Documento válido como respaldo ejecutivo de la cotización. Sujeto a validación operacional final.",
        styles["BodyText"]
    ))

    doc.build(elements)
    return pdf_path


def generar_pdf_manual_individual(nombre_cotizacion, manual_df, resumen):
    resumen_pdf = {
        "Cotización": nombre_cotizacion,
        "Tipo": "Cotización individual a 1 destino",
        "Comuna": resumen.get("Comuna", ""),
        "Peso cobrado kg": resumen.get("Peso cobrado kg", ""),
        "Costo base": _fmt_money_pdf(resumen.get("Costo base", 0)),
        "Costo +5%": _fmt_money_pdf(resumen.get("Costo +5%", 0)),
        "Valor final": _fmt_money_pdf(resumen.get("Valor final", 0)),
        "Estado tarifa": resumen.get("Estado tarifa", ""),
    }

    return _crear_pdf_simple_solicitud(
        titulo="COTIZACIÓN LOGÍSTICA INDIVIDUAL",
        resumen=resumen_pdf,
        tablas=[("Detalle de cotización", manual_df)],
        observaciones=[
            "Cotización correspondiente a un destino individual.",
            "El valor fue calculado según tarifa, peso real/volumétrico y reglas configuradas.",
            "El detalle operativo completo se encuentra disponible en Excel."
        ],
        filename=f"{nombre_cotizacion}.pdf"
    )


def generar_pdf_camion_individual(nombre_cotizacion, resumen_camion, alternativas, detalle):
    resumen_pdf = {
        "Cotización": nombre_cotizacion,
        "Tipo": "Cubicación / cotización de camión",
        "Destino": resumen_camion.get("Destino", "Santiago"),
        "Tipo carga": resumen_camion.get("Tipo carga", ""),
        "Total bultos": resumen_camion.get("Total bultos", ""),
        "M3 total": resumen_camion.get("M3 total", ""),
        "Peso total kg": resumen_camion.get("Peso total kg", ""),
        "Pallets estimados": resumen_camion.get("Pallets estimados", ""),
        "Camión recomendado": resumen_camion.get("Camión recomendado", ""),
        "Viajes": resumen_camion.get("Viajes", ""),
        "Costo camión": _fmt_money_pdf(resumen_camion.get("Costo camión", 0)),
        "Peoneta": _fmt_money_pdf(resumen_camion.get("Peoneta", 0)),
        "Grúa 1 hora": _fmt_money_pdf(resumen_camion.get("Grúa 1 hora", 0)),
        "Costo total": _fmt_money_pdf(resumen_camion.get("Costo total", 0)),
    }

    tablas = []
    if alternativas is not None and not alternativas.empty:
        cols = [c for c in ["Camión", "Servicio", "Capacidad m3", "Capacidad pallets", "Viajes requeridos", "Costo total"] if c in alternativas.columns]
        tablas.append(("Alternativas de camiones", alternativas[cols] if cols else alternativas))

    if detalle is not None and not detalle.empty:
        tablas.append(("Detalle resumido de bultos", detalle))

    return _crear_pdf_simple_solicitud(
        titulo="COTIZACIÓN LOGÍSTICA CAMIÓN SANTIAGO",
        resumen=resumen_pdf,
        tablas=tablas,
        observaciones=[
            "Cotización independiente para carga destinada a Santiago.",
            "Carga granel considera peoneta por camión/viaje.",
            "Carga paletizada considera hora de grúa por camión/viaje.",
            "El detalle completo se encuentra disponible en Excel."
        ],
        filename=f"{nombre_cotizacion}.pdf"
    )


def procesar_solicitud_automaticamente(registro):
    """
    Procesa internamente una solicitud nueva y guarda resultados para el Admin.
    El usuario NO ve los resultados.

    Soporta:
    - Cotización con planilla.
    - Cotización individual 1 destino.
    - Cubicación de camiones.
    """
    resultado = {
        "procesada": False,
        "estado_proceso": "No procesada",
        "error": "",
        "resumen": {},
        "tablas": {},
        "archivos": {}
    }

    try:
        tipo = registro.get("tipo_solicitud", "")
        solicitud_id = registro.get("id", "")
        estructura = registro.get("estructura", {}) or {}

        if tipo == "Cotización con planilla":
            archivo_path = Path(registro.get("archivo", ""))

            if not archivo_path.exists():
                raise FileNotFoundError("No se encontró la planilla enviada por el usuario.")

            # Reglas base desde estructura indicada por usuario.
            reglas_usuario = RulesConfig(
                embalaje_cm=2.0,
                max_peso_bulto_kg=25.0,
                factor_volumetrico=250.0,
                recargo_operativo=0.05,
                divisor_margen=0.75,
                espesor_default_mm=1.0,
                cobrar_rm_una_vez_global=True,
                cobrar_adicional_interior_una_vez=True,
                fila_encabezados_materiales=int(estructura.get("fila_encabezados_materiales", 1) or 1),
                fila_inicio_datos=int(estructura.get("fila_inicio_datos", 2) or 2),
                columna_codigo_default=int(estructura.get("columna_codigo_local", 1) or 1),
                separar_parante_madera=True,
                separar_bond_adhesivo_rollo=True,
                altura_maxima_rollo_cm=180.0,
                rut_cliente="",
                usar_base_referencial_materiales=True,
                base_referencial_materiales_path="data/BASE_REFERENCIAL_MATERIALES.xlsx",
                comuna_directa_columna_a=bool(estructura.get("comuna_columna_a", False)),
            )

            output_path = SOLICITUDES_DIR / solicitud_id / "resultados" / "cotizacion_resultado.xlsx"
            output_path.parent.mkdir(parents=True, exist_ok=True)

            summary, bundle_df, detail_df, alerts_df = process_campaign(
                campaign_file=archivo_path,
                dir_file=DIR_MASTER_PATH,
                tariff_file=TARIFAS_PATH,
                rules=reglas_usuario
            )

            export_quote_excel(
                output_path,
                summary,
                bundle_df,
                detail_df,
                alerts_df
            )

            # PDF ejecutivo si existe función disponible.
            pdf_path = None
            try:
                if "generar_pdf_profesional" in globals():
                    resumen_m2_df, _ = generar_resumen_m2_materiales(detail_df)
                    pdf_path = generar_pdf_profesional(
                        tipo="Cotización por planilla - Prevalidación Admin",
                        resumen={
                            "Costo base": _pdf_money(summary.get("costo_base", 0)),
                            "Costo +5%": _pdf_money(summary.get("costo_mas_5", 0)),
                            "Valor final": _pdf_money(summary.get("valor_final", 0)),
                            "Destinos": summary.get("destinos", ""),
                            "Bultos": summary.get("bultos", ""),
                            "Estado": "Pendiente validación admin",
                        },
                        tablas=[
                            ("Resumen M2 materiales", resumen_m2_df, None, 20),
                        ],
                        observaciones=[
                            "Resultado calculado automáticamente al recibir la solicitud.",
                            "Pendiente validación del administrador.",
                        ],
                        filename=f"prevalidacion_{solicitud_id}.pdf"
                    )
            except Exception:
                pdf_path = None

            resultado["procesada"] = True
            resultado["estado_proceso"] = "Procesada automáticamente"
            resultado["resumen"] = summary
            resultado["tablas"] = {
                "bundle_df": bundle_df.to_dict(orient="records") if bundle_df is not None else [],
                "alerts_df": alerts_df.head(100).to_dict(orient="records") if alerts_df is not None else [],
            }
            resultado["archivos"] = {
                "excel": str(output_path),
                "pdf": str(pdf_path) if pdf_path else ""
            }

        elif tipo == "Cotización individual 1 destino":
            data = registro.get("cotizacion_manual", {}) or {}

            comuna = data.get("comuna", "")
            alto_cm = float(data.get("largo_cm", 0) or 0)
            ancho_cm = float(data.get("ancho_cm", 0) or 0)
            espesor_cm = float(data.get("alto_cm", 0) or 0)
            peso_real = float(data.get("peso_real_total_kg", 0) or 0)
            cantidad_bultos = int(data.get("cantidad_bultos", 1) or 1)

            if alto_cm <= 0 or ancho_cm <= 0 or espesor_cm <= 0:
                raise ValueError("Medidas insuficientes para cotización individual.")

            peso_vol = (alto_cm / 100) * (ancho_cm / 100) * (espesor_cm / 100) * 250.0
            peso_cobrado = max(peso_real, peso_vol)

            tariff_df_manual = manual_load_tariffs(TARIFAS_PATH)
            tariff_row, estado_tarifa = manual_lookup_tariff(tariff_df_manual, comuna)

            calc = manual_calculate_cost(
                tariff_row,
                tariff_df_manual,
                comuna,
                peso_cobrado,
                cantidad_bultos,
                rm_unico=True,
                interior_unico=True
            )

            costo_base = calc["costo"]
            costo_mas_5 = costo_base * 1.05
            valor_final = costo_mas_5 / 0.75

            manual_df = pd.DataFrame([{
                "Comuna": comuna.upper(),
                "Tipo destino": calc.get("tipo", ""),
                "Medio": calc.get("medio", ""),
                "Medida bulto cm": f"{alto_cm:.1f}x{ancho_cm:.1f}x{espesor_cm:.1f}",
                "Cantidad bultos": cantidad_bultos,
                "Peso real kg": peso_real,
                "Peso volumétrico kg": peso_vol,
                "Peso cobrado kg": peso_cobrado,
                "Tarifa base": calc.get("tarifa_base", 0),
                "Adicional interior": calc.get("adicional", 0),
                "Costo base": costo_base,
                "Costo +5%": costo_mas_5,
                "Valor final": valor_final,
                "Estado tarifa": estado_tarifa,
                "Observación": calc.get("observacion", ""),
            }])

            output_path = SOLICITUDES_DIR / solicitud_id / "resultados" / "cotizacion_individual.xlsx"
            output_path.parent.mkdir(parents=True, exist_ok=True)
            with pd.ExcelWriter(output_path, engine="xlsxwriter") as writer:
                manual_df.to_excel(writer, sheet_name="COTIZACION MANUAL", index=False)

            resumen_manual = {
                "Comuna": comuna.upper(),
                "Peso cobrado kg": round(peso_cobrado, 2),
                "Costo base": costo_base,
                "Costo +5%": costo_mas_5,
                "Valor final": valor_final,
                "Estado tarifa": estado_tarifa,
            }

            pdf_manual = generar_pdf_manual_individual(
                registro.get("nombre_cotizacion", solicitud_id),
                manual_df,
                resumen_manual
            )

            pdf_destino = SOLICITUDES_DIR / solicitud_id / "resultados" / f"{registro.get('nombre_cotizacion', solicitud_id)}.pdf"
            shutil.copy(pdf_manual, pdf_destino)

            resultado["procesada"] = True
            resultado["estado_proceso"] = "Procesada automáticamente"
            resultado["resumen"] = resumen_manual
            resultado["tablas"] = {"manual_df": manual_df.to_dict(orient="records")}
            resultado["archivos"] = {"excel": str(output_path), "pdf": str(pdf_destino)}

        elif tipo == "Cubicación de camiones":
            data = registro.get("camion_manual", {}) or {}
            bultos = data.get("bultos", []) or []
            tipo_carga = data.get("tipo_carga", "Granel")

            if not bultos:
                raise ValueError("No hay bultos para cubicación.")

            bultos_df = pd.DataFrame([
                {
                    "Tipo bulto": b.get("tipo_bulto", "Bulto"),
                    "Cantidad": b.get("cantidad", 0),
                    "Largo cm": b.get("largo_cm", 0),
                    "Ancho cm": b.get("ancho_cm", 0),
                    "Alto cm": b.get("alto_cm", 0),
                    "Peso unit kg": b.get("peso_unit_kg", 0),
                }
                for b in bultos
            ])

            camion_result = calcular_camion_independiente(bultos_df, tipo_carga)
            resumen = camion_result["resumen"]
            detalle = camion_result["detalle"]
            alternativas = camion_result["alternativas"]

            output_path = SOLICITUDES_DIR / solicitud_id / "resultados" / "cubicacion_camion.xlsx"
            output_path.parent.mkdir(parents=True, exist_ok=True)
            with pd.ExcelWriter(output_path, engine="xlsxwriter") as writer:
                pd.DataFrame([resumen]).to_excel(writer, sheet_name="RESUMEN", index=False)
                alternativas.to_excel(writer, sheet_name="ALTERNATIVAS", index=False)
                detalle.to_excel(writer, sheet_name="DETALLE_BULTOS", index=False)

            pdf_camion = generar_pdf_camion_individual(
                registro.get("nombre_cotizacion", solicitud_id),
                resumen,
                alternativas,
                detalle
            )

            pdf_destino = SOLICITUDES_DIR / solicitud_id / "resultados" / f"{registro.get('nombre_cotizacion', solicitud_id)}.pdf"
            shutil.copy(pdf_camion, pdf_destino)

            resultado["procesada"] = True
            resultado["estado_proceso"] = "Procesada automáticamente"
            resultado["resumen"] = resumen
            resultado["tablas"] = {
                "detalle": detalle.to_dict(orient="records"),
                "alternativas": alternativas.to_dict(orient="records"),
            }
            resultado["archivos"] = {"excel": str(output_path), "pdf": str(pdf_destino)}

    except Exception as e:
        resultado["procesada"] = False
        resultado["estado_proceso"] = "Error al procesar"
        resultado["error"] = str(e)
        resultado["traceback"] = traceback.format_exc()

    return resultado


def actualizar_resultado_solicitud(solicitud_id, resultado):
    solicitudes = cargar_solicitudes()
    for s in solicitudes:
        if s.get("id") == solicitud_id:
            s["resultado"] = resultado
            s["procesada"] = resultado.get("procesada", False)
            s["estado_proceso"] = resultado.get("estado_proceso", "")
            s["fecha_proceso"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            break
    guardar_solicitudes(solicitudes)



def _norm_region_text(value):
    if value is None:
        return ""
    text = str(value).strip().upper()
    text = unicodedata.normalize("NFD", text)
    text = "".join(ch for ch in text if unicodedata.category(ch) != "Mn")
    text = text.replace("Ñ", "N")
    text = text.replace(".", " ").replace(",", " ").replace("-", " ").replace("_", " ")
    return " ".join(text.split())


def _cargar_ruta_lookup_dir():
    """
    Carga la ruta de despacho desde la DIR.
    En la nueva DIR las columnas son:
    RUT, NOMBRE, CODIGO, COMUNA, REGION

    Para el resumen solicitado, REGION se usa como RUTA/REGIÓN DE DESPACHO.
    La relación se hace principalmente por CODIGO y como respaldo por COMUNA.
    """
    path = Path("data") / "DIR_master.xlsx"
    if not path.exists():
        return {}, {}

    try:
        df = pd.read_excel(path)
    except Exception:
        return {}, {}

    # Columnas exactas esperadas en la nueva base.
    codigo_col = None
    comuna_col = None
    ruta_col = None

    for c in df.columns:
        cu = str(c).strip().upper()
        if cu == "CODIGO":
            codigo_col = c
        elif cu == "COMUNA":
            comuna_col = c
        elif cu == "REGION":
            ruta_col = c

    # Fallbacks controlados
    if codigo_col is None:
        for c in df.columns:
            if "COD" in str(c).strip().upper():
                codigo_col = c
                break

    if comuna_col is None:
        for c in df.columns:
            if "COMUNA" in str(c).strip().upper():
                comuna_col = c
                break

    if ruta_col is None:
        for c in df.columns:
            cu = str(c).strip().upper()
            if "RUTA" in cu or "REGION" in cu or "REGIÓN" in cu:
                ruta_col = c
                break

    by_codigo = {}
    by_comuna = {}

    if ruta_col is None:
        return {}, {}

    for _, row in df.iterrows():
        ruta = str(row.get(ruta_col, "")).strip()
        if not ruta or ruta.upper() == "NAN":
            continue

        if codigo_col is not None:
            codigo = str(row.get(codigo_col, "")).strip()
            if codigo and codigo.upper() != "NAN":
                by_codigo[_norm_region_text(codigo)] = ruta

        if comuna_col is not None:
            comuna = str(row.get(comuna_col, "")).strip()
            if comuna and comuna.upper() != "NAN":
                by_comuna[_norm_region_text(comuna)] = ruta

    return by_codigo, by_comuna


def _resolver_ruta_fila(row, ruta_by_codigo, ruta_by_comuna):
    """
    Devuelve la ruta/region de despacho asociada al código o comuna.
    """
    # Si ya viene en el resultado, úsala.
    for c in ["ruta_despacho", "Ruta de despacho", "RUTA DE DESPACHO", "region", "REGION", "Región", "Ruta"]:
        if c in row and str(row.get(c, "")).strip():
            return str(row.get(c)).strip()

    # Primero por código, porque es el identificador más confiable.
    for c in ["codigo", "Código", "CODIGO", "cod", "COD", "local", "Local"]:
        if c in row:
            key = _norm_region_text(row.get(c, ""))
            if key in ruta_by_codigo:
                return ruta_by_codigo[key]

    # Respaldo por comuna.
    for c in ["comuna", "Comuna", "destino", "Destino"]:
        if c in row:
            key = _norm_region_text(row.get(c, ""))
            if key in ruta_by_comuna:
                return ruta_by_comuna[key]

    return "Sin ruta"





def _norm_region_text(value):
    if value is None:
        return ""
    text = str(value).strip().upper()
    text = text.replace("Á", "A").replace("É", "E").replace("Í", "I").replace("Ó", "O").replace("Ú", "U").replace("Ñ", "N")
    text = re.sub(r"[^A-Z0-9]+", " ", text)
    return " ".join(text.split())


def _dir_ruta_maps():
    """
    Usa DIR_master.xlsx:
    RUT | NOMBRE | CODIGO | COMUNA | REGION
    REGION se utiliza como ruta de despacho.
    """
    path = Path("data") / "DIR_master.xlsx"

    if not path.exists():
        return {}, {}

    try:
        df = pd.read_excel(path)
    except Exception:
        return {}, {}

    cols = {str(c).strip().upper(): c for c in df.columns}

    codigo_col = cols.get("CODIGO")
    comuna_col = cols.get("COMUNA")
    region_col = cols.get("REGION")

    by_codigo = {}
    by_comuna = {}

    if region_col is None:
        return {}, {}

    for _, row in df.iterrows():

        ruta = str(row.get(region_col, "")).strip()

        if not ruta or ruta.upper() == "NAN":
            continue

        if codigo_col is not None:
            codigo = str(row.get(codigo_col, "")).strip()

            if codigo and codigo.upper() != "NAN":
                by_codigo[_norm_region_text(codigo)] = ruta

        if comuna_col is not None:
            comuna = str(row.get(comuna_col, "")).strip()

            if comuna and comuna.upper() != "NAN":
                by_comuna[_norm_region_text(comuna)] = ruta

    return by_codigo, by_comuna


def _ruta_from_row(row, by_codigo, by_comuna):

    for c in ["codigo", "CODIGO", "Código", "cod", "COD", "local", "Local"]:

        if c in row:
            key = _norm_region_text(row.get(c, ""))

            if key in by_codigo:
                return by_codigo[key]

    for c in ["comuna", "COMUNA", "Comuna", "destino", "Destino"]:

        if c in row:
            key = _norm_region_text(row.get(c, ""))

            if key in by_comuna:
                return by_comuna[key]

    return "Sin ruta"



def generar_resumen_region_admin(bundle_records, detail_records=None):
    columnas = [
        "Ruta despacho",
        "Destinos",
        "Kg despachados",
        "M2 despachados",
        "Costo total",
        "$/kg promedio",
        "$/m2 promedio"
    ]

    if not bundle_records:
        return pd.DataFrame(columns=columnas)

    by_codigo, by_comuna = _dir_ruta_maps()

    b = pd.DataFrame(bundle_records).copy()

    b["Ruta despacho"] = b.apply(
        lambda r: _ruta_from_row(r, by_codigo, by_comuna),
        axis=1
    )

    if "codigo" in b.columns and "comuna" in b.columns:
        b["_dest"] = b["codigo"].astype(str) + "|" + b["comuna"].astype(str)
    else:
        b["_dest"] = b.index.astype(str)

    b["_kg"] = pd.to_numeric(
        b.get("peso_cobrado_kg", 0),
        errors="coerce"
    ).fillna(0)

    costo_cols = [
        "costo_total",
        "valor_final",
        "Valor final",
        "costo",
        "Costo total",
        "Costo base",
        "costo_base"
    ]

    b["_costo"] = 0
    for c in costo_cols:
        if c in b.columns:
            b["_costo"] = pd.to_numeric(
                b[c],
                errors="coerce"
            ).fillna(0)
            break

    m2_por_ruta = {}

    if detail_records:
        d = pd.DataFrame(detail_records).copy()

        m2_col = None
        for c in [
            "m2_base_material",
            "m2_material",
            "M2 total",
            "m2",
            "M2"
        ]:
            if c in d.columns:
                m2_col = c
                break

        if m2_col:
            d["_m2"] = pd.to_numeric(
                d[m2_col],
                errors="coerce"
            ).fillna(0)
        else:
            d["_m2"] = 0

        d["Ruta despacho"] = d.apply(
            lambda r: _ruta_from_row(r, by_codigo, by_comuna),
            axis=1
        )

        m2_por_ruta = (
            d.groupby("Ruta despacho")["_m2"]
            .sum()
            .to_dict()
        )

    resumen = (
        b.groupby("Ruta despacho")
        .agg(
            Destinos=("_dest", "nunique"),
            **{
                "Kg despachados": ("_kg", "sum"),
                "Costo total": ("_costo", "sum")
            }
        )
        .reset_index()
    )

    resumen["M2 despachados"] = (
        resumen["Ruta despacho"]
        .map(m2_por_ruta)
        .fillna(0)
    )

    resumen["$/kg promedio"] = resumen.apply(
        lambda r: round(r["Costo total"] / r["Kg despachados"], 2)
        if r["Kg despachados"] > 0 else 0,
        axis=1
    )

    resumen["$/m2 promedio"] = resumen.apply(
        lambda r: round(r["Costo total"] / r["M2 despachados"], 2)
        if r["M2 despachados"] > 0 else 0,
        axis=1
    )

    return resumen[columnas]

def obtener_config_smtp():
    """
    Lee configuración SMTP desde st.secrets.

    En Streamlit Cloud crear secrets.toml con:

    [smtp]
    host = "smtp.gmail.com"
    port = 587
    user = "correo@empresa.cl"
    password = "clave_app"
    sender_name = "Cotizador Logístico"
    sender_email = "correo@empresa.cl"
    """
    try:
        smtp = st.secrets.get("smtp", {})
    except Exception:
        smtp = {}

    return {
        "host": smtp.get("host", ""),
        "port": int(smtp.get("port", 587) or 587),
        "user": smtp.get("user", ""),
        "password": smtp.get("password", ""),
        "sender_name": smtp.get("sender_name", "Cotizador Logístico"),
        "sender_email": smtp.get("sender_email", smtp.get("user", "")),
    }


def smtp_configurado():
    cfg = obtener_config_smtp()
    return bool(cfg.get("host") and cfg.get("user") and cfg.get("password") and cfg.get("sender_email"))


def generar_cuerpo_correo_cotizacion(solicitud):
    nombre = solicitud.get("nombre", "")
    cliente = solicitud.get("cliente", "")
    nombre_cotizacion = solicitud.get("nombre_cotizacion", solicitud.get("id", ""))

    valor_aprobado = solicitud.get("valor_aprobado_admin", "")
    texto_valor = ""
    try:
        if valor_aprobado not in ["", None]:
            costo_base_aprobado = float(valor_aprobado)
            valor_final_recalculado = (costo_base_aprobado * 1.05) / 0.75
            texto_valor = f"\nValor final aprobado: ${valor_final_recalculado:,.0f}".replace(",", ".") + "\n"
    except Exception:
        texto_valor = ""

    return f"""Estimado/a {nombre},

Junto con saludar, informamos que la cotización solicitada para el cliente {cliente} ha sido revisada y aprobada.

Adjuntamos el resumen PDF correspondiente a la cotización {nombre_cotizacion}.{texto_valor}

El documento adjunto contiene el respaldo ejecutivo de la cotización. En caso de requerir mayor detalle operacional, este puede ser solicitado al área correspondiente.

Saludos cordiales,
Equipo de Cotizaciones Logísticas
"""



def _num_value(value):
    try:
        if isinstance(value, str):
            value = value.replace("$", "").replace(".", "").replace(",", ".").strip()
        return float(value or 0)
    except Exception:
        return 0.0


def _recalcular_resumen_con_valor_aprobado(solicitud):
    """
    Si Admin define un valor manual, este se interpreta como VALOR BASE APROBADO.

    Recalculo correcto:
    - Costo base aprobado = valor ingresado por Admin.
    - Costo +5% = costo base aprobado * 1.05.
    - Valor final = costo +5% / 0.75.
      Esto equivale a aplicar margen comercial 25%.

    En el PDF NO se muestran los valores automáticos originales.
    """
    resultado = solicitud.get("resultado", {}) or {}
    resumen_original = dict(resultado.get("resumen", {}) or {})

    valor_admin = solicitud.get("valor_aprobado_admin", None)

    if valor_admin in [None, ""]:
        return resumen_original, False

    costo_base_aprobado = _num_value(valor_admin)
    costo_mas_5 = costo_base_aprobado * 1.05
    valor_final = costo_mas_5 / 0.75 if costo_mas_5 else 0

    # Mantener solo información relevante no monetaria y reemplazar valores comerciales.
    resumen = {}

    for k, v in resumen_original.items():
        kl = str(k).lower()

        # Eliminar valores monetarios originales para evitar confusión en PDF.
        if (
            "costo" in kl
            or "valor" in kl
            or "tarifa" in kl
            or "$" in kl
            or "peoneta" in kl
            or "grúa" in kl
            or "grua" in kl
        ):
            continue

        resumen[k] = v

    resumen["Costo base aprobado Admin"] = costo_base_aprobado
    resumen["Costo +5% recalculado"] = costo_mas_5
    resumen["Valor final con margen 25%"] = valor_final
    resumen["Ajuste aplicado por Admin"] = "Sí"

    obs = solicitud.get("observacion_valor_admin", "")
    if obs:
        resumen["Observación ajuste"] = obs

    return resumen, True



def generar_pdf_envio_con_valor_aprobado(solicitud):
    """
    Regenera un PDF de envío usando el valor aprobado por Admin cuando exista.
    Este PDF es el que debe adjuntarse al correo.
    """
    resultado = solicitud.get("resultado", {}) or {}
    tablas = resultado.get("tablas", {}) or {}
    nombre_cotizacion = solicitud.get("nombre_cotizacion", solicitud.get("id", "cotizacion"))

    resumen_final, tiene_ajuste = _recalcular_resumen_con_valor_aprobado(solicitud)

    # Convertir importes a texto para el PDF.
    resumen_pdf = {}
    for k, v in resumen_final.items():
        if isinstance(v, (int, float)) and (
            "valor" in str(k).lower()
            or "costo" in str(k).lower()
            or "$" in str(k).lower()
        ):
            resumen_pdf[k] = _fmt_money_pdf(v) if "_fmt_money_pdf" in globals() else f"${v:,.0f}".replace(",", ".")
        else:
            resumen_pdf[k] = v

    resumen_pdf["Cotización"] = nombre_cotizacion
    resumen_pdf["Cliente"] = solicitud.get("cliente", "")
    resumen_pdf["Estado"] = "Aprobada por Admin"
    if tiene_ajuste:
        resumen_pdf["Nota"] = "PDF recalculado con valor final aprobado por Admin."

    tablas_pdf = []

    # Incluir tabla regional si está disponible para planillas.
    bundle_records = tablas.get("bundle_df", [])
    detail_records = tablas.get("detail_df", []) or tablas.get("detalle_df", [])
    try:
        if bundle_records:
            resumen_ruta = generar_resumen_region_admin(bundle_records, detail_records)
            if resumen_ruta is not None and not resumen_ruta.empty:
                # Si hay valor aprobado, distribuir el nuevo valor proporcionalmente por costo original
                if tiene_ajuste and "Costo total" in resumen_ruta.columns:
                    total_original = pd.to_numeric(resumen_ruta["Costo total"], errors="coerce").fillna(0).sum()
                    valor_base_admin = _num_value(solicitud.get("valor_aprobado_admin"))
                    valor_final = (valor_base_admin * 1.05) / 0.75 if valor_base_admin else 0
                    if total_original > 0 and valor_final > 0:
                        resumen_ruta["Costo total"] = pd.to_numeric(resumen_ruta["Costo total"], errors="coerce").fillna(0)
                        resumen_ruta["Costo total"] = resumen_ruta["Costo total"] / total_original * valor_final
                        resumen_ruta["$/kg promedio"] = resumen_ruta.apply(
                            lambda r: round(r["Costo total"] / r["Kg despachados"], 2) if r.get("Kg despachados", 0) else 0,
                            axis=1
                        )
                        resumen_ruta["$/m2 promedio"] = resumen_ruta.apply(
                            lambda r: round(r["Costo total"] / r["M2 despachados"], 2) if r.get("M2 despachados", 0) else 0,
                            axis=1
                        )
                        resumen_ruta["Costo total"] = resumen_ruta["Costo total"].round(0).astype(int)
                tablas_pdf.append(("Resumen por ruta de despacho", resumen_ruta))
    except Exception:
        pass

    # Tablas breves según tipo.
    if "manual_df" in tablas:
        tablas_pdf.append(("Detalle cotización individual", pd.DataFrame(tablas["manual_df"])))

    if "alternativas" in tablas:
        tablas_pdf.append(("Alternativas camión", pd.DataFrame(tablas["alternativas"])))

    if "detalle" in tablas:
        tablas_pdf.append(("Detalle bultos camión", pd.DataFrame(tablas["detalle"])))

    filename = f"{nombre_cotizacion}_APROBADA.pdf"

    if "_crear_pdf_simple_solicitud" in globals():
        pdf_path = _crear_pdf_simple_solicitud(
            titulo="COTIZACIÓN LOGÍSTICA APROBADA",
            resumen=resumen_pdf,
            tablas=tablas_pdf,
            observaciones=[
                "Documento emitido posterior a validación del administrador.",
                "Si existe ajuste manual, los valores de este PDF reemplazan el cálculo automático original.",
                "El valor final aprobado es el valor oficial de envío al cliente."
            ],
            filename=filename
        )
    else:
        # Fallback con generador profesional si existe.
        pdf_path = generar_pdf_profesional(
            tipo="Cotización logística aprobada",
            resumen=resumen_pdf,
            tablas=[],
            observaciones=[
                "Documento emitido posterior a validación del administrador.",
                "Valor final aprobado por Admin."
            ],
            filename=filename
        )

    destino = SOLICITUDES_DIR / solicitud.get("id", "tmp") / "resultados" / filename
    destino.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy(pdf_path, destino)

    # Actualizar referencia al PDF aprobado dentro de la solicitud.
    solicitudes = cargar_solicitudes()
    for s in solicitudes:
        if s.get("id") == solicitud.get("id"):
            resultado_s = s.get("resultado", {}) or {}
            archivos_s = resultado_s.get("archivos", {}) or {}
            archivos_s["pdf"] = str(destino)
            archivos_s["pdf_aprobado"] = str(destino)
            resultado_s["archivos"] = archivos_s
            resultado_s["resumen"] = resumen_final
            s["resultado"] = resultado_s
            break
    guardar_solicitudes(solicitudes)

    return destino


def enviar_correo_cotizacion_aprobada(solicitud, pdf_path, mensaje_adicional=""):
    """
    Envía correo al usuario con PDF adjunto.
    Si Admin aprobó un valor distinto, regenera el PDF con ese valor antes de enviarlo.
    """
    try:
        pdf_path = generar_pdf_envio_con_valor_aprobado(solicitud)
    except Exception:
        # Si falla la regeneración, se usa el PDF existente.
        pass

    cfg = obtener_config_smtp()

    if not smtp_configurado():
        raise ValueError(
            "SMTP no configurado. Debes configurar st.secrets['smtp'] en Streamlit Cloud."
        )

    destinatario = solicitud.get("correo", "")
    if not destinatario:
        raise ValueError("La solicitud no tiene correo de destinatario.")

    pdf_path = Path(pdf_path)
    if not pdf_path.exists():
        raise FileNotFoundError("No se encontró el PDF de respaldo para adjuntar.")

    nombre_cotizacion = solicitud.get("nombre_cotizacion", solicitud.get("id", "cotizacion"))

    subject = f"Cotización aprobada - {nombre_cotizacion}"

    body = generar_cuerpo_correo_cotizacion(solicitud)
    if mensaje_adicional:
        body += "\nComentarios adicionales:\n"
        body += mensaje_adicional.strip() + "\n"

    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = formataddr((cfg["sender_name"], cfg["sender_email"]))
    msg["To"] = destinatario
    msg.set_content(body)

    with open(pdf_path, "rb") as f:
        msg.add_attachment(
            f.read(),
            maintype="application",
            subtype="pdf",
            filename=f"{nombre_cotizacion}.pdf"
        )

    with smtplib.SMTP(cfg["host"], cfg["port"]) as server:
        server.starttls()
        server.login(cfg["user"], cfg["password"])
        server.send_message(msg)

    return True


def marcar_solicitud_enviada(solicitud_id):
    solicitudes = cargar_solicitudes()
    for s in solicitudes:
        if s.get("id") == solicitud_id:
            s["estado"] = "Enviada al cliente"
            s["fecha_envio_cliente"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            break
    guardar_solicitudes(solicitudes)



def guardar_valor_aprobado_admin(solicitud_id, valor_aprobado, observacion_valor=""):
    """
    Guarda valor final aprobado/modificado por Admin sin perder el valor automático.
    """
    solicitudes = cargar_solicitudes()

    for s in solicitudes:
        if s.get("id") == solicitud_id:
            s["valor_aprobado_admin"] = float(valor_aprobado or 0)
            s["observacion_valor_admin"] = observacion_valor
            s["fecha_valor_admin"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

            resultado = s.get("resultado", {}) or {}
            resumen = resultado.get("resumen", {}) or {}

            resumen["Valor base aprobado admin"] = float(valor_aprobado or 0)
            resumen["Observación valor admin"] = observacion_valor
            resultado["resumen"] = resumen
            s["resultado"] = resultado
            break

    guardar_solicitudes(solicitudes)


def obtener_valor_automatico_resumen(resumen):
    """
    Busca el valor final automático según el tipo de cotización.
    """
    if not resumen:
        return 0

    for key in [
        "Valor final",
        "valor_final",
        "Costo total",
        "Costo total camión",
        "Costo total camion",
        "costo_total",
    ]:
        if key in resumen:
            try:
                return float(resumen.get(key) or 0)
            except Exception:
                pass

    return 0



def _fmt_fecha_doc():
    return datetime.now().strftime("%d/%m/%Y %H:%M")


def _extract_resumen_m2_para_orden(detail_records):
    if not detail_records:
        return pd.DataFrame(columns=["Material", "M2 total"])

    d = pd.DataFrame(detail_records).copy()

    if "bulto" in d.columns:
        control = d[d["bulto"].astype(str).str.upper() == "CONTROL M2 BASE MATERIAL"].copy()
        if not control.empty:
            d = control

    if "m2_base_material" in d.columns:
        d["_m2"] = pd.to_numeric(d["m2_base_material"], errors="coerce").fillna(0)
    elif "m2_material" in d.columns:
        d["_m2"] = pd.to_numeric(d["m2_material"], errors="coerce").fillna(0)
    elif "M2 total" in d.columns:
        d["_m2"] = pd.to_numeric(d["M2 total"], errors="coerce").fillna(0)
    else:
        d["_m2"] = 0

    material_col = None
    for c in ["material", "tipo_material", "material_type", "descripcion", "Descripción"]:
        if c in d.columns:
            material_col = c
            break

    if material_col is None:
        d["Material"] = "Material cotizado"
        material_col = "Material"

    resumen = (
        d.groupby(material_col, dropna=False)["_m2"]
        .sum()
        .reset_index()
        .rename(columns={material_col: "Material", "_m2": "M2 total"})
        .sort_values("M2 total", ascending=False)
    )
    resumen["M2 total"] = resumen["M2 total"].round(2)
    return resumen


def _extract_resumen_bultos_para_orden(bundle_records, detail_records=None):
    if not bundle_records:
        return pd.DataFrame(columns=["Bulto", "Medidas", "Peso cobrado kg", "Bultos físicos"])

    b = pd.DataFrame(bundle_records).copy()

    for col in ["bulto", "base_cm", "peso_cobrado_kg", "bultos_fisicos"]:
        if col not in b.columns:
            b[col] = "" if col in ["bulto", "base_cm"] else 0

    b["peso_cobrado_kg"] = pd.to_numeric(b["peso_cobrado_kg"], errors="coerce").fillna(0)
    b["bultos_fisicos"] = pd.to_numeric(b["bultos_fisicos"], errors="coerce").fillna(0)

    resumen = (
        b.groupby(["bulto", "base_cm"], dropna=False)
        .agg(
            **{
                "Peso cobrado kg": ("peso_cobrado_kg", "sum"),
                "Bultos físicos": ("bultos_fisicos", "sum"),
                "Cantidad líneas": ("bulto", "count"),
            }
        )
        .reset_index()
        .rename(columns={"bulto": "Bulto", "base_cm": "Medidas"})
    )

    resumen["Peso cobrado kg"] = resumen["Peso cobrado kg"].round(2)
    resumen["Bultos físicos"] = resumen["Bultos físicos"].round(0).astype(int)
    return resumen


def _pdf_table_orden(data, header_color="#0B67D1", font_size=8, col_widths=None):
    table = Table(data, colWidths=col_widths)
    table.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,0), colors.HexColor(header_color)),
        ("TEXTCOLOR", (0,0), (-1,0), colors.white),
        ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
        ("GRID", (0,0), (-1,-1), 0.4, colors.HexColor("#9AAEC3")),
        ("BACKGROUND", (0,1), (-1,-1), colors.HexColor("#F7FAFC")),
        ("FONTSIZE", (0,0), (-1,-1), font_size),
        ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
        ("BOTTOMPADDING", (0,0), (-1,0), 7),
        ("TOPPADDING", (0,0), (-1,0), 7),
    ]))
    return table


def generar_orden_despacho_pdf(solicitud):
    """
    Genera un PDF tipo orden de despacho / producción a partir de una cotización procesada.
    No reemplaza el PDF comercial; es un respaldo operativo para producción/despacho.
    """
    resultado = solicitud.get("resultado", {}) or {}
    resumen = resultado.get("resumen", {}) or {}
    tablas = resultado.get("tablas", {}) or {}

    nombre_cotizacion = solicitud.get("nombre_cotizacion", solicitud.get("id", "cotizacion"))
    cliente = solicitud.get("cliente", "")
    solicitante = solicitud.get("nombre", "")
    correo = solicitud.get("correo", "")
    tipo_solicitud = solicitud.get("tipo_solicitud", "")
    comentario = solicitud.get("comentario", "")

    bundle_records = tablas.get("bundle_df", []) or []
    detail_records = tablas.get("detail_df", []) or tablas.get("detalle_df", []) or []

    carpeta = SOLICITUDES_DIR / solicitud.get("id", "tmp") / "resultados"
    carpeta.mkdir(parents=True, exist_ok=True)

    pdf_path = carpeta / f"ORDEN_DESPACHO_{nombre_cotizacion}.pdf"

    doc = SimpleDocTemplate(
        str(pdf_path),
        pagesize=letter,
        rightMargin=35,
        leftMargin=35,
        topMargin=35,
        bottomMargin=30
    )

    styles = getSampleStyleSheet()
    elements = []

    elements.append(Paragraph("<b>ORDEN DE DESPACHO / PRODUCCIÓN</b>", styles["Title"]))
    elements.append(Spacer(1, 10))
    elements.append(Paragraph(
        "Documento operativo generado automáticamente desde la cotización aprobada o prevalidada.",
        styles["BodyText"]
    ))
    elements.append(Spacer(1, 14))

    valor_base_admin = solicitud.get("valor_aprobado_admin", "")
    valor_final = ""
    try:
        if valor_base_admin not in ["", None]:
            valor_final = (float(valor_base_admin) * 1.05) / 0.75
    except Exception:
        valor_final = ""

    encabezado = [
        ["Campo", "Detalle"],
        ["Cotización", nombre_cotizacion],
        ["Fecha emisión", _fmt_fecha_doc()],
        ["Cliente", cliente],
        ["Solicitante", solicitante],
        ["Correo solicitante", correo],
        ["Tipo solicitud", tipo_solicitud],
        ["Estado", solicitud.get("estado", "")],
    ]

    if valor_final not in ["", None]:
        encabezado.append(["Valor final aprobado", f"${valor_final:,.0f}".replace(",", ".")])

    elements.append(Paragraph("<b>Antecedentes generales</b>", styles["Heading2"]))
    elements.append(_pdf_table_orden(encabezado, "#0B67D1", 8, [160, 330]))
    elements.append(Spacer(1, 14))

    # Resumen técnico desde summary.
    resumen_tecnico = []
    for k, v in resumen.items():
        kl = str(k).lower()
        if any(word in kl for word in ["costo", "valor", "tarifa", "$"]):
            continue
        resumen_tecnico.append([str(k), str(v)])

    if resumen_tecnico:
        resumen_tecnico = [["Concepto", "Valor"]] + resumen_tecnico[:18]
        elements.append(Paragraph("<b>Resumen técnico de cotización</b>", styles["Heading2"]))
        elements.append(_pdf_table_orden(resumen_tecnico, "#13B981", 8, [190, 300]))
        elements.append(Spacer(1, 14))

    # Resumen por destino/ruta
    try:
        if bundle_records:
            resumen_ruta = generar_resumen_region_admin(bundle_records, detail_records)
            if resumen_ruta is not None and not resumen_ruta.empty:
                view = resumen_ruta.copy().head(20)
                data = [view.columns.astype(str).tolist()] + view.astype(str).values.tolist()
                elements.append(Paragraph("<b>Resumen por ruta de despacho</b>", styles["Heading2"]))
                elements.append(_pdf_table_orden(data, "#0B67D1", 7))
                elements.append(Spacer(1, 14))
    except Exception:
        pass

    # Resumen bultos
    resumen_bultos = _extract_resumen_bultos_para_orden(bundle_records, detail_records)
    if not resumen_bultos.empty:
        view = resumen_bultos.head(20)
        data = [view.columns.astype(str).tolist()] + view.astype(str).values.tolist()
        elements.append(Paragraph("<b>Resumen operativo de bultos</b>", styles["Heading2"]))
        elements.append(_pdf_table_orden(data, "#FFC857", 7))
        elements.append(Spacer(1, 14))

    # Resumen M2
    resumen_m2 = _extract_resumen_m2_para_orden(detail_records)
    if not resumen_m2.empty:
        view = resumen_m2.head(20)
        data = [view.columns.astype(str).tolist()] + view.astype(str).values.tolist()
        total_m2 = resumen_m2["M2 total"].sum() if "M2 total" in resumen_m2.columns else 0
        data.append(["TOTAL GENERAL", f"{total_m2:.2f}"])
        elements.append(Paragraph("<b>Resumen de M2 materiales</b>", styles["Heading2"]))
        elements.append(_pdf_table_orden(data, "#13B981", 7, [360, 120]))
        elements.append(Spacer(1, 14))

    if comentario:
        elements.append(Paragraph("<b>Observaciones solicitud</b>", styles["Heading2"]))
        elements.append(Paragraph(str(comentario), styles["BodyText"]))
        elements.append(Spacer(1, 10))

    elements.append(Paragraph("<b>Observaciones operativas</b>", styles["Heading2"]))
    obs = [
        "Documento generado desde información de cotización.",
        "Validar contra arte final, OP interna y planificación de producción antes de ejecutar.",
        "La información comercial no reemplaza la validación administrativa.",
        "Distribución y despacho sujetos a confirmación operacional final."
    ]
    for o in obs:
        elements.append(Paragraph(f"• {o}", styles["BodyText"]))

    doc.build(elements)

    # guardar referencia en solicitud
    solicitudes = cargar_solicitudes()
    for s in solicitudes:
        if s.get("id") == solicitud.get("id"):
            resultado_s = s.get("resultado", {}) or {}
            archivos_s = resultado_s.get("archivos", {}) or {}
            archivos_s["orden_despacho_pdf"] = str(pdf_path)
            resultado_s["archivos"] = archivos_s
            s["resultado"] = resultado_s
            break
    guardar_solicitudes(solicitudes)

    return pdf_path



def _op_num():
    return str(random.randint(10000, 99999))


def _op_float(v):
    try:
        if isinstance(v, str):
            v = v.replace("$", "").replace(".", "").replace(",", ".")
        return float(v or 0)
    except Exception:
        return 0.0


def _op_col(df, opciones):
    for c in opciones:
        if c in df.columns:
            return c
    return None


def _op_materiales_desde_detalle(detail_records):
    if not detail_records:
        return pd.DataFrame(columns=["Material", "Cantidad", "Medidas", "M2 total"])

    df = pd.DataFrame(detail_records).copy()
    if "bulto" in df.columns:
        df = df[df["bulto"].astype(str).str.upper() != "CONTROL M2 BASE MATERIAL"].copy()

    mat_col = _op_col(df, ["material", "Material", "tipo_material", "material_type", "descripcion", "Descripción"])
    qty_col = _op_col(df, ["cantidad", "Cantidad", "qty", "QTY", "unidades", "Unidades"])
    m2_col = _op_col(df, ["m2_base_material", "m2_material", "M2 total", "m2", "M2"])
    medida_col = _op_col(df, ["medida_original_material_cm", "medida_cm", "base_cm", "medidas", "Medidas"])

    if mat_col is None:
        df["Material"] = "Material cotizado"
        mat_col = "Material"
    df["_qty"] = pd.to_numeric(df[qty_col], errors="coerce").fillna(0) if qty_col else 1
    df["_m2"] = pd.to_numeric(df[m2_col], errors="coerce").fillna(0) if m2_col else 0
    df["_medida"] = df[medida_col].astype(str) if medida_col else ""

    rows = []
    for mat, grp in df.groupby(mat_col, dropna=False):
        medidas = grp["_medida"].dropna().astype(str)
        medidas = medidas[(medidas != "") & (medidas.str.upper() != "NAN")]
        top = medidas.value_counts().head(3)
        rows.append({
            "Material": str(mat or "Material cotizado").strip(),
            "Cantidad": int(round(grp["_qty"].sum(), 0)),
            "Medidas": " / ".join([f"{m} ({c})" for m, c in top.items()]) if len(top) else "No indicada",
            "M2 total": round(grp["_m2"].sum(), 2),
        })
    return pd.DataFrame(rows).sort_values("Material")


def _op_table(data, widths=None, header="#D9EAF7", fs=8):
    t = Table(data, colWidths=widths)
    t.setStyle(TableStyle([
        ("GRID", (0,0), (-1,-1), 0.5, colors.black),
        ("BACKGROUND", (0,0), (-1,0), colors.HexColor(header)),
        ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
        ("FONTSIZE", (0,0), (-1,-1), fs),
        ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
        ("LEFTPADDING", (0,0), (-1,-1), 5),
        ("RIGHTPADDING", (0,0), (-1,-1), 5),
        ("TOPPADDING", (0,0), (-1,-1), 5),
        ("BOTTOMPADDING", (0,0), (-1,-1), 5),
    ]))
    return t


def _crear_op_pdf(path_pdf, solicitud, row, op):
    doc = SimpleDocTemplate(str(path_pdf), pagesize=letter, rightMargin=28, leftMargin=28, topMargin=28, bottomMargin=24)
    styles = getSampleStyleSheet()
    story = []
    cliente = solicitud.get("cliente", "")
    cot = solicitud.get("nombre_cotizacion", solicitud.get("id", ""))
    fecha = datetime.now().strftime("%d/%m/%Y %H:%M")
    mat = str(row.get("Material", "Material cotizado"))
    cant = row.get("Cantidad", 0)
    med = str(row.get("Medidas", "No indicada"))
    m2 = _op_float(row.get("M2 total", 0))

    header = [[Paragraph("<b>ORDEN DE PRODUCCIÓN</b>", styles["Title"]), Paragraph(f"<b>OP:</b> {op}<br/><b>Fecha ingreso:</b> {fecha}", styles["BodyText"])]]
    h = Table(header, colWidths=[330, 190])
    h.setStyle(TableStyle([("BOX",(0,0),(-1,-1),1,colors.black),("BACKGROUND",(0,0),(-1,-1),colors.HexColor("#F2F2F2")),("VALIGN",(0,0),(-1,-1),"MIDDLE"),("PADDING",(0,0),(-1,-1),8)]))
    story.append(h)
    story.append(Spacer(1, 8))

    story.append(_op_table([
        ["Nota de venta / Cotización", cot, "Requiere distribución", "SI"],
        ["Cliente", cliente, "Fecha entrega", ""],
        ["Campaña", cot, "Solicitante", solicitud.get("nombre", "")],
        ["Producto", mat, "Tipo solicitud", solicitud.get("tipo_solicitud", "")],
        ["Trabajo", mat, "Estado", solicitud.get("estado", "")],
    ], [150, 190, 120, 90], "#D9EAF7", 8))
    story.append(Spacer(1, 8))
    story.append(_op_table([
        ["Ítem", "Detalle"],
        ["Material", mat],
        ["Terminación", "Según especificación de cotización"],
        ["Cantidad", str(cant)],
        ["Medidas", med],
        ["M² total", f"{m2:.2f}"],
    ], [150, 400], "#E2F0D9", 8))
    story.append(Spacer(1, 8))
    obs = solicitud.get("comentario", "") or "Orden generada automáticamente desde cotización. Validar arte final, medidas y material antes de producir."
    story.append(_op_table([["Observaciones"], [obs], ["Control interno"], ["Producción: ____________________    Calidad: ____________________    Despacho: ____________________"]], [550], "#FFF2CC", 8))
    doc.build(story)
    return path_pdf


def generar_ordenes_produccion_por_material_3filas(solicitud):
    resultado = solicitud.get("resultado", {}) or {}
    tablas = resultado.get("tablas", {}) or {}
    detalle = tablas.get("detail_df", []) or tablas.get("detalle_df", []) or []
    nombre = solicitud.get("nombre_cotizacion", solicitud.get("id", "cotizacion"))
    carpeta = SOLICITUDES_DIR / solicitud.get("id", "tmp") / "resultados" / "ordenes_produccion"
    carpeta.mkdir(parents=True, exist_ok=True)

    materiales = _op_materiales_desde_detalle(detalle)
    if materiales.empty:
        # Fallback ultra permisivo:
        # usar cualquier línea del detalle como material genérico.
        try:
            df_fallback = pd.DataFrame(detalle).copy()

            if not df_fallback.empty:
                if "bulto" in df_fallback.columns:
                    df_fallback = df_fallback[
                        df_fallback["bulto"].astype(str).str.upper() != "CONTROL M2 BASE MATERIAL"
                    ].copy()

                filas_fb = []

                for idx, r in df_fallback.iterrows():
                    material = ""

                    for c in ["material", "Material", "tipo_material", "material_type", "descripcion", "Descripción"]:
                        if c in df_fallback.columns:
                            val = str(r.get(c, "")).strip()
                            if val and val.upper() != "NAN":
                                material = val
                                break

                    if not material:
                        material = f"ITEM_{idx+1}"

                    qty = 1
                    for c in ["cantidad", "Cantidad", "qty", "QTY", "unidades", "Unidades"]:
                        if c in df_fallback.columns:
                            try:
                                qty = float(r.get(c, 1) or 1)
                            except Exception:
                                qty = 1
                            break

                    medida = ""
                    for c in ["medida_original_material_cm", "medida_cm", "base_cm", "medidas", "Medidas"]:
                        if c in df_fallback.columns:
                            medida = str(r.get(c, "")).strip()
                            break

                    m2 = 0
                    for c in ["m2_base_material", "m2_material", "M2 total", "m2", "M2"]:
                        if c in df_fallback.columns:
                            try:
                                m2 = float(r.get(c, 0) or 0)
                            except Exception:
                                m2 = 0
                            break

                    filas_fb.append({
                        "Material": material,
                        "Cantidad": int(round(qty, 0)),
                        "Medidas": medida or "No indicada",
                        "M2 total": round(m2, 2),
                    })

                if filas_fb:
                    materiales = pd.DataFrame(filas_fb)

        except Exception:
            pass

    if materiales.empty:
        raise ValueError(
            "No fue posible identificar materiales desde el detalle de la cotización."
        )

    pdfs, registros = [], []
    for _, row in materiales.iterrows():
        op = _op_num()
        safe_mat = re.sub(r"[^A-Za-z0-9_]+", "_", str(row.get("Material", "MATERIAL"))).strip("_")[:35] or "MATERIAL"
        pdf = carpeta / f"OP_{op}_{safe_mat}.pdf"
        _crear_op_pdf(pdf, solicitud, row, op)
        pdfs.append(pdf)
        registros.append({"OP": op, **row.to_dict(), "Archivo": str(pdf)})

    combinado = carpeta / f"ORDENES_PRODUCCION_{nombre}.pdf"
    doc = SimpleDocTemplate(str(combinado), pagesize=letter, rightMargin=28, leftMargin=28, topMargin=28, bottomMargin=24)
    styles = getSampleStyleSheet()
    story = []
    for idx, r in enumerate(registros):
        story.append(Paragraph("<b>ORDEN DE PRODUCCIÓN</b>", styles["Title"]))
        story.append(Spacer(1, 8))
        story.append(_op_table([
            ["OP", r["OP"], "Cotización", nombre],
            ["Cliente", solicitud.get("cliente", ""), "Fecha ingreso", datetime.now().strftime("%d/%m/%Y %H:%M")],
            ["Producto", r["Material"], "Requiere distribución", "SI"],
            ["Trabajo", r["Material"], "Tipo solicitud", solicitud.get("tipo_solicitud", "")],
            ["Cantidad", r["Cantidad"], "M² total", r["M2 total"]],
            ["Medidas", r["Medidas"], "Terminación", "Según cotización"],
        ], [120,180,120,130], "#D9EAF7", 8))
        story.append(Spacer(1, 8))
        story.append(_op_table([["Observaciones"], [solicitud.get("comentario", "") or "Validar arte final, medidas y material antes de producir."]], [550], "#FFF2CC", 8))
        if idx < len(registros) - 1:
            story.append(PageBreak())
    doc.build(story)

    zip_path = carpeta / f"ORDENES_PRODUCCION_{nombre}.zip"
    if zip_path.exists():
        zip_path.unlink()
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
        for p in pdfs:
            z.write(p, p.name)
        z.write(combinado, combinado.name)

    solicitudes = cargar_solicitudes()
    for s in solicitudes:
        if s.get("id") == solicitud.get("id"):
            res = s.get("resultado", {}) or {}
            arch = res.get("archivos", {}) or {}
            arch["ordenes_produccion_zip"] = str(zip_path)
            arch["ordenes_produccion_pdf"] = str(combinado)
            res["archivos"] = arch
            res["ordenes_produccion"] = registros
            s["resultado"] = res
            break
    guardar_solicitudes(solicitudes)
    return zip_path, combinado, pd.DataFrame(registros)



# ============================================================
# ÓRDENES DE PRODUCCIÓN DESDE ESTRUCTURA 3 FILAS
# Fila 1: área/proceso | Fila 2: material | Fila 3: detalle técnico
# ============================================================

def _op5():
    return str(random.randint(10000, 99999))


def _num_op(v):
    try:
        if isinstance(v, str):
            v = v.replace("$", "").replace(".", "").replace(",", ".").strip()
        return float(v or 0)
    except Exception:
        return 0.0


def _norm_op_text(v):
    return str(v or "").strip()


def _op_parse_dims_from_text(text):
    """
    Detecta medidas simples tipo:
    40x27
    40 x 27 cm
    120*80
    """
    s = str(text or "").lower().replace(",", ".")
    m = re.search(r"(\d+(?:\.\d+)?)\s*[xX\*]\s*(\d+(?:\.\d+)?)", s)
    if not m:
        return None, None
    try:
        return float(m.group(1)), float(m.group(2))
    except Exception:
        return None, None


def _op_detect_area(value):
    s = str(value or "").upper()
    for area in ["DIGITAL", "OFFSET", "SELLADO", "EXTERNO"]:
        if area in s:
            return area
    return _norm_op_text(value) or "GENERAL"


def _op_read_excel_any(path):
    """
    Mantiene lectura simple.
    Primero intenta pandas normal; si falla, intenta openpyxl.
    """
    try:
        return pd.ExcelFile(path)
    except Exception:
        return pd.ExcelFile(path, engine="openpyxl")


def extraer_resumen_productivo_3_filas(archivo_path):
    """
    Lee la planilla original y genera resumen productivo:
    area | material | detalle | cantidad_total | medidas | m2_total

    Estructura esperada:
    fila 1: área/proceso
    fila 2: material
    fila 3: detalle técnico / medidas
    fila 4+: cantidades por local/destino
    """
    archivo_path = Path(archivo_path)
    if not archivo_path.exists():
        return pd.DataFrame(columns=["Área", "Material", "Detalle técnico", "Cantidad", "Medidas", "M2 total"])

    xls = _op_read_excel_any(archivo_path)
    filas = []

    for sheet in xls.sheet_names:
        try:
            raw = pd.read_excel(archivo_path, sheet_name=sheet, header=None)
        except Exception:
            raw = pd.read_excel(archivo_path, sheet_name=sheet, header=None, engine="openpyxl")

        if raw.shape[0] < 4:
            continue

        fila_area = raw.iloc[0]
        fila_material = raw.iloc[1]
        fila_detalle = raw.iloc[2]
        data = raw.iloc[3:].copy()

        for col in raw.columns:
            area = _op_detect_area(fila_area.get(col, ""))
            material = _norm_op_text(fila_material.get(col, ""))
            detalle = _norm_op_text(fila_detalle.get(col, ""))

            # Saltar columnas administrativas o vacías
            material_upper = material.upper()
            detalle_upper = detalle.upper()
            area_upper = area.upper()

            if not material and not detalle:
                continue

            if material_upper in ["CODIGO", "CÓDIGO", "LOCAL", "COMUNA", "DIRECCION", "DIRECCIÓN", "RUT"]:
                continue

            if detalle_upper in ["CODIGO", "CÓDIGO", "LOCAL", "COMUNA", "DIRECCION", "DIRECCIÓN", "RUT"]:
                continue

            # Si no hay material claro, usar detalle como material
            if not material:
                material = detalle[:80] if detalle else f"Material columna {col}"

            cantidades = pd.to_numeric(data[col], errors="coerce").fillna(0)
            cantidad_total = float(cantidades.sum())

            # Si cantidad es 0, normalmente no hay producción para ese material
            if cantidad_total <= 0:
                continue

            w, h = _op_parse_dims_from_text(detalle)
            medidas = "No indicada"
            m2_total = 0.0
            if w and h:
                medidas = f"{w:g} x {h:g} cm"
                m2_unit = (w / 100.0) * (h / 100.0)
                m2_total = m2_unit * cantidad_total

            filas.append({
                "Hoja": sheet,
                "Área": area,
                "Material": material,
                "Detalle técnico": detalle,
                "Cantidad": int(round(cantidad_total, 0)),
                "Medidas": medidas,
                "M2 total": round(m2_total, 2),
            })

    if not filas:
        return pd.DataFrame(columns=["Área", "Material", "Detalle técnico", "Cantidad", "Medidas", "M2 total"])

    df = pd.DataFrame(filas)

    # Consolidar si el mismo material aparece más de una vez
    resumen = (
        df.groupby(["Área", "Material", "Detalle técnico", "Medidas"], dropna=False)
        .agg(
            Cantidad=("Cantidad", "sum"),
            **{"M2 total": ("M2 total", "sum")}
        )
        .reset_index()
    )

    resumen["M2 total"] = resumen["M2 total"].round(2)
    return resumen.sort_values(["Área", "Material"])


def guardar_resumen_productivo_en_solicitud(solicitud_id, resumen_df):
    solicitudes = cargar_solicitudes()
    for s in solicitudes:
        if s.get("id") == solicitud_id:
            resultado = s.get("resultado", {}) or {}
            resultado["resumen_productivo_op"] = resumen_df.to_dict(orient="records")
            s["resultado"] = resultado
            break
    guardar_solicitudes(solicitudes)


def _op_table(data, widths=None, header="#D9EAF7", fs=8):
    t = Table(data, colWidths=widths)
    t.setStyle(TableStyle([
        ("GRID", (0,0), (-1,-1), 0.5, colors.black),
        ("BACKGROUND", (0,0), (-1,0), colors.HexColor(header)),
        ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
        ("FONTSIZE", (0,0), (-1,-1), fs),
        ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
        ("LEFTPADDING", (0,0), (-1,-1), 5),
        ("RIGHTPADDING", (0,0), (-1,-1), 5),
        ("TOPPADDING", (0,0), (-1,-1), 5),
        ("BOTTOMPADDING", (0,0), (-1,-1), 5),
    ]))
    return t


def _crear_op_pdf_3filas(path_pdf, solicitud, row, op):
    doc = SimpleDocTemplate(str(path_pdf), pagesize=letter, rightMargin=28, leftMargin=28, topMargin=28, bottomMargin=24)
    styles = getSampleStyleSheet()
    story = []

    cliente = solicitud.get("cliente", "")
    cot = solicitud.get("nombre_cotizacion", solicitud.get("id", ""))
    fecha = datetime.now().strftime("%d/%m/%Y %H:%M")

    area = row.get("Área", "GENERAL")
    material = row.get("Material", "Material")
    detalle = row.get("Detalle técnico", "")
    cantidad = row.get("Cantidad", 0)
    medidas = row.get("Medidas", "No indicada")
    m2_total = _num_op(row.get("M2 total", 0))

    header = [[
        Paragraph("<b>ORDEN DE PRODUCCIÓN</b>", styles["Title"]),
        Paragraph(f"<b>OP:</b> {op}<br/><b>Fecha ingreso:</b> {fecha}", styles["BodyText"])
    ]]
    h = Table(header, colWidths=[330, 190])
    h.setStyle(TableStyle([
        ("BOX",(0,0),(-1,-1),1,colors.black),
        ("BACKGROUND",(0,0),(-1,-1),colors.HexColor("#F2F2F2")),
        ("VALIGN",(0,0),(-1,-1),"MIDDLE"),
        ("LEFTPADDING",(0,0),(-1,-1),8),
        ("RIGHTPADDING",(0,0),(-1,-1),8),
        ("TOPPADDING",(0,0),(-1,-1),8),
        ("BOTTOMPADDING",(0,0),(-1,-1),8),
    ]))
    story.append(h)
    story.append(Spacer(1, 8))

    story.append(_op_table([
        ["Nota de venta / Cotización", cot, "Requiere distribución", "SI"],
        ["Cliente", cliente, "Fecha entrega", ""],
        ["Campaña", cot, "Solicitante", solicitud.get("nombre", "")],
        ["Área / Proceso", area, "Tipo solicitud", solicitud.get("tipo_solicitud", "")],
        ["Producto", material, "Estado", solicitud.get("estado", "")],
        ["Trabajo", detalle or material, "OP", op],
    ], [150, 190, 120, 90], "#D9EAF7", 8))
    story.append(Spacer(1, 8))

    story.append(_op_table([
        ["Ítem", "Detalle"],
        ["Área / Proceso", area],
        ["Material / Producto", material],
        ["Detalle técnico", detalle],
        ["Cantidad total", str(cantidad)],
        ["Medidas", medidas],
        ["M² total", f"{m2_total:.2f}"],
        ["Terminación", "Según especificación de cotización"],
    ], [150, 400], "#E2F0D9", 8))
    story.append(Spacer(1, 8))

    obs = solicitud.get("comentario", "") or "Orden generada automáticamente desde cotización. Validar arte final, medidas y material antes de producir."
    story.append(_op_table([
        ["Observaciones"],
        [obs],
        ["Control interno"],
        ["Producción: ____________________    Calidad: ____________________    Despacho: ____________________"],
    ], [550], "#FFF2CC", 8))

    doc.build(story)
    return path_pdf


def generar_ordenes_produccion_por_material_3filas(solicitud):
    resultado = solicitud.get("resultado", {}) or {}
    nombre = solicitud.get("nombre_cotizacion", solicitud.get("id", "cotizacion"))
    carpeta = SOLICITUDES_DIR / solicitud.get("id", "tmp") / "resultados" / "ordenes_produccion"
    carpeta.mkdir(parents=True, exist_ok=True)

    registros = resultado.get("resumen_productivo_op", []) or []

    # Si no existe guardado, intentar leer desde archivo original de solicitud
    if not registros:
        archivo = solicitud.get("archivo", "")
        if archivo:
            resumen_df = extraer_resumen_productivo_3_filas(archivo)
            if not resumen_df.empty:
                guardar_resumen_productivo_en_solicitud(solicitud.get("id"), resumen_df)
                registros = resumen_df.to_dict(orient="records")

    if not registros:
        raise ValueError(
            "No se pudo generar resumen productivo. Verifica que la planilla tenga fila 1 área, fila 2 material, fila 3 detalle técnico y fila 4+ cantidades."
        )

    pdfs = []
    op_rows = []

    for row in registros:
        op = _op5()
        area = str(row.get("Área", "GENERAL"))
        mat = str(row.get("Material", "MATERIAL"))
        safe = re.sub(r"[^A-Za-z0-9_]+", "_", f"{area}_{mat}").strip("_")[:45] or "MATERIAL"
        pdf = carpeta / f"OP_{op}_{safe}.pdf"
        _crear_op_pdf_3filas(pdf, solicitud, row, op)
        pdfs.append(pdf)
        op_rows.append({"OP": op, **row, "Archivo": str(pdf)})

    combinado = carpeta / f"ORDENES_PRODUCCION_{nombre}.pdf"
    doc = SimpleDocTemplate(str(combinado), pagesize=letter, rightMargin=28, leftMargin=28, topMargin=28, bottomMargin=24)
    styles = getSampleStyleSheet()
    story = []

    for idx, row in enumerate(op_rows):
        story.append(Paragraph("<b>ORDEN DE PRODUCCIÓN</b>", styles["Title"]))
        story.append(Spacer(1, 8))
        story.append(_op_table([
            ["OP", row["OP"], "Cotización", nombre],
            ["Cliente", solicitud.get("cliente", ""), "Fecha ingreso", datetime.now().strftime("%d/%m/%Y %H:%M")],
            ["Área / Proceso", row.get("Área", ""), "Requiere distribución", "SI"],
            ["Producto", row.get("Material", ""), "Tipo solicitud", solicitud.get("tipo_solicitud", "")],
            ["Trabajo", row.get("Detalle técnico", ""), "M² total", row.get("M2 total", 0)],
            ["Cantidad", row.get("Cantidad", 0), "Medidas", row.get("Medidas", "")],
        ], [120, 180, 120, 130], "#D9EAF7", 8))
        story.append(Spacer(1, 8))
        story.append(_op_table([["Observaciones"], [solicitud.get("comentario", "") or "Validar arte final, medidas y material antes de producir."]], [550], "#FFF2CC", 8))
        if idx < len(op_rows) - 1:
            story.append(PageBreak())

    doc.build(story)

    zip_path = carpeta / f"ORDENES_PRODUCCION_{nombre}.zip"
    if zip_path.exists():
        zip_path.unlink()

    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
        for p in pdfs:
            z.write(p, p.name)
        z.write(combinado, combinado.name)

    solicitudes = cargar_solicitudes()
    for s in solicitudes:
        if s.get("id") == solicitud.get("id"):
            res = s.get("resultado", {}) or {}
            arch = res.get("archivos", {}) or {}
            arch["ordenes_produccion_zip"] = str(zip_path)
            arch["ordenes_produccion_pdf"] = str(combinado)
            res["archivos"] = arch
            res["ordenes_produccion"] = op_rows
            s["resultado"] = res
            break
    guardar_solicitudes(solicitudes)

    return zip_path, combinado, pd.DataFrame(op_rows)


def render_vista_usuario():
    aplicar_estilo_usuario_admin()
    ocultar_sidebar_usuario()
    forzar_estilo_usuario_sin_sidebar()
    st.markdown("""
    <div class="hero-card">
        <div class="hero-inner">
            <div class="hero-icon">📤</div>
            <div>
                <h1>Portal de Solicitudes</h1>
                <p>Envía requerimientos de cotización con el mismo estándar visual y operativo del panel administrador.</p>
                <div class="badge-row">
                    <span class="badge">Planilla Excel</span>
                    <span class="badge green">Cotización 1 destino</span>
                    <span class="badge">Camiones Santiago</span>
                </div>
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    st.markdown('<div class="soft-panel">', unsafe_allow_html=True)
    tipo_solicitud = st.radio(
        "Tipo de solicitud",
        ["Cotización con planilla", "Cotización individual 1 destino", "Cubicación de camiones"],
        horizontal=True
    )
    st.markdown("</div>", unsafe_allow_html=True)

    clientes = cargar_clientes_dir()

    with st.form("form_solicitud_usuario_v2"):
        st.markdown('<div class="soft-panel">', unsafe_allow_html=True)
        st.subheader("Datos básicos")
        c1, c2, c3 = st.columns(3)
        with c1:
            nombre = st.text_input("Nombre")
        with c2:
            correo = st.text_input("Correo")
        with c3:
            cliente = st.selectbox("Cliente a cotizar", clientes)

        cliente_nuevo = ""
        if cliente == "Cliente nuevo / no registrado":
            cliente_nuevo = st.text_input("Nombre cliente nuevo")

        st.markdown("</div>", unsafe_allow_html=True)

        archivo = None
        estructura = {}
        cotizacion_manual = {}
        camion_manual = {}

        if tipo_solicitud == "Cotización con planilla":
            st.markdown('<div class="soft-panel">', unsafe_allow_html=True)
            st.subheader("Planilla e instrucciones")
            archivo = st.file_uploader("Subir planilla Excel", type=["xlsx"])

            c3, c4, c5 = st.columns(3)
            with c3:
                fila_encabezados = st.number_input("Fila encabezados materiales", min_value=1, value=1, step=1)
                fila_inicio = st.number_input("Fila inicio datos", min_value=1, value=2, step=1)
            with c4:
                columna_codigo = st.number_input("Columna código/local", min_value=1, value=1, step=1)
                comuna_col_a = st.checkbox("La comuna viene en columna A", value=False)
            with c5:
                columna_comuna = st.text_input("Columna comuna si aplica", placeholder="Ej: A")
                columna_cantidad = st.text_input("Columna cantidad si aplica", placeholder="Ej: D")

            c6, c7 = st.columns(2)
            with c6:
                columna_material = st.text_input("Columna material/descripción si aplica", placeholder="Ej: F")
            with c7:
                columna_medidas = st.text_input("Columna medidas si aplica", placeholder="Ej: G")

            estructura = {
                "fila_encabezados_materiales": int(fila_encabezados),
                "fila_inicio_datos": int(fila_inicio),
                "columna_codigo_local": int(columna_codigo),
                "comuna_columna_a": bool(comuna_col_a),
                "columna_comuna": columna_comuna,
                "columna_cantidad": columna_cantidad,
                "columna_material": columna_material,
                "columna_medidas": columna_medidas,
            }
            st.markdown("</div>", unsafe_allow_html=True)

        elif tipo_solicitud == "Cotización individual 1 destino":
            st.markdown('<div class="soft-panel">', unsafe_allow_html=True)
            st.subheader("Datos de cotización individual")
            c1, c2, c3 = st.columns(3)
            with c1:
                comuna = st.text_input("Comuna destino")
                cantidad_bultos = st.number_input("Cantidad de bultos", min_value=1, value=1, step=1)
            with c2:
                largo = st.number_input("Largo cm", min_value=0.0, value=0.0, step=1.0)
                ancho = st.number_input("Ancho cm", min_value=0.0, value=0.0, step=1.0)
            with c3:
                alto = st.number_input("Alto/Espesor cm", min_value=0.0, value=0.0, step=1.0)
                peso = st.number_input("Peso real total kg", min_value=0.0, value=0.0, step=0.5)

            cotizacion_manual = {
                "comuna": comuna,
                "cantidad_bultos": int(cantidad_bultos),
                "largo_cm": float(largo),
                "ancho_cm": float(ancho),
                "alto_cm": float(alto),
                "peso_real_total_kg": float(peso),
            }
            st.markdown("</div>", unsafe_allow_html=True)

        elif tipo_solicitud == "Cubicación de camiones":
            st.markdown('<div class="soft-panel">', unsafe_allow_html=True)
            st.subheader("Datos de cubicación de camiones")
            tipo_carga = st.radio("Tipo de carga", ["Granel", "Paletizada"], horizontal=True)
            cantidad_tipos = st.number_input("Cantidad de tipos de bultos", min_value=1, max_value=10, value=3, step=1)

            bultos = []
            for i in range(int(cantidad_tipos)):
                st.markdown(f"**Bulto tipo {i + 1}**")
                c1, c2, c3, c4, c5 = st.columns(5)
                with c1:
                    nombre_bulto = st.text_input("Nombre", value=f"Bulto {i+1}", key=f"user_cam_nombre_{i}")
                with c2:
                    cantidad = st.number_input("Cantidad", min_value=0, value=0 if i > 0 else 1, step=1, key=f"user_cam_cant_{i}")
                with c3:
                    largo = st.number_input("Largo cm", min_value=0.0, value=0.0, step=1.0, key=f"user_cam_largo_{i}")
                with c4:
                    ancho = st.number_input("Ancho cm", min_value=0.0, value=0.0, step=1.0, key=f"user_cam_ancho_{i}")
                with c5:
                    alto = st.number_input("Alto cm", min_value=0.0, value=0.0, step=1.0, key=f"user_cam_alto_{i}")

                peso_unit = st.number_input(
                    f"Peso unitario kg - {nombre_bulto}",
                    min_value=0.0,
                    value=0.0,
                    step=0.5,
                    key=f"user_cam_peso_{i}"
                )

                bultos.append({
                    "tipo_bulto": nombre_bulto,
                    "cantidad": int(cantidad),
                    "largo_cm": float(largo),
                    "ancho_cm": float(ancho),
                    "alto_cm": float(alto),
                    "peso_unit_kg": float(peso_unit),
                })

            camion_manual = {
                "tipo_carga": tipo_carga,
                "destino": "Santiago",
                "bultos": bultos,
            }
            st.markdown("</div>", unsafe_allow_html=True)

        comentario = st.text_area("Comentarios adicionales")
        enviado = st.form_submit_button("Enviar solicitud", use_container_width=True, type="primary")

        if enviado:
            cliente_final = cliente_nuevo if cliente == "Cliente nuevo / no registrado" else cliente

            if not nombre.strip():
                st.error("Debes ingresar tu nombre.")
            elif not correo.strip():
                st.error("Debes ingresar tu correo.")
            elif not cliente_final.strip():
                st.error("Debes indicar cliente a cotizar.")
            elif tipo_solicitud == "Cotización con planilla" and archivo is None:
                st.error("Debes subir una planilla Excel.")
            else:
                registro = guardar_nueva_solicitud(
                    tipo_solicitud=tipo_solicitud,
                    archivo=archivo,
                    nombre=nombre,
                    correo=correo,
                    cliente=cliente_final,
                    comentario=comentario,
                    estructura=estructura,
                    cotizacion_manual=cotizacion_manual,
                    camion_manual=camion_manual,
                )

                with st.spinner("Solicitud recibida. Procesando internamente para validación del administrador..."):
                    resultado_auto = procesar_solicitud_automaticamente(registro)
                    actualizar_resultado_solicitud(registro["id"], resultado_auto)

                    if tipo_solicitud == "Cotización con planilla" and archivo is not None:
                        try:
                            resumen_op_df = extraer_resumen_productivo_3_filas(registro.get("archivo", ""))
                            if not resumen_op_df.empty:
                                guardar_resumen_productivo_en_solicitud(registro["id"], resumen_op_df)
                        except Exception:
                            pass

                st.success("Solicitud enviada correctamente.")
                st.info(f"Cotización registrada: {registro['nombre_cotizacion']}")
                st.caption("El resultado fue calculado internamente y quedará disponible solo para validación del administrador.")


def render_bandeja_admin():
    st.markdown("""
    <div class="hero-card">
        <div class="hero-inner">
            <div class="hero-icon">📥</div>
            <div>
                <h1>Bandeja Administrador</h1>
                <p>Gestiona solicitudes de planilla, cotizaciones individuales y cubicaciones de camiones.</p>
                <div class="badge-row">
                    <span class="badge">Pendientes</span>
                    <span class="badge green">En revisión</span>
                    <span class="badge">Finalizadas</span>
                </div>
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    solicitudes = cargar_solicitudes()

    if not solicitudes:
        st.info("No hay solicitudes registradas.")
        return

    df_solicitudes = pd.DataFrame([
        {
            "Cotización": s.get("nombre_cotizacion", ""),
            "ID": s.get("id", ""),
            "Fecha": s.get("fecha", ""),
            "Estado": s.get("estado", ""),
            "Tipo": s.get("tipo_solicitud", ""),
            "Solicitante": s.get("nombre", ""),
            "Cliente": s.get("cliente", ""),
            "Archivo": s.get("archivo_nombre", ""),
        }
        for s in solicitudes
    ])

    st.markdown('<div class="soft-panel">', unsafe_allow_html=True)
    st.subheader("Solicitudes recibidas")
    st.dataframe(df_solicitudes, use_container_width=True, height=260)

    labels_map = {}
    for s in solicitudes:
        nombre = s.get("nombre_cotizacion", s.get("id", "SIN_NOMBRE"))
        estado = s.get("estado", "")
        tipo = s.get("tipo_solicitud", "")
        label = f"{nombre} | {estado} | {tipo}"
        labels_map[label] = s.get("id")

    selected_label = st.selectbox(
        "Seleccionar cotización",
        list(labels_map.keys())
    )

    selected_id = labels_map[selected_label]
    solicitud = next((s for s in solicitudes if s.get("id") == selected_id), None)

    if solicitud:
        st.markdown('<div class="soft-panel">', unsafe_allow_html=True)
        st.subheader("Detalle de solicitud")

        c1, c2, c3 = st.columns(3)
        c1.metric("Estado", solicitud.get("estado", ""))
        c2.metric("Tipo", solicitud.get("tipo_solicitud", ""))
        c3.metric("Cotización", solicitud.get("nombre_cotizacion", ""))

        st.write("**Datos básicos**")
        st.write({
            "Solicitante": solicitud.get("nombre", ""),
            "Correo": solicitud.get("correo", ""),
            "Fecha": solicitud.get("fecha", ""),
        })

        tipo = solicitud.get("tipo_solicitud", "")

        if tipo == "Cotización con planilla":
            st.write("**Estructura indicada por usuario**")
            st.json(solicitud.get("estructura", {}))

            archivo_path = Path(solicitud.get("archivo", ""))
            if archivo_path.exists():
                with open(archivo_path, "rb") as f:
                    st.download_button(
                        "Descargar planilla enviada",
                        data=f,
                        file_name=solicitud.get("archivo_nombre", "planilla.xlsx"),
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True
                    )
            else:
                st.warning("No se encontró el archivo asociado a esta solicitud.")

        elif tipo == "Cotización individual 1 destino":
            st.write("**Datos de cotización individual**")
            st.json(solicitud.get("cotizacion_manual", {}))

        elif tipo == "Cubicación de camiones":
            st.write("**Datos de cubicación de camiones**")
            st.json(solicitud.get("camion_manual", {}))

        if solicitud.get("comentario"):
            st.write("**Comentarios**")
            st.info(solicitud.get("comentario"))

        resultado = solicitud.get("resultado", {})
        if resultado:
            st.subheader("Resultado calculado automáticamente")

            if resultado.get("procesada"):
                st.success(resultado.get("estado_proceso", "Procesada"))

                resumen_resultado = resultado.get("resumen", {})
                if resumen_resultado:
                    st.write("**Resumen para validación**")
                    st.dataframe(pd.DataFrame([resumen_resultado]), use_container_width=True)

                    valor_auto = obtener_valor_automatico_resumen(resumen_resultado)
                    valor_guardado = solicitud.get("valor_aprobado_admin", valor_auto)

                    st.subheader("Validación de valor final")
                    col_val1, col_val2 = st.columns(2)

                    with col_val1:
                        st.metric(
                            "Valor automático",
                            f"${valor_auto:,.0f}".replace(",", ".")
                        )

                    with col_val2:
                        valor_aprobado = st.number_input(
                            "Valor base aprobado por Admin",
                            min_value=0.0,
                            value=float(valor_guardado or 0),
                            step=1000.0,
                            key=f"valor_admin_{solicitud.get('id')}"
                        )

                    observacion_valor = st.text_area(
                        "Observación del ajuste de valor",
                        value=solicitud.get("observacion_valor_admin", ""),
                        placeholder="Ej: ajuste comercial, redondeo, validación manual, descuento autorizado...",
                        key=f"obs_valor_admin_{solicitud.get('id')}"
                    )

                    if st.button(
                        "Guardar valor base aprobado",
                        use_container_width=True,
                        key=f"guardar_valor_admin_{solicitud.get('id')}"
                    ):
                        guardar_valor_aprobado_admin(
                            solicitud.get("id"),
                            valor_aprobado,
                            observacion_valor
                        )
                        st.success("Valor aprobado guardado correctamente.")
                        st.rerun()


                tablas = resultado.get("tablas", {}) or {}

                bundle_records = tablas.get("bundle_df", [])
                detail_records = tablas.get("detail_df", []) or tablas.get("detalle_df", [])
                if bundle_records:
                    resumen_region = generar_resumen_region_admin(bundle_records, detail_records)
                    if not resumen_region.empty:
                        st.subheader("Resumen por ruta de despacho")
                        st.caption("Promedios sobre costo total, kg cotizados y m² despachados por ruta de despacho.")
                        st.dataframe(resumen_region, use_container_width=True, height=260)

                if tablas:
                    with st.expander("Ver tablas calculadas"):
                        for nombre_tabla, registros in tablas.items():
                            if registros:
                                st.write(f"**{nombre_tabla}**")
                                st.dataframe(pd.DataFrame(registros), use_container_width=True, height=260)

                archivos = resultado.get("archivos", {}) or {}

                excel_path = archivos.get("excel", "")
                if excel_path and Path(excel_path).exists():
                    with open(excel_path, "rb") as f:
                        st.download_button(
                            "Descargar resultado Excel calculado",
                            data=f,
                            file_name=f"{solicitud.get('nombre_cotizacion', 'cotizacion')}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True
                        )

                pdf_path = archivos.get("pdf", "")
                if pdf_path and Path(pdf_path).exists():
                    with open(pdf_path, "rb") as f:
                        st.download_button(
                            "Descargar respaldo PDF calculado",
                            data=f,
                            file_name=f"{solicitud.get('nombre_cotizacion', 'cotizacion')}.pdf",
                            mime="application/pdf",
                            use_container_width=True
                        )



                st.subheader("Orden de despacho / producción")

                generar_orden = st.button(
                    "Generar orden de despacho",
                    use_container_width=True,
                    key=f"generar_orden_{solicitud.get('id')}"
                )

                if generar_orden:
                    try:
                        orden_path = generar_orden_despacho_pdf(solicitud)
                        st.success("Orden de despacho generada correctamente.")
                        with open(orden_path, "rb") as f:
                            st.download_button(
                                "Descargar orden de despacho PDF",
                                data=f,
                                file_name=Path(orden_path).name,
                                mime="application/pdf",
                                use_container_width=True,
                                key=f"descargar_orden_generada_{solicitud.get('id')}"
                            )
                    except Exception as e:
                        st.error("No fue posible generar la orden de despacho.")
                        st.exception(e)

                archivos_orden = resultado.get("archivos", {}) or {}
                orden_guardada = archivos_orden.get("orden_despacho_pdf", "")
                if orden_guardada and Path(orden_guardada).exists():
                    with open(orden_guardada, "rb") as f:
                        st.download_button(
                            "Descargar última orden de despacho generada",
                            data=f,
                            file_name=Path(orden_guardada).name,
                            mime="application/pdf",
                            use_container_width=True,
                            key=f"descargar_orden_guardada_{solicitud.get('id')}"
                        )



                st.subheader("Órdenes de producción por material")

                generar_ops = st.button(
                    "Generar órdenes de producción por material",
                    use_container_width=True,
                    key=f"generar_ops_{solicitud.get('id')}"
                )

                if generar_ops:
                    try:
                        zip_ops, pdf_ops, df_ops = generar_ordenes_produccion_por_material_3filas(solicitud)
                        st.success("Órdenes de producción generadas correctamente.")
                        st.dataframe(df_ops, use_container_width=True, height=220)
                        with open(zip_ops, "rb") as f:
                            st.download_button("Descargar ZIP con órdenes individuales", data=f, file_name=Path(zip_ops).name, mime="application/zip", use_container_width=True, key=f"zip_ops_{solicitud.get('id')}")
                        with open(pdf_ops, "rb") as f:
                            st.download_button("Descargar PDF combinado de órdenes", data=f, file_name=Path(pdf_ops).name, mime="application/pdf", use_container_width=True, key=f"pdf_ops_{solicitud.get('id')}")
                    except Exception as e:
                        st.error("No fue posible generar las órdenes de producción.")
                        st.exception(e)

                archivos_ops = resultado.get("archivos", {}) or {}
                zip_guardado = archivos_ops.get("ordenes_produccion_zip", "")
                pdf_guardado = archivos_ops.get("ordenes_produccion_pdf", "")
                if zip_guardado and Path(zip_guardado).exists():
                    with open(zip_guardado, "rb") as f:
                        st.download_button("Descargar últimas órdenes individuales ZIP", data=f, file_name=Path(zip_guardado).name, mime="application/zip", use_container_width=True, key=f"zip_ops_guardado_{solicitud.get('id')}")
                if pdf_guardado and Path(pdf_guardado).exists():
                    with open(pdf_guardado, "rb") as f:
                        st.download_button("Descargar últimas órdenes PDF combinado", data=f, file_name=Path(pdf_guardado).name, mime="application/pdf", use_container_width=True, key=f"pdf_ops_guardado_{solicitud.get('id')}")


                st.subheader("Aprobación y envío al cliente")

                correo_destino = solicitud.get("correo", "")
                st.caption(f"Correo destinatario registrado: {correo_destino}")

                if solicitud.get("valor_aprobado_admin") is not None:
                    st.success(
                        f"Valor base aprobado registrado: ${float(solicitud.get('valor_aprobado_admin', 0)):,.0f}".replace(",", ".")
                    )
                else:
                    st.warning("Aún no se ha guardado un valor base aprobado por Admin. Puedes enviarla igual, pero se recomienda validar el valor antes.")

                if smtp_configurado():
                    st.success("SMTP configurado correctamente.")
                else:
                    st.warning(
                        "SMTP no configurado. Configura st.secrets['smtp'] en Streamlit Cloud para habilitar el envío real."
                    )

                mensaje_adicional = st.text_area(
                    "Mensaje adicional para el correo",
                    placeholder="Opcional: agrega comentarios comerciales u operacionales para el cliente.",
                    key=f"mensaje_envio_{solicitud.get('id')}"
                )

                pdf_disponible_envio = False
                pdf_envio_path = ""

                try:
                    archivos_envio = resultado.get("archivos", {}) or {}
                    pdf_envio_path = archivos_envio.get("pdf", "")
                    if pdf_envio_path and Path(pdf_envio_path).exists():
                        pdf_disponible_envio = True
                except Exception:
                    pdf_disponible_envio = False

                if not pdf_disponible_envio:
                    st.warning("Esta solicitud aún no tiene PDF disponible para adjuntar. Al enviar, se intentará generar un PDF aprobado actualizado.")

                aprobar_envio = st.button(
                    "Aprobar valor cotizado y enviar PDF al cliente",
                    use_container_width=True,
                    type="primary",
                    disabled=not pdf_disponible_envio
                )

                if aprobar_envio:
                    try:
                        enviar_correo_cotizacion_aprobada(
                            solicitud,
                            pdf_envio_path,
                            mensaje_adicional=mensaje_adicional
                        )
                        marcar_solicitud_enviada(solicitud.get("id"))
                        st.success("Cotización aprobada y enviada correctamente al cliente.")
                        st.rerun()
                    except Exception as e:
                        st.error("No fue posible enviar el correo.")
                        st.exception(e)

                st.info("Este resultado es una pre-cotización automática. Debe ser validada por el administrador antes de enviarse al cliente.")

            else:
                st.error(resultado.get("estado_proceso", "Error al procesar"))
                if resultado.get("error"):
                    st.warning(resultado.get("error"))

        else:
            st.warning("Esta solicitud aún no tiene resultado automático calculado.")
            if st.button("Procesar ahora esta solicitud", use_container_width=True):
                resultado_auto = procesar_solicitud_automaticamente(solicitud)
                actualizar_resultado_solicitud(solicitud["id"], resultado_auto)
                st.success("Solicitud procesada.")
                st.rerun()


        st.subheader("Actualizar estado")
        c4, c5 = st.columns([1, 2])
        estados = ["Pendiente", "Procesada automáticamente", "En revisión", "Validada", "Cotizada", "Rechazada", "Finalizada"]
        with c4:
            actual = solicitud.get("estado", "Pendiente")
            nuevo_estado = st.selectbox("Estado", estados, index=estados.index(actual) if actual in estados else 0)
        with c5:
            nota_admin = st.text_input("Nota interna admin", value=solicitud.get("nota_admin", ""))

        if st.button("Guardar estado", use_container_width=True):
            actualizar_estado_solicitud(selected_id, nuevo_estado, nota_admin)
            st.success("Estado actualizado correctamente.")
            st.rerun()

        st.markdown("</div>", unsafe_allow_html=True)


def aplicar_estilo_usuario_admin():
    st.markdown("""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;600;700;800;900&display=swap');

    html, body, [class*="css"] {
        font-family: 'Inter', system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
    }

    [data-testid="stAppViewContainer"] {
        background:
          radial-gradient(circle at top right, rgba(19,185,129,.12), transparent 24%),
          linear-gradient(135deg, #F6FAFF 0%, #ECF6FF 52%, #F6FFF6 100%);
    }

    .block-container {
        padding-top: 1.05rem;
        padding-bottom: 3rem;
        max-width: 1280px;
    }

    .hero-card {
        position: relative;
        overflow: hidden;
        background:
          radial-gradient(circle at 92% 22%, rgba(17, 205, 147, .40), transparent 24%),
          radial-gradient(circle at 74% 10%, rgba(13, 139, 232, .34), transparent 26%),
          linear-gradient(125deg, #041B3F 0%, #053F82 48%, #03A976 100%);
        color: white;
        padding: 34px 40px;
        border-radius: 24px;
        box-shadow: 0 22px 45px rgba(6,39,90,.26);
        margin-bottom: 20px;
    }

    .hero-inner {
        display: flex;
        align-items: center;
        gap: 28px;
        position: relative;
        z-index: 2;
    }

    .hero-icon {
        width: 94px;
        height: 94px;
        min-width: 94px;
        border-radius: 50%;
        display: grid;
        place-items: center;
        font-size: 48px;
        background: linear-gradient(145deg, rgba(255,255,255,.14), rgba(255,255,255,.05));
        border: 4px solid rgba(113, 214, 255, .8);
        box-shadow: inset 0 0 0 3px rgba(68, 235, 167, .56), 0 15px 32px rgba(0,0,0,.20);
    }

    .hero-card h1 {
        color: white !important;
        font-size: 2.15rem;
        line-height: 1.05;
        margin: 0 0 11px 0;
        letter-spacing: -0.03em;
        font-weight: 950 !important;
    }

    .hero-card p {
        color: #E8F6FF;
        font-size: 1.02rem;
        max-width: 720px;
        margin: 0;
        line-height: 1.55;
    }

    .badge-row {
        display: flex;
        flex-wrap: wrap;
        gap: 12px;
        margin-top: 24px;
    }

    .badge {
        background: linear-gradient(180deg, rgba(32,130,255,.95), rgba(11,93,207,.95));
        border: 1px solid rgba(255,255,255,.22);
        color: white;
        padding: 10px 18px;
        border-radius: 999px;
        font-size: .86rem;
        font-weight: 900;
        box-shadow: 0 8px 18px rgba(0,0,0,.16);
    }

    .badge.green {
        background: linear-gradient(180deg, #18C68E, #00A878);
    }

    .soft-panel {
        background: #FFFFFF;
        border: 1px solid #DDE8F2;
        border-radius: 22px;
        padding: 24px 26px;
        box-shadow: 0 16px 35px rgba(6,39,90,.08);
        margin-bottom: 20px;
    }

    .section-title {
        display: flex;
        align-items: center;
        gap: 14px;
        font-size: 1.65rem;
        color: #082F63;
        font-weight: 950;
        letter-spacing: -0.03em;
        margin-bottom: 20px;
    }

    .section-icon {
        width: 52px;
        height: 52px;
        min-width: 52px;
        border-radius: 50%;
        display: inline-grid;
        place-items: center;
        color: white;
        font-size: 26px;
        background: linear-gradient(145deg, #0B67D1, #0A4FB0);
        box-shadow: 0 12px 26px rgba(11,103,209,.28);
    }

    .section-icon.green {
        background: linear-gradient(145deg, #13B981, #00A878);
    }

    div[data-testid="stMetric"] {
        background: linear-gradient(145deg, #FFFFFF 0%, #F8FCFF 100%);
        border: 1px solid #DCEAF5;
        padding: 18px;
        border-radius: 18px;
        box-shadow: 0 8px 24px rgba(6,39,90,.10);
    }

    .stButton > button {
        background: linear-gradient(90deg, #0B67D1 0%, #13B981 100%);
        color: white !important;
        border: 0;
        border-radius: 14px;
        padding: .72rem 1.1rem;
        font-weight: 950;
        box-shadow: 0 10px 22px rgba(11,103,209,.24);
    }

    .stDownloadButton > button {
        background: linear-gradient(90deg, #13B981 0%, #65C95D 100%);
        color: white !important;
        border: 0;
        border-radius: 14px;
        font-weight: 950;
        box-shadow: 0 10px 22px rgba(19,185,129,.22);
    }

    [data-testid="stFileUploader"] section {
        border: 1px dashed #C4D8EA;
        background: linear-gradient(90deg, #FBFDFF, #F5FAFF);
        border-radius: 14px !important;
    }

    div[data-testid="stDataFrame"] {
        border-radius: 18px;
        overflow: hidden;
        box-shadow: 0 8px 22px rgba(6,39,90,.08);
    }
    </style>
    """, unsafe_allow_html=True)


def ocultar_sidebar_usuario():
    st.markdown("""
    <style>
    [data-testid="stSidebar"] {
        display: none !important;
    }
    [data-testid="collapsedControl"] {
        display: none !important;
    }
    .block-container {
        max-width: 1100px;
        padding-left: 2rem;
        padding-right: 2rem;
    }
    </style>
    """, unsafe_allow_html=True)


def forzar_estilo_usuario_sin_sidebar():
    st.markdown("""
    <style>
    [data-testid="stSidebar"], section[data-testid="stSidebar"] {
        display: none !important;
        visibility: hidden !important;
        width: 0px !important;
        min-width: 0px !important;
        max-width: 0px !important;
    }
    [data-testid="collapsedControl"] {
        display: none !important;
        visibility: hidden !important;
    }
    .block-container {
        max-width: 1160px !important;
        padding-left: 2.2rem !important;
        padding-right: 2.2rem !important;
    }
    </style>
    """, unsafe_allow_html=True)

st.set_page_config(page_title="Cotizador Logístico Autónomo", page_icon="📦", layout="wide")

DATA_DIR = Path("data")

with st.sidebar:
    st.markdown("""
    <div class="sidebar-brand">
        <div class="sidebar-logo">📦</div>
        <div>
            <div class="sidebar-title">Cotizador</div>
            <div class="sidebar-subtitle">Logístico Inteligente</div>
        </div>
    </div>
    """, unsafe_allow_html=True)

    st.markdown('<div class="sidebar-section">Lectura planilla</div>', unsafe_allow_html=True)

    fila_header = st.number_input(
        "Fila encabezados materiales",
        min_value=1,
        value=1,
        step=1
    )

    fila_inicio = st.number_input(
        "Fila inicio datos",
        min_value=1,
        value=2,
        step=1
    )

    col_codigo = st.number_input(
        "Columna código local",
        min_value=1,
        value=1,
        step=1
    )

    st.markdown('<div class="sidebar-section">Reglas</div>', unsafe_allow_html=True)

    rm_unico = st.checkbox(
        "RM: cobrar una sola vez por destino global",
        value=True
    )

    interior_unico = st.checkbox(
        "Interior: adicional una sola vez por destino",
        value=True
    )

    separar_parante = st.checkbox(
        "Separar parante madera",
        value=True
    )

    separar_rollos = st.checkbox(
        "Separar bond/adhesivo en rollo",
        value=True
    )

    comuna_col_a = st.checkbox(
        "Tomar comuna directamente desde columna A (cliente nuevo)",
        value=False
    )

    st.markdown('<div class="sidebar-section">Rollos</div>', unsafe_allow_html=True)

    altura_rollo = st.number_input(
        "Altura máxima rollo (cm)",
        min_value=50.0,
        value=180.0,
        step=10.0
    )

    st.caption(
        "Rollo tipo tubo: altura por medida menor, diámetro estimado automáticamente."
    )

    st.markdown('<div class="sidebar-section">Configuración logística</div>', unsafe_allow_html=True)

    embalaje_cm = st.number_input(
        "Embalaje adicional por bulto (cm)",
        min_value=0.0,
        value=2.0,
        step=0.5
    )

    max_peso = st.number_input(
        "Peso máximo físico por bulto (kg)",
        min_value=1.0,
        value=25.0,
        step=1.0
    )

    factor_vol = st.number_input(
        "Factor volumétrico",
        min_value=1.0,
        value=250.0,
        step=10.0
    )

    st.markdown('<div class="sidebar-section">Comercial</div>', unsafe_allow_html=True)

    recargo = st.number_input(
        "Recargo operativo",
        min_value=0.0,
        value=0.05,
        step=0.01
    )

    divisor_margen = st.number_input(
        "Divisor margen valor final",
        min_value=0.1,
        value=0.75,
        step=0.01
    )

    st.markdown('<div class="sidebar-section">Materiales</div>', unsafe_allow_html=True)

    espesor_default = st.number_input(
        "Espesor default si no indica mm",
        min_value=0.1,
        value=1.0,
        step=0.1
    )

    usar_ref_materiales = st.checkbox(
        "Usar base referencial de materiales",
        value=True
    )

    st.markdown(
        '<div class="sidebar-footer"><span>v2.4.1</span><span class="sidebar-pill">ACTUALIZADO</span></div>',
        unsafe_allow_html=True
    )


DIR_MASTER_PATH = DATA_DIR / "DIR_master.xlsx"
TARIFAS_PATH = DATA_DIR / "BASE_TARIFAS_2026.xlsx"



# ============================================================
# SELECTOR DE INTERFAZ USUARIO / ADMIN
# ============================================================

st.markdown('<div class="soft-panel">', unsafe_allow_html=True)
modo_app = st.radio(
    "Modo de uso",
    ["Usuario - Enviar solicitud", "Admin - Cotizar y gestionar"],
    horizontal=True
)
st.markdown("</div>", unsafe_allow_html=True)

if modo_app == "Usuario - Enviar solicitud":
    aplicar_estilo_usuario_admin()
    ocultar_sidebar_usuario()
    forzar_estilo_usuario_sin_sidebar()
    render_vista_usuario()
    st.stop()

st.markdown('<div class="soft-panel">', unsafe_allow_html=True)
admin_password = st.text_input("Clave administrador", type="password")
st.markdown("</div>", unsafe_allow_html=True)

if admin_password != ADMIN_PASSWORD_DEFAULT:
    st.warning("Ingresa la clave de administrador para acceder a la bandeja y cotizador.")
    st.stop()

render_bandeja_admin()

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;600;700;800;900&display=swap');

:root {
    --navy: #06275A;
    --navy-2: #031B3F;
    --blue: #0B67D1;
    --blue-2: #0D8BE8;
    --green: #13B981;
    --green-2: #00A878;
    --yellow: #FFC857;
    --bg: #F4F8FC;
    --card: #FFFFFF;
    --line: #DCE7F2;
    --text: #10233F;
    --muted: #637B96;
}

html, body, [class*="css"] {
    font-family: 'Inter', system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
}

[data-testid="stAppViewContainer"] {
    background:
      radial-gradient(circle at top right, rgba(19,185,129,.12), transparent 24%),
      linear-gradient(135deg, #F6FAFF 0%, #ECF6FF 52%, #F6FFF6 100%);
}

.block-container {
    padding-top: 1.05rem;
    padding-bottom: 3rem;
    max-width: 1280px;
}

header[data-testid="stHeader"] {
    background: rgba(255,255,255,0.78);
    backdrop-filter: blur(14px);
    border-bottom: 1px solid rgba(220,231,242,.8);
}

[data-testid="stSidebar"] {
    background: linear-gradient(180deg, #041B3F 0%, #063A68 52%, #008577 100%);
    border-right: 1px solid rgba(255,255,255,.14);
}

[data-testid="stSidebar"] [data-testid="stMarkdownContainer"],
[data-testid="stSidebar"] label,
[data-testid="stSidebar"] p,
[data-testid="stSidebar"] span {
    color: #FFFFFF !important;
}

[data-testid="stSidebar"] h1,
[data-testid="stSidebar"] h2,
[data-testid="stSidebar"] h3 {
    color: #FFFFFF !important;
}

[data-testid="stSidebar"] input,
[data-testid="stSidebar"] textarea,
[data-testid="stSidebar"] select {
    color: #10233F !important;
    background: #FFFFFF !important;
    border-radius: 12px !important;
}

[data-testid="stSidebar"] [data-testid="stNumberInput"] input {
    border: 1px solid rgba(255,255,255,.25) !important;
    min-height: 44px;
    box-shadow: 0 8px 18px rgba(0,0,0,.10);
}

[data-testid="stSidebar"] .stCheckbox {
    background: rgba(255,255,255,.03);
    border-radius: 12px;
    padding: 2px 0;
}

[data-testid="stSidebar"] hr {
    border-color: rgba(255,255,255,.16);
}

.sidebar-brand {
    display: flex;
    align-items: center;
    gap: 12px;
    padding: 6px 0 18px 0;
    margin-bottom: 8px;
}

.sidebar-logo {
    width: 56px;
    height: 56px;
    border-radius: 16px;
    background: linear-gradient(145deg, #FFC857, #F59E0B);
    display: grid;
    place-items: center;
    box-shadow: 0 14px 26px rgba(0,0,0,.20);
    font-size: 30px;
}

.sidebar-title {
    font-weight: 900;
    font-size: 1.18rem;
    line-height: 1.05;
    color: white;
}

.sidebar-subtitle {
    color: #51E7A7;
    font-weight: 800;
    margin-top: 3px;
}

.sidebar-section {
    margin-top: 18px;
    margin-bottom: 10px;
    color: #AFC4DD;
    font-size: .74rem;
    letter-spacing: .08em;
    font-weight: 800;
    text-transform: uppercase;
    display: flex;
    align-items: center;
    gap: 9px;
}

.sidebar-section:after {
    content: "";
    height: 1px;
    flex: 1;
    background: rgba(255,255,255,.20);
}

.sidebar-footer {
    margin-top: 26px;
    display: flex;
    align-items: center;
    gap: 12px;
    color: rgba(255,255,255,.72);
    font-size: .82rem;
}

.sidebar-pill {
    background: linear-gradient(90deg, #47C266, #14B877);
    color: white;
    font-weight: 900;
    padding: 6px 12px;
    border-radius: 999px;
    box-shadow: 0 8px 18px rgba(20,184,119,.25);
}

.topbar {
    display: flex;
    justify-content: space-between;
    align-items: center;
    gap: 16px;
    margin-bottom: 18px;
}

.topbar-left {
    display: flex;
    gap: 12px;
    align-items: center;
}

.top-button {
    background: rgba(255,255,255,.88);
    border: 1px solid #DCE7F2;
    color: #0D2B55;
    border-radius: 14px;
    padding: 12px 18px;
    font-weight: 900;
    box-shadow: 0 7px 20px rgba(6,39,90,.08);
}

.export-button {
    background: linear-gradient(90deg, #0B67D1, #0257C2);
    color: white;
    border-radius: 14px;
    padding: 12px 18px;
    font-weight: 900;
    box-shadow: 0 10px 24px rgba(11,103,209,.25);
}

.hero-card {
    position: relative;
    overflow: hidden;
    background:
      radial-gradient(circle at 92% 22%, rgba(17, 205, 147, .40), transparent 24%),
      radial-gradient(circle at 74% 10%, rgba(13, 139, 232, .34), transparent 26%),
      linear-gradient(125deg, #041B3F 0%, #053F82 48%, #03A976 100%);
    color: white;
    padding: 34px 40px;
    border-radius: 24px;
    box-shadow: 0 22px 45px rgba(6,39,90,.26);
    margin-bottom: 20px;
}

.hero-inner {
    display: flex;
    align-items: center;
    gap: 28px;
    position: relative;
    z-index: 2;
}

.hero-icon {
    width: 94px;
    height: 94px;
    min-width: 94px;
    border-radius: 50%;
    display: grid;
    place-items: center;
    font-size: 48px;
    background: linear-gradient(145deg, rgba(255,255,255,.14), rgba(255,255,255,.05));
    border: 4px solid rgba(113, 214, 255, .8);
    box-shadow: inset 0 0 0 3px rgba(68, 235, 167, .56), 0 15px 32px rgba(0,0,0,.20);
}

.hero-card h1 {
    color: white !important;
    font-size: 2.15rem;
    line-height: 1.05;
    margin: 0 0 11px 0;
    letter-spacing: -0.03em;
    font-weight: 950 !important;
}

.hero-card p {
    color: #E8F6FF;
    font-size: 1.02rem;
    max-width: 720px;
    margin: 0;
    line-height: 1.55;
}

.badge-row {
    display: flex;
    flex-wrap: wrap;
    gap: 12px;
    margin-top: 24px;
}

.badge {
    background: linear-gradient(180deg, rgba(32,130,255,.95), rgba(11,93,207,.95));
    border: 1px solid rgba(255,255,255,.22);
    color: white;
    padding: 10px 18px;
    border-radius: 999px;
    font-size: .86rem;
    font-weight: 900;
    box-shadow: 0 8px 18px rgba(0,0,0,.16);
}

.badge.green {
    background: linear-gradient(180deg, #18C68E, #00A878);
}

.soft-panel {
    background: #FFFFFF;
    border: 1px solid #DDE8F2;
    border-radius: 22px;
    padding: 24px 26px;
    box-shadow: 0 16px 35px rgba(6,39,90,.08);
    margin-bottom: 20px;
}

.section-title {
    display: flex;
    align-items: center;
    gap: 14px;
    font-size: 1.65rem;
    color: #082F63;
    font-weight: 950;
    letter-spacing: -0.03em;
    margin-bottom: 20px;
}

.section-icon {
    width: 52px;
    height: 52px;
    min-width: 52px;
    border-radius: 50%;
    display: grid;
    place-items: center;
    color: white;
    font-size: 26px;
    background: linear-gradient(145deg, #0B67D1, #0A4FB0);
    box-shadow: 0 12px 26px rgba(11,103,209,.28);
}

.section-icon.green {
    background: linear-gradient(145deg, #13B981, #00A878);
}

.system-expander {
    background: rgba(255,255,255,.90);
    border: 1px solid #DCE7F2;
    border-radius: 16px;
    box-shadow: 0 8px 22px rgba(6,39,90,.08);
    margin-bottom: 20px;
    overflow: hidden;
}

.system-summary {
    padding: 14px 18px;
    display: flex;
    align-items: center;
    gap: 12px;
    color: #064C8C;
    font-weight: 900;
}

.system-grid {
    padding: 0 18px 16px 18px;
    display: grid;
    gap: 10px;
}

.status-mini {
    background: linear-gradient(90deg, #F2FFF9, #FFFFFF);
    border-left: 5px solid #13B981;
    border-radius: 14px;
    padding: 11px 13px;
    color: #0D4B3A;
    font-size: .92rem;
}

.info-note {
    background: linear-gradient(90deg, #EEF7FF, #F8FCFF);
    border: 1px solid #D7E9FA;
    color: #064C8C;
    padding: 14px 16px;
    border-radius: 14px;
    margin-top: 14px;
}

.okbox {
    background: linear-gradient(90deg, #E9FFF7 0%, #F6FFFB 100%);
    border-left: 7px solid #13B981;
    padding: 14px 17px;
    border-radius: 16px;
    margin-bottom: 11px;
    color: #104B3A;
    box-shadow: 0 6px 16px rgba(0,168,120,.08);
}

.warnbox {
    background: linear-gradient(90deg, #FFF7DA 0%, #FFFFFF 100%);
    border-left: 7px solid #FFC857;
    padding: 14px 17px;
    border-radius: 16px;
    margin-bottom: 11px;
    color: #6B4A00;
    box-shadow: 0 6px 16px rgba(255,200,87,.12);
}

[data-testid="stSelectbox"] div,
[data-testid="stFileUploader"] section {
    border-radius: 14px !important;
}

[data-testid="stFileUploader"] section {
    border: 1px dashed #C4D8EA;
    background: linear-gradient(90deg, #FBFDFF, #F5FAFF);
}

div[data-testid="stMetric"] {
    background: linear-gradient(145deg, #FFFFFF 0%, #F8FCFF 100%);
    border: 1px solid #DCEAF5;
    padding: 18px;
    border-radius: 18px;
    box-shadow: 0 8px 24px rgba(6,39,90,.10);
}

div[data-testid="stMetric"] label {
    color: #55708A !important;
    font-weight: 800;
}

div[data-testid="stMetric"] [data-testid="stMetricValue"] {
    color: #063B6D;
    font-weight: 950;
}

.stButton > button {
    background: linear-gradient(90deg, #0B67D1 0%, #13B981 100%);
    color: white !important;
    border: 0;
    border-radius: 14px;
    padding: .72rem 1.1rem;
    font-weight: 950;
    box-shadow: 0 10px 22px rgba(11,103,209,.24);
}

.stDownloadButton > button {
    background: linear-gradient(90deg, #13B981 0%, #65C95D 100%);
    color: white !important;
    border: 0;
    border-radius: 14px;
    font-weight: 950;
    box-shadow: 0 10px 22px rgba(19,185,129,.22);
}

div[data-testid="stDataFrame"] {
    border-radius: 18px;
    overflow: hidden;
    box-shadow: 0 8px 22px rgba(6,39,90,.08);
}

@media (max-width: 900px) {
    .hero-inner { flex-direction: column; align-items: flex-start; }
    .hero-card { padding: 26px; }
    .hero-card h1 { font-size: 1.75rem; }
}
</style>
""", unsafe_allow_html=True)

st.markdown("""
<div class="hero-card">
    <div class="hero-inner">
        <div class="hero-icon">📦</div>
        <div>
            <h1>Cotizador Logístico Inteligente</h1>
            <p>Automatiza cotizaciones por planilla o manual, con cálculo volumétrico, m², rollos, destinos aéreos y tarifas integradas.</p>
            <div class="badge-row">
                <span class="badge">RM único</span>
                <span class="badge">Interior controlado</span>
                <span class="badge green">Aéreo por kg</span>
                <span class="badge">Rollos tipo tubo</span>
                <span class="badge">M² material base</span>
            </div>
        </div>
    </div>
</div>
""", unsafe_allow_html=True)

status_items = []

if DIR_MASTER_PATH.exists():
    status_items.append("✅ Matriz DIR integrada correctamente.")
else:
    status_items.append("⚠️ No existe DIR_master.xlsx dentro de data/")

if TARIFAS_PATH.exists():
    status_items.append("✅ Base de tarifas integrada correctamente.")
else:
    status_items.append("⚠️ No existe BASE_TARIFAS_2026.xlsx dentro de data/")

if (DATA_DIR / "BASE_REFERENCIAL_MATERIALES.xlsx").exists():
    status_items.append("✅ Base referencial de materiales integrada correctamente.")
else:
    status_items.append("⚠️ No existe BASE_REFERENCIAL_MATERIALES.xlsx dentro de data/")

status_items.append("✈️ Regla aérea activa: destinos catalogados como aéreo se calculan como kg a cotizar × valor kg exceso.")
status_items.append("🧭 Normalización comunas activa: elimina tildes, limpia caracteres especiales y usa búsqueda aproximada.")

status_html = "".join([f'<div class="status-mini">{item}</div>' for item in status_items])

st.markdown(f"""
<details class="system-expander">
    <summary class="system-summary">ℹ️ Información del sistema</summary>
    <div class="system-grid">{status_html}</div>
</details>
""", unsafe_allow_html=True)

st.markdown('<div class="soft-panel">', unsafe_allow_html=True)
st.markdown('<div class="section-title"><span class="section-icon">👤</span>Seleccionar cliente</div>', unsafe_allow_html=True)

rut_cliente = ""

if DIR_MASTER_PATH.exists():
    try:
        dir_preview = pd.read_excel(DIR_MASTER_PATH)

        cols_upper = {str(c).strip().upper(): c for c in dir_preview.columns}

        rut_col = None
        nombre_col = None

        for c in cols_upper:
            if "RUT" in c:
                rut_col = cols_upper[c]
                break

        for c in cols_upper:
            if "CLIENTE" in c or "NOMBRE" in c or "RAZON" in c or "RAZÓN" in c:
                nombre_col = cols_upper[c]
                break

        if rut_col is not None:
            clientes = dir_preview[[rut_col]].copy()

            if nombre_col is not None:
                clientes["DISPLAY"] = (
                    dir_preview[nombre_col].astype(str).str.strip()
                    + " | "
                    + dir_preview[rut_col].astype(str).str.strip()
                )
            else:
                clientes["DISPLAY"] = dir_preview[rut_col].astype(str).str.strip()

            clientes = clientes.drop_duplicates(subset=["DISPLAY"]).sort_values("DISPLAY")

            selected_cliente = st.selectbox(
                "Cliente",
                clientes["DISPLAY"].tolist()
            )

            if " | " in selected_cliente:
                rut_cliente = selected_cliente.split(" | ")[-1].strip()
            else:
                rut_cliente = selected_cliente.strip()

            st.caption(f"RUT seleccionado: {rut_cliente}")

    except Exception as e:
        st.error(f"No fue posible cargar clientes: {e}")

st.markdown("""
<div class="info-note">ℹ️ Si el cliente no existe en la matriz DIR, puedes activar la opción <strong>Tomar comuna directamente desde columna A</strong>. La app utilizará las comunas escritas en la columna A de la planilla.</div>
""", unsafe_allow_html=True)

st.markdown("</div>", unsafe_allow_html=True)

st.markdown('<div class="soft-panel"><div class="section-title"><span class="section-icon green">📄</span>Subir campaña</div>', unsafe_allow_html=True)

campaign_file = st.file_uploader(
    "Planilla de cotización",
    type=["xlsx"]
)

st.markdown("</div>", unsafe_allow_html=True)



activar_cubicacion_camion = locals().get("activar_cubicacion_camion", True)
tipo_carga_camion = locals().get("tipo_carga_camion", "Granel")

# Defaults de seguridad para evitar NameError si un control visual queda fuera de flujo.
embalaje_cm = locals().get("embalaje_cm", 2.0)
max_peso = locals().get("max_peso", 25.0)
factor_vol = locals().get("factor_vol", 250.0)
recargo = locals().get("recargo", 0.05)
divisor_margen = locals().get("divisor_margen", 0.75)
espesor_default = locals().get("espesor_default", 1.0)
fila_header = locals().get("fila_header", 1)
fila_inicio = locals().get("fila_inicio", 2)
col_codigo = locals().get("col_codigo", 1)
rm_unico = locals().get("rm_unico", True)
interior_unico = locals().get("interior_unico", True)
comuna_col_a = locals().get("comuna_col_a", False)
separar_parante = locals().get("separar_parante", True)
separar_rollos = locals().get("separar_rollos", True)
altura_rollo = locals().get("altura_rollo", 180.0)
usar_ref_materiales = locals().get("usar_ref_materiales", True)
rut_cliente = locals().get("rut_cliente", "")

rules = RulesConfig(
    embalaje_cm=embalaje_cm,
    max_peso_bulto_kg=max_peso,
    factor_volumetrico=factor_vol,
    recargo_operativo=recargo,
    divisor_margen=divisor_margen,
    espesor_default_mm=espesor_default,
    cobrar_rm_una_vez_global=rm_unico,
    cobrar_adicional_interior_una_vez=interior_unico,
    fila_encabezados_materiales=int(fila_header),
    fila_inicio_datos=int(fila_inicio),
    columna_codigo_default=int(col_codigo),
    separar_parante_madera=separar_parante,
    separar_bond_adhesivo_rollo=separar_rollos,
    comuna_directa_columna_a=comuna_col_a,
    altura_maxima_rollo_cm=altura_rollo,
    rut_cliente=rut_cliente,
    usar_base_referencial_materiales=usar_ref_materiales,
    base_referencial_materiales_path="data/BASE_REFERENCIAL_MATERIALES.xlsx",
)

if st.button("Procesar cotización", type="primary", use_container_width=True):

    if not campaign_file:
        st.error("Debes subir una planilla de cotización.")
    elif not DIR_MASTER_PATH.exists():
        st.error("No existe matriz DIR integrada.")
    elif not TARIFAS_PATH.exists():
        st.error("No existe base de tarifas integrada.")
    else:

        with st.spinner("Procesando cotización..."):

            try:

                summary, bundle_df, detail_df, alerts_df = process_campaign(
                    campaign_file=campaign_file,
                    dir_file=DIR_MASTER_PATH,
                    tariff_file=TARIFAS_PATH,
                    rules=rules
                )

                output_path = Path(tempfile.gettempdir()) / "cotizacion_logistica_resultado.xlsx"

                export_quote_excel(
                    output_path,
                    summary,
                    bundle_df,
                    detail_df,
                    alerts_df
                )

                st.success("Cotización procesada correctamente.")

                st.subheader("Resumen ejecutivo")

                k1, k2, k3, k4, k5 = st.columns(5)

                k1.metric("Costo Base", f"${summary['costo_base']:,.0f}".replace(",", "."))
                k2.metric("Costo +5%", f"${summary['costo_mas_5']:,.0f}".replace(",", "."))
                k3.metric("Valor Final", f"${summary['valor_final']:,.0f}".replace(",", "."))
                k4.metric("Destinos", summary["destinos"])
                k5.metric("Bultos", summary["bultos"])

                
                st.subheader("Barrido ejecutivo de bultos")
                resumen_bultos_texto = generar_resumen_bultos_general(bundle_df, detail_df)
                st.info(resumen_bultos_texto)

                st.subheader("Resumen M² materiales")
                st.caption("Los M² deben ser invariantes: se calculan con la medida original del material, no con la medida del bulto/rollo.")
                resumen_m2_df, resumen_m2_texto = generar_resumen_m2_materiales(detail_df)
                st.success(resumen_m2_texto)

                if resumen_m2_df is not None:
                    st.dataframe(resumen_m2_df, use_container_width=True, height=220)

                st.subheader("Resumen por bulto")
                st.dataframe(bundle_df, use_container_width=True, height=350)



                st.subheader("Detalle de materiales")
                st.dataframe(detail_df, use_container_width=True, height=350)

                if alerts_df is not None and not alerts_df.empty:
                    st.subheader("Alertas")
                    st.dataframe(alerts_df, use_container_width=True)

                with open(output_path, "rb") as f:
                    st.download_button(
                        "Descargar cotización Excel",
                        data=f,
                        file_name="cotizacion_logistica_resultado.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True
                    )

                pdf_planilla = generar_pdf_profesional(
                    tipo="Cotización por planilla - Resumen ejecutivo",
                    resumen={
                        "Costo base": _pdf_money(summary.get("costo_base", 0)),
                        "Costo +5%": _pdf_money(summary.get("costo_mas_5", 0)),
                        "Valor final": _pdf_money(summary.get("valor_final", 0)),
                        "Destinos totales": summary.get("destinos", ""),
                        "Bultos totales": summary.get("bultos", ""),
                        "Estado RUT": summary.get("estado_rut", ""),
                    },
                    tablas=[
                        ("Destinos y gasto por categoría", resumen_pdf_categorias_destino(bundle_df), None, 20),
                        ("Resumen M2 materiales", resumen_pdf_m2_acotado(detail_df), None, 20),
                    ],
                    observaciones=[
                        "PDF ejecutivo acotado. El detalle completo por destino, bulto y material se encuentra en Excel.",
                        "Categorías consideradas: RM, Región, Interior y Aéreo.",
                        "Los M2 se calculan desde la medida base del material.",
                        "Valores sujetos a validación operacional final.",
                    ],
                    filename="cotizacion_planilla.pdf"
                )

                with open(pdf_planilla, "rb") as fpdf:
                    st.download_button(
                        "Descargar cotización PDF",
                        data=fpdf,
                        file_name="cotizacion_planilla.pdf",
                        mime="application/pdf",
                        use_container_width=True
                    )

            except Exception as e:
                st.exception(e)

st.caption("Para actualizar clientes o tarifas, reemplaza los archivos dentro de la carpeta data/")


st.markdown('<div class="sidebar-section"></div>', unsafe_allow_html=True)
st.header("Cotización manual sin planilla")
st.caption("Ingresa comuna, medidas y peso del bulto para cotizar sin cargar una campaña.")

with st.expander("Abrir cotizador manual", expanded=False):
    c1, c2, c3 = st.columns(3)
    with c1:
        comuna_manual = st.text_input("Comuna destino", key="manual_comuna")
        alto_cm = st.number_input("Alto / largo (cm)", min_value=0.0, value=0.0, step=1.0, key="manual_alto")
    with c2:
        ancho_cm = st.number_input("Ancho (cm)", min_value=0.0, value=0.0, step=1.0, key="manual_ancho")
        espesor_cm_manual = st.number_input("Espesor / alto bulto (cm)", min_value=0.0, value=0.0, step=1.0, key="manual_espesor")
    with c3:
        peso_real_manual = st.number_input("Peso real total (kg)", min_value=0.0, value=0.0, step=0.5, key="manual_peso")
        cantidad_bultos_manual = st.number_input("Cantidad de bultos", min_value=1, value=1, step=1, key="manual_bultos")

    aplicar_redondeo_manual = st.checkbox("Redondear espesor hacia arriba", value=True, key="manual_redondeo")

    if st.button("Calcular cotización manual", type="primary", use_container_width=True):
        if not comuna_manual.strip():
            st.error("Debes ingresar una comuna.")
        elif alto_cm <= 0 or ancho_cm <= 0 or espesor_cm_manual <= 0:
            st.error("Debes ingresar medidas mayores a cero.")
        elif not TARIFAS_PATH.exists():
            st.error("No existe base de tarifas integrada.")
        else:
            try:
                espesor_usado = math.ceil(espesor_cm_manual) if aplicar_redondeo_manual else espesor_cm_manual
                peso_vol_manual = (
                    (alto_cm / 100)
                    * (ancho_cm / 100)
                    * (espesor_usado / 100)
                    * factor_vol
                )
                peso_cobrado_manual = max(peso_real_manual, peso_vol_manual)

                tariff_df_manual = manual_load_tariffs(TARIFAS_PATH)
                tariff_row_manual, estado_tarifa_manual = manual_lookup_tariff(tariff_df_manual, comuna_manual)

                resultado_manual = manual_calculate_cost(
                    tariff_row_manual,
                    tariff_df_manual,
                    comuna_manual,
                    peso_cobrado_manual,
                    int(cantidad_bultos_manual),
                    rm_unico=rm_unico,
                    interior_unico=interior_unico
                )

                costo_base_manual = resultado_manual["costo"]
                costo_mas_5_manual = costo_base_manual * (1 + recargo)
                valor_final_manual = costo_mas_5_manual / divisor_margen

                st.success("Cotización manual calculada.")

                m1, m2, m3, m4 = st.columns(4)
                m1.metric("Peso volumétrico", f"{peso_vol_manual:.2f} kg")
                m2.metric("Peso cobrado", f"{peso_cobrado_manual:.2f} kg")
                m3.metric("Costo base", f"${costo_base_manual:,.0f}".replace(",", "."))
                m4.metric("Valor final", f"${valor_final_manual:,.0f}".replace(",", "."))

                manual_df = pd.DataFrame([{
                    "Comuna": comuna_manual.upper(),
                    "Tipo destino": resultado_manual["tipo"],
                    "Medio": resultado_manual["medio"],
                    "Medida bulto cm": f"{alto_cm:.1f}x{ancho_cm:.1f}x{espesor_usado:.1f}",
                    "Cantidad bultos": int(cantidad_bultos_manual),
                    "Peso real kg": peso_real_manual,
                    "Peso volumétrico kg": peso_vol_manual,
                    "Peso cobrado kg": peso_cobrado_manual,
                    "Tarifa base": resultado_manual["tarifa_base"],
                    "Adicional interior": resultado_manual["adicional"],
                    "Costo base": costo_base_manual,
                    "Costo +5%": costo_mas_5_manual,
                    "Valor final": valor_final_manual,
                    "Estado tarifa": estado_tarifa_manual,
                    "Observación": resultado_manual["observacion"]
                }])

                st.dataframe(manual_df, use_container_width=True)

                output_manual = Path(tempfile.gettempdir()) / "cotizacion_manual.xlsx"
                with pd.ExcelWriter(output_manual, engine="xlsxwriter") as writer:
                    manual_df.to_excel(writer, sheet_name="COTIZACION MANUAL", index=False)

                with open(output_manual, "rb") as f:
                    st.download_button(
                        "Descargar cotización manual Excel",
                        data=f,
                        file_name="cotizacion_manual.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True
                    )

                pdf_manual = generar_pdf_profesional(
                    tipo="Cotización manual",
                    resumen={
                        "Comuna": comuna_manual.upper(),
                        "Tipo destino": resultado_manual["tipo"],
                        "Medio": resultado_manual["medio"],
                        "Medida bulto": f"{alto_cm:.1f}x{ancho_cm:.1f}x{espesor_usado:.1f} cm",
                        "Cantidad bultos": int(cantidad_bultos_manual),
                        "Peso real": f"{peso_real_manual:.2f} kg",
                        "Peso volumétrico": f"{peso_vol_manual:.2f} kg",
                        "Peso cobrado": f"{peso_cobrado_manual:.2f} kg",
                        "Costo base": _pdf_money(costo_base_manual),
                        "Costo +5%": _pdf_money(costo_mas_5_manual),
                        "Valor final": _pdf_money(valor_final_manual),
                    },
                    tablas=[("Detalle cotización manual", manual_df, None, 10)],
                    observaciones=[resultado_manual["observacion"], "Cotización manual generada sin planilla."],
                    filename="cotizacion_manual.pdf"
                )

                with open(pdf_manual, "rb") as fpdf:
                    st.download_button(
                        "Descargar cotización manual PDF",
                        data=fpdf,
                        file_name="cotizacion_manual.pdf",
                        mime="application/pdf",
                        use_container_width=True
                    )

            except Exception as e:
                st.exception(e)



st.divider()
st.markdown('<div class="soft-panel">', unsafe_allow_html=True)
st.markdown('<div class="section-title"><span class="section-icon green">🚚</span>Cubicación independiente de camiones - Santiago</div>', unsafe_allow_html=True)

st.caption(
    "Módulo separado de la cotización logística. Utilízalo solo para cargas destinadas a un único punto en Santiago."
)

with st.expander("Abrir cubicador de camiones", expanded=False):
    tipo_carga_ind = st.radio(
        "Tipo de carga",
        ["Granel", "Paletizada"],
        horizontal=True,
        key="tipo_carga_independiente"
    )

    cantidad_tipos = st.number_input(
        "Cantidad de tipos de bultos a ingresar",
        min_value=1,
        max_value=20,
        value=3,
        step=1,
        key="cantidad_tipos_bultos_camion"
    )

    bultos_manual = []

    for i in range(int(cantidad_tipos)):
        st.markdown(f"**Bulto tipo {i + 1}**")
        c1, c2, c3, c4, c5 = st.columns(5)

        with c1:
            nombre_bulto = st.text_input(
                "Nombre",
                value=f"Bulto {i + 1}",
                key=f"camion_nombre_{i}"
            )

        with c2:
            cantidad_bulto = st.number_input(
                "Cantidad",
                min_value=0,
                value=0 if i > 0 else 1,
                step=1,
                key=f"camion_cantidad_{i}"
            )

        with c3:
            largo_bulto = st.number_input(
                "Largo cm",
                min_value=0.0,
                value=0.0,
                step=1.0,
                key=f"camion_largo_{i}"
            )

        with c4:
            ancho_bulto = st.number_input(
                "Ancho cm",
                min_value=0.0,
                value=0.0,
                step=1.0,
                key=f"camion_ancho_{i}"
            )

        with c5:
            alto_bulto = st.number_input(
                "Alto cm",
                min_value=0.0,
                value=0.0,
                step=1.0,
                key=f"camion_alto_{i}"
            )

        peso_bulto = st.number_input(
            f"Peso unitario kg - {nombre_bulto}",
            min_value=0.0,
            value=0.0,
            step=0.5,
            key=f"camion_peso_{i}"
        )

        bultos_manual.append({
            "Tipo bulto": nombre_bulto,
            "Cantidad": cantidad_bulto,
            "Largo cm": largo_bulto,
            "Ancho cm": ancho_bulto,
            "Alto cm": alto_bulto,
            "Peso unit kg": peso_bulto,
        })

    if st.button("Calcular cubicación de camión", type="primary", use_container_width=True):
        bultos_df = pd.DataFrame(bultos_manual)

        resultado_camion = calcular_camion_independiente(
            bultos_df,
            tipo_carga_ind
        )

        resumen_camion = resultado_camion["resumen"]
        detalle_camion = resultado_camion["detalle"]
        alternativas_camion = resultado_camion["alternativas"]

        st.success("Cubicación calculada correctamente.")

        k1, k2, k3, k4, k5 = st.columns(5)
        k1.metric("M³ total", f"{resumen_camion['M3 total']:.2f}")
        k2.metric("Bultos", resumen_camion["Total bultos"])
        k3.metric("Pallets", resumen_camion["Pallets estimados"])
        k4.metric("Camión", resumen_camion["Camión recomendado"])
        k5.metric("Costo total", f"${resumen_camion['Costo total']:,.0f}".replace(",", "."))

        st.info(
            "Carga granel: se agrega 1 peoneta por cada camión/viaje. "
            "Carga paletizada: se calculan pallets SHEP 100x120 cm y se agrega 1 hora de grúa por cada camión/viaje."
        )

        st.subheader("Resumen camión recomendado")
        st.dataframe(pd.DataFrame([resumen_camion]), use_container_width=True)


        if tipo_carga_ind == "Paletizada":
            st.subheader("Optimización de pallets SHEP 120×100")
            st.caption(
                "La app prueba la mejor orientación de base por bulto, incluyendo la altura del paquete como posible base, "
                "y luego unifica la mayor cantidad posible dentro de cada pallet."
            )

            if not resultado_camion["orientaciones"].empty:
                st.dataframe(resultado_camion["orientaciones"], use_container_width=True, height=220)

            if not resultado_camion["resumen_pallets"].empty:
                st.subheader("Resumen de pallets utilizados")
                st.dataframe(resultado_camion["resumen_pallets"], use_container_width=True, height=260)

            mostrar_detalle_pallet = st.checkbox("Mostrar detalle de acomodo por pallet", value=False)
            if mostrar_detalle_pallet:
                st.dataframe(resultado_camion["detalle_pallets"], use_container_width=True, height=320)


        st.subheader("Alternativas de camiones")
        st.dataframe(alternativas_camion, use_container_width=True, height=220)

        st.subheader("Detalle de bultos ingresados")
        st.dataframe(detalle_camion, use_container_width=True, height=260)

        output_camion = Path(tempfile.gettempdir()) / "cubicacion_camion_santiago.xlsx"
        with pd.ExcelWriter(output_camion, engine="xlsxwriter") as writer:
            pd.DataFrame([resumen_camion]).to_excel(writer, sheet_name="RESUMEN", index=False)
            alternativas_camion.to_excel(writer, sheet_name="ALTERNATIVAS", index=False)
            detalle_camion.to_excel(writer, sheet_name="DETALLE_BULTOS", index=False)
            if "orientaciones" in resultado_camion and not resultado_camion["orientaciones"].empty:
                resultado_camion["orientaciones"].to_excel(writer, sheet_name="ORIENTACION_PALLET", index=False)
            if "resumen_pallets" in resultado_camion and not resultado_camion["resumen_pallets"].empty:
                resultado_camion["resumen_pallets"].to_excel(writer, sheet_name="RESUMEN_PALLETS", index=False)
            if "detalle_pallets" in resultado_camion and not resultado_camion["detalle_pallets"].empty:
                resultado_camion["detalle_pallets"].to_excel(writer, sheet_name="DETALLE_PALLETS", index=False)

        with open(output_camion, "rb") as f:
            st.download_button(
                "Descargar cubicación Excel",
                data=f,
                file_name="cubicacion_camion_santiago.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

        pdf_camion = generar_pdf_profesional(
            tipo="Cotización camión Santiago",
            resumen={
                "Tipo carga": resumen_camion.get("Tipo carga", ""),
                "Destino": resumen_camion.get("Destino", "Santiago"),
                "Total bultos": resumen_camion.get("Total bultos", ""),
                "M3 total": resumen_camion.get("M3 total", ""),
                "Pallets estimados": resumen_camion.get("Pallets estimados", ""),
                "Camión recomendado": resumen_camion.get("Camión recomendado", ""),
                "Viajes": resumen_camion.get("Viajes", ""),
                "Costo camión": _pdf_money(resumen_camion.get("Costo camión", 0)),
                "Peoneta": _pdf_money(resumen_camion.get("Peoneta", 0)),
                "Grúa 1 hora": _pdf_money(resumen_camion.get("Grúa 1 hora", 0)),
                "Costo total": _pdf_money(resumen_camion.get("Costo total", 0)),
            },
            tablas=[
                ("Alternativas de camiones", alternativas_camion, None, 10),
                ("Detalle bultos", detalle_camion, None, 40),
                ("Resumen pallets", resultado_camion.get("resumen_pallets", pd.DataFrame()), None, 40),
            ],
            observaciones=[
                "Módulo independiente para cargas de un único destino en Santiago.",
                "Carga granel considera peoneta por camión/viaje.",
                "Carga paletizada considera hora de grúa por camión/viaje.",
            ],
            filename="cotizacion_camion_santiago.pdf"
        )

        with open(pdf_camion, "rb") as fpdf:
            st.download_button(
                "Descargar cotización camión PDF",
                data=fpdf,
                file_name="cotizacion_camion_santiago.pdf",
                mime="application/pdf",
                use_container_width=True
            )

st.markdown("</div>", unsafe_allow_html=True)

