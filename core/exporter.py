from pathlib import Path
import pandas as pd

def _calcular_resumen_m2_export(detail_df):
    """
    Calcula M² por material usando exclusivamente la medida base original.
    Nunca usa medidas del rollo/tubo ni dimensiones del bulto.
    """
    if detail_df is None or detail_df.empty:
        return pd.DataFrame(columns=["Material", "M2 total"])

    df = detail_df.copy()

    # Si existen filas de control M2 BASE, usar exclusivamente esas filas.
    # Esto evita que rollos separados o bultos planos cambien los totales.
    if "bulto" in df.columns:
        control = df[df["bulto"].astype(str).str.upper() == "CONTROL M2 BASE MATERIAL"].copy()
        if not control.empty:
            df = control

    if "m2_base_material" in df.columns:
        df["m2_calculo_final"] = df["m2_base_material"]
    elif "m2_material" in df.columns:
        df["m2_calculo_final"] = df["m2_material"]
    elif "medida_original_material_cm" in df.columns and "cantidad" in df.columns:
        def calc_m2_base(row):
            try:
                medida = str(row.get("medida_original_material_cm", "")).replace(",", ".").lower()
                if "x" not in medida:
                    return 0
                a, b = medida.split("x")[:2]
                a = float(a.strip())
                b = float(b.strip())
                qty = float(row.get("cantidad", 0) or 0)
                return round((a / 100) * (b / 100) * qty, 4)
            except Exception:
                return 0
        df["m2_calculo_final"] = df.apply(calc_m2_base, axis=1)
    else:
        return pd.DataFrame(columns=["Material", "M2 total"])

    material_col = "material" if "material" in df.columns else "tipo_material"

    resumen = (
        df.groupby(material_col, dropna=False)["m2_calculo_final"]
        .sum()
        .reset_index()
        .rename(columns={material_col: "Material", "m2_calculo_final": "M2 total"})
        .sort_values("M2 total", ascending=False)
    )

    total = pd.DataFrame([{"Material": "TOTAL GENERAL", "M2 total": resumen["M2 total"].sum()}])
    return pd.concat([resumen, total], ignore_index=True)

def export_quote_excel(output_path, summary, bundle_df, detail_df, alerts_df):
    output_path = Path(output_path)
    with pd.ExcelWriter(output_path, engine="xlsxwriter") as writer:
        summary_df = pd.DataFrame([
            ["Costo Base", round(summary["costo_base"])],
            ["Costo +5%", round(summary["costo_mas_5"])],
            ["Valor Final Sugerido", round(summary["valor_final"])],
            ["Destinos procesados", summary["destinos"]],
            ["Bultos totales", summary["bultos"]],
            ["Peso real total kg", round(summary["peso_real_total"], 2)],
            ["Peso volumétrico total kg", round(summary["peso_vol_total"], 2)],
            ["Alertas", summary["alertas"]],
        ], columns=["Concepto", "Valor"])
        summary_df.to_excel(writer, sheet_name="RESUMEN GENERAL", index=False)
        bundle_df.to_excel(writer, sheet_name="RESUMEN BULTOS", index=False)
        detail_df.to_excel(writer, sheet_name="DETALLE MATERIALES", index=False)
        if alerts_df is not None and not alerts_df.empty:
            alerts_df.to_excel(writer, sheet_name="ALERTAS", index=False)
        else:
            pd.DataFrame(columns=["pestaña", "codigo", "tipo", "detalle"]).to_excel(writer, sheet_name="ALERTAS", index=False)

        workbook = writer.book
        header_fmt = workbook.add_format({"bold": True, "font_color": "white", "bg_color": "#0F2A44", "border": 1})
        text_fmt = workbook.add_format({"text_wrap": True, "valign": "top"})
        for sheet_name in writer.sheets:
            ws = writer.sheets[sheet_name]
            ws.freeze_panes(1, 0)
            ws.set_column(0, 35, 20, text_fmt)
        for df, sheet in [(summary_df, "RESUMEN GENERAL"), (bundle_df, "RESUMEN BULTOS"), (detail_df, "DETALLE MATERIALES")]:
            for col_num, col_name in enumerate(df.columns):
                writer.sheets[sheet].write(0, col_num, col_name, header_fmt)
    return output_path
