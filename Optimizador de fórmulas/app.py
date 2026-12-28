import io
from copy import copy
import numpy as np
import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
from scipy.optimize import linprog
import streamlit as st

st.set_page_config(
    page_title="Optimizador de Fórmulas Nutricionales",
    layout="wide",
)

NUT_KEYS = ["PC", "EM", "FD", "FDN", "EE", "CT", "CNE", "FC", "MS", "ALM"]
OPT_NUT_KEYS = ["PC", "EM", "EE", "CT", "CNE", "FC", "MS", "ALM"]
NUT_COLS_MAP = {k: ("FD" if k == "FDN" else k) for k in NUT_KEYS}

GROUP_DEFS = [
    ("Afrecho de trigo + subproducto de avena", 50.0, ["AFRECHILLO", "AVENA"]),
    ("Maíz", 65.0, ["MAIZ"]),
    ("Triticale", 65.0, ["TRITICALE"]),
    ("Maíz + triticale", 65.0, ["MAIZ", "TRITICALE"]),
    ("Torta de raps", 50.0, ["TORTA DE RAPS"]),
    ("Harina de soya", 50.0, ["HARINA SOYA"]),
    ("Torta de raps + afrecho de soya", 50.0, ["TORTA DE RAPS", "SOYA"]),
    ("Arvejas", 25.0, ["ARVEJA"]),
]


def round_to_sum_100(x: np.ndarray, decimals: int = 1) -> np.ndarray:
    tot = float(np.sum(x))
    if tot <= 0:
        return np.zeros_like(x)
    scaled = x / tot * 100.0
    factor = 10 ** decimals
    scaled_f = scaled * factor
    floored = np.floor(scaled_f)
    rem = int(round(100 * factor - float(np.sum(floored))))
    if rem > 0:
        idx = np.argsort(-(scaled_f - floored))
        for k in range(rem):
            floored[idx[k]] += 1.0
    elif rem < 0:
        idx = np.argsort(scaled_f - floored)
        for k in range(-rem):
            if floored[idx[k]] > 0:
                floored[idx[k]] -= 1.0
    return floored / factor


def copy_style(src, dst) -> None:
    if src.has_style:
        dst.font = copy(src.font)
        dst.fill = copy(src.fill)
        dst.border = copy(src.border)
        dst.alignment = copy(src.alignment)
        dst.number_format = src.number_format


def build_optimized_workbook(formulas_bytes: bytes, restrictions_bytes: bytes, maestra_bytes: bytes):
    wb_f_val = openpyxl.load_workbook(io.BytesIO(formulas_bytes), data_only=True)
    ws_f_val = wb_f_val["Última fórmula"]
    ws_mm = wb_f_val["_Maestra_Macro"]

    wb_r = openpyxl.load_workbook(io.BytesIO(restrictions_bytes), data_only=True)
    ws_tol = wb_r["Tolerancia nutrientes"]

    xls_m = pd.ExcelFile(io.BytesIO(maestra_bytes))
    df_m = pd.read_excel(xls_m, sheet_name=xls_m.sheet_names[0])
    df_m["Código_str"] = df_m["Código"].astype(str).str.strip()
    maestra_dict = {row["Código_str"]: row for _, row in df_m.iterrows()}

    mm_dict = {}
    for r in range(2, ws_mm.max_row + 1):
        code = str(ws_mm.cell(r, 1).value).strip()
        mm_dict[code] = {
            ws_mm.cell(1, c).value: ws_mm.cell(r, c).value
            for c in range(3, ws_mm.max_column + 1)
        }

    sku_rows = [r for r in range(7, 53) if ws_f_val.cell(r, 1).value is not None]
    n_skus = len(sku_rows)

    nut_rows = {}
    for r in range(60, ws_f_val.max_row + 1):
        val = ws_f_val.cell(r, 1).value
        if val:
            s = str(val).strip()
            if s in NUT_KEYS:
                nut_rows[s] = r

    opt_nut_names = [n for n in OPT_NUT_KEYS if n in nut_rows]
    A_opt = np.zeros((len(opt_nut_names), n_skus))
    fd_vec = np.zeros(n_skus)
    costs = np.zeros(n_skus)
    sku_names = []

    for i, r in enumerate(sku_rows):
        code = str(ws_f_val.cell(r, 1).value).strip()
        name = str(ws_f_val.cell(r, 2).value or "").upper()
        sku_names.append(name)
        ppp = ws_f_val.cell(r, 3).value
        costs[i] = float(ppp) if isinstance(ppp, (int, float)) else 0.0

        for j, n in enumerate(opt_nut_names):
            mcol = NUT_COLS_MAP[n]
            val = None
            if code in maestra_dict and mcol in maestra_dict[code] and pd.notna(maestra_dict[code][mcol]):
                val = float(maestra_dict[code][mcol])
            elif code in mm_dict and mcol in mm_dict[code] and mm_dict[code][mcol] is not None:
                val = float(mm_dict[code][mcol])
            A_opt[j, i] = val if val is not None else 0.0

        fd_val = None
        if code in maestra_dict and "FD" in maestra_dict[code] and pd.notna(maestra_dict[code]["FD"]):
            fd_val = float(maestra_dict[code]["FD"])
        elif code in mm_dict and "FD" in mm_dict[code] and mm_dict[code]["FD"] is not None:
            fd_val = float(mm_dict[code]["FD"])
        fd_vec[i] = fd_val if fd_val is not None else 0.0

    group_rows = []
    for gname, max_pct, kw_list in GROUP_DEFS:
        vec = np.zeros(n_skus)
        for i, nm in enumerate(sku_names):
            if any(kw in nm for kw in kw_list):
                vec[i] = 1.0
        if vec.sum() > 0:
            group_rows.append((gname, max_pct, vec))

    tol = {}
    for r in range(2, ws_tol.max_row + 1):
        n = ws_tol.cell(r, 1).value
        if n:
            dec_v = ws_tol.cell(r, 2).value
            inc_v = ws_tol.cell(r, 3).value
            dec_f = float(dec_v) if isinstance(dec_v, (int, float)) else None
            inc_f = float(inc_v) if isinstance(inc_v, (int, float)) else None
            tol[str(n).strip()] = (dec_f, inc_f)

    var_cols = [
        c
        for c in range(4, ws_f_val.max_column + 1)
        if str(ws_f_val.cell(3, c).value).strip().lower() == "variable"
    ]

    opt_vectors = {}
    cost_before = {}
    cost_after = {}
    feasible_count = 0

    for c in var_cols:
        x0 = np.array(
            [
                float(ws_f_val.cell(r, c).value)
                if isinstance(ws_f_val.cell(r, c).value, (int, float))
                else 0.0
                for r in sku_rows
            ]
        )
        total_x0 = float(x0.sum())
        if total_x0 <= 0:
            opt_vectors[c] = np.zeros(n_skus)
            cost_before[c] = 0.0
            cost_after[c] = 0.0
            continue

        x0_100 = x0 / total_x0 * 100.0
        b0 = A_opt @ x0_100
        bounds = [(0.0, 100.0) for _ in range(n_skus)]
        A_ub, b_ub = [], []

        for j, n in enumerate(opt_nut_names):
            dec_max, inc_max = tol.get(n, (None, None))
            if inc_max is not None:
                A_ub.append(A_opt[j])
                b_ub.append(b0[j] + inc_max * 100.0)
            if dec_max is not None and dec_max <= 0:
                A_ub.append(-A_opt[j])
                b_ub.append(-b0[j] - dec_max * 100.0)

        for _, max_pct, gvec in group_rows:
            A_ub.append(gvec)
            b_ub.append(max_pct)

        res = linprog(
            costs,
            A_ub=np.array(A_ub) if A_ub else None,
            b_ub=np.array(b_ub) if b_ub else None,
            A_eq=np.ones((1, n_skus)),
            b_eq=np.array([100.0]),
            bounds=bounds,
            method="highs",
        )
        if res.success:
            x_opt = round_to_sum_100(res.x, decimals=1)
            feasible_count += 1
        else:
            x_opt = round_to_sum_100(x0_100, decimals=1)

        opt_vectors[c] = x_opt
        cost_before[c] = float(costs @ x0_100) / 100.0
        cost_after[c] = float(costs @ x_opt) / 100.0

    wb_src = openpyxl.load_workbook(io.BytesIO(formulas_bytes), data_only=False)
    ws_src = wb_src["Última fórmula"]

    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = "Última fórmula"

    ws_mm_out = wb_out.create_sheet("_Maestra_Macro")
    ws_mm_src = wb_src["_Maestra_Macro"]
    for r in range(1, ws_mm_src.max_row + 1):
        for c in range(1, ws_mm_src.max_column + 1):
            ws_mm_out.cell(r, c).value = ws_mm_src.cell(r, c).value

    yellow_fill = PatternFill(start_color="FFF9C4", end_color="FFF9C4", fill_type="solid")
    green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

    for c in range(1, 4):
        col_l = get_column_letter(c)
        ws_out.column_dimensions[col_l].width = ws_src.column_dimensions[col_l].width or 18
        for r in range(1, ws_src.max_row + 1):
            src = ws_src.cell(r, c)
            dst = ws_out.cell(r, c)
            dst.value = src.value
            copy_style(src, dst)

    suma_row = 53
    r_start, r_end = min(sku_rows), max(sku_rows)
    out_col = 4
    var_set = set(var_cols)

    for c in range(4, ws_src.max_column + 1):
        col_src_l = get_column_letter(c)
        is_var = c in var_set

        # SAP column
        col_sap_l = get_column_letter(out_col)
        ws_out.column_dimensions[col_sap_l].width = ws_src.column_dimensions[col_src_l].width or 16
        for r in range(1, ws_src.max_row + 1):
            src = ws_src.cell(r, c)
            dst = ws_out.cell(r, out_col)
            copy_style(src, dst)
            if r <= 6:
                dst.value = src.value
            elif r in sku_rows:
                v = ws_f_val.cell(r, c).value
                dst.value = float(v) if isinstance(v, (int, float)) else v
                dst.number_format = "0.0"
            elif r == suma_row:
                dst.value = f"=SUM({col_sap_l}{r_start}:{col_sap_l}{r_end})/100"
                dst.number_format = "0.0%"
            elif r == 54:
                dst.value = f"=SUMPRODUCT({col_sap_l}{r_start}:{col_sap_l}{r_end},$C${r_start}:$C${r_end})/100"
                dst.number_format = "#,##0.00"
            elif r == 55:
                other_val = ws_f_val.cell(55, c).value
                dst.value = other_val if other_val is not None else 0
            elif r == 56:
                dst.value = f"=0.1*{col_sap_l}58"
                dst.number_format = "#,##0.00"
            elif r == 57:
                dst.value = f"={col_sap_l}54+{col_sap_l}55+{col_sap_l}56"
                dst.number_format = "#,##0.00"
            elif r == 58:
                dst.value = ws_f_val.cell(58, c).value
            elif r == 59:
                dst.value = f"=IF({col_sap_l}58=0,0,({col_sap_l}58-{col_sap_l}57)/{col_sap_l}58)"
                dst.number_format = "0.0%"
            elif r >= 61:
                lbl = str(ws_src.cell(r, 1).value or "").strip()
                if lbl in opt_nut_names:
                    j = opt_nut_names.index(lbl)
                    x0 = np.array(
                        [
                            float(ws_f_val.cell(rr, c).value)
                            if isinstance(ws_f_val.cell(rr, c).value, (int, float))
                            else 0.0
                            for rr in sku_rows
                        ]
                    )
                    tot0 = float(x0.sum())
                    dst.value = round(float((A_opt[j] @ x0) / tot0), 2) if tot0 > 0 else 0.0
                    dst.number_format = "0.00"
                elif lbl == "FD":
                    x0 = np.array(
                        [
                            float(ws_f_val.cell(rr, c).value)
                            if isinstance(ws_f_val.cell(rr, c).value, (int, float))
                            else 0.0
                            for rr in sku_rows
                        ]
                    )
                    tot0 = float(x0.sum())
                    dst.value = round(float((fd_vec @ x0) / tot0), 2) if tot0 > 0 else 0.0
                    dst.number_format = "0.00"
                else:
                    dst.value = ws_f_val.cell(r, c).value
        out_col += 1

        if is_var:
            col_sug_l = get_column_letter(out_col)
            ws_out.column_dimensions[col_sug_l].width = ws_src.column_dimensions[col_src_l].width or 16
            x_opt = opt_vectors[c]
            for r in range(1, ws_src.max_row + 1):
                src = ws_src.cell(r, c)
                dst = ws_out.cell(r, out_col)
                copy_style(src, dst)
                if r <= 5:
                    dst.value = src.value
                    dst.fill = yellow_fill
                elif r == 6:
                    dst.value = "Sugerida"
                    dst.fill = yellow_fill
                elif r in sku_rows:
                    idx = sku_rows.index(r)
                    dst.value = float(x_opt[idx])
                    dst.number_format = "0.0"
                elif r == suma_row:
                    dst.value = f"=SUM({col_sug_l}{r_start}:{col_sug_l}{r_end})/100"
                    dst.number_format = "0.0%"
                elif r == 54:
                    dst.value = f"=SUMPRODUCT({col_sug_l}{r_start}:{col_sug_l}{r_end},$C${r_start}:$C${r_end})/100"
                    dst.number_format = "#,##0.00"
                elif r == 55:
                    other_val = ws_f_val.cell(55, c).value
                    dst.value = other_val if other_val is not None else 0
                elif r == 56:
                    dst.value = f"=0.1*{col_sug_l}58"
                    dst.number_format = "#,##0.00"
                elif r == 57:
                    dst.value = f"={col_sug_l}54+{col_sug_l}55+{col_sug_l}56"
                    dst.number_format = "#,##0.00"
                elif r == 58:
                    dst.value = ws_f_val.cell(58, c).value
                elif r == 59:
                    dst.value = f"=IF({col_sug_l}58=0,0,({col_sug_l}58-{col_sug_l}57)/{col_sug_l}58)"
                    dst.number_format = "0.0%"
                elif r >= 61:
                    lbl = str(ws_src.cell(r, 1).value or "").strip()
                    if lbl in opt_nut_names:
                        j = opt_nut_names.index(lbl)
                        dst.value = round(float((A_opt[j] @ x_opt) / 100.0), 2)
                        dst.number_format = "0.00"
                    elif lbl == "FD":
                        dst.value = round(float((fd_vec @ x_opt) / 100.0), 2)
                        dst.number_format = "0.00"
                    else:
                        dst.value = ws_f_val.cell(r, c).value
            out_col += 1

    last_col_l = get_column_letter(out_col - 1)
    rng_suma = f"D{suma_row}:{last_col_l}{suma_row}"
    ws_out.conditional_formatting.add(rng_suma, CellIsRule(operator="equal", formula=["1"], fill=green_fill))
    ws_out.conditional_formatting.add(rng_suma, CellIsRule(operator="notEqual", formula=["1"], fill=red_fill))

    rng_margen = f"D59:{last_col_l}59"
    ws_out.conditional_formatting.add(rng_margen, CellIsRule(operator="greaterThan", formula=["0"], fill=green_fill))
    ws_out.conditional_formatting.add(rng_margen, CellIsRule(operator="lessThan", formula=["0"], fill=red_fill))

    ws_out.freeze_panes = "D7"

    # Resumen_Optimizacion
    ws_sum = wb_out.create_sheet("Resumen_Optimizacion")
    hdr_fill = PatternFill(start_color="1F3A5F", end_color="1F3A5F", fill_type="solid")
    hdr_font = Font(color="FFFFFF", bold=True)
    summary_headers = [
        "N_Formula",
        "Material",
        "Nombre_Material",
        "Costo_SAP",
        "Costo_Sugerida",
        "Ahorro_$/kg",
        "Ahorro_%",
    ]
    ws_sum.append(summary_headers)
    for col_i in range(1, 8):
        cell = ws_sum.cell(1, col_i)
        cell.fill = hdr_fill
        cell.font = hdr_font

    summary_records = []
    for idx, c in enumerate(var_cols, start=2):
        fnum = ws_f_val.cell(1, c).value
        mat = ws_f_val.cell(2, c).value
        fname = ws_f_val.cell(4, c).value
        c0 = cost_before[c]
        c1 = cost_after[c]
        diff = c0 - c1
        pct = (diff / c0) if c0 > 0 else 0.0
        ws_sum.append([fnum, mat, fname, round(c0, 2), round(c1, 2), round(diff, 2), round(pct, 4)])
        ws_sum.cell(idx, 4).number_format = "#,##0.00"
        ws_sum.cell(idx, 5).number_format = "#,##0.00"
        ws_sum.cell(idx, 6).number_format = "#,##0.00"
        ws_sum.cell(idx, 7).number_format = "0.0%"
        summary_records.append(
            {
                "N_Formula": fnum,
                "Material": mat,
                "Nombre_Material": fname,
                "Costo_SAP": round(c0, 2),
                "Costo_Sugerida": round(c1, 2),
                "Ahorro_$/kg": round(diff, 2),
                "Ahorro_%": round(pct * 100.0, 2),
            }
        )

    max_chart_row = min(16, len(summary_records) + 1)
    if max_chart_row >= 2:
        chart = BarChart()
        chart.title = "Costo Fórmula: SAP vs Sugerida (Top 15)"
        chart.y_axis.title = "$/kg"
        chart.x_axis.title = "Fórmula"
        data = Reference(ws_sum, min_col=4, max_col=5, min_row=1, max_row=max_chart_row)
        cats = Reference(ws_sum, min_col=1, min_row=2, max_row=max_chart_row)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        ws_sum.add_chart(chart, "I2")

    out_buf = io.BytesIO()
    wb_out.save(out_buf)
    out_buf.seek(0)
    return out_buf.getvalue(), pd.DataFrame(summary_records), feasible_count, len(var_cols)


st.title("Optimizador de Fórmulas Nutricionales (SAP vs. Sugerida)")
st.write(
    "Sube los 3 archivos Excel para generar el libro optimizado con restricciones de tolerancia "
    "y `Máximo grupos`, suma porcentual en fila 53, formato condicional y hoja `Resumen_Optimizacion`."
)

col1, col2, col3 = st.columns(3)
with col1:
    f_formulas = st.file_uploader("1. Fórmulas base (.xlsx)", type=["xlsx"])
with col2:
    f_restr = st.file_uploader("2. Restricciones (.xlsx)", type=["xlsx"])
with col3:
    f_maestra = st.file_uploader("3. Maestra macronutrientes (.xlsx)", type=["xlsx"])

if f_formulas and f_restr and f_maestra:
    with st.spinner("Optimizando fórmulas..."):
        xlsx_bytes, df_res, feasible_cnt, total_var = build_optimized_workbook(
            f_formulas.getvalue(),
            f_restr.getvalue(),
            f_maestra.getvalue(),
        )

    c1, c2, c3 = st.columns(3)
    c1.metric("Fórmulas Variables", total_var)
    c2.metric("Factibles con Grupos", f"{feasible_cnt}/{total_var}")
    c3.metric("Ahorro Promedio ($/kg)", f"{df_res['Ahorro_$/kg'].mean():.2f}" if not df_res.empty else "0.00")

    st.download_button(
        label="Descargar Excel Optimizado (.xlsx)",
        data=xlsx_bytes,
        file_name="Formulas_Optimizadas_27-12-2026-final-v10.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    st.subheader("Resumen de Optimización")
    st.dataframe(df_res, use_container_width=True)

    if not df_res.empty:
        st.subheader("Comparativa Costo SAP vs. Sugerida")
        st.bar_chart(df_res.set_index("N_Formula")[["Costo_SAP", "Costo_Sugerida"]])
else:
    st.info("Carga los 3 archivos Excel para ejecutar la optimización y previsualizar el resultado.")
