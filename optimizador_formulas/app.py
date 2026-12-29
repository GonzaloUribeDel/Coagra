import html
import io
from copy import copy
import numpy as np
import openpyxl
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import PatternFill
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

GROUP_KEYWORDS = {
    "afrecho": ["AFRECHILLO", "AVENA"],
    "maíz": ["MAIZ"],
    "maiz": ["MAIZ"],
    "triticale": ["TRITICALE"],
    "maíz + triticale": ["MAIZ", "TRITICALE"],
    "maiz + triticale": ["MAIZ", "TRITICALE"],
    "torta de raps": ["TORTA DE RAPS"],
    "harina de soya": ["HARINA SOYA"],
    "torta de raps + afrecho de soya": ["TORTA DE RAPS", "SOYA"],
    "arvejas": ["ARVEJA"],
}

CRITICAL_PLANT_SKUS = {
    "ALISUR": ["MAIZ PRODUCCION SEGRA", "TRIGO-TRITICALE PRODUCCION SEGRA"],
    "SEGRA": ["MAIZ PRODUCCION ALISUR", "TRIGO-TRITICALE PRODUCCION ALISUR"],
}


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


def _is_empty_row(ws, r: int) -> bool:
    for c in range(1, ws.max_column + 1):
        v = ws.cell(r, c).value
        if v is not None and str(v).strip() != "":
            return False
    return True


def parse_tolerances(wb_r) -> dict[str, tuple[float | None, float | None]]:
    tol: dict[str, tuple[float | None, float | None]] = {}
    if "Tolerancia nutrientes" not in wb_r.sheetnames:
        return tol
    ws_tol = wb_r["Tolerancia nutrientes"]
    for r in range(2, ws_tol.max_row + 1):
        if _is_empty_row(ws_tol, r):
            continue
        n = ws_tol.cell(r, 1).value
        if not n:
            continue
        nut = str(n).strip()
        if nut.lower() in {"nutriente", "nutrient"}:
            continue
        dec_v = ws_tol.cell(r, 2).value
        inc_v = ws_tol.cell(r, 3).value
        dec_f = float(dec_v) if isinstance(dec_v, (int, float)) else None
        inc_f = float(inc_v) if isinstance(inc_v, (int, float)) else None
        tol[nut] = (dec_f, inc_f)
    return tol


def parse_max_groups(wb_r) -> list[tuple[str, float, list[str]]]:
    if "Máximo grupos" not in wb_r.sheetnames:
        return []
    ws_g = wb_r["Máximo grupos"]
    groups = []
    for r in range(1, ws_g.max_row + 1):
        if _is_empty_row(ws_g, r):
            continue
        label = ws_g.cell(r, 1).value
        val = ws_g.cell(r, 2).value
        if label is None or not isinstance(val, (int, float)):
            continue
        lbl_str = str(label).strip()
        lbl_low = lbl_str.lower()
        if "máximo" in lbl_low and "grupo" in lbl_low:
            continue
        max_pct = float(val) * 100.0 if float(val) <= 1.0 else float(val)
        kw_list = None
        for k, kws in GROUP_KEYWORDS.items():
            if k in lbl_low:
                kw_list = kws
                break
        if kw_list is None:
            kw_list = [w.strip().upper() for w in lbl_str.split("+") if w.strip()]
        groups.append((lbl_str, max_pct, kw_list))
    return groups


def parse_plant_priorities(wb_r) -> dict[str, list[str]]:
    priorities: dict[str, list[str]] = {}
    if "Prioridades Plantas" not in wb_r.sheetnames:
        return priorities
    ws_p = wb_r["Prioridades Plantas"]
    for r in range(2, ws_p.max_row + 1):
        if _is_empty_row(ws_p, r):
            continue
        mat = ws_p.cell(r, 1).value
        if mat is None or str(mat).strip() == "":
            continue
        mat_key = str(mat).strip()
        if mat_key.lower() in {"material", "código", "codigo"}:
            continue
        plants = []
        for c in range(3, ws_p.max_column + 1):
            pv = ws_p.cell(r, c).value
            if pv is not None:
                p_clean = str(pv).strip().upper()
                if p_clean and p_clean not in plants:
                    plants.append(p_clean)
        if plants:
            priorities[mat_key] = plants
    return priorities



def _xlsx_color_to_css(cell, default_bg="#ffffff", default_fg="#111827"):
    fill = cell.fill
    bg = default_bg
    if fill and fill.fill_type == "solid" and fill.fgColor:
        fg = fill.fgColor
        if fg.type == "rgb" and fg.rgb:
            rgb = str(fg.rgb)
            if len(rgb) == 8:
                rgb = rgb[2:]
            if rgb and rgb.upper() != "000000":
                bg = f"#{rgb}"
        elif fg.type == "theme":
            theme_map = {
                0: "#ffffff",
                1: "#111827",
                2: "#e5e7eb",
                3: "#1f2937",
            }
            bg = theme_map.get(fg.theme, default_bg)
    fg_color = default_fg
    font = cell.font
    if font and font.color and font.color.type == "rgb" and font.color.rgb:
        rgb = str(font.color.rgb)
        if len(rgb) == 8:
            rgb = rgb[2:]
        if rgb:
            fg_color = f"#{rgb}"
    return bg, fg_color


def _format_cell_display(val, num_fmt):
    if val is None or val == "":
        return ""
    if isinstance(val, (int, float)):
        fmt = (num_fmt or "").strip()
        if fmt == "0.0%":
            return f"{val * 100:.1f}%"
        if fmt == "0.0":
            return f"{val:.1f}"
        if fmt == "0.00":
            return f"{val:.2f}"
        if "#,##0.00" in fmt:
            return f"{val:,.2f}"
        return f"{val:g}"
    return str(val)


def _num(val, default=0.0):
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return float(val)
    if isinstance(val, str):
        s = val.strip().replace("%", "").replace(",", ".")
        try:
            return float(s)
        except ValueError:
            return default
    return default


def render_material_formula_html(xlsx_bytes: bytes, material_code: str):
    target = str(material_code or "").strip()
    if not target:
        return None, "Ingresa un código de material."

    wb_val = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
    ws = wb_val["Última fórmula"]

    matched_cols = []
    for c in range(4, ws.max_column + 1):
        v = ws.cell(2, c).value
        if v is not None and str(v).strip() == target:
            matched_cols.append(c)

    if not matched_cols:
        return None, f"No se encontró el material '{target}' en la hoja Última fórmula."

    sku_rows = [r for r in range(7, 53) if ws.cell(r, 1).value is not None or ws.cell(r, 2).value is not None]
    ppp_map = {r: _num(ws.cell(r, 3).value, 0.0) for r in sku_rows}

    # Precompute all row calculations in Python per matched column
    calc_by_col = {}
    for c in matched_cols:
        col_vals = {}
        qty_map = {r: _num(ws.cell(r, c).value, 0.0) for r in sku_rows}
        total_qty = sum(qty_map.values())
        suma_pct = total_qty / 100.0

        costo_mp = sum(qty_map[r] * ppp_map.get(r, 0.0) for r in sku_rows) / 100.0
        otros_costos = _num(ws.cell(55, c).value, 0.0)
        precio_venta = _num(ws.cell(58, c).value, 0.0)
        gasto_comercial = 0.1 * precio_venta
        costo_total = costo_mp + otros_costos + gasto_comercial
        margen_pesos = precio_venta - costo_total
        margen_pct = (margen_pesos / precio_venta) if precio_venta != 0 else 0.0

        col_vals[53] = (f"{suma_pct * 100:.1f}%", suma_pct)
        col_vals[54] = (f"{costo_mp:,.2f}", costo_mp)
        col_vals[55] = (f"{otros_costos:,.2f}", otros_costos)
        col_vals[56] = (f"{gasto_comercial:,.2f}", gasto_comercial)
        col_vals[57] = (f"{costo_total:,.2f}", costo_total)
        col_vals[58] = (f"{precio_venta:,.2f}", precio_venta)
        col_vals[59] = (f"{margen_pct * 100:.1f}%", margen_pct)

        # Nutrient rows >= 60 if present
        for r in range(60, ws.max_row + 1):
            lbl = ws.cell(r, 1).value
            if lbl is None or str(lbl).strip() == "":
                continue
            raw_cell = ws.cell(r, c).value
            if isinstance(raw_cell, (int, float)) and not isinstance(raw_cell, bool):
                v = float(raw_cell)
                col_vals[r] = (f"{v:.2f}", v)
            else:
                # Fallback weighted average if formula/blank
                col_vals[r] = (str(raw_cell) if raw_cell is not None else "", None)

        calc_by_col[c] = col_vals

    rows_to_show = list(range(1, min(ws.max_row + 1, 60)))
    for r in range(60, ws.max_row + 1):
        lbl = ws.cell(r, 1).value
        if lbl is not None and str(lbl).strip() != "":
            rows_to_show.append(r)

    # Header columns
    hdr_cells = []
    for c in (1, 2, 3):
        cell = ws.cell(1, c)
        bg, fg = _xlsx_color_to_css(cell, default_bg="#e5e7eb", default_fg="#111827")
        title = html.escape(str(cell.value or ""))
        hdr_cells.append(
            f"<th style='background:{bg};color:{fg};border:1px solid #cbd5e1;padding:6px 8px;text-align:center;font-weight:700;'>{title}</th>"
        )
    for c in matched_cols:
        cell = ws.cell(1, c)
        bg, fg = _xlsx_color_to_css(cell, default_bg="#e5e7eb", default_fg="#111827")
        lbl = html.escape(str(ws.cell(6, c).value or ws.cell(1, c).value or ""))
        hdr_cells.append(
            f"<th style='background:{bg};color:{fg};border:1px solid #cbd5e1;padding:6px 8px;text-align:center;font-weight:700;'>{lbl}</th>"
        )

    body_rows = []
    for r in rows_to_show:
        if 7 <= r <= 52 and ws.cell(r, 1).value is None and ws.cell(r, 2).value is None:
            continue

        tds = []
        for c in (1, 2, 3):
            cell = ws.cell(r, c)
            default_bg = "#e5e7eb" if r <= 5 else "#ffffff"
            bg, fg = _xlsx_color_to_css(cell, default_bg=default_bg, default_fg="#111827")
            bold = "700" if (r <= 6 or c == 1 or r in (53, 54, 57, 59)) else ("600" if cell.font and cell.font.bold else "400")
            align = "right" if c == 3 and r >= 7 else "left"
            txt = html.escape(_format_cell_display(cell.value, cell.number_format))
            tds.append(
                f"<td style='background:{bg};color:{fg};border:1px solid #cbd5e1;padding:5px 8px;font-weight:{bold};text-align:{align};white-space:nowrap;'>{txt}</td>"
            )

        for c in matched_cols:
            cell = ws.cell(r, c)
            is_sug = str(ws.cell(6, c).value or "").strip().lower() == "sugerida"
            default_bg = "#fff9c4" if is_sug else "#ffffff"
            if r <= 5:
                default_bg = "#e5e7eb" if default_bg == "#ffffff" else default_bg
            bg, fg = _xlsx_color_to_css(cell, default_bg=default_bg, default_fg="#111827")

            if r in calc_by_col[c]:
                txt_plain, num_val = calc_by_col[c][r]
                if r == 53 and num_val is not None:
                    bg = "#c6efce" if abs(num_val - 1.0) < 1e-6 else "#ffc7ce"
                elif r == 59 and num_val is not None:
                    bg = "#c6efce" if num_val > 0 else "#ffc7ce"
                txt = html.escape(txt_plain)
            elif r in sku_rows:
                val = _num(ws.cell(r, c).value, 0.0)
                txt = html.escape(f"{val:.1f}")
            else:
                txt = html.escape(_format_cell_display(cell.value, cell.number_format))

            bold = "700" if (r <= 6 or r in (53, 54, 55, 56, 57, 58, 59) or (cell.font and cell.font.bold)) else "400"
            align = "center" if r <= 6 else "right"
            tds.append(
                f"<td style='background:{bg};color:{fg};border:1px solid #cbd5e1;padding:5px 8px;font-weight:{bold};text-align:{align};white-space:nowrap;'>{txt}</td>"
            )
        body_rows.append(f"<tr>{''.join(tds)}</tr>")

    # Plain-text calculation summary block (computed in Python, no Excel formula reliance)
    summary_lines = []
    for c in matched_cols:
        col_lbl = str(ws.cell(6, c).value or ws.cell(1, c).value or f"Col {c}").strip()
        cb = calc_by_col[c]
        suma_txt = cb[53][0] if 53 in cb else "-"
        mp_txt = cb[54][0] if 54 in cb else "-"
        otros_txt = cb[55][0] if 55 in cb else "-"
        gasto_txt = cb[56][0] if 56 in cb else "-"
        tot_txt = cb[57][0] if 57 in cb else "-"
        venta_txt = cb[58][0] if 58 in cb else "-"
        margen_txt = cb[59][0] if 59 in cb else "-"
        margen_pesos = (cb[58][1] - cb[57][1]) if (58 in cb and 57 in cb and cb[58][1] is not None and cb[57][1] is not None) else 0.0
        summary_lines.append(
            f"{col_lbl}: Suma={suma_txt} | Costo MP={mp_txt} | Otros={otros_txt} | "
            f"Gasto Com. (10%)={gasto_txt} | Costo Total={tot_txt} | Venta={venta_txt} | "
            f"Margen={margen_pesos:,.2f} ({margen_txt})"
        )

    plain_block = (
        "<pre style='background:#f8fafc;border:1px solid #cbd5e1;border-radius:4px;"
        "padding:10px 12px;margin-bottom:10px;font-size:0.84rem;color:#111827;overflow-x:auto;'>"
        + html.escape("\n".join(summary_lines))
        + "</pre>"
    )

    table_html = (
        plain_block
        + "<div style='overflow-x:auto;max-height:620px;overflow-y:auto;border:1px solid #cbd5e1;border-radius:4px;'>"
        "<table style='width:100%;border-collapse:collapse;font-size:0.84rem;font-family:Calibri,Arial,sans-serif;'>"
        f"<thead><tr>{''.join(hdr_cells)}</tr></thead>"
        f"<tbody>{''.join(body_rows)}</tbody>"
        "</table></div>"
    )
    return table_html, f"Se encontraron {len(matched_cols)} columna(s) para el material {target} (cálculos ejecutados en Python)."


def build_optimized_workbook(formulas_bytes: bytes, restrictions_bytes: bytes, maestra_bytes: bytes):
    wb_f_val = openpyxl.load_workbook(io.BytesIO(formulas_bytes), data_only=True)
    ws_f_val = wb_f_val["Última fórmula"]
    ws_mm = wb_f_val["_Maestra_Macro"]

    wb_r = openpyxl.load_workbook(io.BytesIO(restrictions_bytes), data_only=True)
    tol = parse_tolerances(wb_r)
    max_groups_cfg = parse_max_groups(wb_r)
    plant_priorities = parse_plant_priorities(wb_r)

    xls_m = pd.ExcelFile(io.BytesIO(maestra_bytes))
    df_m = pd.read_excel(xls_m, sheet_name=xls_m.sheet_names[0])
    df_m["Código_str"] = df_m["Código"].astype(str).str.strip()
    maestra_dict = {row["Código_str"]: row for _, row in df_m.iterrows()}

    mm_dict = {}
    for r in range(2, ws_mm.max_row + 1):
        if _is_empty_row(ws_mm, r):
            continue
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
        name = str(ws_f_val.cell(r, 2).value or "").upper().strip()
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
    for gname, max_pct, kw_list in max_groups_cfg:
        vec = np.zeros(n_skus)
        for i, nm in enumerate(sku_names):
            if any(kw in nm for kw in kw_list):
                vec[i] = 1.0
        if vec.sum() > 0:
            group_rows.append((gname, max_pct, vec))

    var_cols = [
        c
        for c in range(4, ws_f_val.max_column + 1)
        if str(ws_f_val.cell(3, c).value).strip().lower() == "variable"
    ]

    opt_vectors, cost_before, cost_after = {}, {}, {}
    plant_sap, plant_sug = {}, {}
    feasible_count = 0

    for c in var_cols:
        mat_code = str(ws_f_val.cell(2, c).value or "").strip()
        orig_plant = str(ws_f_val.cell(5, c).value or "").strip().upper()
        plant_sap[c] = orig_plant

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
            plant_sug[c] = orig_plant
            continue

        x0_100 = x0 / total_x0 * 100.0
        b0 = A_opt @ x0_100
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

        candidate_plants = plant_priorities.get(mat_code, ["ALISUR", "SEGRA"])
        best_res = None
        best_plant = orig_plant or candidate_plants[0]

        for cand_plant in candidate_plants:
            bounds = [(0.0, 100.0) for _ in range(n_skus)]
            forbidden_names = CRITICAL_PLANT_SKUS.get(cand_plant, [])
            for i, nm in enumerate(sku_names):
                if any(fn in nm for fn in forbidden_names):
                    bounds[i] = (0.0, 0.0)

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
                if best_res is None or res.fun < best_res.fun:
                    best_res = res
                    best_plant = cand_plant

        if best_res is not None:
            x_opt = round_to_sum_100(best_res.x, decimals=1)
            feasible_count += 1
            plant_sug[c] = best_plant
        else:
            x_opt = round_to_sum_100(x0_100, decimals=1)
            plant_sug[c] = orig_plant

        opt_vectors[c] = x_opt
        cost_before[c] = float(costs @ x0_100) / 100.0
        cost_after[c] = float(costs @ x_opt) / 100.0

    # Build output Excel with ONLY "Última fórmula" keeping original row layout (no extra row)
    wb_src = openpyxl.load_workbook(io.BytesIO(formulas_bytes), data_only=False)
    ws_src = wb_src["Última fórmula"]

    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = "Última fórmula"

    yellow_fill = PatternFill(start_color="FFF9C4", end_color="FFF9C4", fill_type="solid")
    green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

    max_src_row = ws_src.max_row
    for c in range(1, 4):
        col_l = get_column_letter(c)
        ws_out.column_dimensions[col_l].width = ws_src.column_dimensions[col_l].width or 18
        for r in range(1, max_src_row + 1):
            src = ws_src.cell(r, c)
            dst = ws_out.cell(r, c)
            dst.value = src.value
            copy_style(src, dst)
            if c == 2 and 1 <= r <= 5:
                ref_fill = None
                for ref_c in (2, 1, 3):
                    fl = ws_src.cell(r, ref_c).fill
                    if fl and fl.fill_type:
                        ref_fill = copy(fl)
                        break
                if ref_fill is not None:
                    dst.fill = ref_fill

    r_start, r_end = min(sku_rows), max(sku_rows)
    suma_row = 53
    out_col = 4
    var_set = set(var_cols)

    summary_records = []

    for c in range(4, ws_src.max_column + 1):
        col_src_l = get_column_letter(c)
        is_var = c in var_set
        orig_p = str(ws_f_val.cell(5, c).value or "").strip().upper()
        sug_p = plant_sug.get(c, orig_p)
        sap_row6_val = ws_f_val.cell(6, c).value

        # Original / SAP column
        col_sap_l = get_column_letter(out_col)
        ws_out.column_dimensions[col_sap_l].width = ws_src.column_dimensions[col_src_l].width or 16
        for r in range(1, max_src_row + 1):
            src = ws_src.cell(r, c)
            dst = ws_out.cell(r, out_col)
            copy_style(src, dst)
            if r <= 5:
                dst.value = src.value
            elif r == 6:
                dst.value = sap_row6_val
            elif r in sku_rows:
                v = ws_f_val.cell(r, c).value
                dst.value = float(v) if isinstance(v, (int, float)) else v
                dst.number_format = "0.0"
            elif r == 53:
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
            for r in range(1, max_src_row + 1):
                src = ws_src.cell(r, c)
                dst = ws_out.cell(r, out_col)
                copy_style(src, dst)
                if r <= 4:
                    dst.value = src.value
                    dst.fill = yellow_fill
                elif r == 5:
                    # Planta row: put the new suggested plant above "Sugerida"
                    dst.value = sug_p
                    dst.fill = yellow_fill
                elif r == 6:
                    # Keep "Sugerida" row as-is
                    dst.value = "Sugerida"
                    dst.fill = yellow_fill
                elif r in sku_rows:
                    idx = sku_rows.index(r)
                    dst.value = float(x_opt[idx])
                    dst.number_format = "0.0"
                elif r == 53:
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

            c0 = cost_before[c]
            c1 = cost_after[c]
            diff = c0 - c1
            pct = (diff / c0 * 100.0) if c0 > 0 else 0.0
            summary_records.append(
                {
                    "N_Formula": ws_f_val.cell(1, c).value,
                    "Material": mat_code,
                    "Nombre_Material": ws_f_val.cell(4, c).value,
                    "Planta_SAP": orig_p,
                    "Planta_Sugerida": sug_p,
                    "Costo_SAP": round(c0, 2),
                    "Costo_Sugerida": round(c1, 2),
                    "Ahorro_$/kg": round(diff, 2),
                    "Ahorro_%": round(pct, 2),
                }
            )

    last_col_l = get_column_letter(out_col - 1)
    rng_suma = f"D{suma_row}:{last_col_l}{suma_row}"
    ws_out.conditional_formatting.add(rng_suma, CellIsRule(operator="equal", formula=["1"], fill=green_fill))
    ws_out.conditional_formatting.add(rng_suma, CellIsRule(operator="notEqual", formula=["1"], fill=red_fill))

    rng_margen = f"D59:{last_col_l}59"
    ws_out.conditional_formatting.add(rng_margen, CellIsRule(operator="greaterThan", formula=["0"], fill=green_fill))
    ws_out.conditional_formatting.add(rng_margen, CellIsRule(operator="lessThan", formula=["0"], fill=red_fill))

    ws_out.freeze_panes = "D7"

    out_buf = io.BytesIO()
    wb_out.save(out_buf)
    out_buf.seek(0)
    return out_buf.getvalue(), pd.DataFrame(summary_records), feasible_count, len(var_cols)


st.title("Optimizador de Fórmulas")
st.write("Sube los 3 archivos Excel para generar el libro optimizado.")

col1, col2, col3 = st.columns(3)
with col1:
    f_formulas = st.file_uploader("1. Fórmulas base (.xlsx)", type=["xlsx"])
with col2:
    f_restr = st.file_uploader("2. Restricciones (.xlsx)", type=["xlsx"])
with col3:
    f_maestra = st.file_uploader("3. Maestra macronutrientes (.xlsx)", type=["xlsx"])

if f_formulas and f_restr and f_maestra:
    with st.spinner("Optimizando fórmulas y seleccionando planta..."):
        xlsx_bytes, df_res, feasible_cnt, total_var = build_optimized_workbook(
            f_formulas.getvalue(),
            f_restr.getvalue(),
            f_maestra.getvalue(),
        )

    c1, c2, c3 = st.columns(3)
    c1.metric("Fórmulas Variables", total_var)
    c2.metric("Factibles con Grupos y Planta", f"{feasible_cnt}/{total_var}")
    c3.metric("Ahorro Promedio ($/kg)", f"{df_res['Ahorro_$/kg'].mean():.2f}" if not df_res.empty else "0.00")

    st.download_button(
        label="Descargar Excel Optimizado (.xlsx)",
        data=xlsx_bytes,
        file_name="Formulas_Optimizadas_27-12-2026-final-v10.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    st.divider()
    st.subheader("Revisar fórmula")
    col_in, col_btn, col_clr = st.columns([3, 1, 1])
    with col_in:
        mat_query = st.text_input(
            "Revisar fórmula",
            placeholder="Ej: 5101283",
            label_visibility="collapsed",
        )
    with col_btn:
        revisar_clicked = st.button("Revisar", use_container_width=True)
    with col_clr:
        limpiar_clicked = st.button("Ver todo", use_container_width=True)

    if "revisar_material" not in st.session_state:
        st.session_state["revisar_material"] = ""
    if revisar_clicked:
        st.session_state["revisar_material"] = mat_query.strip()
    if limpiar_clicked:
        st.session_state["revisar_material"] = ""

    active_material = st.session_state["revisar_material"]
    if active_material:
        html_formula, msg = render_material_formula_html(xlsx_bytes, active_material)
        if html_formula:
            st.caption(msg)
            st.markdown(html_formula, unsafe_allow_html=True)
        else:
            st.warning(msg)
    else:
        st.divider()
        st.subheader("Resumen de Optimización (Planta SAP vs. Planta Sugerida)")
        records = df_res.to_dict(orient="records") if not df_res.empty else []
        if records:
            raw_cols = list(records[0].keys())
            clean_cols = [
                ("Fórmula" if idx == 0 else c.replace("_", " "))
                for idx, c in enumerate(raw_cols)
            ]
            bold_cols = {"Material", "Planta_SAP", "Planta_Sugerida", "Ahorro_$/kg", "Ahorro_%"}
            center_cols = set(raw_cols[-6:]) if len(raw_cols) >= 6 else {"Planta_SAP", "Planta_Sugerida", "Costo_SAP", "Costo_Sugerida", "Ahorro_$/kg", "Ahorro_%"}
            th_html = "".join(
                f"<th style='text-align:center;padding:7px 10px;border-bottom:1px solid #bdbdbd;background:#e5e7eb;color:#111827;font-weight:700;'>{html.escape(str(lbl))}</th>"
                for lbl in clean_cols
            )
            rows_html = []
            for row in records:
                p_sap = str(row.get("Planta_SAP", "") or "").strip().upper()
                p_sug = str(row.get("Planta_Sugerida", "") or "").strip().upper()
                plant_changed = p_sug != p_sap
                tds = []
                for c in raw_cols:
                    val = row.get(c, "")
                    align = "center" if c in center_cols else "left"
                    styles = [f"text-align:{align}", "padding:6px 10px", "border-bottom:1px solid #e5e7eb"]
                    if c in bold_cols:
                        styles.append("font-weight:700")
                    if c == "Planta_Sugerida" and plant_changed:
                        styles.append("background:#fff9c4")
                        styles.append("color:#111827")
                    tds.append(f"<td style='{';'.join(styles)};'>{html.escape(str(val))}</td>")
                rows_html.append(f"<tr>{''.join(tds)}</tr>")
            table_html = (
                "<div style='overflow-x:auto;max-height:420px;overflow-y:auto;'>"
                "<table style='width:100%;border-collapse:collapse;font-size:0.9rem;'>"
                f"<thead><tr>{th_html}</tr></thead>"
                f"<tbody>{''.join(rows_html)}</tbody>"
                "</table></div>"
            )
            st.markdown(table_html, unsafe_allow_html=True)
        else:
            st.info("No hay fórmulas variables para mostrar.")
else:
    st.info("Carga los 3 archivos Excel para ejecutar la optimización y previsualizar el resultado.")
