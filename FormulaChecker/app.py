from __future__ import annotations

from datetime import date
from io import BytesIO
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components

st.set_page_config(page_title="Comparador Fórmulas vs SAP", layout="wide")

HOJAS_PROGRAMA = ["Fórmulas ALISUR", "Fórmulas SEGRA"]
TOLERANCIA_PCT = 0.2  # Tolerancia en puntos porcentuales (escala 0-100)


def _norm_cod(val: Any) -> str:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return ""
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s[:7]


def _to_pct_100(val: Any) -> float:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return 0.0
    num = float(val)
    return round(num * 100.0 if abs(num) <= 1.05 else num, 4)


def _expand_merges(ws: openpyxl.worksheet.worksheet.Worksheet) -> dict[tuple[int, int], Any]:
    grid: dict[tuple[int, int], Any] = {}
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            grid[(r, c)] = ws.cell(r, c).value

    for rng in ws.merged_cells.ranges:
        top_val = ws.cell(rng.min_row, rng.min_col).value
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                grid[(r, c)] = top_val
    return grid


def parsear_programa(file_bytes: bytes) -> tuple[pd.DataFrame, list[dict[str, Any]]]:
    wb = openpyxl.load_workbook(BytesIO(file_bytes), data_only=True)
    registros: list[dict[str, Any]] = []
    alertas_100: list[dict[str, Any]] = []

    for hoja in HOJAS_PROGRAMA:
        if hoja not in wb.sheetnames:
            st.warning(f"No se encontró la hoja '{hoja}' en el archivo de programa.")
            continue

        planta = "ALISUR" if "ALISUR" in hoja.upper() else "SEGRA"
        ws = wb[hoja]
        grid = _expand_merges(ws)

        sku_rows: list[tuple[int, str, str]] = []
        for r in range(10, ws.max_row + 1):
            col_a_raw = str(grid.get((r, 1)) or "").strip()
            col_a_low = col_a_raw.lower()
            ing = str(grid.get((r, 2)) or "").strip()
            ing_low = ing.lower()
            # Regla de corte: detenerse en la fila 'Suma' (priorizando columna A, con respaldo en B y 'costo ')
            if (
                col_a_low.startswith("suma")
                or col_a_low == "total"
                or ing_low.startswith("suma")
                or ing_low.startswith("costo ")
            ):
                break
            # Regla de seguridad: ignorar filas de total/suma/100% aunque tengan formato numérico
            if "suma" in col_a_low or "suma" in ing_low:
                continue
            sku = _norm_cod(col_a_raw)
            if sku.isdigit():
                sku_rows.append((r, sku, ing))

        for col in range(4, ws.max_column + 1):
            version = str(grid.get((8, col)) or "").strip().lower()
            if version != "sugerida":
                continue

            num_formula = str(grid.get((4, col)) or "").strip()
            if num_formula.endswith(".0"):
                num_formula = num_formula[:-2]
            cod_sap = _norm_cod(grid.get((5, col)))
            producto = str(grid.get((6, col)) or "").strip()
            if not cod_sap:
                continue

            suma_col = 0.0
            for r, sku, ing in sku_rows:
                raw_val = grid.get((r, col))
                pct = _to_pct_100(raw_val)
                # Regla de seguridad: un ingrediente individual no puede ser una fila de suma del 100%
                if abs(pct - 100.0) <= TOLERANCIA_PCT and "suma" in ing.lower():
                    continue
                suma_col += pct
                if pct != 0.0:
                    registros.append(
                        {
                            "Planta": planta,
                            "Codigo_SAP": cod_sap,
                            "N_Formula": num_formula,
                            "Producto": producto,
                            "SKU": sku,
                            "Ingrediente": ing,
                            "Pct_Sugerida": pct,
                        }
                    )

            if abs(suma_col - 100.0) > TOLERANCIA_PCT:
                alertas_100.append(
                    {
                        "Planta": planta,
                        "Codigo_SAP": cod_sap,
                        "N_Formula": num_formula,
                        "Suma_Sugerida_%": round(suma_col, 2),
                    }
                )

    df_prog = pd.DataFrame(registros)
    if not df_prog.empty:
        df_prog = df_prog.groupby(["Planta", "Codigo_SAP", "SKU"], as_index=False).agg(
            N_Formula=("N_Formula", "first"),
            Producto=("Producto", "first"),
            Ingrediente=("Ingrediente", "first"),
            Pct_Sugerida=("Pct_Sugerida", "sum"),
        )
        df_prog["Pct_Sugerida"] = df_prog["Pct_Sugerida"].round(2)

    return df_prog, alertas_100


def _limpio_texto(val: Any) -> str:
    if val is None:
        return ""
    try:
        if pd.isna(val):
            return ""
    except (TypeError, ValueError):
        pass
    s = str(val).strip()
    return "" if s.lower() in ("nan", "none", "nat") else s


def parsear_sap(file_bytes: bytes, fecha_desde: date, fecha_hasta: date) -> pd.DataFrame:
    df_sap = pd.read_excel(BytesIO(file_bytes), sheet_name="Sheet1")
    df_sap = df_sap.dropna(subset=["Producto terminado"]).copy()

    df_sap["Fecha_dt"] = pd.to_datetime(df_sap["Fecha"], errors="coerce").dt.date
    df_sap = df_sap[
        (df_sap["Fecha_dt"] >= fecha_desde) & (df_sap["Fecha_dt"] <= fecha_hasta)
    ].copy()

    df_sap["Planta"] = df_sap["Planta"].astype(str).str.strip().str.upper()
    df_sap = df_sap[df_sap["Planta"].isin(["ALISUR", "SEGRA"])].copy()

    df_sap["Codigo_SAP"] = df_sap["Producto terminado"].apply(_norm_cod)
    df_sap["SKU"] = df_sap["Materia prima"].apply(_norm_cod)
    df_sap["Pct_SAP"] = pd.to_numeric(df_sap["Porcentaje"], errors="coerce").fillna(0.0)

    if df_sap.empty:
        return pd.DataFrame(
            columns=["Planta", "Codigo_SAP", "Producto_SAP", "SKU", "Pct_SAP"]
        )

    max_fechas = df_sap.groupby(["Planta", "Codigo_SAP"])["Fecha_dt"].transform("max")
    df_sap = df_sap[df_sap["Fecha_dt"] == max_fechas].copy()

    if "Número de fórmula" in df_sap.columns:
        num_f = pd.to_numeric(df_sap["Número de fórmula"], errors="coerce")
        max_f = num_f.groupby([df_sap["Planta"], df_sap["Codigo_SAP"]]).transform("max")
        df_sap = df_sap[(num_f == max_f) | (max_f.isna())].copy()

    col_mp_txt = "Texto breve de material.1" if "Texto breve de material.1" in df_sap.columns else None
    if col_mp_txt:
        df_sap["Texto_MP_SAP"] = df_sap[col_mp_txt].apply(_limpio_texto)
    else:
        df_sap["Texto_MP_SAP"] = ""

    df_sap["Producto_SAP"] = df_sap["Texto breve de material"].apply(_limpio_texto)

    df_sap = df_sap.groupby(["Planta", "Codigo_SAP", "SKU"], as_index=False).agg(
        Producto_SAP=("Producto_SAP", lambda s: next((x for x in s if x), "")),
        Texto_MP_SAP=("Texto_MP_SAP", lambda s: next((x for x in s if x), "")),
        Pct_SAP=("Pct_SAP", "sum"),
    )
    df_sap["Pct_SAP"] = df_sap["Pct_SAP"].round(2)
    return df_sap


def comparar_formulas(df_prog: pd.DataFrame, df_sap: pd.DataFrame) -> pd.DataFrame:
    claves = ["Planta", "Codigo_SAP", "SKU"]
    merged = pd.merge(df_prog, df_sap, on=claves, how="outer", indicator=True)

    merged["Planta"] = merged["Planta"].apply(_limpio_texto)
    merged["Codigo_SAP"] = merged["Codigo_SAP"].apply(_limpio_texto)
    merged["SKU"] = merged["SKU"].apply(_limpio_texto)

    if "Producto" not in merged.columns:
        merged["Producto"] = ""
    if "Producto_SAP" not in merged.columns:
        merged["Producto_SAP"] = ""
    if "Ingrediente" not in merged.columns:
        merged["Ingrediente"] = ""
    if "Texto_MP_SAP" not in merged.columns:
        merged["Texto_MP_SAP"] = ""

    merged["Producto"] = merged["Producto"].apply(_limpio_texto)
    merged["Producto_SAP"] = merged["Producto_SAP"].apply(_limpio_texto)
    merged["Ingrediente"] = merged["Ingrediente"].apply(_limpio_texto)
    merged["Texto_MP_SAP"] = merged["Texto_MP_SAP"].apply(_limpio_texto)

    # Rellenar nombre de material si falta en alguno de los lados
    mapa_prod_sap = (
        merged[merged["Producto_SAP"] != ""]
        .groupby(["Planta", "Codigo_SAP"])["Producto_SAP"]
        .first()
        .to_dict()
    )
    mapa_prod_prog = (
        merged[merged["Producto"] != ""]
        .groupby(["Planta", "Codigo_SAP"])["Producto"]
        .first()
        .to_dict()
    )
    merged["Producto_SAP"] = [
        ps or mapa_prod_sap.get((p, c), "") or mapa_prod_prog.get((p, c), "")
        for p, c, ps in zip(merged["Planta"], merged["Codigo_SAP"], merged["Producto_SAP"])
    ]
    merged["Producto"] = [
        pr or mapa_prod_prog.get((p, c), "") or mapa_prod_sap.get((p, c), "")
        for p, c, pr in zip(merged["Planta"], merged["Codigo_SAP"], merged["Producto"])
    ]

    # Rellenar Ingrediente (columna SKU/Ingrediente) con el segundo "Texto breve de material" de SAP si está vacío/NaN
    mapa_mp_sap = (
        merged[merged["Texto_MP_SAP"] != ""]
        .groupby("SKU")["Texto_MP_SAP"]
        .first()
        .to_dict()
    )
    merged["Ingrediente"] = [
        ing or mp or (f"SKU {sku}" if sku else "")
        for sku, ing, mp in zip(merged["SKU"], merged["Ingrediente"], merged["Texto_MP_SAP"])
    ]

    prog_pairs = (
        set(zip(df_prog["Planta"], df_prog["Codigo_SAP"]))
        if not df_prog.empty
        else set()
    )
    sap_pairs = (
        set(zip(df_sap["Planta"], df_sap["Codigo_SAP"]))
        if not df_sap.empty
        else set()
    )

    en_prog_vals: list[bool] = []
    en_sap_vals: list[bool] = []
    origen_vals: list[str] = []

    for p, c in zip(merged["Planta"], merged["Codigo_SAP"]):
        in_p = (p, c) in prog_pairs
        in_s = (p, c) in sap_pairs
        en_prog_vals.append(in_p)
        en_sap_vals.append(in_s)
        if in_p and in_s:
            origen_vals.append("AMBOS")
        elif in_s and not in_p:
            origen_vals.append("SOLO_SAP")
        elif in_p and not in_s:
            origen_vals.append("SOLO_SUGERIDA")
        else:
            origen_vals.append("AMBOS")

    merged["En_Programa"] = en_prog_vals
    merged["En_SAP"] = en_sap_vals
    merged["Origen_Formula"] = origen_vals

    merged["Pct_SAP"] = merged.apply(
        lambda r: round(float(r["Pct_SAP"]), 2) if (r["En_SAP"] and pd.notna(r["Pct_SAP"])) else None,
        axis=1,
    )
    merged["Pct_Sugerida"] = merged.apply(
        lambda r: round(float(r["Pct_Sugerida"]), 2) if (r["En_Programa"] and pd.notna(r["Pct_Sugerida"])) else None,
        axis=1,
    )

    def _dif(r: pd.Series) -> float | None:
        if r["Origen_Formula"] != "AMBOS":
            return None
        v_sug = 0.0 if pd.isna(r["Pct_Sugerida"]) else float(r["Pct_Sugerida"])
        v_sap = 0.0 if pd.isna(r["Pct_SAP"]) else float(r["Pct_SAP"])
        return round(v_sug - v_sap, 2)

    merged["Diferencia_pts"] = merged.apply(_dif, axis=1)

    sku_distinto = (
        (merged["Origen_Formula"] != "AMBOS")
        | (merged["Diferencia_pts"].fillna(0.0).abs() > TOLERANCIA_PCT)
    )
    pares_distintos = set(
        zip(
            merged.loc[sku_distinto, "Planta"],
            merged.loc[sku_distinto, "Codigo_SAP"],
        )
    )

    merged["Formula_Diferente"] = [
        (p, c) in pares_distintos
        for p, c in zip(merged["Planta"], merged["Codigo_SAP"])
    ]
    merged["Estado_Formula"] = merged["Formula_Diferente"].map(
        {True: "DIFERENTE", False: "IGUAL"}
    )
    return merged


def _orden_formulas_alisur_segra_desc(formulas_df: pd.DataFrame) -> list[tuple[Any, ...]]:
    """
    Ordena:
      1. Fórmulas presentes en AMBOS: primero ALISUR y luego SEGRA, derecha a izquierda.
      2. Al final a la derecha, casos exclusivos de un solo Excel:
         - Primero SOLO_SAP (ALISUR -> SEGRA, derecha a izquierda)
         - Luego SOLO_SUGERIDA (ALISUR -> SEGRA, derecha a izquierda)
    """
    def _sort_planta_desc(df_sub: pd.DataFrame) -> pd.DataFrame:
        alisur = df_sub[df_sub["Planta"] == "ALISUR"].sort_values(
            ["Codigo_SAP", "N_Formula"], ascending=[False, False]
        )
        segra = df_sub[df_sub["Planta"] == "SEGRA"].sort_values(
            ["Codigo_SAP", "N_Formula"], ascending=[False, False]
        )
        otras = df_sub[~df_sub["Planta"].isin(["ALISUR", "SEGRA"])].sort_values(
            ["Planta", "Codigo_SAP", "N_Formula"], ascending=[True, False, False]
        )
        return pd.concat([alisur, segra, otras], ignore_index=True)

    origen_col = "Origen_Formula" if "Origen_Formula" in formulas_df.columns else None
    if origen_col is None:
        return list(_sort_planta_desc(formulas_df).itertuples(index=False))

    ambos = _sort_planta_desc(formulas_df[formulas_df[origen_col] == "AMBOS"])
    solo_sap = _sort_planta_desc(formulas_df[formulas_df[origen_col] == "SOLO_SAP"])
    solo_sug = _sort_planta_desc(formulas_df[formulas_df[origen_col] == "SOLO_SUGERIDA"])
    resto = _sort_planta_desc(
        formulas_df[~formulas_df[origen_col].isin(["AMBOS", "SOLO_SAP", "SOLO_SUGERIDA"])]
    )

    ordenado = pd.concat([ambos, solo_sap, solo_sug, resto], ignore_index=True)
    return list(ordenado.itertuples(index=False))


def _etiqueta_formula_material(n_form: str, cod_sap: str) -> str:
    if n_form and n_form != "-" and cod_sap:
        return f"{n_form} · {cod_sap}"
    return cod_sap or n_form or "-"


def _construir_matriz_df(
    base: pd.DataFrame,
    ordenar_por_diferencia: bool = False,
    incluir_fila_grupo_dif: bool = False,
) -> tuple[pd.DataFrame, set[int], dict[int, str], dict[int, bool]]:
    """
    Devuelve (df_matriz_sin_encabezado_extra, inicio_bloque_cols, origen_por_col, dif_por_col).
    """
    if base.empty:
        return pd.DataFrame(), set(), {}, {}

    cols_req = ["Planta", "Codigo_SAP", "N_Formula", "Producto", "Producto_SAP", "Origen_Formula"]
    if "Formula_Diferente" in base.columns:
        cols_req.append("Formula_Diferente")

    formulas = base[cols_req].drop_duplicates(subset=["Planta", "Codigo_SAP"]).copy()

    if ordenar_por_diferencia and "Formula_Diferente" in formulas.columns:
        con_dif = formulas[formulas["Formula_Diferente"] == True]
        sin_dif = formulas[formulas["Formula_Diferente"] != True]
        formulas_ord = _orden_formulas_alisur_segra_desc(con_dif) + _orden_formulas_alisur_segra_desc(sin_dif)
    else:
        formulas_ord = _orden_formulas_alisur_segra_desc(formulas)

    skus_df = base[["SKU", "Ingrediente"]].copy()
    skus_df["Ingrediente"] = skus_df["Ingrediente"].apply(_limpio_texto)
    skus = (
        skus_df.groupby("SKU", as_index=False)["Ingrediente"]
        .agg(lambda s: next((x for x in s if x), ""))
        .sort_values("SKU")
    )
    lookup = {
        (r.Planta, r.Codigo_SAP, r.SKU): (r.Pct_SAP, r.Pct_Sugerida)
        for r in base.itertuples(index=False)
    }

    hdr_grupo = ["", ""]
    hdr_formula_mat = ["", ""]
    hdr_nombre = ["", ""]
    hdr_planta = ["", ""]
    hdr_version = ["SKU", "Ingrediente"]

    keys_orden: list[tuple[str, str, str, bool]] = []
    inicio_bloque_cols: set[int] = {2}
    origen_por_col: dict[int, str] = {}
    dif_por_col: dict[int, bool] = {}

    for f in formulas_ord:
        n_form = str(f.N_Formula or "-")
        cod_sap = str(f.Codigo_SAP or "")
        combo_fm = _etiqueta_formula_material(n_form, cod_sap)
        nombre_mat = _limpio_texto(f.Producto) or _limpio_texto(f.Producto_SAP) or cod_sap
        planta = str(f.Planta or "")
        origen = str(getattr(f, "Origen_Formula", "AMBOS") or "AMBOS")
        es_dif = bool(getattr(f, "Formula_Diferente", True))
        etiqueta_grupo = "Con diferencia" if es_dif else "Sin diferencia"

        col_idx_sap = len(hdr_version)
        col_idx_sug = col_idx_sap + 1
        inicio_bloque_cols.add(col_idx_sap)
        origen_por_col[col_idx_sap] = origen
        origen_por_col[col_idx_sug] = origen
        dif_por_col[col_idx_sap] = es_dif
        dif_por_col[col_idx_sug] = es_dif

        hdr_grupo.extend([etiqueta_grupo, etiqueta_grupo])
        hdr_formula_mat.extend([combo_fm, combo_fm])
        hdr_nombre.extend([nombre_mat, nombre_mat])
        hdr_planta.extend([planta, planta])
        hdr_version.extend(["Registro SAP", "Sugerida"])
        keys_orden.append((f.Planta, f.Codigo_SAP, origen, es_dif))

    rows_out: list[list[Any]] = []
    if incluir_fila_grupo_dif:
        rows_out.append(hdr_grupo)
    rows_out.extend([hdr_formula_mat, hdr_nombre, hdr_planta, hdr_version])

    for s in skus.itertuples(index=False):
        row: list[Any] = [s.SKU, s.Ingrediente]
        for planta, cod_sap, origen, _ in keys_orden:
            pct_sap, pct_sug = lookup.get((planta, cod_sap, s.SKU), (None, None))
            if origen == "SOLO_SAP":
                val_sap = 0.0 if pct_sap is None or pd.isna(pct_sap) else pct_sap
                val_sug = ""
            elif origen == "SOLO_SUGERIDA":
                val_sap = ""
                val_sug = 0.0 if pct_sug is None or pd.isna(pct_sug) else pct_sug
            else:
                val_sap = 0.0 if pct_sap is None or pd.isna(pct_sap) else pct_sap
                val_sug = 0.0 if pct_sug is None or pd.isna(pct_sug) else pct_sug
            row.extend([val_sap, val_sug])
        rows_out.append(row)

    return pd.DataFrame(rows_out), inicio_bloque_cols, origen_por_col, dif_por_col


def construir_formato_pantalla(df_comp: pd.DataFrame):
    """
    Cabecera de 4 niveles (MultiIndex) con Número de fórmula y Material combinados.
    - Sin match:
      * SOLO_SAP: Registro SAP en blanco (#FFFFFF), Sugerida vacía (blanco/neutro), cabecera en amarillo claro sutil.
      * SOLO_SUGERIDA: Sugerida en verde claro sutil (#E8F5E9), Registro SAP vacía, cabecera en amarillo claro sutil.
    """
    df_dif = df_comp[df_comp["Formula_Diferente"]].copy()
    if df_dif.empty:
        return None

    formulas = (
        df_dif[
            ["Planta", "Codigo_SAP", "N_Formula", "Producto", "Producto_SAP", "Origen_Formula"]
        ]
        .drop_duplicates(subset=["Planta", "Codigo_SAP"])
    )
    formulas_ord = _orden_formulas_alisur_segra_desc(formulas)
    skus_df = df_dif[["SKU", "Ingrediente"]].copy()
    skus_df["Ingrediente"] = skus_df["Ingrediente"].apply(_limpio_texto)
    skus = (
        skus_df.groupby("SKU", as_index=False)["Ingrediente"]
        .agg(lambda s: next((x for x in s if x), ""))
        .sort_values("SKU")
    )
    lookup = {
        (r.Planta, r.Codigo_SAP, r.SKU): (r.Pct_SAP, r.Pct_Sugerida)
        for r in df_dif.itertuples(index=False)
    }

    tuples_cols: list[tuple[str, str, str, str]] = [
        ("", "", "", "SKU"),
        ("", "", "", "Ingrediente"),
    ]
    keys_orden: list[tuple[str, str, str]] = []
    inicio_bloque_cols: set[int] = {2}
    origen_por_col: dict[int, str] = {}

    for f in formulas_ord:
        n_form = str(f.N_Formula or "-")
        cod_sap = str(f.Codigo_SAP or "")
        combo_fm = _etiqueta_formula_material(n_form, cod_sap)
        nombre_mat = _limpio_texto(f.Producto) or _limpio_texto(f.Producto_SAP) or cod_sap
        planta = str(f.Planta or "")
        origen = str(f.Origen_Formula or "AMBOS")

        col_idx_sap = len(tuples_cols)
        col_idx_sug = col_idx_sap + 1
        inicio_bloque_cols.add(col_idx_sap)
        origen_por_col[col_idx_sap] = origen
        origen_por_col[col_idx_sug] = origen

        tuples_cols.append((combo_fm, nombre_mat, planta, "Registro SAP"))
        tuples_cols.append((combo_fm, nombre_mat, planta, "Sugerida"))
        keys_orden.append((f.Planta, f.Codigo_SAP, origen))

    rows_out: list[list[Any]] = []
    for s in skus.itertuples(index=False):
        row: list[Any] = [s.SKU, s.Ingrediente]
        for planta, cod_sap, origen in keys_orden:
            pct_sap, pct_sug = lookup.get((planta, cod_sap, s.SKU), (None, None))
            if origen == "SOLO_SAP":
                val_sap = 0.0 if pct_sap is None or pd.isna(pct_sap) else pct_sap
                val_sug = ""
            elif origen == "SOLO_SUGERIDA":
                val_sap = ""
                val_sug = 0.0 if pct_sug is None or pd.isna(pct_sug) else pct_sug
            else:
                val_sap = 0.0 if pct_sap is None or pd.isna(pct_sap) else pct_sap
                val_sug = 0.0 if pct_sug is None or pd.isna(pct_sug) else pct_sug
            row.extend([val_sap, val_sug])
        rows_out.append(row)

    multi_cols = pd.MultiIndex.from_tuples(
        tuples_cols,
        names=["N° fórmula / Material", "Nombre de material", "Planta", "Versión"],
    )
    df_out = pd.DataFrame(rows_out, columns=multi_cols)

    def _estilo_cuerpo_col(col_series: pd.Series) -> list[str]:
        col_idx = list(df_out.columns).index(col_series.name)
        ver = col_series.name[3]
        origen = origen_por_col.get(col_idx, "AMBOS")
        borde_izq = "border-left: 3px solid #000000;" if col_idx in inicio_bloque_cols else ""

        if origen == "SOLO_SAP":
            if ver == "Registro SAP":
                fondo = "background-color: #FFFFFF; color: #111827;"
            else:
                fondo = "background-color: #FFFFFF; color: #111827;"
        elif origen == "SOLO_SUGERIDA":
            if ver == "Sugerida":
                fondo = "background-color: #E8F5E9; color: #1B5E20;"
            else:
                fondo = "background-color: #FFFFFF; color: #111827;"
        elif ver == "Sugerida":
            fondo = "background-color: #E8F5E9; color: #1B5E20;"
        else:
            fondo = "background-color: #FFFFFF; color: #111827;"
        return [f"{fondo} {borde_izq}"] * len(col_series)

    table_styles = [
        {
            "selector": "th.col_heading",
            "props": "white-space: normal !important; word-wrap: break-word !important; vertical-align: middle !important; min-width: 145px; padding: 8px 10px !important;",
        },
        {
            "selector": "th.col_heading.level0.col0, th.col_heading.level0.col1, th.col_heading.level1.col0, th.col_heading.level1.col1, th.col_heading.level2.col0, th.col_heading.level2.col1",
            "props": "min-width: 175px;",
        },
        {
            "selector": "th.col_heading.level3",
            "props": "font-weight: 800 !important; height: 40px;",
        },
        {
            "selector": "th.col_heading.level1",
            "props": "min-height: 54px; height: 54px;",
        },
        {
            "selector": "td.data",
            "props": "white-space: normal !important; word-wrap: break-word !important; padding: 6px 8px !important;",
        },
    ]
    for col_idx, col_tuple in enumerate(df_out.columns):
        ver = col_tuple[3]
        origen = origen_por_col.get(col_idx, "AMBOS")
        borde_izq = "border-left: 1.5px solid #000000 !important;" if col_idx in inicio_bloque_cols else ""
        for lvl in range(4):
            peso = "800" if lvl == 3 else "600"
            if origen in ("SOLO_SAP", "SOLO_SUGERIDA"):
                bg = f"background-color: #FFF9C4 !important; color: #5D4037 !important; font-weight: {peso} !important;"
            elif lvl == 3 and ver == "Sugerida":
                bg = "background-color: #E8F5E9 !important; color: #1B5E20 !important; font-weight: 800 !important;"
            elif lvl == 3 and ver == "Registro SAP":
                bg = "background-color: #FFFFFF !important; color: #111827 !important; font-weight: 800 !important;"
            elif lvl == 3:
                bg = "background-color: #F3F4F6 !important; color: #111827 !important; font-weight: 800 !important;"
            else:
                bg = "background-color: #FFFFFF !important; color: #111827 !important; font-weight: 600;"
            table_styles.append(
                {
                    "selector": f"th.col_heading.level{lvl}.col{col_idx}",
                    "props": f"{bg} {borde_izq}",
                }
            )

    return df_out.style.set_table_styles(table_styles, overwrite=False).apply(_estilo_cuerpo_col, axis=0)


def _aplicar_bordes_y_anchos(ws, inicio_bloque_cols: set[int], fila_version: int, fila_nombre: int):
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 38
    for col_idx in range(3, ws.max_column + 1):
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        nombre_val = str(ws.cell(fila_nombre, col_idx).value or "")
        ws.column_dimensions[col_letter].width = max(18, min(36, len(nombre_val) // 2 + 12))

    grid_side = Side(style="thin", color="CBD5E1")
    blk_side = Side(style="medium", color="000000")

    for row_idx in range(1, ws.max_row + 1):
        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row_idx, col_idx)
            es_inicio_mat = col_idx in inicio_bloque_cols
            es_fin_mat = (col_idx >= 3 and col_idx % 2 == 0)
            left_s = blk_side if es_inicio_mat else grid_side
            right_s = blk_side if es_fin_mat else grid_side
            cell.border = Border(
                left=left_s,
                right=right_s,
                top=grid_side,
                bottom=grid_side,
            )

    for r_idx in range(1, fila_version + 1):
        if r_idx == fila_nombre:
            ws.row_dimensions[r_idx].height = 42
        elif r_idx == fila_version:
            ws.row_dimensions[r_idx].height = 28
        else:
            ws.row_dimensions[r_idx].height = 24
    for r_idx in range(fila_version + 1, ws.max_row + 1):
        ws.row_dimensions[r_idx].height = 20




def _fmt_pct_1dec(val: Any) -> str:
    if val is None or val == "" or (isinstance(val, float) and pd.isna(val)):
        return ""
    try:
        return f"{float(val):.1f}"
    except (ValueError, TypeError):
        return str(val)


def renderizar_tabla_pantalla_html(df_comp: pd.DataFrame) -> str | None:
    df_dif = df_comp[df_comp["Formula_Diferente"]].copy()
    if df_dif.empty:
        return None

    formulas = (
        df_dif[
            ["Planta", "Codigo_SAP", "N_Formula", "Producto", "Producto_SAP", "Origen_Formula"]
        ]
        .drop_duplicates(subset=["Planta", "Codigo_SAP"])
    )
    formulas_ord = _orden_formulas_alisur_segra_desc(formulas)
    skus_df = df_dif[["SKU", "Ingrediente"]].copy()
    skus_df["Ingrediente"] = skus_df["Ingrediente"].apply(_limpio_texto)
    skus = (
        skus_df.groupby("SKU", as_index=False)["Ingrediente"]
        .agg(lambda s: next((x for x in s if x), ""))
        .sort_values("SKU")
    )
    lookup = {
        (r.Planta, r.Codigo_SAP, r.SKU): (r.Pct_SAP, r.Pct_Sugerida)
        for r in df_dif.itertuples(index=False)
    }

    n_mat = len(formulas_ord)
    total_cols = 2 + n_mat * 2

    css = """
    <style>
      .mat-wrap {
        overflow-x: auto;
        max-height: 72vh;
        border: 1px solid #CBD5E1;
        border-radius: 6px;
        background: #FFFFFF;
      }
      table.mat-tbl {
        border-collapse: separate;
        border-spacing: 0;
        width: max-content;
        min-width: 100%;
        font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
        font-size: 12.5px;
      }
      table.mat-tbl th, table.mat-tbl td {
        border-top: 1px solid #CBD5E1;
        border-bottom: 1px solid #CBD5E1;
        border-left: 1px solid #CBD5E1;
        border-right: 1px solid #CBD5E1;
        padding: 6px 8px;
        vertical-align: middle;
        white-space: normal;
        word-break: break-word;
      }
      table.mat-tbl th.mat-left, table.mat-tbl td.mat-left {
        text-align: left;
        background: #F8FAFC;
        color: #111827;
        font-weight: 700;
      }
      table.mat-tbl th.mat-meta {
        text-align: center;
        min-width: 150px;
        max-width: 230px;
      }
      table.mat-tbl th.mat-ver {
        text-align: center;
        font-weight: 800;
        min-width: 86px;
      }
      table.mat-tbl td.mat-sku {
        font-weight: 700;
        text-align: center;
        background: #FFFFFF;
        color: #111827;
      }
      table.mat-tbl td.mat-ing {
        text-align: left;
        background: #FFFFFF;
        color: #111827;
        min-width: 220px;
        max-width: 340px;
      }
      table.mat-tbl td.mat-val {
        text-align: right;
        font-variant-numeric: tabular-nums;
      }
      /* Línea negra vertical continua de arriba a abajo entre materiales */
      table.mat-tbl .blk-start {
        border-left: 2.5px solid #000000 !important;
      }
      table.mat-tbl .blk-end {
        border-right: 2.5px solid #000000 !important;
      }
      table.mat-tbl thead th {
        position: sticky;
        z-index: 6;
        background-clip: padding-box;
        box-sizing: border-box;
      }
      table.mat-tbl thead tr:nth-child(1) th { top: 0px; height: 32px; }
      table.mat-tbl thead tr:nth-child(2) th { top: 32px; height: 46px; }
      table.mat-tbl thead tr:nth-child(3) th { top: 78px; height: 32px; }
      table.mat-tbl thead tr:nth-child(4) th { top: 110px; height: 34px; }

      /* Fijar las dos primeras columnas (Planta y SKU/Ingrediente) al desplazar horizontalmente,
         enmarcadas en negro opaco para que no se trasluzcan las columnas que quedan detrás */
      table.mat-tbl th.mat-left,
      table.mat-tbl td.mat-sku,
      table.mat-tbl td.mat-ing {
        position: sticky;
        background-clip: padding-box;
      }
      table.mat-tbl th.mat-left:nth-child(1),
      table.mat-tbl td.mat-sku {
        left: 0;
        min-width: 96px;
        max-width: 96px;
        border-left: 2.5px solid #000000 !important;
        border-right: 1px solid #CBD5E1 !important;
        box-shadow: none;
        z-index: 4;
      }
      table.mat-tbl th.mat-left:nth-child(2),
      table.mat-tbl td.mat-ing {
        left: 96px;
        min-width: 240px;
        max-width: 340px;
        border-left: 1px solid #CBD5E1 !important;
        border-right: 2.5px solid #000000 !important;
        box-shadow: 6px 0 8px -4px rgba(0, 0, 0, 0.22);
        z-index: 4;
      }
      table.mat-tbl td.mat-sku,
      table.mat-tbl td.mat-ing {
        background-color: #FFFFFF !important;
      }
      table.mat-tbl thead th.mat-left {
        z-index: 8;
        background-color: #F8FAFC !important;
      }
      table.mat-tbl thead tr:nth-child(1) th.mat-left,
      table.mat-tbl thead tr:nth-child(2) th.mat-left,
      table.mat-tbl thead tr:nth-child(3) th.mat-left {
        position: sticky !important;
        left: 0 !important;
        width: 336px;
        min-width: 336px;
        max-width: 336px;
        border-top: 1px solid #CBD5E1 !important;
        border-bottom: 1px solid #CBD5E1 !important;
        border-left: 2.5px solid #000000 !important;
        border-right: 2.5px solid #000000 !important;
        box-shadow: 6px 0 8px -4px rgba(0, 0, 0, 0.22);
        z-index: 12 !important;
        background-color: #F8FAFC !important;
      }
      table.mat-tbl thead tr:nth-child(1) th.mat-left { top: 0px !important; height: 32px; }
      table.mat-tbl thead tr:nth-child(2) th.mat-left { top: 32px !important; height: 46px; }
      table.mat-tbl thead tr:nth-child(3) th.mat-left { top: 78px !important; height: 32px; }
      table.mat-tbl thead tr:nth-child(4) th {
        border-top: 2.5px solid #000000 !important;
        border-bottom: 2.5px solid #000000 !important;
      }
      table.mat-tbl thead tr:nth-child(4) th.mat-left:nth-child(1) {
        position: sticky !important;
        left: 0 !important;
        top: 110px !important;
        height: 34px;
        border-left: 2.5px solid #000000 !important;
        z-index: 12 !important;
        background-color: #F8FAFC !important;
      }
      table.mat-tbl thead tr:nth-child(4) th.mat-left:nth-child(2) {
        position: sticky !important;
        left: 96px !important;
        top: 110px !important;
        height: 34px;
        z-index: 12 !important;
        background-color: #F8FAFC !important;
      }

    </style>
    """

    # Cabeceras: etiquetas de fila apiladas en la zona izquierda (colspan=2) y SKU / Ingrediente en fila 4
    r_fm = ['<th class="mat-left" colspan="2">N° fórmula / Material · Detalle</th>']
    r_nom = ['<th class="mat-left" colspan="2">Nombre de material</th>']
    r_pl = ['<th class="mat-left" colspan="2">Planta</th>']
    r_ver = ['<th class="mat-left mat-ver">SKU</th>', '<th class="mat-left mat-ver">Ingrediente</th>']

    for idx_f, f in enumerate(formulas_ord):
        n_form = str(f.N_Formula or "-")
        cod_sap = str(f.Codigo_SAP or "")
        combo_fm = _etiqueta_formula_material(n_form, cod_sap)
        nombre_mat = _limpio_texto(f.Producto) or _limpio_texto(f.Producto_SAP) or cod_sap
        planta = str(f.Planta or "")
        origen = str(f.Origen_Formula or "AMBOS")
        es_excl = origen in ("SOLO_SAP", "SOLO_SUGERIDA")

        hdr_bg = "#FFF9C4" if es_excl else "#FFFFFF"
        hdr_fg = "#5D4037" if es_excl else "#111827"
        blk_cls = " blk-start blk-end"

        r_fm.append(
            f'<th class="mat-meta{blk_cls}" colspan="2" style="background:{hdr_bg};color:{hdr_fg};font-weight:700;">{combo_fm}</th>'
        )
        r_nom.append(
            f'<th class="mat-meta{blk_cls}" colspan="2" style="background:{hdr_bg};color:{hdr_fg};font-weight:500;height:46px;">{nombre_mat}</th>'
        )
        r_pl.append(
            f'<th class="mat-meta{blk_cls}" colspan="2" style="background:{hdr_bg};color:{hdr_fg};font-weight:700;">{planta}</th>'
        )

        if es_excl:
            sap_bg, sap_fg = "#FFF9C4", "#5D4037"
            sug_bg, sug_fg = "#FFF9C4", "#5D4037"
        else:
            sap_bg, sap_fg = "#FFFFFF", "#111827"
            sug_bg, sug_fg = "#E8F5E9", "#1B5E20"

        r_ver.append(
            f'<th class="mat-ver blk-start" style="background:{sap_bg};color:{sap_fg};">Registro SAP</th>'
        )
        r_ver.append(
            f'<th class="mat-ver blk-end" style="background:{sug_bg};color:{sug_fg};">Sugerida</th>'
        )

    thead_html = (
        "<thead>"
        f"<tr>{''.join(r_fm)}</tr>"
        f"<tr>{''.join(r_nom)}</tr>"
        f"<tr>{''.join(r_pl)}</tr>"
        f"<tr>{''.join(r_ver)}</tr>"
        "</thead>"
    )

    body_rows: list[str] = []
    for s in skus.itertuples(index=False):
        tds = [
            f'<td class="mat-sku">{s.SKU}</td>',
            f'<td class="mat-ing" title="{s.Ingrediente}">{s.Ingrediente}</td>',
        ]
        for f in formulas_ord:
            origen = str(f.Origen_Formula or "AMBOS")
            pct_sap, pct_sug = lookup.get((f.Planta, f.Codigo_SAP, s.SKU), (None, None))
            if origen == "SOLO_SAP":
                val_sap = _fmt_pct_1dec(0.0 if pct_sap is None or pd.isna(pct_sap) else pct_sap)
                val_sug = ""
                sap_bg, sap_fg = "#FFFFFF", "#111827"
                sug_bg, sug_fg = "#FFFFFF", "#111827"
            elif origen == "SOLO_SUGERIDA":
                val_sap = ""
                val_sug = _fmt_pct_1dec(0.0 if pct_sug is None or pd.isna(pct_sug) else pct_sug)
                sap_bg, sap_fg = "#FFFFFF", "#111827"
                sug_bg, sug_fg = "#E8F5E9", "#1B5E20"
            else:
                val_sap = _fmt_pct_1dec(0.0 if pct_sap is None or pd.isna(pct_sap) else pct_sap)
                val_sug = _fmt_pct_1dec(0.0 if pct_sug is None or pd.isna(pct_sug) else pct_sug)
                sap_bg, sap_fg = "#FFFFFF", "#111827"
                sug_bg, sug_fg = "#E8F5E9", "#1B5E20"

            tds.append(
                f'<td class="mat-val blk-start" style="background:{sap_bg};color:{sap_fg};">{val_sap}</td>'
            )
            tds.append(
                f'<td class="mat-val blk-end" style="background:{sug_bg};color:{sug_fg};">{val_sug}</td>'
            )
        body_rows.append(f"<tr>{''.join(tds)}</tr>")

    return f"""{css}<div class="mat-wrap"><table class="mat-tbl">{thead_html}<tbody>{"".join(body_rows)}</tbody></table></div>"""<div id="{uid}" class="mat-wrap"><table class="mat-tbl">{thead_html}<tbody>{"".join(body_rows)}</tbody></table></div>{js_sync}


def exportar_excel(df_comp: pd.DataFrame) -> bytes:
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        # 1. Hoja "Con diferencia": exactamente el desplegado en pantalla
        df_dif = df_comp[df_comp["Formula_Diferente"]].copy()
        df_mat_dif, bloques_dif, orig_dif, _ = _construir_matriz_df(
            df_dif, ordenar_por_diferencia=False, incluir_fila_grupo_dif=False
        )
        if not df_mat_dif.empty:
            df_mat_dif.to_excel(writer, sheet_name="Con diferencia", index=False, header=False)
            ws_dif = writer.sheets["Con diferencia"]
            fill_blanco = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
            fill_verde = PatternFill(start_color="E8F5E9", end_color="E8F5E9", fill_type="solid")
            fill_amarillo = PatternFill(start_color="FFF9C4", end_color="FFF9C4", fill_type="solid")
            font_verde = Font(color="1B5E20", bold=True)
            font_verde_norm = Font(color="1B5E20", bold=False)
            font_amarillo = Font(color="5D4037", bold=True)
            font_bold = Font(color="111827", bold=True)

            for c_idx in range(1, ws_dif.max_column + 1):
                c4 = ws_dif.cell(4, c_idx)
                c4.font = font_bold
                c4.alignment = Alignment(horizontal="left" if c_idx == 2 else "center", vertical="center", wrap_text=True)

            for c_idx in range(3, ws_dif.max_column + 1):
                origen = orig_dif.get(c_idx - 1, "AMBOS")
                ver = ws_dif.cell(4, c_idx).value
                for r_idx in range(1, 5):
                    cell = ws_dif.cell(r_idx, c_idx)
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                    if origen in ("SOLO_SAP", "SOLO_SUGERIDA"):
                        cell.fill = fill_amarillo
                        cell.font = font_amarillo
                    elif r_idx == 4 and ver == "Sugerida":
                        cell.fill = fill_verde
                        cell.font = font_verde
                    else:
                        cell.fill = fill_blanco
                        cell.font = font_bold if r_idx == 4 else Font(color="111827", bold=False)

                for r_idx in range(5, ws_dif.max_row + 1):
                    cell = ws_dif.cell(r_idx, c_idx)
                    cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
                    if origen == "SOLO_SAP":
                        cell.fill = fill_blanco
                    elif origen == "SOLO_SUGERIDA":
                        cell.fill = fill_verde if ver == "Sugerida" else fill_blanco
                        cell.font = font_verde_norm if ver == "Sugerida" else Font(color="111827")
                    else:
                        cell.fill = fill_verde if ver == "Sugerida" else fill_blanco
                        cell.font = font_verde_norm if ver == "Sugerida" else Font(color="111827")

            _aplicar_bordes_y_anchos(ws_dif, bloques_dif, fila_version=4, fila_nombre=2)

        # 2. Hoja "Total fórmulas": todas las fórmulas analizadas, ordenadas partiendo por las que tengan diferencia
        df_mat_tot, bloques_tot, orig_tot, dif_tot = _construir_matriz_df(
            df_comp, ordenar_por_diferencia=True, incluir_fila_grupo_dif=True
        )
        if not df_mat_tot.empty:
            df_mat_tot.to_excel(writer, sheet_name="Total fórmulas", index=False, header=False)
            ws_tot = writer.sheets["Total fórmulas"]
            fill_blanco = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
            fill_verde_hdr = PatternFill(start_color="E8F5E9", end_color="E8F5E9", fill_type="solid")
            fill_rojo_hdr = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
            font_rojo_hdr = Font(color="9C0006", bold=True)
            font_verde_hdr = Font(color="1B5E20", bold=True)
            font_bold = Font(color="111827", bold=True)

            for c_idx in range(1, ws_tot.max_column + 1):
                c1 = ws_tot.cell(1, c_idx)
                c1.font = font_bold
                c5 = ws_tot.cell(5, c_idx)
                c5.font = font_bold
                c5.alignment = Alignment(horizontal="left" if c_idx == 2 else "center", vertical="center", wrap_text=True)

            # Combinar fila 1 ("Con diferencia" / "Sin diferencia") una por cada fórmula (pares de columnas 3-4, 5-6, ...)
            for c_idx in range(3, ws_tot.max_column, 2):
                ws_tot.merge_cells(start_row=1, start_column=c_idx, end_row=1, end_column=c_idx + 1)

            for c_idx in range(3, ws_tot.max_column + 1):
                es_dif = dif_tot.get(c_idx - 1, False)
                fill_hdr = fill_rojo_hdr if es_dif else fill_verde_hdr
                font_hdr = font_rojo_hdr if es_dif else font_verde_hdr

                for r_idx in range(1, 6):
                    cell = ws_tot.cell(r_idx, c_idx)
                    cell.fill = fill_hdr
                    cell.font = font_hdr if r_idx in (1, 5) else Font(color="111827", bold=(r_idx == 1))
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

                for r_idx in range(6, ws_tot.max_row + 1):
                    cell = ws_tot.cell(r_idx, c_idx)
                    cell.fill = fill_blanco
                    cell.font = Font(color="111827", bold=False)
                    cell.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)

            _aplicar_bordes_y_anchos(ws_tot, bloques_tot, fila_version=5, fila_nombre=3)

    buf.seek(0)
    return buf.getvalue()


st.title("FormulaChecker")
st.caption("Comparación entre las sugerencias entregadas por NutrimMix y lo ingresado a SAP")

col1, col2 = st.columns(2)
with col1:
    archivo_prog = st.file_uploader(
        "1. Programa (Con las sugerencias de cambio fórmulas)",
        type=["xlsx", "xls"],
    )
with col2:
    archivo_sap = st.file_uploader(
        "2. Reporte SAP (Transacción ZNA017)",
        type=["xlsx", "xls"],
    )

hoy = date.today()
col_f1, col_f2 = st.columns(2)
with col_f1:
    fecha_desde = st.date_input(
        "Fecha inicio SAP",
        value=hoy,
    )
with col_f2:
    fecha_hasta = st.date_input(
        "Fecha fin SAP",
        value=hoy,
    )

if fecha_desde > fecha_hasta:
    st.warning("La fecha de inicio es posterior a la fecha de fin; se ajustará el rango para el cruce.")
    fecha_desde, fecha_hasta = fecha_hasta, fecha_desde

if archivo_prog and archivo_sap:
    df_prog, alertas_100 = parsear_programa(archivo_prog.getvalue())
    df_sap = parsear_sap(archivo_sap.getvalue(), fecha_desde, fecha_hasta)

    if alertas_100:
        with st.expander(f"Alertas: {len(alertas_100)} columnas Sugerida fuera de 100%"):
            st.dataframe(pd.DataFrame(alertas_100), use_container_width=True)

    df_comp = comparar_formulas(df_prog, df_sap)
    n_dif = df_comp.loc[df_comp["Formula_Diferente"], ["Planta", "Codigo_SAP"]].drop_duplicates().shape[0]
    n_tot = df_comp[["Planta", "Codigo_SAP"]].drop_duplicates().shape[0]

    m1, m2, m3 = st.columns(3)
    m1.metric("Fórmulas analizadas", n_tot)
    m2.metric("Fórmulas diferentes", n_dif)
    m3.metric("Rango SAP", f"{fecha_desde} → {fecha_hasta}")

    st.subheader("Diferencias (ALISUR → SEGRA, derecha a izquierda · Registro SAP vs Sugerida)")
    html_pantalla = renderizar_tabla_pantalla_html(df_comp)
    if html_pantalla is None:
        st.success("No se encontraron diferencias entre las fórmulas del programa y SAP.")
    else:
        full_html = f"""<!doctype html>
<html>
<head>
<meta charset="utf-8">
<style>
  html, body {{ margin: 0; padding: 0; background: #FFFFFF; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; }}
  .mat-wrap {{
    overflow: auto;
    height: 640px;
    width: 100%;
    border: 1px solid #CBD5E1;
    border-radius: 6px;
    background: #FFFFFF;
    position: relative;
  }}
  table.mat-tbl {{
    border-collapse: separate;
    border-spacing: 0;
    width: max-content;
    min-width: 100%;
    font-size: 12.5px;
  }}
  table.mat-tbl th, table.mat-tbl td {{
    border-top: 1px solid #CBD5E1;
    border-bottom: 1px solid #CBD5E1;
    border-left: 1px solid #CBD5E1;
    border-right: 1px solid #CBD5E1;
    padding: 6px 8px;
    vertical-align: middle;
    box-sizing: border-box;
  }}
  table.mat-tbl thead tr:nth-child(1) th {{ position: sticky; top: 0px; z-index: 6; height: 34px; background-clip: padding-box; }}
  table.mat-tbl thead tr:nth-child(2) th {{ position: sticky; top: 34px; z-index: 6; height: 48px; background-clip: padding-box; }}
  table.mat-tbl thead tr:nth-child(3) th {{ position: sticky; top: 82px; z-index: 6; height: 34px; background-clip: padding-box; }}
  table.mat-tbl thead tr:nth-child(4) th {{ position: sticky; top: 116px; z-index: 6; height: 34px; background-clip: padding-box; border-top: 2.5px solid #000000 !important; border-bottom: 2.5px solid #000000 !important; }}

  table.mat-tbl th.mat-left {{ background: #F8FAFC !important; color: #111827 !important; font-weight: 700; text-align: left; }}
  table.mat-tbl td.mat-sku {{ position: sticky; left: 0px; z-index: 4; min-width: 96px; max-width: 96px; width: 96px; background: #FFFFFF !important; color: #111827; font-weight: 700; text-align: center; border-left: 2.5px solid #000000 !important; }}
  table.mat-tbl td.mat-ing {{ position: sticky; left: 96px; z-index: 4; min-width: 240px; max-width: 340px; width: 260px; background: #FFFFFF !important; color: #111827; text-align: left; border-right: 2.5px solid #000000 !important; box-shadow: 6px 0 8px -4px rgba(0, 0, 0, 0.22); }}

  table.mat-tbl thead tr:nth-child(1) th.mat-left,
  table.mat-tbl thead tr:nth-child(2) th.mat-left,
  table.mat-tbl thead tr:nth-child(3) th.mat-left {{
    position: sticky;
    left: 0px;
    z-index: 10;
    min-width: 356px;
    max-width: 356px;
    border-left: 2.5px solid #000000 !important;
    border-right: 2.5px solid #000000 !important;
    box-shadow: 6px 0 8px -4px rgba(0, 0, 0, 0.22);
  }}
  table.mat-tbl thead tr:nth-child(4) th.mat-left:nth-child(1) {{ position: sticky; left: 0px; z-index: 10; min-width: 96px; max-width: 96px; width: 96px; border-left: 2.5px solid #000000 !important; }}
  table.mat-tbl thead tr:nth-child(4) th.mat-left:nth-child(2) {{ position: sticky; left: 96px; z-index: 10; min-width: 240px; max-width: 340px; width: 260px; border-right: 2.5px solid #000000 !important; box-shadow: 6px 0 8px -4px rgba(0, 0, 0, 0.22); }}

  table.mat-tbl td.mat-val {{ text-align: right; font-variant-numeric: tabular-nums; min-width: 86px; }}
  table.mat-tbl .blk-start {{ border-left: 2.5px solid #000000 !important; }}
  table.mat-tbl .blk-end {{ border-right: 2.5px solid #000000 !important; }}
</style>
</head>
<body>
{html_pantalla.split("</style>", 1)[-1] if "</style>" in html_pantalla else html_pantalla}
<script>
(function() {
  const wrap = document.querySelector('.mat-wrap');
  if (!wrap) return;
  const tbl = wrap.querySelector('table.mat-tbl');
  if (!tbl) return;
  function syncSticky() {
    const trs = Array.from(tbl.querySelectorAll('thead tr'));
    let cumTop = 0;
    trs.forEach((tr) => {
      const h = Math.round(tr.getBoundingClientRect().height) || 34;
      tr.querySelectorAll('th').forEach((th) => {
        th.style.top = cumTop + 'px';
      });
      cumTop += h;
    });
    const r4 = trs[3];
    if (r4) {
      const ths = r4.querySelectorAll('th.mat-left');
      if (ths.length >= 2) {
        const w0 = Math.round(ths[0].getBoundingClientRect().width) || 96;
        const w1 = Math.round(ths[1].getBoundingClientRect().width) || 260;
        ths[0].style.left = '0px';
        ths[1].style.left = w0 + 'px';
        trs.slice(0, 3).forEach((tr) => {
          const thL = tr.querySelector('th.mat-left');
          if (thL) {
            thL.style.width = (w0 + w1) + 'px';
            thL.style.minWidth = (w0 + w1) + 'px';
            thL.style.maxWidth = (w0 + w1) + 'px';
          }
        });
        tbl.querySelectorAll('tbody tr').forEach((tr) => {
          const td0 = tr.querySelector('td.mat-sku');
          const td1 = tr.querySelector('td.mat-ing');
          if (td0) td0.style.left = '0px';
          if (td1) td1.style.left = w0 + 'px';
        });
      }
    }
  }
  syncSticky();
  window.addEventListener('resize', syncSticky);
})();
</script>
</body>
</html>"""
        components.html(full_html, height=660, scrolling=False)

    excel_bytes = exportar_excel(df_comp)
    st.download_button(
        label="Descargar Excel (Con diferencia y Total fórmulas)",
        data=excel_bytes,
        file_name=f"cruce_formulas_{fecha_desde}_{fecha_hasta}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
else:
    st.info("Sube ambos archivos Excel para ejecutar el cruce.")
