from __future__ import annotations

from datetime import date
from io import BytesIO
from typing import Any

import openpyxl
from openpyxl.styles import Font, PatternFill
import pandas as pd
import streamlit as st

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
    # En las hojas Fórmulas ALISUR / SEGRA los porcentajes vienen en decimal (0.392 -> 39.2)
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

        # Detectar última fila de ingredientes (antes de 'Suma' o filas sin SKU)
        sku_rows: list[tuple[int, str, str]] = []
        for r in range(10, ws.max_row + 1):
            ing = str(grid.get((r, 2)) or "").strip()
            if ing.lower().startswith("suma") or ing.lower().startswith("costo "):
                break
            sku = _norm_cod(grid.get((r, 1)))
            if sku.isdigit():
                sku_rows.append((r, sku, ing))

        # Recorrer columnas desde D (col 4) buscando las que dicen 'Sugerida' en fila 8
        for col in range(4, ws.max_column + 1):
            version = str(grid.get((8, col)) or "").strip().lower()
            if version != "sugerida":
                continue

            num_formula = str(grid.get((4, col)) or "").strip()
            cod_sap = _norm_cod(grid.get((5, col)))
            producto = str(grid.get((6, col)) or "").strip()
            if not cod_sap:
                continue

            suma_col = 0.0
            for r, sku, ing in sku_rows:
                pct = _to_pct_100(grid.get((r, col)))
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
        df_prog = (
            df_prog.groupby(
                ["Planta", "Codigo_SAP", "SKU"], as_index=False
            ).agg(
                N_Formula=("N_Formula", "first"),
                Producto=("Producto", "first"),
                Ingrediente=("Ingrediente", "first"),
                Pct_Sugerida=("Pct_Sugerida", "sum"),
            )
        )
        df_prog["Pct_Sugerida"] = df_prog["Pct_Sugerida"].round(2)

    return df_prog, alertas_100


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

    # Tomar la última fecha de fórmula dentro del rango por Planta y Producto terminado
    max_fechas = (
        df_sap.groupby(["Planta", "Codigo_SAP"])["Fecha_dt"].transform("max")
    )
    df_sap = df_sap[df_sap["Fecha_dt"] == max_fechas].copy()

    # Si hubiera más de un N° de fórmula en esa fecha, conservar el mayor
    if "Número de fórmula" in df_sap.columns:
        num_f = pd.to_numeric(df_sap["Número de fórmula"], errors="coerce")
        max_f = num_f.groupby([df_sap["Planta"], df_sap["Codigo_SAP"]]).transform("max")
        df_sap = df_sap[(num_f == max_f) | (max_f.isna())].copy()

    df_sap = df_sap.groupby(["Planta", "Codigo_SAP", "SKU"], as_index=False).agg(
        Producto_SAP=("Texto breve de material", "first"),
        Pct_SAP=("Pct_SAP", "sum"),
    )
    df_sap["Pct_SAP"] = df_sap["Pct_SAP"].round(2)
    return df_sap


def comparar_formulas(df_prog: pd.DataFrame, df_sap: pd.DataFrame) -> pd.DataFrame:
    claves = ["Planta", "Codigo_SAP", "SKU"]
    merged = pd.merge(df_prog, df_sap, on=claves, how="outer")

    merged["Planta"] = merged["Planta"].fillna("")
    merged["Codigo_SAP"] = merged["Codigo_SAP"].fillna("")
    merged["SKU"] = merged["SKU"].fillna("")
    merged["Pct_SAP"] = merged["Pct_SAP"].fillna(0.0).round(2)
    merged["Pct_Sugerida"] = merged["Pct_Sugerida"].fillna(0.0).round(2)
    merged["Diferencia_pts"] = (merged["Pct_Sugerida"] - merged["Pct_SAP"]).round(2)

    # Marcar fórmula completa como diferente si cualquier SKU difiere o falta en algún lado
    sku_distinto = merged["Diferencia_pts"].abs() > TOLERANCIA_PCT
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


def construir_formato_pantalla(df_comp: pd.DataFrame) -> pd.DataFrame:
    """Formato ancho inspirado en el primer documento: fila 8 'SAP' - 'Sugerida'."""
    df_dif = df_comp[df_comp["Formula_Diferente"]].copy()
    if df_dif.empty:
        return pd.DataFrame()

    formulas = (
        df_dif[["Planta", "Codigo_SAP", "N_Formula", "Producto", "Producto_SAP"]]
        .drop_duplicates(subset=["Planta", "Codigo_SAP"])
        .sort_values(["Planta", "Codigo_SAP"])
    )

    skus = (
        df_dif[["SKU", "Ingrediente"]]
        .drop_duplicates(subset=["SKU"])
        .sort_values("SKU")
    )

    lookup = {
        (r.Planta, r.Codigo_SAP, r.SKU): (r.Pct_SAP, r.Pct_Sugerida)
        for r in df_dif.itertuples(index=False)
    }

    # MultiIndex de columnas similar a la estructura del programa
    cols: list[tuple[str, str, str, str]] = [
        ("", "", "SKU", ""),
        ("", "", "Ingrediente", ""),
    ]
    keys_orden: list[tuple[str, str]] = []
    for f in formulas.itertuples(index=False):
        label = f"{f.Planta} | {f.Codigo_SAP} | F:{f.N_Formula or '-'}"
        prod = f.Producto or f.Producto_SAP or ""
        cols.append((label, prod, "SAP", "SAP"))
        cols.append((label, prod, "Sugerida", "Sugerida"))
        keys_orden.append((f.Planta, f.Codigo_SAP))

    rows_out: list[list[Any]] = []
    for s in skus.itertuples(index=False):
        row: list[Any] = [s.SKU, s.Ingrediente]
        for planta, cod_sap in keys_orden:
            pct_sap, pct_sug = lookup.get((planta, cod_sap, s.SKU), (0.0, 0.0))
            row.extend([pct_sap, pct_sug])
        rows_out.append(row)

    multi_cols = pd.MultiIndex.from_tuples(
        [(c[0], c[1], c[2]) for c in cols],
        names=["Formula", "Producto", "Version"],
    )
    return pd.DataFrame(rows_out, columns=multi_cols)


def exportar_excel(df_comp: pd.DataFrame) -> bytes:
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_comp.to_excel(writer, sheet_name="Todas_las_formulas", index=False)

        resumen = (
            df_comp.groupby(["Planta", "Codigo_SAP", "Estado_Formula"], as_index=False)
            .agg(
                N_Formula=("N_Formula", "first"),
                Producto=("Producto", "first"),
                Suma_SAP_Pct=("Pct_SAP", "sum"),
                Suma_Sugerida_Pct=("Pct_Sugerida", "sum"),
                Max_Dif_Abs=("Diferencia_pts", lambda s: round(s.abs().max(), 2)),
            )
        )
        resumen.to_excel(writer, sheet_name="Resumen_formulas", index=False)

        ws = writer.sheets["Todas_las_formulas"]
        fill_dif = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
        font_dif = Font(color="9C0006", bold=True)
        estado_col = list(df_comp.columns).index("Estado_Formula") + 1

        for row_idx in range(2, ws.max_row + 1):
            if ws.cell(row_idx, estado_col).value == "DIFERENTE":
                for col_idx in range(1, ws.max_column + 1):
                    ws.cell(row_idx, col_idx).fill = fill_dif
                ws.cell(row_idx, estado_col).font = font_dif

    buf.seek(0)
    return buf.getvalue()


st.title("Cruce de Fórmulas: Programa (ALISUR / SEGRA) vs SAP")

col1, col2 = st.columns(2)
with col1:
    archivo_prog = st.file_uploader(
        "1. Programa (con hojas 'Fórmulas ALISUR' y 'Fórmulas SEGRA')",
        type=["xlsx", "xls"],
    )
with col2:
    archivo_sap = st.file_uploader(
        "2. Reporte SAP (con 'Producto terminado', 'Materia prima', 'Porcentaje', 'Fecha')",
        type=["xlsx", "xls"],
    )

hoy = date.today()
rango_fechas = st.date_input(
    "Rango de fechas SAP (si no eliges o dejas un día, se usa la fecha seleccionada)",
    value=(hoy, hoy),
)

if isinstance(rango_fechas, tuple) and len(rango_fechas) == 2:
    fecha_desde, fecha_hasta = rango_fechas
elif isinstance(rango_fechas, tuple) and len(rango_fechas) == 1:
    fecha_desde = fecha_hasta = rango_fechas[0]
else:
    fecha_desde = fecha_hasta = rango_fechas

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

    st.subheader("Diferencias (formato Programa · SAP vs Sugerida)")
    df_pantalla = construir_formato_pantalla(df_comp)
    if df_pantalla.empty:
        st.success("No se encontraron diferencias entre las fórmulas del programa y SAP.")
    else:
        st.dataframe(df_pantalla, use_container_width=True)

    excel_bytes = exportar_excel(df_comp)
    st.download_button(
        label="Descargar Excel (todas las fórmulas marcando diferencias)",
        data=excel_bytes,
        file_name=f"cruce_formulas_{fecha_desde}_{fecha_hasta}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
else:
    st.info("Sube ambos archivos Excel para ejecutar el cruce.")
