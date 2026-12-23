# Comparador de Fórmulas (Programa vs SAP)

Aplicación en Streamlit para cruzar las hojas **Fórmulas ALISUR** y **Fórmulas SEGRA**
(versión **Sugerida**) contra el reporte de fórmulas de **SAP** dentro de un rango de fechas.

- En casos sin match (`SOLO_SAP` / `SOLO_SUGERIDA`), la columna existente siempre muestra sus valores (`0.0` si aplica) y la faltante queda vacía.
- En la hoja **Total fórmulas**, la fila superior **Con diferencia** / **Sin diferencia** se combina horizontalmente una por cada fórmula.
- Rango de fechas SAP con **Fecha inicio SAP** y **Fecha fin SAP** inicializadas por defecto en la fecha actual (`date.today()`).
- Corte de lectura de ingredientes en **Suma** (priorizando columna A, con respaldo en columna B y regla de seguridad para no tratar filas de suma/100% como materia prima).
