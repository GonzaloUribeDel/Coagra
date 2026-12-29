# Optimizador de Fórmulas Nutricionales (Streamlit)

- Lectura dinámica sin límite fijo de filas en `Tolerancia nutrientes`, `Máximo grupos` y `Prioridades Plantas` (ignora filas vacías o encabezados repetidos).
- Exclusión mutua por planta en ingredientes críticos (`MAIZ PRODUCCION ALISUR/SEGRA` y `TRIGO-TRITICALE PRODUCCION ALISUR/SEGRA`).
- Divide la fila de planta en `Planta SAP` y `Planta Sugerida` (solo hoja `Última fórmula` en la exportación).
