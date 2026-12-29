# Optimizador de Fórmulas Nutricionales (Streamlit)

- Mantiene la estructura original de filas de `Última fórmula` (sin fila extra para planta): fila 5 con la planta original en SAP y la planta sugerida sobre `Sugerida` (fila 6).
- Lectura dinámica sin límite fijo de filas en `Tolerancia nutrientes`, `Máximo grupos` y `Prioridades Plantas`.
- Exclusión mutua por planta en ingredientes críticos (`MAIZ PRODUCCION ALISUR/SEGRA` y `TRIGO-TRITICALE PRODUCCION ALISUR/SEGRA`).
