# FormulaChecker

Aplicación en Streamlit para comparar las sugerencias de cambio de fórmulas entregadas por **NutrimMix** (hojas **Fórmulas ALISUR** y **Fórmulas SEGRA**, versión **Sugerida**) contra lo ingresado a **SAP** (**Transacción ZNA017**) dentro de un rango de fechas.

- Columnas fijas enmarcadas con bordes negros opacos (`background-clip: padding-box`, `box-shadow` y fondos sólidos `#F8FAFC` / `#FFFFFF`) para evitar que se trasluzcan las columnas detrás al desplazar horizontalmente.
- Cabecera izquierda apilada de arriba a abajo en filas distintas (`N° fórmula / Material`, `Detalle`, `Planta` y luego `Planta` / `SKU`).
- Limpieza de `nan` en cabeceras: reemplaza valores vacíos/NaN del nombre de material con `Texto breve de material` (y respaldo cruzado entre SAP y Programa).
- Relleno de ingredientes (`SKU` / `Ingrediente`): si falta el nombre del ingrediente, toma el segundo `Texto breve de material` (`Texto breve de material.1`) del reporte SAP.
- En pantalla: tabla con cabecera unida y fija, línea negra vertical continua de arriba a abajo entre cada material, y porcentajes con **1 decimal**.
- En Excel: cuadrícula de celdas visible (`#CBD5E1`), línea negra vertical continua entre materiales, columnas del cuerpo en blanco en **Total fórmulas**, y dos hojas (**Con diferencia** y **Total fórmulas**).
