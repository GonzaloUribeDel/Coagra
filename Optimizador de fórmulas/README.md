# Optimizador de Fórmulas Nutricionales (Streamlit)

Carpeta lista para ejecutar la aplicación y revisar el resultado generado.

## Contenido
- `app.py`: Aplicación Streamlit que recibe los 3 Excel (`Últimas fórmulas al 27-12-2026_v6.xlsx`, `Restricciones.xlsx`, `Maestra macronutrientes.xlsx`), optimiza las fórmulas variables, muestra métricas/tabla/gráfico y permite descargar el Excel resultante.
- `Formulas_Optimizadas_27-12-2026-final-v10.xlsx`: Excel optimizado de referencia (sin pestañas de precio sombra ni sensibilidad).
- `requirements.txt`: Dependencias necesarias.

## Ejecución
```bash
pip install -r requirements.txt
streamlit run app.py
```
