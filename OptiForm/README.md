# Optiform · App web

Aplicación web en **Streamlit** para cargar los archivos Excel del programa semanal, ajustar tolerancias, ejecutar la optimización de fórmulas y descargar los resultados.

## Estructura del repositorio

```text
.
├── app.py                   # Interfaz web Streamlit
├── requirements.txt         # Dependencias Python
├── .streamlit/config.toml   # Tema visual y límite de carga (50 MB)
├── .gitignore               # Excluye Excel, PDF, ZIP, entornos y secretos
└── optiform/
    ├── __init__.py          # Exportaciones públicas del paquete
    ├── loaders.py           # Lectura de Excel/SAP (incluye load_formulas_aprobadas)
    ├── engine.py            # Motor de optimización (SciPy / HiGHS)
    ├── report.py            # Generación del Excel de salida
    └── extras.py            # Hojas adicionales, alertas, compras y sensibilidad
```

## Ejecución local

```bash
python -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate
pip install -r requirements.txt
streamlit run app.py
```

## Despliegue en Streamlit Community Cloud

1. Sube este repositorio a GitHub (recomendado: **privado**).
2. En `share.streamlit.io`, selecciona el repositorio, rama `main` y archivo principal `app.py`.
