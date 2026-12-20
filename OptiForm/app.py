"""App Streamlit: programa semanal de producción y reformulación a mínimo costo.
Ejecutar:  streamlit run app.py
"""
import collections
import copy
import hashlib
import html
import io
import re
import time
from datetime import datetime

import openpyxl
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title='Optiform · Programa semanal de producción',
    page_icon='📊',
    layout='wide',
    initial_sidebar_state='expanded',
)

# Estilos suaves para tarjetas de carga y métricas
st.markdown(
    """
    <style>
    .block-container { padding-top: 1.4rem; padding-bottom: 2.5rem; }
    div[data-testid="stMetric"] {
        background-color: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 10px;
        padding: 0.75rem 1rem;
    }
    .opt-banner {
        background: linear-gradient(90deg, #1E3A5F 0%, #2C6E7A 100%);
        color: #FFFFFF;
        padding: 1.15rem 1.4rem;
        border-radius: 12px;
        margin-bottom: 1rem;
    }
    .opt-banner h1 { margin: 0; font-size: 1.65rem; font-weight: 700; color: #FFFFFF; }
    .opt-banner p { margin: 0.25rem 0 0 0; font-size: 0.92rem; color: #DBEAFE; }
    .file-ok {
        font-size: 0.80rem;
        color: #166534;
        background: #F0FDF4;
        border: 1px solid #BBF7D0;
        border-radius: 6px;
        padding: 0.22rem 0.5rem;
        margin-top: -0.35rem;
        margin-bottom: 0.55rem;
    }
    .file-err {
        font-size: 0.80rem;
        color: #991B1B;
        background: #FEF2F2;
        border: 1px solid #FECACA;
        border-radius: 6px;
        padding: 0.22rem 0.5rem;
        margin-top: -0.35rem;
        margin-bottom: 0.55rem;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# Encabezado principal
st.markdown(
    """
    <div class="opt-banner">
        <h1>Programa semanal de producción · Optiform</h1>
        <p>Carga tus archivos Excel, ajusta tolerancias si lo necesitas, ejecuta la optimización y descarga los resultados.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

# Verificación amigable del paquete local optiform/
try:
    import optiform as of
    from optiform.engine import DIAS
    from optiform.loaders import NUT, STOCK_COMUN, load_formulas_aprobadas
    from optiform.report import linea_capacidad

    _REQUERIDOS = (
        'load_formulas', 'load_nutrients', 'load_params',
        'load_program', 'load_stock', 'load_capacity',
        'Semana', 'excel',
    )
    _faltantes_mod = [n for n in _REQUERIDOS if not hasattr(of, n)]
    if _faltantes_mod:
        raise ImportError('Faltan exportaciones en optiform/__init__.py: ' + ', '.join(_faltantes_mod))
except (ModuleNotFoundError, ImportError, AttributeError) as exc:
    st.error('Falta la carpeta del motor `optiform/` en este repositorio o entorno.')
    st.markdown(
        """
        Para que la aplicación pueda leer los Excel y optimizar fórmulas, copia tu carpeta
        `optiform/` junto a `app.py` con estos archivos:

        - `optiform/__init__.py`
        - `optiform/loaders.py`
        - `optiform/engine.py`
        - `optiform/report.py`

        Luego haz `git push` (si usas GitHub) y reinicia la app en Streamlit Community Cloud.
        """
    )
    st.caption(f'Detalle técnico: `{exc}`')
    st.stop()


# ---------------- Funciones auxiliares
@st.cache_data(show_spinner=False)
def inspeccionar_excel(contenido: bytes):
    """Devuelve (lista_hojas, filas_hoja_1) sin cargar todo el libro en memoria."""
    wb = None
    try:
        wb = openpyxl.load_workbook(io.BytesIO(contenido), read_only=True, data_only=True)
        hojas = list(wb.sheetnames)
        filas = wb[hojas[0]].max_row if hojas else 0
        return hojas, (filas or 0)
    except Exception:
        return None, None
    finally:
        if wb is not None:
            wb.close()


@st.cache_data(show_spinner=False)
def cargar_parametros_cache(contenido: bytes):
    """Lee el Excel de parámetros una sola vez mientras no cambie el archivo."""
    return of.load_params(io.BytesIO(contenido))


def mostrar_estado_archivo(archivo):
    if archivo is None:
        return
    datos = archivo.getvalue()
    kb = len(datos) / 1024
    tam_txt = f'{kb / 1024:.2f} MB' if kb >= 1024 else f'{kb:.0f} KB'
    hojas, filas = inspeccionar_excel(datos)
    if hojas is None:
        st.markdown(
            '<div class="file-err">No se pudo leer este archivo como Excel (.xlsx válido).</div>',
            unsafe_allow_html=True,
        )
        return
    resumen_hojas = ', '.join(hojas[:3]) + (f' (+{len(hojas) - 3})' if len(hojas) > 3 else '')
    filas_txt = f' · ~{filas:,} filas en 1ª hoja' if filas else ''
    st.markdown(
        f'<div class="file-ok">Cargado · {tam_txt} · {len(hojas)} hoja(s): {html.escape(resumen_hojas)}{filas_txt}</div>',
        unsafe_allow_html=True,
    )


def df_a_csv_bytes(dataframe: pd.DataFrame) -> bytes:
    """Exporta DataFrame a CSV UTF-8 con BOM para apertura directa en Excel."""
    return dataframe.to_csv(index=False).encode('utf-8-sig')


def slug_seguro(texto: str) -> str:
    return re.sub(r'[^A-Za-z0-9_-]+', '_', texto).strip('_')[:40] or 'item'


def huella_entradas(archivos, opciones) -> str:
    """Calcula una firma breve para detectar cambios desde la última corrida."""
    h = hashlib.md5()
    for a in archivos:
        if a is None:
            h.update(b'NONE|')
        else:
            h.update(a.name.encode('utf-8', errors='replace'))
            h.update(b':')
            h.update(a.getvalue())
            h.update(b'|')
    h.update(repr(opciones).encode('utf-8'))
    return h.hexdigest()


# ---------------- Paso 1: Carga de archivos Excel en pantalla principal
tiene_resultados = 'sem' in st.session_state

with st.expander('1. Cargar archivos Excel (5 obligatorios · 2 opcionales)', expanded=not tiene_resultados):
    col_sem, col_mae = st.columns(2, gap='large')

    with col_sem:
        st.markdown('**Archivos de la semana**')
        f_prog = st.file_uploader(
            'Programa semanal (SEM xx) *',
            type=['xlsx', 'XLSX'],
            key='u_prog',
            help='Obligatorio. Planilla con los pedidos y kg programados de la semana.',
        )
        mostrar_estado_archivo(f_prog)

        f_stock = st.file_uploader(
            'Stock SAP *',
            type=['xlsx', 'XLSX'],
            key='u_stock',
            help='Obligatorio. Stock disponible por planta desde SAP.',
        )
        mostrar_estado_archivo(f_stock)

        f_cap = st.file_uploader(
            'Capacidad por planta (opcional)',
            type=['xlsx', 'XLSX'],
            key='u_cap',
            help='Opcional. Permite evaluar el uso diario por línea en la pestaña Capacidad.',
        )
        mostrar_estado_archivo(f_cap)

    with col_mae:
        st.markdown('**Maestros**')
        f_form = st.file_uploader(
            'Planilla maestra de fórmulas *',
            type=['xlsx', 'XLSX'],
            key='u_form',
            help='Obligatorio. Composición base de las fórmulas vigentes.',
        )
        mostrar_estado_archivo(f_form)

        f_ing = st.file_uploader(
            'Nutrientes de ingredientes *',
            type=['xlsx', 'XLSX'],
            key='u_ing',
            help='Obligatorio. Matriz nutricional de materias primas.',
        )
        mostrar_estado_archivo(f_ing)

        f_par = st.file_uploader(
            'Parámetros (tolerancias y máximos) *',
            type=['xlsx', 'XLSX'],
            key='u_par',
            help='Obligatorio. Tolerancias nutricionales y límites de inclusión.',
        )
        mostrar_estado_archivo(f_par)

        f_apr = st.file_uploader(
            'Fórmulas aprobadas CAMBIOS (opcional)',
            type=['xlsx', 'XLSX'],
            key='u_apr',
            help='Opcional. Si se carga, tiene prioridad sobre la planilla maestra.',
        )
        mostrar_estado_archivo(f_apr)

obligatorios = [
    ('Programa semanal', f_prog),
    ('Stock SAP', f_stock),
    ('Planilla maestra de fórmulas', f_form),
    ('Nutrientes de ingredientes', f_ing),
    ('Parámetros', f_par),
]
faltan = [nombre for nombre, archivo in obligatorios if archivo is None]
cargados = len(obligatorios) - len(faltan)

# ---------------- Barra lateral: Checklist, opciones y ejecución
with st.sidebar:
    st.header('Estado de archivos')
    st.progress(cargados / len(obligatorios), text=f'{cargados} de {len(obligatorios)} obligatorios listos')
    for nombre, archivo in obligatorios:
        st.caption(f'{"✅" if archivo is not None else "⬜"} {nombre}')
    for nombre, archivo in [('Capacidad (opcional)', f_cap), ('Aprobadas (opcional)', f_apr)]:
        st.caption(f'{"✅" if archivo is not None else "➖"} {nombre}')

    st.divider()
    st.header('Opciones del motor')
    uso_stock = st.slider('Uso máximo del stock', 0.80, 1.00, 0.99, 0.01)
    min_inc = st.number_input('Inclusión mínima si se usa (%)', 0.0, 5.0, 1.0, 0.5) / 100
    calc_sombra = st.checkbox('Calcular valor sombra del stock', value=True)

    correr = st.button(
        'Optimizar programa',
        type='primary',
        use_container_width=True,
        disabled=bool(faltan),
    )

    if tiene_resultados:
        st.caption(
            f'Última corrida: {st.session_state.get("fecha_corrida", "—")} '
            f'({st.session_state.get("tiempo_seg", 0):.1f} s)'
        )
        if st.button('Limpiar resultados', use_container_width=True):
            for clave in ('sem', 'res', 'cap', 'sombra', 'aprob', 'fecha_corrida', 'tiempo_seg', 'huella'):
                st.session_state.pop(clave, None)
            st.rerun()

if faltan:
    st.info('Sube los archivos obligatorios para habilitar **Optimizar programa**. Faltan: ' + ', '.join(faltan) + '.')
    st.stop()

# ---------------- Paso 2: Tolerancias editables
par_bytes = f_par.getvalue()
par_hash = hashlib.md5(par_bytes).hexdigest()[:8]
try:
    params = copy.deepcopy(cargar_parametros_cache(par_bytes))
    params.setdefault('tol', {})
except Exception as exc:
    st.error('No se pudo leer el archivo de **Parámetros**. Verifica que corresponda al formato esperado.')
    st.caption(f'Detalle técnico: `{exc}`')
    st.stop()

with st.expander('2. Tolerancias nutricionales (editables antes de optimizar)', expanded=False):
    tol_df = pd.DataFrame(
        [
            {
                'Nutriente': n,
                'Mínimo': params['tol'].get(n, (None, None))[0],
                'Máximo': params['tol'].get(n, (None, None))[1],
            }
            for n in NUT
        ]
    )
    tol_df['Mínimo'] = pd.to_numeric(tol_df['Mínimo'], errors='coerce')
    tol_df['Máximo'] = pd.to_numeric(tol_df['Máximo'], errors='coerce')
    tol_df = st.data_editor(
        tol_df,
        hide_index=True,
        disabled=['Nutriente'],
        use_container_width=True,
        key=f'tol_{par_hash}',
        column_config={
            'Mínimo': st.column_config.NumberColumn('Mínimo', format='%.2f'),
            'Máximo': st.column_config.NumberColumn('Máximo', format='%.2f'),
        },
    )
    params['tol'] = {
        r.Nutriente: (
            None if pd.isna(r.Mínimo) else float(r.Mínimo),
            None if pd.isna(r.Máximo) else float(r.Máximo),
        )
        for r in tol_df.itertuples()
    }
    st.caption('Verifica las tolerancias vigentes (por ejemplo, el mínimo de cada nutriente) antes de optimizar.')

huella_actual = huella_entradas(
    [f_prog, f_stock, f_cap, f_form, f_ing, f_par, f_apr],
    (uso_stock, min_inc, calc_sombra, tuple(sorted(params['tol'].items()))),
)

# ---------------- Ejecución del motor
if correr:
    t0 = time.perf_counter()
    with st.spinner('Leyendo planillas Excel…'):
        try:
            ings, forms = of.load_formulas(io.BytesIO(f_form.getvalue()))
            of.load_nutrients(io.BytesIO(f_ing.getvalue()), ings)
            if f_apr is not None:
                forms = load_formulas_aprobadas(io.BytesIO(f_apr.getvalue()), ings) + forms
            program = of.load_program(io.BytesIO(f_prog.getvalue()))
            stock = of.load_stock(io.BytesIO(f_stock.getvalue()))
            cap = of.load_capacity(io.BytesIO(f_cap.getvalue())) if f_cap is not None else None
            sem = of.Semana(
                ings,
                forms,
                program,
                stock,
                params,
                min_inclusion=min_inc,
                uso_stock=uso_stock,
            )
        except Exception as exc:
            st.error('Ocurrió un error al leer los archivos Excel. Revisa columnas, hojas y formato de cada planilla.')
            st.caption(f'Detalle técnico: `{exc}`')
            st.stop()

    barra = st.progress(0, text='Optimizando fórmulas…')
    try:
        res = sem.optimizar(
            progreso=lambda i: barra.progress(
                min(0.1 + i * 0.1, 0.9),
                text=f'Optimizando (iteración {i + 1})…',
            )
        )
        sombra = []
        if calc_sombra:
            barra.progress(0.95, text='Calculando valor sombra del stock…')
            sombra = sem.valor_sombra_stock()
    except RuntimeError as exc:
        barra.empty()
        st.error(str(exc))
        st.stop()
    except Exception as exc:
        barra.empty()
        st.error('Error inesperado durante la optimización.')
        st.caption(f'Detalle técnico: `{exc}`')
        st.stop()

    barra.empty()
    st.session_state.update(
        sem=sem,
        res=res,
        cap=cap,
        sombra=sombra,
        aprob=[True] * len(res),
        ed_ver=st.session_state.get('ed_ver', 0) + 1,
        fecha_corrida=datetime.now().strftime('%d-%m-%Y %H:%M'),
        tiempo_seg=time.perf_counter() - t0,
        huella=huella_actual,
    )
    st.rerun()

if 'sem' not in st.session_state:
    st.info('Todos los archivos obligatorios están listos. Revisa las opciones en la barra lateral y presiona **Optimizar programa**.')
    st.stop()

if st.session_state.get('huella') and st.session_state['huella'] != huella_actual:
    st.warning(
        'Los archivos, tolerancias u opciones cambiaron desde la última corrida. '
        'Presiona **Optimizar programa** para recalcular con los datos actuales.'
    )

# ---------------- Resultados y descargas
sem, res, cap, sombra = (st.session_state[k] for k in ('sem', 'res', 'cap', 'sombra'))
df = pd.DataFrame(res)

if df.empty:
    st.warning('La optimización no devolvió fórmulas para mostrar.')
    st.stop()

st.subheader('3. Resultados y descarga')

con_p = df[df.precio.notna()]
w = con_p.kg * con_p.precio
k1, k2, k3, k4 = st.columns(4)
k1.metric('Kg reformulados', f'{df.kg.sum():,.0f}')
if not con_p.empty and w.sum() > 0:
    k2.metric(
        'Margen ponderado',
        f'{(con_p.margen_sugerido * w).sum() / w.sum():.1%}',
        f'{((con_p.margen_sugerido - con_p.margen_actual) * w).sum() / w.sum() * 100:+.1f} pts',
    )
else:
    k2.metric('Margen ponderado', '—')
k3.metric('Ahorro semana', f'${df.ahorro_semana.sum():,.0f}')
if not con_p.empty:
    bajo_5_sug = int((con_p.margen_sugerido < 0.05).sum())
    bajo_5_act = int((con_p.margen_actual < 0.05).sum())
    k4.metric('Fórmulas bajo 5%', bajo_5_sug, f'{bajo_5_sug - bajo_5_act}', delta_color='inverse')
else:
    k4.metric('Fórmulas bajo 5%', '—')

t1, t2, t3, t4, t5 = st.tabs(
    ['Resumen y aprobación', 'Detalle de fórmula', 'Stock', 'Capacidad', 'Pedidos']
)

with t1:
    cols_res = [
        'planta', 'codigo', 'formula', 'producto', 'kg', 'precio',
        'costo_actual', 'costo_sugerido', 'ahorro_kg',
        'margen_actual', 'margen_sugerido', 'ahorro_semana', 'cumple', 'notas',
    ]
    vista = df[cols_res].copy()
    aprob_prev = st.session_state.get('aprob', [])
    if len(aprob_prev) != len(vista):
        aprob_prev = [True] * len(vista)

    b_col1, b_col2, b_col3 = st.columns([1.2, 1.4, 4.4])
    if b_col1.button('Aprobar todas', use_container_width=True):
        st.session_state['aprob'] = [True] * len(vista)
        st.session_state['ed_ver'] = st.session_state.get('ed_ver', 0) + 1
        st.rerun()
    if b_col2.button('Desmarcar todas', use_container_width=True):
        st.session_state['aprob'] = [False] * len(vista)
        st.session_state['ed_ver'] = st.session_state.get('ed_ver', 0) + 1
        st.rerun()
    b_col3.caption(f'**{sum(aprob_prev)} de {len(vista)}** fórmulas marcadas como aprobadas para el Excel final.')

    vista.insert(0, 'Aprobar', aprob_prev)
    ed = st.data_editor(
        vista,
        key=f"editor_aprob_{st.session_state.get('ed_ver', 0)}",
        hide_index=True,
        use_container_width=True,
        height=490,
        disabled=[c for c in vista.columns if c != 'Aprobar'],
        column_config={
            'margen_actual': st.column_config.NumberColumn('Margen actual', format='percent'),
            'margen_sugerido': st.column_config.NumberColumn('Margen sugerido', format='percent'),
            'kg': st.column_config.NumberColumn('Kg', format='%d'),
            'precio': st.column_config.NumberColumn('Precio', format='%.0f'),
            'costo_actual': st.column_config.NumberColumn('Costo actual', format='%.1f'),
            'costo_sugerido': st.column_config.NumberColumn('Costo sugerido', format='%.1f'),
            'ahorro_kg': st.column_config.NumberColumn('Ahorro $/kg', format='%.1f'),
            'ahorro_semana': st.column_config.NumberColumn('Ahorro semana', format='$%d'),
        },
    )
    st.session_state['aprob'] = list(ed['Aprobar'])
    st.caption(
        'Semáforo: margen sugerido bajo 5% requiere revisar precio. '
        'Desmarca "Aprobar" para mantener la fórmula vigente en el Excel descargado.'
    )

    d_col1, d_col2 = st.columns([2, 2])
    try:
        xls = of.excel(sem, cap, sombra, aprobadas=st.session_state['aprob'])
        d_col1.download_button(
            'Descargar propuesta (Excel)',
            data=xls,
            file_name='propuesta_programa_semanal.xlsx',
            mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            type='primary',
            use_container_width=True,
        )
    except Exception as exc:
        d_col1.error(f'No se pudo generar el Excel de salida: {exc}')

    d_col2.download_button(
        'Descargar resumen (CSV)',
        data=df_a_csv_bytes(ed),
        file_name='resumen_optimizacion.csv',
        mime='text/csv',
        use_container_width=True,
    )

with t2:
    if not sem.blocks:
        st.info('No hay detalle de fórmulas disponible.')
    else:
        i = st.selectbox(
            'Producto',
            range(len(sem.blocks)),
            format_func=lambda idx_b: f"{sem.blocks[idx_b]['pl']} · {sem.blocks[idx_b]['it']['producto']}",
        )
        b = sem.blocks[i]
        filas = [
            dict(
                SKU=g['sku'],
                Ingrediente=g['name'],
                Rol='Variable' if g['sku'] in b['V'] else 'Fijo',
                Precio=float(sem.price[b['pl']][j]),
                Actual=b['x0'][j] * 100,
                Sugerido=b['x1'][j] * 100,
                Cambio=(b['x1'][j] - b['x0'][j]) * 100,
            )
            for j, g in enumerate(sem.ings)
            if b['x0'][j] or b['x1'][j]
        ]
        df_det = pd.DataFrame(filas)
        c1, c2 = st.columns([3, 2])
        if df_det.empty:
            c1.info('No hay ingredientes con inclusión distinta de cero para esta fórmula.')
        else:
            c1.dataframe(
                df_det.style.format(
                    {'Precio': '{:,.1f}', 'Actual': '{:.1f}%', 'Sugerido': '{:.1f}%', 'Cambio': '{:+.1f}'}
                ).map(
                    lambda v: 'background-color:#FCE4EC' if isinstance(v, float) and abs(v) > 1e-6 else '',
                    subset=['Cambio'],
                ),
                hide_index=True,
                use_container_width=True,
            )
            c1.download_button(
                'Descargar detalle de fórmula (CSV)',
                data=df_a_csv_bytes(df_det),
                file_name=f"detalle_{slug_seguro(str(b['it']['producto']))}.csv",
                mime='text/csv',
            )

        nut = pd.DataFrame({'Actual': b['n0'], 'Sugerido': b['n1']}, index=NUT)
        nut['Mín'] = [
            b['n0'][j] + sem.params['tol'][n][0]
            if sem.params['tol'].get(n, (None,))[0] is not None
            else None
            for j, n in enumerate(NUT)
        ]
        nut['Máx'] = [
            b['n0'][j] + sem.params['tol'][n][1]
            if sem.params['tol'].get(n, (None, None))[1] is not None
            else None
            for j, n in enumerate(NUT)
        ]
        c2.dataframe(nut.style.format('{:.2f}', na_rep='—'), use_container_width=True)
        c2.metric('Costo fórmula', f"${b['cost1']:,.1f}/kg", f"{b['cost1'] - b['cost0']:+.1f}", delta_color='inverse')

with t3:
    u0, u1 = sem.uso_ingredientes()
    filas_st = [
        dict(
            Planta=pl,
            SKU=s,
            Ingrediente=sem.ings[sem.idx[s]]['name'],
            Stock=sem.stock[pl].get(s, 0),
            Uso_actual=u0[(pl, s)],
            Uso_sugerido=u1[(pl, s)],
        )
        for (pl, s) in sorted(set(u0) | set(u1))
        if u0[(pl, s)] > 0.5 or u1[(pl, s)] > 0.5
    ]
    if not filas_st:
        st.info('No hay consumos registrados en esta corrida.')
    else:
        sd = pd.DataFrame(filas_st)
        sd['Saldo'] = sd.Stock - sd.Uso_sugerido
        sd['Estado'] = [
            ('Traspaso (stock común)' if s in STOCK_COMUN else 'FALTA') if v < 0 else 'OK'
            for s, v in zip(sd.SKU, sd.Saldo)
        ]
        st.dataframe(
            sd.style.format(
                {c: '{:,.0f}' for c in ('Stock', 'Uso_actual', 'Uso_sugerido', 'Saldo')}
            ).map(
                lambda v: 'color:#C00000;font-weight:bold' if v == 'FALTA' else '',
                subset=['Estado'],
            ),
            hide_index=True,
            use_container_width=True,
            height=460,
        )
        st.download_button(
            'Descargar stock (CSV)',
            data=df_a_csv_bytes(sd),
            file_name='uso_stock.csv',
            mime='text/csv',
        )

    if sombra:
        st.subheader('Stock limitante (valor sombra)')
        df_sombra = pd.DataFrame(sombra)
        if {'precio', 'ahorro_por_kg'}.issubset(df_sombra.columns):
            df_sombra = df_sombra.assign(compra_hasta=lambda d: d.precio + d.ahorro_por_kg)
            st.dataframe(
                df_sombra.style.format(
                    {'precio': '{:,.0f}', 'ahorro_por_kg': '{:,.0f}', 'compra_hasta': '{:,.0f}'}
                ),
                hide_index=True,
                use_container_width=True,
            )
        else:
            st.dataframe(df_sombra, hide_index=True, use_container_width=True)

with t4:
    if not cap:
        st.info('Sube el archivo opcional de capacidad por planta para ver esta vista.')
    else:
        prog = collections.defaultdict(float)
        for x in sem.program:
            if x['kg'] > 0 and x['fecha']:
                prog[(linea_capacidad(x), DIAS[x['fecha'].weekday()])] += x['kg']
        filas_cap = []
        for linea, vals in cap.items():
            for d, cpd in zip(DIAS[:6], vals):
                p = prog.get((linea, d), 0)
                filas_cap.append(
                    dict(
                        Línea=linea,
                        Día=d,
                        Capacidad=cpd,
                        Programado=p,
                        Uso=(p / cpd if cpd else (None if not p else float('inf'))),
                    )
                )
        cd = pd.DataFrame(filas_cap)
        if cd.empty:
            st.info('El archivo de capacidad no contiene líneas para mostrar.')
        else:
            piv = cd.pivot(index='Línea', columns='Día', values='Uso')
            dias_ord = [d for d in DIAS[:6] if d in piv.columns]
            piv = piv[dias_ord]
            st.dataframe(
                piv.style.format(
                    lambda v: '—' if pd.isna(v) else ('sin cap.' if v == float('inf') else f'{v:.0%}')
                ).map(
                    lambda v: 'background-color:#F8CBAD;color:#C00000' if isinstance(v, float) and v > 1 else ''
                ),
                use_container_width=True,
            )
            st.caption('Uso = kg programados / capacidad del día. En rojo: sobre capacidad.')
            st.download_button(
                'Descargar capacidad (CSV)',
                data=df_a_csv_bytes(cd),
                file_name='uso_capacidad.csv',
                mime='text/csv',
            )

with t5:
    filas_ped = [
        {k: x[k] for k in ('fecha', 'planta', 'pedido', 'cliente', 'producto', 'kg', 'precio', 'margen_inf', 'nota')}
        for x in sem.program
        if x['kg'] > 0
    ]
    if not filas_ped:
        st.info('No hay pedidos con kg > 0 en el programa cargado.')
    else:
        pdf = pd.DataFrame(filas_ped)
        st.dataframe(
            pdf,
            hide_index=True,
            use_container_width=True,
            height=490,
            column_config={'margen_inf': st.column_config.NumberColumn('Margen informado', format='percent')},
        )
        st.download_button(
            'Descargar pedidos (CSV)',
            data=df_a_csv_bytes(pdf),
            file_name='pedidos_programa.csv',
            mime='text/csv',
        )
