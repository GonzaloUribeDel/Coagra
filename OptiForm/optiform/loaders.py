"""Lectura de los archivos de entrada tal como se usan hoy (Excel/SAP)."""
import re, datetime, collections
import openpyxl

NUT = ['PC', 'EM', 'FDN', 'EE', 'CT', 'CNE', 'FC', 'MS', 'ALM']
_num = lambda v: v if isinstance(v, (int, float)) and not isinstance(v, bool) else None
PLANTAS_PROPIAS = ('ALISUR', 'SEGRA')
PL_NORM = {'KIMBER': 'KIMBER', 'ALISUR': 'ALISUR', 'SEGRA': 'SEGRA', 'MV': 'MV', 'TRIMMA': 'TRIMMA',
           'HUGASA': 'HUGASA', 'SPRODI': 'SOPRODI'}


def load_formulas(path):
    """Planilla maestra de fórmulas (hoja 'Formulas', formato 03.12).
    Devuelve ingredientes [{sku,name,price}] y fórmulas [{planta,codigo,formula,name,pct[]}]."""
    ws = openpyxl.load_workbook(path, data_only=True)['Formulas']
    ings = []
    for r in range(17, 103):
        sku = ws.cell(r, 2).value
        if sku is None:
            continue
        ings.append(dict(sku=int(sku), name=str(ws.cell(r, 3).value).strip(), price=_num(ws.cell(r, 8).value) or 0.0, row=r))
    rows = [g['row'] for g in ings]
    forms = []
    for c in range(9, ws.max_column + 1):
        pl = ws.cell(13, c).value
        if pl is None:
            continue
        pct = [_num(ws.cell(r, c).value) or 0.0 for r in rows]
        if sum(pct) == 0:
            continue
        forms.append(dict(planta=PL_NORM.get(str(pl).strip().upper(), str(pl).strip().upper()),
                          codigo=ws.cell(14, c).value, formula=ws.cell(11, c).value,
                          name=str(ws.cell(16, c).value or '').strip(), proceso=str(ws.cell(15, c).value or '').strip(),
                          pct=pct, suma=sum(pct)))
    return ings, forms


EQUIV_NOMBRE = {5000129: 'Pellet de Avena', 5000097: 'Torta de Raps', 5000145: 'Cáscara De Soya',
                5000052: 'Fiber', 5000055: 'Afrecho Rosa Mosqueta', 5101088: 'NOTOX'}


def load_nutrients(path, ings, relleno=None):
    """Archivo 'Todos los ingredientes' (nutrientes en texto 'PC: 11,5 | EM: ...').
    Asigna nutrientes a cada ingrediente por código; si no hay dato, usa relleno (MS 95, CT 90, resto 0)."""
    relleno = relleno or {'MS': 95.0, 'CT': 90.0}
    ws = openpyxl.load_workbook(path, data_only=True).active
    nf, bycode = {}, {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row[1] or not row[7]:
            continue
        d = {k: float(v.replace(',', '.')) for k, v in (p.split(': ') for p in str(row[7]).split(' | '))}
        nf[row[1]] = d
        for c in re.findall(r'COD: (\d+)', str(row[8] or '')):
            bycode[int(c)] = row[1]
    for g in ings:
        k = bycode.get(g['sku'])
        if k:
            g['nut'], g['fuente'] = nf[k], f'Archivo ingredientes: {k}'
        elif g['sku'] in EQUIV_NOMBRE and EQUIV_NOMBRE[g['sku']] in nf:
            k = EQUIV_NOMBRE[g['sku']]
            g['nut'], g['fuente'] = nf[k], f'Equivalente por nombre: {k}'
        else:
            g['nut'] = {n: relleno.get(n, 0.0) for n in NUT}
            g['fuente'] = 'Sin dato: relleno'
        g['nut'] = {n: g['nut'].get(n, 0.0) for n in NUT}
    return ings


def load_params(path):
    """Libro de parámetros: tolerancias nutricionales y máximos por planta."""
    ws = openpyxl.load_workbook(path, data_only=True).active
    tol, var, maxf = {}, collections.defaultdict(list), {}
    for r in ws.iter_rows(min_row=1, values_only=True):
        if r[0] in NUT:
            tol[r[0]] = (r[1], r[2])
        if r[0] in PLANTAS_PROPIAS and isinstance(r[1], (int, float)):
            var[r[0]].append(int(r[1])); maxf[(r[0], int(r[1]))] = float(r[3])
    return dict(tol=tol, var=dict(var), maxf=maxf)


GRUPOS_DEFAULT = [
    ('Afrecho de trigo + subproducto de avena', [5000000, 5000038, 5000129], .50),
    ('Maíz', [5000133, 5000134, 5000094], .65), ('Triticale', [5000136, 5000135], .65),
    ('Maíz + triticale', [5000133, 5000134, 5000094, 5000136, 5000135], .65),
    ('Torta de raps', [5000097], .50), ('Afrecho (harina) de soya', [5000105], .50),
    ('Torta de raps + afrecho de soya', [5000097, 5000105], .50), ('Arvejas', [5000006], .25)]
STOCK_COMUN = [5000000, 5000097, 5000105]   # afrechillo, torta de raps, harina de soya


def load_stock(path):
    """Export SAP de stock: libre utilización y valorización por almacén."""
    ws = openpyxl.load_workbook(path, data_only=True).active
    st = {}
    for r in ws.iter_rows(min_row=2, values_only=True):
        if not str(r[4] or '').strip().isdigit():
            continue
        pl = str(r[3]).strip().upper(); sku = int(r[4])
        a = st.setdefault((pl, sku), [0.0, 0.0]); a[0] += r[6] or 0; a[1] += r[10] or 0
    return {k: dict(kg=v[0], precio=(v[1] / v[0] if v[0] > 0 else None)) for k, v in st.items()}


def _norm(h):
    import unicodedata
    h = unicodedata.normalize('NFKD', str(h or '')).encode('ascii', 'ignore').decode().upper()
    return ' '.join(h.replace('\n', ' ').split())


# nombre de encabezado (normalizado, prefijo) -> campo
_CAMPOS = [('FORM', 'form'), ('PLANTA', 'planta'), ('PEDIDO', 'pedido'), ('FECHA ENTREGA', 'fecha'), ('CLIENTE', 'cliente'),
           ('MATERIAL', 'material'), ('PRODUCTO', 'producto'), ('CANTIDAD', 'kg'), ('ENVASE', 'envase'), ('TIPO FORMATO', 'tipo'),
           ('MARGEN CONTABLE', 'margen_inf'), ('PRECIO PEDIDO', 'precio'), ('ZMCV', 'zmcv'), ('COSTO PPP', 'costo_ppp'),
           ('COSTO DE FORMULA', 'cform'), ('COSTO DE COMPRA', 'compra'), ('SERVICIO', 'servicio'), ('FLETE', 'flete'),
           ('ZFL1', 'extra'), ('SACO', 'saco'), ('ZOG1', 'zog')]


def load_program(path):
    """Programa semanal (hoja 'SEM xx'): un pedido por fila. Las columnas se ubican por el nombre del encabezado (fila 2)."""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = next(w for w in wb if w.title.upper().startswith('SEM'))
    col = {}
    for c in range(1, ws.max_column + 1):
        h = _norm(ws.cell(2, c).value)
        for pref, campo in _CAMPOS:
            if campo not in col and (h == pref or h.startswith(pref + ' ') or (pref in ('ZOG1',) and h == 'ZOG1')):
                col[campo] = c; break
    faltan = [c for c in ('form', 'planta', 'material', 'producto', 'kg', 'precio') if c not in col]
    if faltan:
        raise ValueError('No se encontraron las columnas: ' + ', '.join(faltan))
    out = []
    for r in range(3, ws.max_row + 1):
        g = lambda campo: ws.cell(r, col[campo]).value if campo in col else None
        if not g('producto'):
            continue
        try:
            f = datetime.datetime.strptime(str(g('fecha')), '%d.%m.%Y').date()
        except ValueError:
            f = None
        x = dict(form=g('form'), planta=str(g('planta') or '').strip(), pedido=g('pedido'), fecha=f, cliente=g('cliente'),
                 material=g('material'), producto=str(g('producto')).strip().replace('\xa0', ' '), envase=g('envase'), tipo=g('tipo'))
        for k in ('kg', 'margen_inf', 'precio', 'zmcv', 'costo_ppp', 'cform', 'compra', 'servicio', 'flete', 'extra', 'saco', 'zog'):
            x[k] = _num(g(k))
        x['kg'] = x['kg'] or 0
        x['precio_original'] = x['precio']
        out.append(x)
    return out


def load_formulas_aprobadas(path, ings, hoja='FORMULA'):
    """Fórmulas aprobadas en formato CAMBIOS_PROGRAMA (ingredientes en filas desde la 11, una fórmula por columna desde C:
    fila 5 N° fórmula, 7 planta, 8 código SAP, 9 proceso, 10 producto). Tienen prioridad sobre la planilla maestra."""
    ws = openpyxl.load_workbook(path, data_only=True)[hoja]
    idx = {g['sku']: i for i, g in enumerate(ings)}
    forms = []
    for c in range(3, ws.max_column + 1):
        pl, cod = ws.cell(7, c).value, ws.cell(8, c).value
        if pl is None or cod is None:
            continue
        pct = [0.0] * len(ings)
        for r in range(11, ws.max_row + 1):
            s, v = ws.cell(r, 1).value, _num(ws.cell(r, c).value)
            if isinstance(s, int) and v:
                if s not in idx:
                    raise ValueError(f'Ingrediente {s} de la fórmula {cod} no está en la planilla maestra')
                pct[idx[s]] = v
        forms.append(dict(planta=str(pl).strip().upper(), codigo=cod, formula=ws.cell(5, c).value,
                          name=str(ws.cell(10, c).value or '').strip(), proceso=str(ws.cell(9, c).value or ''),
                          pct=pct, suma=sum(pct), aprobada=True))
    return forms


def load_capacity(path):
    """Capacidad por planta, formato y día (kg)."""
    ws = openpyxl.load_workbook(path, data_only=True).active
    cap, cur = {}, None
    for row in ws.iter_rows(min_row=4, values_only=True):
        if row[0]:
            cur = str(row[0]).strip()
        fm = str(row[1] or '').strip()
        if not fm or 'TOTAL' in fm.upper() or (cur and cur.upper().startswith('SUMA')):
            continue
        cap[f'{cur}|{fm}'.replace('MOLIDO- ', 'MOLIDO-')] = [row[i] or 0 for i in range(2, 8)]
    return cap
