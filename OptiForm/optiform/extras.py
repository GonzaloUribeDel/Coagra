"""Análisis adicionales: rangos de precio (valor sombra), compras de MP, sensibilización de precios y terceros."""
import collections
import numpy as np
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import ScatterChart, Reference, Series
from .loaders import PLANTAS_PROPIAS, STOCK_COMUN

F = 'Arial'
HF = Font(name=F, bold=True, color='FFFFFF', size=10); HDR = PatternFill('solid', fgColor='1F4E78')
NR = Font(name=F, size=10); B = Font(name=F, size=10, bold=True); INP = Font(name=F, size=10, color='0000FF')
GRN = Font(name=F, size=10, color='008000'); IT = Font(name=F, size=9, italic=True); RED = Font(name=F, size=10, bold=True, color='C00000')
YEL = PatternFill('solid', fgColor='FFFF00'); OKF = PatternFill('solid', fgColor='E2EFDA')


def _hdr(ws, r, vals, h=None, c0=1):
    for i, v in enumerate(vals):
        c = ws.cell(r, c0 + i, v); c.font = HF; c.fill = HDR
        c.alignment = Alignment(wrap_text=True, horizontal='center', vertical='center')
    if h: ws.row_dimensions[r].height = h


def _w(ws, ws_):
    for i, w in enumerate(ws_, 1): ws.column_dimensions[L(i)].width = w


# ---------------- rangos de precio por ingrediente
def _uso(sem, sol, pl, s):
    u = 0.0
    for b in sem.blocks:
        if (pl == 'AMBAS' or b['pl'] == pl) and s in b['V']:
            u += sol.x[b['off'] + b['V'].index(s)] * b['it']['kg']
    return u


def rangos_precio(sem, iters=8, curvas_de=None, progreso=None):
    base, _ = sem._resolver()
    claves = [('AMBAS', s) for s in STOCK_COMUN] + [(pl, s) for pl in PLANTAS_PROPIAS for s in sem.params['var'].get(pl, []) if s not in STOCK_COMUN]

    def correr(pl, s, p):
        over = {(q, s): p for q in PLANTAS_PROPIAS} if pl == 'AMBAS' else {(pl, s): p}
        sol, _ = sem._resolver(pr_over=over)
        return (sol, _uso(sem, sol, pl, s)) if sol is not None else (None, 0.0)

    def bis(f, lo, hi):
        for _ in range(iters):
            m = (lo + hi) / 2
            if f(m): lo = m
            else: hi = m
        return lo
    out = []
    for n, (pl, s) in enumerate(claves):
        if progreso: progreso(n / len(claves))
        p0 = float(sem.price['ALISUR' if pl == 'AMBAS' else pl][sem.idx[s]])
        ub = _uso(sem, base, pl, s)
        maxu = sum(b['u'][b['V'].index(s)] * b['it']['kg'] for b in sem.blocks if (pl == 'AMBAS' or b['pl'] == pl) and s in b['V'])
        if maxu == 0: continue
        u = lambda p: correr(pl, s, p)[1]
        r = dict(planta=pl, sku=s, ingrediente=sem.ings[sem.idx[s]]['name'], precio=p0, uso=ub, uso_max=maxu)
        if ub > 50:
            r['hold'] = None if u(p0 * 3) >= ub * 0.99 else bis(lambda p: u(p) >= ub * 0.99, p0, p0 * 3)
            r['half'] = None if u(p0 * 3) >= ub * 0.5 else bis(lambda p: u(p) >= ub * 0.5, p0, p0 * 3)
        if ub < maxu - 50:
            r['entry'] = None if u(p0 * 0.3) <= ub + 50 else bis(lambda p: u(p) > ub + 50, p0 * 0.3, p0)
        out.append(r)
    curvas = []
    for pl, s in (curvas_de or []):
        p0 = float(sem.price['ALISUR' if pl == 'AMBAS' else pl][sem.idx[s]])
        for p in np.arange(round(p0 * 0.75 / 5) * 5, round(p0 * 1.3 / 5) * 5 + 1, 5):
            sol, us = correr(pl, s, float(p))
            curvas.append(dict(planta=pl, sku=s, ingrediente=sem.ings[sem.idx[s]]['name'], precio=float(p), uso=us, costo=sol.fun if sol is not None else None))
    return out, curvas


def hoja_valor_sombra(wb, rangos, sombra_stock, curvas, pos=None):
    ws = wb.create_sheet('Valor sombra', pos)
    ws['A1'] = 'Rangos de precio por ingrediente (re-optimizando todo el programa)'; ws['A1'].font = Font(name=F, bold=True, size=12)
    _hdr(ws, 3, ['Planta', 'SKU', 'Ingrediente', 'Precio actual ($/kg)', 'Uso sugerido (kg)', 'Precio máx. sin cambiar el uso ($/kg)',
                 'Holgura ($/kg)', 'Precio de quiebre: uso cae a la mitad ($/kg)', 'Precio de entrada: se usaría más ($/kg)', 'Valor sombra del stock ($/kg adicional)', 'Lectura'], h=60)
    sh = {(x['plantas'] if '+' not in x['plantas'] else 'AMBAS', x['sku']): x['ahorro_por_kg'] for x in (sombra_stock or [])}
    r = 4
    for x in rangos:
        hold, half, en = x.get('hold'), x.get('half'), x.get('entry'); used = x['uso'] > 50
        v = sh.get((x['planta'], x['sku']), 0.0)
        vals = [x['planta'], x['sku'], x['ingrediente'], x['precio'], x['uso'], (hold if hold else 'No se alcanza') if used else '', None,
                (half if half else 'No se alcanza') if used else '', en if en else ('Uso al máximo' if x['uso'] >= x['uso_max'] - 50 else 'No entra'), v]
        for j, val in enumerate(vals, 1): ws.cell(r, j, val).font = NR
        ws.cell(r, 7, f'=IF(ISNUMBER(F{r}),F{r}-D{r},"")')
        for j, f in ((4, '#,##0.0'), (5, '#,##0'), (6, '#,##0.0'), (7, '+#,##0.0'), (8, '#,##0.0'), (9, '#,##0.0'), (10, '#,##0.0;-#,##0.0;-')):
            ws.cell(r, j).number_format = f
        if not used: t = 'No se usa.' + (f' Entraría bajo ${en:,.0f}/kg.' if en else '')
        else:
            t = f'La fórmula sugerida no cambia hasta ${hold:,.0f}/kg' if hold else 'Se usa aun a 3 veces el precio'
            if half: t += f'; sobre ${half:,.0f}/kg se pierde más de la mitad de su uso'
            t += '.'
            if hold and hold > 1.3 * x['precio']: t += ' Techo alto: es necesario para los nutrientes, no conviene pagarlo.'
        if v > 0.5: t += f' STOCK LIMITANTE: cada kg adicional ahorra ${v:,.0f}; conviene comprar hasta ~${x["precio"] + v:,.0f}/kg.'
        c = ws.cell(r, 11, t); c.font = Font(name=F, size=9); c.alignment = Alignment(wrap_text=True, vertical='top'); r += 1
    _w(ws, [8, 9, 34, 10, 12, 13, 10, 13, 13, 12, 70]); ws.freeze_panes = 'D4'
    if curvas:
        wc = wb.create_sheet('Curvas precio-uso', (pos + 1) if pos is not None else None)
        _hdr(wc, 1, ['Planta', 'Ingrediente', 'Precio ($/kg)', 'Uso en el programa (kg)', 'Costo fórmula total del programa ($)'])
        filas = collections.OrderedDict()
        for i, c in enumerate(curvas, 2):
            for j, v in enumerate([c['planta'], c['ingrediente'], c['precio'], round(c['uso']), round(c['costo'] or 0)], 1):
                x = wc.cell(i, j, v); x.font = NR
                if j >= 3: x.number_format = '#,##0'
            filas.setdefault((c['planta'], c['ingrediente']), []).append(i)
        _w(wc, [8, 36, 10, 14, 18]); wc.freeze_panes = 'A2'
        for n, ((pl, nm), rr) in enumerate(list(filas.items())[:4]):
            ch = ScatterChart(); ch.title = f'{nm.title()} ({pl}): uso según precio'; ch.style = 13
            ch.x_axis.title = 'Precio ($/kg)'; ch.y_axis.title = 'Uso (kg)'
            se = Series(Reference(wc, min_col=4, min_row=rr[0], max_row=rr[-1]), Reference(wc, min_col=3, min_row=rr[0], max_row=rr[-1]), title=nm)
            se.marker.symbol = 'circle'; ch.series.append(se)
            ch.roundedCorners = False; ch.legend = None; ch.title.overlay = False
            ch.x_axis.title.overlay = False; ch.y_axis.title.overlay = False; ch.x_axis.delete = False; ch.y_axis.delete = False
            ch.x_axis.scaling.min = float(wc.cell(rr[0], 3).value); ch.height = 8; ch.width = 17
            wc.add_chart(ch, f'G{2 + n * 18}')


# ---------------- compras de MP y stock de resguardo
def hoja_compras(wb, sem, pos=None, dias_default=30):
    ws = wb.create_sheet('Compras MP y resguardo', pos)
    ws['A1'] = 'Requerimiento de compras de materias primas y stock de resguardo'; ws['A1'].font = Font(name=F, bold=True, size=12)
    lab = [('Base de consumo', 'Sugerido', 'Actual = fórmulas del programa; Sugerido = fórmulas mejoradas'),
           ('Días de resguardo', dias_default, 'Días corridos de producción que debe cubrir el stock'),
           ('Días por semana del programa', 7, 'El consumo semanal se divide por este valor para obtener el consumo diario')]
    for i, (a, v, n) in enumerate(lab, 3):
        ws.cell(i, 1, a).font = B; c = ws.cell(i, 2, v); c.font = INP; c.fill = YEL; ws.cell(i, 3, n).font = IT
    dv = DataValidation(type='list', formula1='"Actual,Sugerido"'); ws.add_data_validation(dv); dv.add('B3')
    H = ['Planta', 'SKU', 'Ingrediente', 'Rol', 'Precio ($/kg)', 'Stock 18.12 (kg)', 'Consumo semana actual (kg)', 'Consumo semana sugerido (kg)',
         'Consumo semana base (kg)', 'Consumo diario (kg)', 'Cobertura actual (días)', 'Stock crítico (kg)', 'Compra para la semana (kg)',
         'Compra para el resguardo (kg)', 'Valor compra resguardo ($)', 'Prioridad']
    _hdr(ws, 7, H, h=48)
    u0, u1 = sem.uso_ingredientes()
    keys = [(pl, s) for pl in PLANTAS_PROPIAS if pl in getattr(sem, '_layout', {}) for s in sem._layout[pl]['skus']]
    ws.cell(7, 17, 'Stock final semana (kg)').font = HF; ws.cell(7, 17).fill = HDR; ws.cell(7, 17).alignment = Alignment(wrap_text=True, horizontal='center')
    r = 8; filas = []
    for pl, s in keys:
        filas.append((pl, s, r, u1[(pl, s)] / 7.0, u0[(pl, s)] / 7.0))
        g = sem.ings[sem.idx[s]]
        vals = [pl, s, g['name'], 'Variable' if s in sem.params['var'].get(pl, []) else 'Fijo', float(sem.price[pl][sem.idx[s]]),
                sem.stock[pl].get(s, 0), round(u0[(pl, s)], 1), round(u1[(pl, s)], 1)]
        for j, v in enumerate(vals, 1):
            c = ws.cell(r, j, v); c.font = INP if j >= 5 else NR
        lay = sem._layout[pl]; h = f"'{lay['hoja']}'"
        for c, col_ in ((7, lay['ca']), (8, lay['cs'])):
            x = ws.cell(r, c, f"=INDEX({h}!${col_}${lay['R0']}:${col_}${lay['R1']},MATCH($B{r},{h}!$A${lay['R0']}:$A${lay['R1']},0))"); x.font = GRN
        x = ws.cell(r, 17, f'=F{r}-I{r}'); x.number_format = '#,##0;[Red]-#,##0'; x.font = NR
        f = {9: f'=IF($B$3="Actual",G{r},H{r})', 10: f'=I{r}/$B$5', 11: f'=IF(J{r}>0,F{r}/J{r},"")', 12: f'=J{r}*$B$4',
             13: f'=MAX(0,I{r}-F{r})', 14: f'=MAX(0,L{r}-F{r})', 15: f'=N{r}*E{r}',
             16: (f'=IF(M{r}>0,"1. Falta en planta: traspaso o compra (ver stock común)",IF(K{r}="","",IF(K{r}<$B$4,"2. Bajo resguardo","OK")))' if s in STOCK_COMUN
                  else f'=IF(M{r}>0,"1. Falta para la semana",IF(K{r}="","",IF(K{r}<$B$4,"2. Bajo resguardo","OK")))')}
        for c, v in f.items(): ws.cell(r, c, v).font = NR
        for j, fm in ((5, '#,##0.0'), (6, '#,##0'), (7, '#,##0'), (8, '#,##0'), (9, '#,##0'), (10, '#,##0'), (11, '0.0'), (12, '#,##0'), (13, '#,##0'), (14, '#,##0'), (15, '$#,##0')):
            ws.cell(r, j).number_format = fm
        r += 1
    R = r - 1
    ws.cell(r, 3, 'TOTAL').font = B
    for c in (13, 14, 15):
        x = ws.cell(r, c, f'=SUM({L(c)}8:{L(c)}{R})'); x.font = B; x.number_format = '$#,##0' if c == 15 else '#,##0'
    ws.conditional_formatting.add(f'P8:P{R}', FormulaRule(formula=['LEFT(P8,1)="1"'], font=RED, fill=PatternFill('solid', fgColor='F8CBAD')))
    ws.conditional_formatting.add(f'P8:P{R}', FormulaRule(formula=['LEFT(P8,1)="2"'], font=Font(name=F, bold=True, color='C65911')))
    r += 2
    ws.cell(r, 1, 'Stock común Alisur + Segra (se permite traspaso)').font = B; r += 1
    _hdr(ws, r, ['Ingrediente', 'SKU', 'Stock total (kg)', 'Consumo semana base (kg)', 'Stock objetivo (kg)', 'Compra para la semana (kg)', 'Compra para el resguardo (kg)']); r += 1
    for s in STOCK_COMUN:
        rng = lambda col: f'SUMIFS({col}$8:{col}${R},$B$8:$B${R},$B{r})'
        ws.cell(r, 1, sem.ings[sem.idx[s]]['name']).font = NR; ws.cell(r, 2, s).font = NR
        ws.cell(r, 3, '=' + rng('F')); ws.cell(r, 4, '=' + rng('I')); ws.cell(r, 5, f'=D{r}/$B$5*$B$4')
        ws.cell(r, 6, f'=MAX(0,D{r}-C{r})'); ws.cell(r, 7, f'=MAX(0,E{r}-C{r})')
        for c in range(3, 8): ws.cell(r, c).number_format = '#,##0'; ws.cell(r, c).font = NR
        r += 1
    r += 1
    for t in ['El consumo considera solo las fórmulas propias de ALISUR y SEGRA del programa (pedidos con fórmula completa).',
              'Stock crítico = consumo diario × días de resguardo. Supone que la semana programada es representativa de las siguientes.',
              'Compra para la semana: lo que falta para producir el programa. Compra para el resguardo: lo que falta para llegar al stock objetivo (incluye la semana).',
              'Prioridad 1 = falta para la semana; 2 = cobertura menor que los días de resguardo.']:
        ws.cell(r, 1, '• ' + t).font = IT; r += 1
    _w(ws, [8, 10, 38, 9, 9, 12, 12, 12, 12, 11, 10, 12, 12, 13, 14, 22, 12]); ws.freeze_panes = 'D8'; ws.auto_filter.ref = f'A7:Q{R}'
    hoja_stock_critico(wb, sem, filas, pos)


def hoja_stock_critico(wb, sem, filas, pos):
    ws = wb.create_sheet('Stock crítico', pos)
    C = "'Compras MP y resguardo'"
    ws['A1'] = 'Stock crítico para resguardar la producción'; ws['A1'].font = Font(name=F, bold=True, size=12)
    ws['A2'] = f'="Días de resguardo: "&{C}!B4&" · Base de consumo: "&{C}!B3&" (se cambian en la hoja Compras MP y resguardo)"'; ws['A2'].font = IT
    _hdr(ws, 4, ['Planta', 'SKU', 'Ingrediente', 'Rol', 'Stock 18.12 (kg)', 'Consumo diario (kg)', 'Cobertura (días)',
                 'Stock crítico (kg)', 'Diferencia stock − crítico (kg)', 'Valor para llegar al crítico ($)', 'Estado', 'Stock final semana (kg)'], h=40)
    filas = [f for f in filas if f[3] > 0 or f[4] > 0]
    orden = sorted(filas, key=lambda f: (sem.stock[f[0]].get(f[1], 0) / f[3]) if f[3] > 0 else 1e9)
    r = 5
    for pl, s, rc, _, _ in orden:
        for j, col in enumerate(['A', 'B', 'C', 'D', 'F', 'J', 'K', 'L'], 1):
            c = ws.cell(r, j, f'={C}!{col}{rc}'); c.font = GRN
        ws.cell(r, 9, f'=E{r}-H{r}'); ws.cell(r, 10, f'={C}!O{rc}')
        ws.cell(r, 11, f'=IF(G{r}="","Sin consumo",IF(G{r}<7,"CRÍTICO: menos de 1 semana",IF(G{r}<{C}!$B$4,"Bajo resguardo","OK")))')
        for j, fm in ((5, '#,##0'), (6, '#,##0'), (7, '0.0'), (8, '#,##0'), (9, '#,##0;[Red]-#,##0'), (10, '$#,##0')):
            ws.cell(r, j).number_format = fm
        for j in (9, 10, 11): ws.cell(r, j).font = NR
        x = ws.cell(r, 12, f'={C}!Q{rc}'); x.font = GRN; x.number_format = '#,##0;[Red]-#,##0'
        r += 1
    R = r - 1
    ws.cell(r, 3, 'TOTAL').font = B
    x = ws.cell(r, 10, f'=SUM(J5:J{R})'); x.font = B; x.number_format = '$#,##0'
    ws.conditional_formatting.add(f'K5:K{R}', FormulaRule(formula=['LEFT(K5,3)="CRÍ"'], font=RED, fill=PatternFill('solid', fgColor='F8CBAD')))
    ws.conditional_formatting.add(f'K5:K{R}', FormulaRule(formula=['K5="Bajo resguardo"'], font=Font(name=F, bold=True, color='C65911')))
    _w(ws, [8, 10, 38, 9, 12, 12, 10, 12, 14, 16, 26, 12]); ws.freeze_panes = 'D5'; ws.auto_filter.ref = f'A4:L{R}'


# ---------------- sensibilización de precios
def hoja_sensibilizacion(wb, sem, terceros, n_res, pos=None, margenes=(0.05, 0.08, 0.11, 0.14, 0.17, 0.20, 0.23, 0.25)):
    ws = wb.create_sheet('Sensibilización precios', pos)
    ws['A1'] = 'Precio de venta necesario según margen objetivo'; ws['A1'].font = Font(name=F, bold=True, size=12)
    ws['A3'] = 'Base de costo'; ws['A3'].font = B
    c = ws['B3']; c.value = 'Sugerido'; c.font = INP; c.fill = YEL
    ws['C3'] = 'Actual = fórmula del programa; Sugerido = fórmula mejorada (terceros: costo informado en el programa)'; ws['C3'].font = IT
    dv = DataValidation(type='list', formula1='"Actual,Sugerido"'); ws.add_data_validation(dv); dv.add('B3')
    ws['A4'] = 'Precio = costo total / (1 − margen). Verde: el precio de pedido ya alcanza ese margen. Los márgenes de la fila 6 se pueden editar.'; ws['A4'].font = IT
    fijos = ['Planta', 'Código SAP', 'Producto', 'Kg semana', 'Precio pedido ($/kg)', 'Costo total actual ($/kg)', 'Costo total sugerido ($/kg)',
             'Margen actual', 'Margen sugerido', 'Costo base ($/kg)']
    nf = len(fijos)
    _hdr(ws, 7, fijos + [f'Precio margen {int(round(m * 100))}%' for m in margenes], h=40)
    for j, m in enumerate(margenes):
        c = ws.cell(6, nf + 1 + j, m); c.font = INP; c.number_format = '0%'; c.fill = YEL
        c.alignment = Alignment(horizontal='center')
    ws.cell(6, nf, 'Margen objetivo →').font = B
    r = 8
    for k in range(2, n_res + 1):   # productos propios desde Resumen
        for j, col in enumerate(['A', 'B', 'D', 'E', 'F'], 1):
            ws.cell(r, j, f'=Resumen!{col}{k}').font = Font(name=F, size=10, color='008000')
        tr = sem.blocks[k - 2]['_rows']['total']; ws.cell(r, 6, f'=Detalle!E{tr}'); ws.cell(r, 7, f'=Detalle!F{tr}'); r += 1
    for t in terceros:
        for j, v in enumerate([t['planta'], t['codigo'], t['producto'], t['kg'], t['precio'], t['costo'], t['costo']], 1):
            ws.cell(r, j, v).font = INP if j >= 4 else NR
        r += 1
    R = r - 1
    for r in range(8, R + 1):
        ws.cell(r, 8, f'=IF(OR(E{r}="",E{r}=0),"",(E{r}-F{r})/E{r})'); ws.cell(r, 9, f'=IF(OR(E{r}="",E{r}=0),"",(E{r}-G{r})/E{r})')
        ws.cell(r, 10, f'=IF($B$3="Actual",F{r},G{r})')
        for j in range(len(margenes)):
            cl = L(nf + 1 + j)
            ws.cell(r, nf + 1 + j, f'=IF(J{r}="","",J{r}/(1-{cl}$6))').number_format = '#,##0'
        for j, fm in ((4, '#,##0'), (5, '#,##0'), (6, '#,##0.0'), (7, '#,##0.0'), (8, '0.0%;[Red]-0.0%'), (9, '0.0%;[Red]-0.0%'), (10, '#,##0.0')):
            ws.cell(r, j).number_format = fm
        for j in range(6, nf + len(margenes) + 1):
            if ws.cell(r, j).font.color is None or ws.cell(r, j).font.color.rgb not in ('000000FF', '00008000'): ws.cell(r, j).font = NR
    rng = f'{L(nf + 1)}8:{L(nf + len(margenes))}{R}'
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'AND(ISNUMBER({L(nf + 1)}8),ISNUMBER($E8),$E8>0,{L(nf + 1)}8<=$E8)'], fill=OKF))
    ws.conditional_formatting.add(f'H8:I{R}', CellIsRule(operator='lessThan', formula=['0.05'], font=RED))
    _w(ws, [8, 10, 40, 10, 9, 10, 10, 8, 8, 10] + [10] * len(margenes)); ws.freeze_panes = 'D8'; ws.auto_filter.ref = f'A7:{L(nf + len(margenes))}{R}'


def terceros_desde_programa(program):
    agg = collections.OrderedDict()
    for x in program:
        if x['planta'] in PLANTAS_PROPIAS or x['kg'] <= 0: continue
        a = agg.setdefault((x['planta'], x['material']), dict(planta=x['planta'], codigo=x['material'], producto=x['producto'], kg=0, rev=0, kgp=0, cost=0, kgc=0, n=0))
        a['kg'] += x['kg']; a['n'] += 1
        if x['precio']: a['rev'] += x['precio'] * x['kg']; a['kgp'] += x['kg']
        c = x.get('costo_ppp') or x.get('zmcv')
        if c: a['cost'] += c * x['kg']; a['kgc'] += x['kg']
    out = []
    for a in agg.values():
        a['precio'] = a['rev'] / a['kgp'] if a['kgp'] else None
        a['costo'] = a['cost'] / a['kgc'] if a['kgc'] else None
        out.append(a)
    return out


def hoja_terceros(wb, program, terceros, pos=None):
    ws = wb.create_sheet('Terceros y acciones', pos)
    ws['A1'] = 'Productos de terceros y maquila (sin fórmula propia)'; ws['A1'].font = Font(name=F, bold=True, size=12)
    _hdr(ws, 3, ['Planta', 'Código SAP', 'Producto', 'Pedidos', 'Kg', 'Precio pedido prom. ($/kg)', 'Costo total informado ($/kg)', 'Margen', 'Observación'], h=36)
    r = 4
    for t in terceros:
        for j, v in enumerate([t['planta'], t['codigo'], t['producto'], t['n'], t['kg'], t['precio'], t['costo']], 1):
            c = ws.cell(r, j, v); c.font = INP if j >= 5 else NR
        ws.cell(r, 5).number_format = '#,##0'; ws.cell(r, 6).number_format = '#,##0.0'; ws.cell(r, 7).number_format = '#,##0.0'
        ws.cell(r, 8, f'=IF(OR(F{r}="",G{r}="",F{r}=0),"",(F{r}-G{r})/F{r})').number_format = '0.0%;[Red]-0.0%'
        ws.cell(r, 9, f'=IF(H{r}="","Sin precio o costo en el programa",IF(H{r}<0,"Margen negativo",IF(H{r}<0.05,"Bajo 5%","")))')
        r += 1
    ws.conditional_formatting.add(f'H4:H{r}', CellIsRule(operator='lessThan', formula=['0.05'], font=RED))
    r += 1
    mm = [x for x in program if 'MAIZ MOLIDO' in x['producto'].upper() and x['kg'] > 0]
    provs = collections.OrderedDict()
    for x in mm:
        if x.get('compra'):
            provs.setdefault(x['planta'], x)
    if len(provs) > 1:
        ws.cell(r, 1, 'Maíz molido granel: comparación de proveedores (costos del programa)').font = Font(name=F, bold=True, size=11); r += 1
        _hdr(ws, r, ['Proveedor', 'Kg programados', 'Precio pedido prom. ($/kg)', 'Costo compra ($/kg)', 'Servicio ($/kg)', 'Flete ($/kg)', 'Costo total ($/kg)', 'Margen']); r += 1
        pav = sum(x['precio'] * x['kg'] for x in mm if x['precio']) / max(1, sum(x['kg'] for x in mm if x['precio']))
        for pl, e in provs.items():
            vals = [pl, sum(x['kg'] for x in mm if x['planta'] == pl), pav, e['compra'], e['servicio'] or 0, e['flete'] or 0]
            for j, v in enumerate(vals, 1): c = ws.cell(r, j, v); c.font = INP if j > 1 else NR; c.number_format = '#,##0.0' if j > 2 else '#,##0'
            ws.cell(r, 7, f'=D{r}+E{r}+F{r}').number_format = '#,##0.0'; ws.cell(r, 8, f'=(C{r}-G{r})/C{r}').number_format = '0.0%;[Red]-0.0%'
            r += 1
    _w(ws, [10, 11, 42, 8, 10, 12, 12, 9, 30])


def hojas_formulas_por_planta(wb, sem, pos=None):
    """Una hoja por planta: ingredientes en filas, productos en columnas (actual y sugerida).
    Los % se leen de la hoja Detalle (fuente única): un cambio en Detalle se refleja aquí y en las hojas que dependen de esta."""
    PINK = PatternFill('solid', fgColor='FCE4EC'); GRAYF = PatternFill('solid', fgColor='D9E1F2')
    BLUEF = PatternFill('solid', fgColor='DDEBF7'); REDF = PatternFill('solid', fgColor='C00000')
    sem._layout = {}
    for pl in PLANTAS_PROPIAS:
        bl = [b for b in sem.blocks if b['pl'] == pl]
        if not bl: continue
        name = f'Fórmulas {pl}'
        ws = wb.create_sheet(name, pos)
        if pos is not None: pos += 1
        ws['A1'] = f'Fórmulas planta {pl} · % de inclusión'; ws['A1'].font = Font(name=F, bold=True, size=12)
        ws['A2'] = 'Todo se lee de la hoja Detalle (%, costos, otros costos, ZOG1, precio y margen) y los kg de Programa diario: modifique allí y esta hoja se actualiza. Rosado = la sugerida difiere de la actual. La columna Precio es referencial (hoja Ingredientes).'; ws['A2'].font = IT
        var = set(sem.params['var'].get(pl, []))
        usados = [i for i in range(len(sem.ings)) if sem.sku[i] in var or any(b['x0'][i] or b['x1'][i] for b in bl)]
        usados.sort(key=lambda i: (0 if sem.sku[i] in var else 1, -sum(b['x0'][i] * b['it']['kg'] for b in bl)))
        R0 = 10; R1 = R0 + len(usados) - 1
        for r, t in {3: '¿Cambia?', 4: 'N° fórmula', 5: 'Código SAP', 6: 'Producto', 7: 'Kg semana', 8: 'Versión'}.items():
            c = ws.cell(r, 2, t); c.font = HF; c.fill = HDR
        for c_, t in ((1, 'SKU'), (2, 'Ingrediente'), (3, 'Precio ($/kg)')):
            c = ws.cell(9, c_, t); c.font = HF; c.fill = HDR; c.alignment = Alignment(horizontal='center', wrap_text=True)
        for n, i in enumerate(usados):
            r = R0 + n
            ws.cell(r, 1, sem.sku[i]).font = NR; ws.cell(r, 2, sem.ings[i]['name']).font = NR
            ws.cell(r, 3, f"=IFERROR(INDEX(Ingredientes!${'C' if pl == 'ALISUR' else 'D'}:${'C' if pl == 'ALISUR' else 'D'},MATCH($A{r},Ingredientes!$A:$A,0)),0)").number_format = '#,##0.0'
        col = 4; pares = []
        for b in bl:
            it = b['it']; a, z = b['_det']; c0, c1 = col, col + 1
            for cc, nombre, dcol in ((c0, 'Actual', 'E'), (c1, 'Sugerida', 'F')):
                h = ws.cell(8, cc, nombre); h.font = HF; h.fill = HDR if nombre == 'Actual' else REDF; h.alignment = Alignment(horizontal='center')
                for n in range(len(usados)):
                    r = R0 + n
                    c = ws.cell(r, cc, f'=SUMIFS(Detalle!${dcol}${a}:${dcol}${z},Detalle!$A${a}:$A${z},$A{r})')
                    c.number_format = '0.0%;-0.0%;'; c.font = GRN
                ws.column_dimensions[L(cc)].width = 11
            kgf = f"=SUMIFS('Programa diario'!$H:$H,'Programa diario'!$C:$C,\"{pl}\",'Programa diario'!$F:$F,{L(c0)}5)"
            for r, v in ((4, it['formula'] or 's/n'), (5, it['codigo']), (6, it['producto']), (7, kgf)):
                ws.merge_cells(start_row=r, start_column=c0, end_row=r, end_column=c1)
                c = ws.cell(r, c0, v); c.font = B if r == 6 else (GRN if r == 7 else NR); c.fill = BLUEF
                c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                if r == 7: c.number_format = '#,##0'
            ws.merge_cells(start_row=3, start_column=c0, end_row=3, end_column=c1)
            A_, S_ = L(c0), L(c1)
            c = ws.cell(3, c0, f'=IF(SUMPRODUCT(ABS({S_}{R0}:{S_}{R1}-{A_}{R0}:{A_}{R1}))>0.00001,"Cambia","Sin cambio")'); c.font = B
            c.alignment = Alignment(horizontal='center')
            pares.append((b, c0, c1)); col += 2
        last = col - 1
        ws.row_dimensions[6].height = 54
        ws.conditional_formatting.add(f'D3:{L(last)}3', CellIsRule(operator='equal', formula=['"Cambia"'], font=RED))
        for b, c0, c1 in pares:
            ws.conditional_formatting.add(f'{L(c1)}{R0}:{L(c1)}{R1}', FormulaRule(formula=[f'ROUND({L(c1)}{R0},6)<>ROUND({L(c0)}{R0},6)'], fill=PINK))
        # consumo semanal por ingrediente
        ca, cs = last + 2, last + 3
        for cc, t in ((ca, 'Consumo semana actual (kg)'), (cs, 'Consumo semana sugerido (kg)')):
            h = ws.cell(9, cc, t); h.font = HF; h.fill = HDR; h.alignment = Alignment(wrap_text=True, horizontal='center')
            ws.column_dimensions[L(cc)].width = 13
        ws.row_dimensions[9].height = 42
        for n in range(len(usados)):
            r = R0 + n
            ws.cell(r, ca, '=' + '+'.join(f'{L(c0)}$7*{L(c0)}{r}' for b, c0, c1 in pares)).number_format = '#,##0'
            ws.cell(r, cs, '=' + '+'.join(f'{L(c0)}$7*{L(c1)}{r}' for b, c0, c1 in pares)).number_format = '#,##0'
        rs = R1 + 1
        for k, t in enumerate(['Suma', 'Costo fórmula ($/kg)', 'Otros costos: servicio + flete + saco ($/kg)', 'ZOG1 reserva margen ($/kg)', 'Precio de venta ($/kg)', 'Margen']):
            ws.cell(rs + k, 2, t).font = B
        for b, c0, c1 in pares:
            it = b['it']
            R_ = b['_rows']
            for cc, dc in ((c0, 'E'), (c1, 'F')):
                Lc = L(cc)
                x = ws.cell(rs, cc, f'=SUM({Lc}{R0}:{Lc}{R1})'); x.number_format = '0.0%'; x.font = B; x.fill = GRAYF
                x = ws.cell(rs + 1, cc, f'=Detalle!{dc}{R_["costo"]}'); x.number_format = '#,##0.0'; x.font = B
                x = ws.cell(rs + 2, cc, f'=N(Detalle!{dc}{R_["otros"]})'); x.font = GRN; x.number_format = '#,##0.0'
                x = ws.cell(rs + 3, cc, f'=N(Detalle!{dc}{R_["zog"]})'); x.font = GRN; x.number_format = '#,##0.0;-#,##0.0;0.0'
                x = ws.cell(rs + 4, cc, f'=IF(Detalle!{dc}{R_["precio"]}="","",Detalle!{dc}{R_["precio"]})'); x.font = GRN; x.number_format = '#,##0.0'
                x = ws.cell(rs + 5, cc, f'=Detalle!{dc}{R_["margen"]}')
                x.number_format = '0.0%;[Red]-0.0%'; x.font = B
        ws.cell(rs + 6, 2, 'Para agregar un ingrediente a una fórmula use las filas amarillas de su bloque en Detalle; si el ingrediente no figura en esta hoja, no se mostrará aquí.').font = IT
        ws.conditional_formatting.add(f'D{rs}:{L(last)}{rs}', FormulaRule(formula=[f'ABS(D{rs}-1)>0.0005'], font=RED))
        ws.column_dimensions['A'].width = 9; ws.column_dimensions['B'].width = 38; ws.column_dimensions['C'].width = 9
        ws.freeze_panes = ws.cell(R0, 4)
        ws.print_title_rows = '3:9'
        ws.page_setup.orientation = 'landscape'; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
        sem._layout[pl] = dict(hoja=name, R0=R0, R1=R1, ca=L(ca), cs=L(cs), skus=[sem.sku[i] for i in usados])


def relink_uso(wb, sem):
    """Hoja 'Uso vs stock': consumos leídos de las hojas por planta (quedan vivos)."""
    ws = wb['Uso vs stock']
    for r in range(2, ws.max_row + 1):
        pl, s = ws.cell(r, 1).value, ws.cell(r, 2).value
        if pl in sem._layout and isinstance(s, int) and s in sem._layout[pl]['skus']:
            lay = sem._layout[pl]; h = f"'{lay['hoja']}'"
            for c, col in ((5, lay['ca']), (6, lay['cs'])):
                ws.cell(r, c, f"=INDEX({h}!${col}${lay['R0']}:${col}${lay['R1']},MATCH($B{r},{h}!$A${lay['R0']}:$A${lay['R1']},0))").number_format = '#,##0'


def _alertas_pedido(x, sem):
    a = []
    if x['planta'] in PLANTAS_PROPIAS and x['kg'] > 0:
        if not x['form']:
            a.append('Sin N° de fórmula en el programa')
        elif 'no está en la planilla maestra' in (x.get('nota') or ''):
            a.append('N° de fórmula no está en la planilla maestra')
        if 'Fórmula incompleta' in (x.get('nota') or '') or 'Sin fórmula' in (x.get('nota') or ''):
            a.append('Fórmula incompleta o inexistente: no se calcula')
    if x['kg'] > 0 and (not x.get('precio_original')):
        a.append('Sin precio de venta en el pedido')
    return a


def hoja_alertas(wb, sem, pos=None):
    """Alertas de foco especial: pedidos sin N° de fórmula, sin precio de venta o con fórmula incompleta."""
    ws = wb.create_sheet('Alertas', pos)
    ws['A1'] = 'Alertas: pedidos que requieren foco especial'; ws['A1'].font = Font(name=F, bold=True, size=12)
    ws['A2'] = 'Sin N° de fórmula o sin precio de venta: el costo o el margen calculado puede no representar lo que realmente se fabrica o se vende.'; ws['A2'].font = IT
    _hdr(ws, 4, ['Planta', 'Pedido', 'Fecha', 'Cliente', 'Material', 'Producto', 'Kg', 'N° fórmula programa', 'Alerta', 'Qué hacer'], h=30)
    accion = {'Sin N° de fórmula en el programa': 'Asignar N° de fórmula en SAP antes de fabricar',
              'N° de fórmula no está en la planilla maestra': 'Actualizar la planilla maestra o subir la fórmula aprobada',
              'Fórmula incompleta o inexistente: no se calcula': 'Cargar la fórmula completa en la planilla maestra',
              'Sin precio de venta en el pedido': 'Cargar precio de pedido para conocer el margen'}
    r = 5; cuenta = collections.Counter()
    for x in sorted(sem.program, key=lambda x: (x['planta'], str(x['fecha']))):
        for a in _alertas_pedido(x, sem):
            vals = [x['planta'], x['pedido'], x['fecha'], x['cliente'], x['material'], x['producto'], x['kg'], x['form'] or '0 / vacío', a, accion[a]]
            for j, v in enumerate(vals, 1): ws.cell(r, j, v).font = RED if j == 9 else NR
            ws.cell(r, 3).number_format = 'dd-mm-yyyy'; ws.cell(r, 7).number_format = '#,##0'
            cuenta[a] += 1; r += 1
    if r == 5:
        ws.cell(5, 1, 'Sin alertas').font = B
    r += 1
    ws.cell(r, 1, 'Resumen').font = B; r += 1
    for a, n in cuenta.items():
        ws.cell(r, 1, n).font = B; ws.cell(r, 2, a).font = NR; r += 1
    _w(ws, [8, 10, 11, 28, 10, 40, 9, 11, 38, 44]); ws.freeze_panes = 'A5'; ws.auto_filter.ref = f'A4:J{max(5, r)}'
    return cuenta


def marcar_alertas(wb, sem):
    """Columna 'Alerta' en Resumen y Programa diario."""
    porprod = collections.defaultdict(set)
    for x in sem.program:
        for a in _alertas_pedido(x, sem):
            porprod[(x['planta'], x['material'])].add(a)
    ws = wb['Resumen']; c = ws.max_column + 1
    h = ws.cell(1, c, 'Alerta'); h.font = HF; h.fill = HDR; h.alignment = Alignment(wrap_text=True, horizontal='center')
    for r in range(2, ws.max_row + 1):
        k = (ws.cell(r, 1).value, ws.cell(r, 2).value)
        if k in porprod: ws.cell(r, c, '; '.join(sorted(porprod[k]))).font = RED
    ws.column_dimensions[L(c)].width = 34
    wp = wb['Programa diario']; c = wp.max_column + 1
    h = wp.cell(1, c, 'Alerta'); h.font = HF; h.fill = HDR
    filas = sorted([x for x in sem.program if x['kg'] > 0], key=lambda x: (str(x['fecha']), x['planta'], x['producto']))
    for r, x in enumerate(filas, 2):
        a = _alertas_pedido(x, sem)
        if a: wp.cell(r, c, '; '.join(a)).font = RED
    wp.column_dimensions[L(c)].width = 34
