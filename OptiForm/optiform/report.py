"""Genera el Excel de salida (mismo formato que la propuesta semanal)."""
import collections, io
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter as L
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from .loaders import NUT, PLANTAS_PROPIAS, STOCK_COMUN
from .engine import DIAS

F = 'Arial'
HF = Font(name=F, bold=True, color='FFFFFF', size=10); HDR = PatternFill('solid', fgColor='1F4E78')
NR = Font(name=F, size=10); B = Font(name=F, size=10, bold=True); INP = Font(name=F, size=10, color='0000FF')
GRN = Font(name=F, size=10, color='008000'); IT = Font(name=F, size=9, italic=True)
PINK = PatternFill('solid', fgColor='FCE4EC'); GRAY = PatternFill('solid', fgColor='D9E1F2'); YEL = PatternFill('solid', fgColor='FFFF00')
RED = Font(name=F, size=10, bold=True, color='C00000')


def _hdr(ws, r, vals, h=None):
    for i, v in enumerate(vals, 1):
        c = ws.cell(r, i, v); c.font = HF; c.fill = HDR
        c.alignment = Alignment(wrap_text=True, horizontal='center', vertical='center')
    if h:
        ws.row_dimensions[r].height = h


def _w(ws, ws_):
    for i, w in enumerate(ws_, 1):
        ws.column_dimensions[L(i)].width = w


def linea_capacidad(x):
    pl = x['planta']; env = str(x['envase'] or '').upper(); pr = x['producto'].upper(); tp = str(x['tipo'] or '').upper()
    if pl in PLANTAS_PROPIAS:
        return f"{pl}|{'SACO' if env in ('SACO', 'STS', 'MAXISACO') else 'GRANEL'}"
    if pl == 'KIMBER': return 'KIMBER|SACO'
    if pl == 'MV': return 'MONTE VERDE|SACO'
    if 'HOJUELADO' in pr: return 'HOJUELADO|GRANEL'
    if pl == 'TRIMMA': return 'MOLIDO-TRIMMA|GRANEL'
    if pl == 'SPRODI' and 'MAIZ' in pr: return 'MOLIDO-SOPRODI|GRANEL'
    if tp == 'MP' or 'SOYA' in pr or 'RAPS' in pr: return 'MP|GRANEL'
    return 'Sin línea en capacidad'


def excel(sem, capacidad=None, sombra=None, aprobadas=None, rangos=None, curvas=None, dias_resguardo=30):
    """sem: Semana ya optimizada. aprobadas: lista de bool por producto (None = todas)."""
    ings, forms = sem.ings, sem.forms
    wb = Workbook()
    # Supuestos
    ws = wb.active; ws.title = 'Supuestos'
    ws['A1'] = 'Supuestos y parámetros de la corrida'; ws['A1'].font = Font(name=F, bold=True, size=12)
    _hdr(ws, 3, ['Nutriente', 'Tolerancia mínima', 'Tolerancia máxima'])
    TROW = {}
    for i, n in enumerate(NUT, 4):
        lo, hi = sem.params['tol'].get(n, (None, None)); ws.cell(i, 1, n).font = NR
        for j, v in enumerate((lo, hi)):
            c = ws.cell(i, 2 + j, v); c.font = INP
            if v is not None: c.fill = YEL
        TROW[n] = i
    r = 4 + len(NUT) + 1
    ws.cell(r, 1, 'Máximos por grupo').font = B; r += 1
    for g, s, lim in sem.grupos:
        ws.cell(r, 1, g).font = NR; c = ws.cell(r, 2, lim); c.font = INP; c.number_format = '0%'; r += 1
    r += 1
    for t in ['Precios: valorización del stock por planta; si no hay stock, PPP de la planilla maestra.',
              f'Stock: se usa hasta el {sem.uso_stock:.0%}. Afrechillo, torta de raps y harina de soya: stock común Alisur + Segra.',
              f'Inclusión mínima {sem.mininc:.0%} si se usa. Fijos: todo ingrediente que no esté en la lista de reformulables.',
              'Margen = (precio − costo fórmula − servicio − flete − saco − ZOG1) / precio. ZOG1 = reserva para el margen presupuestado, en celda aparte.']:
        ws.cell(r, 1, '• ' + t).font = NR; r += 1
    _w(ws, [40, 14, 14])
    # Ingredientes
    wi = wb.create_sheet('Ingredientes')
    _hdr(wi, 1, ['SKU', 'Ingrediente', 'Precio ALISUR', 'Precio SEGRA'] + NUT + ['Fuente'], h=30)
    for i, g in enumerate(ings, 2):
        wi.cell(i, 1, g['sku']).font = NR; wi.cell(i, 2, g['name']).font = NR
        for j, pl in enumerate(PLANTAS_PROPIAS):
            c = wi.cell(i, 3 + j, float(sem.price[pl][i - 2])); c.font = INP; c.number_format = '#,##0.0'
        for j, n in enumerate(NUT):
            c = wi.cell(i, 5 + j, g['nut'][n]); c.font = INP; c.number_format = '0.00'
        wi.cell(i, 14, g['fuente']).font = IT
    IL = 1 + len(ings); _w(wi, [10, 42, 11, 11] + [7] * 9 + [40])
    # Detalle
    wd = wb.create_sheet('Detalle'); _w(wd, [10, 42, 10, 11, 11, 11, 9] + [8] * 9)
    r = 1; refs = []
    aprob = aprobadas or [True] * len(sem.blocks)
    for b, ok in zip(sem.blocks, aprob):
        it = b['it']; pc = 'C' if b['pl'] == 'ALISUR' else 'D'
        x1 = b['x1'] if ok else b['x0']
        wd.cell(r, 1, f"{b['pl']} | {it['codigo']} | Fórmula {it['formula'] or 's/n'} | {it['producto']}" + ('' if ok else '  (sugerida rechazada)')).font = Font(name=F, bold=True, size=11, color='1F4E78'); r += 1
        _hdr(wd, r, ['SKU', 'Ingrediente', 'Rol', 'Precio', '% actual', '% sugerido', 'Diferencia'] + NUT); r += 1
        a = r; V = set(b['V'])
        for i, g in enumerate(ings):
            if not (b['x0'][i] or x1[i]): continue
            wd.cell(r, 1, g['sku']).font = NR; wd.cell(r, 2, g['name']).font = NR
            wd.cell(r, 3, 'Variable' if g['sku'] in V else 'Fijo').font = NR
            m = f'MATCH($A{r},Ingredientes!$A$2:$A${IL},0)'
            c = wd.cell(r, 4, f'=INDEX(Ingredientes!${pc}$2:${pc}${IL},{m})'); c.font = GRN; c.number_format = '#,##0.0'
            for cc, v in ((5, b['x0'][i]), (6, x1[i])):
                c = wd.cell(r, cc, float(v)); c.font = INP; c.number_format = '0.0%'
            wd.cell(r, 7, f'=(F{r}-E{r})*100').number_format = '[Black]+0.0;[Red]-0.0;-'
            for j in range(len(NUT)):
                c = wd.cell(r, 8 + j, f'=INDEX(Ingredientes!${L(5 + j)}$2:${L(5 + j)}${IL},{m})'); c.font = GRN; c.number_format = '0.00'
            r += 1
        for _ in range(2):   # filas libres para agregar un ingrediente
            c = wd.cell(r, 1); c.fill = YEL; c.font = INP
            wd.cell(r, 2, f'=IF($A{r}="","(agregar SKU)",IFERROR(INDEX(Ingredientes!$B$2:$B${IL},MATCH($A{r},Ingredientes!$A$2:$A${IL},0)),"SKU no existe"))').font = IT
            wd.cell(r, 3, f'=IF($A{r}="","","Nuevo")').font = NR
            m = f'MATCH($A{r},Ingredientes!$A$2:$A${IL},0)'
            c = wd.cell(r, 4, f'=IF($A{r}="",0,IFERROR(INDEX(Ingredientes!${pc}$2:${pc}${IL},{m}),0))'); c.font = GRN; c.number_format = '#,##0.0'
            for cc in (5, 6):
                c = wd.cell(r, cc); c.font = INP; c.number_format = '0.0%'; c.fill = YEL
            wd.cell(r, 7, f'=(N(F{r})-N(E{r}))*100').number_format = '[Black]+0.0;[Red]-0.0;-'
            for j in range(len(NUT)):
                c = wd.cell(r, 8 + j, f'=IF($A{r}="",0,IFERROR(INDEX(Ingredientes!${L(5 + j)}$2:${L(5 + j)}${IL},{m}),0))'); c.font = GRN; c.number_format = '0.00'
            r += 1
        z = r - 1
        wd.conditional_formatting.add(f'A{a}:G{z}', FormulaRule(formula=[f'ROUND(N($E{a}),6)<>ROUND(N($F{a}),6)'], fill=PINK))
        b['_det'] = (a, z)
        wd.cell(r, 2, 'Suma').font = B
        for cc in (5, 6):
            c = wd.cell(r, cc, f'=SUM({L(cc)}{a}:{L(cc)}{z})'); c.number_format = '0.0%'; c.font = B
        r += 1; cr = r; wd.cell(r, 2, 'Costo fórmula ($/kg)').font = B
        for cc in (5, 6):
            c = wd.cell(r, cc, f'=SUMPRODUCT($D{a}:$D{z},{L(cc)}{a}:{L(cc)}{z})'); c.number_format = '#,##0.0'; c.font = B
        c = wd.cell(r, 7, f'=F{r}-E{r}'); c.font = B; c.number_format = '[Black]+#,##0.0;[Red]-#,##0.0;0.0'
        r += 1
        wd.cell(r, 2, 'Otros costos: servicio + flete + saco ($/kg)').font = NR
        for cc in (5, 6):
            c = wd.cell(r, cc, it['cv']); c.font = INP; c.number_format = '#,##0.0'
        r += 1; wd.cell(r, 2, 'ZOG1 reserva margen presupuestado ($/kg)').font = NR
        for cc in (5, 6):
            c = wd.cell(r, cc, it.get('zog', 0)); c.font = INP; c.number_format = '#,##0.0;-#,##0.0;0.0'
        r += 1; wd.cell(r, 2, 'Costo total ($/kg)').font = B
        for cc in (5, 6):
            c = wd.cell(r, cc, f'={L(cc)}{cr}+{L(cc)}{r - 2}+{L(cc)}{r - 1}'); c.font = B; c.number_format = '#,##0.0'
        c = wd.cell(r, 7, f'=F{r}-E{r}'); c.font = B; c.number_format = '[Black]+#,##0.0;[Red]-#,##0.0;0.0'
        r += 1; wd.cell(r, 2, 'Precio de venta pedido ($/kg)').font = NR
        for cc in (5, 6):
            c = wd.cell(r, cc, it['precio']); c.font = INP; c.number_format = '#,##0.0'
        r += 1; wd.cell(r, 2, 'Margen').font = B
        b['_rows'] = dict(costo=cr, otros=r - 4, zog=r - 3, total=r - 2, precio=r - 1, margen=r)
        for cc in (5, 6):
            cl = L(cc)
            c = wd.cell(r, cc, f'=IF(OR({cl}{r - 1}="",{cl}{r - 1}=0),"Sin precio",({cl}{r - 1}-{cl}{r - 2})/{cl}{r - 1})'); c.font = B; c.number_format = '0.0%;[Red]-0.0%'
        c = wd.cell(r, 7, f'=IF(ISNUMBER(E{r}),(F{r}-E{r})*100,"")'); c.font = B; c.number_format = '[Black]+0.0" pts";[Red]-0.0" pts";0.0" pts"'
        r += 1; act = r
        for lbl, cc in (('Aporte actual', 'E'), ('Aporte sugerido', 'F')):
            wd.cell(r, 7, lbl).font = B
            for j in range(len(NUT)):
                nc = L(8 + j); c = wd.cell(r, 8 + j, f'=SUMPRODUCT({nc}{a}:{nc}{z},${cc}{a}:${cc}{z})')
                c.number_format = '0.00'; c.font = B; c.fill = GRAY
            r += 1
        for lbl, tc in (('Mín. permitido', 'B'), ('Máx. permitido', 'C')):
            wd.cell(r, 7, lbl).font = NR
            for j, n in enumerate(NUT):
                nc = L(8 + j); t = f'Supuestos!${tc}${TROW[n]}'
                wd.cell(r, 8 + j, f'=IF({t}="","",{nc}{act}+{t})').number_format = '0.00'
            r += 1
        mn, mx, sug = r - 2, r - 1, act + 1; wd.cell(r, 7, 'Cumple').font = B
        for j in range(len(NUT)):
            nc = L(8 + j)
            wd.cell(r, 8 + j, f'=IF(AND(IF({nc}{mn}="",TRUE,{nc}{sug}>={nc}{mn}-0.0001),IF({nc}{mx}="",TRUE,{nc}{sug}<={nc}{mx}+0.0001)),"Sí","NO")').font = B
        refs.append((b, cr, r, a - 2, ok)); r += 3
    # Resumen
    wr = wb.create_sheet('Resumen', 0)
    H = ['Planta', 'Código SAP', 'N° fórmula', 'Producto', 'Kg semana', 'Precio ($/kg)', 'Margen informado', 'Costo actual ($/kg)',
         'Costo sugerido ($/kg)', 'Ahorro ($/kg)', 'Otros costos: servicio + flete + saco ($/kg)', 'ZOG1 reserva margen ($/kg)', 'Margen actual', 'Margen sugerido', 'Mejora (pts)',
         'Ahorro semana ($)', 'Cumple nutrientes', 'Aprobada', 'Notas', 'Fila Detalle', 'Clave']
    _hdr(wr, 1, H, h=52)
    for k, (b, cr, chk, row, ok) in enumerate(refs, 2):
        it = b['it']
        for j, v in enumerate([it['planta'], it['codigo'], it['formula'] or 's/n', it['producto']], 1): wr.cell(k, j, v).font = NR
        x = wr.cell(k, 7, it['margen_inf']); x.font = INP; x.number_format = '0.0%;[Red]-0.0%'
        R_ = b['_rows']
        for c, rr, f in ((6, R_['precio'], '#,##0.0'), (11, R_['otros'], '#,##0.0'), (12, R_['zog'], '#,##0.0;-#,##0.0;-')):
            x = wr.cell(k, c, f'=IF(Detalle!F{rr}="","",Detalle!F{rr})'); x.font = GRN; x.number_format = f
        x = wr.cell(k, 5, f"=SUMIFS('Programa diario'!$H:$H,'Programa diario'!$C:$C,$A{k},'Programa diario'!$F:$F,$B{k})"); x.font = GRN; x.number_format = '#,##0'
        wr.cell(k, 8, f'=Detalle!E{cr}').font = GRN; wr.cell(k, 9, f'=Detalle!F{cr}').font = GRN
        wr.cell(k, 10, f'=H{k}-I{k}')
        wr.cell(k, 13, f'=IF(ISNUMBER(Detalle!E{R_["margen"]}),Detalle!E{R_["margen"]},"")')
        wr.cell(k, 14, f'=IF(ISNUMBER(Detalle!F{R_["margen"]}),Detalle!F{R_["margen"]},"")'); wr.cell(k, 15, f'=IF(F{k}="","",(N{k}-M{k})*100)')
        wr.cell(k, 16, f'=J{k}*E{k}'); wr.cell(k, 17, f'=IF(COUNTIF(Detalle!H{chk}:P{chk},"NO")=0,"Sí","NO")')
        wr.cell(k, 18, 'Sí' if ok else 'No'); wr.cell(k, 19, '; '.join(it['notas'])).font = IT; wr.cell(k, 20, row)
        wr.cell(k, 21, f'=A{k}&"|"&B{k}')
        for c, f in ((8, '#,##0.0'), (9, '#,##0.0'), (10, '[Black]+#,##0.0;[Red]-#,##0.0;-'), (13, '0.0%;[Red]-0.0%'), (14, '0.0%;[Red]-0.0%'),
                     (15, '[Black]+0.0;[Red]-0.0;-'), (16, '#,##0;[Red]-#,##0;-')):
            wr.cell(k, c).number_format = f
    n = len(refs) + 1; t = n + 1
    wr.cell(t, 4, 'TOTAL').font = B
    for c in (5, 16):
        x = wr.cell(t, c, f'=SUM({L(c)}2:{L(c)}{n})'); x.font = B; x.number_format = '#,##0'
    for c in (13, 14):
        x = wr.cell(t, c, f'=SUMPRODUCT(N(+{L(c)}2:{L(c)}{n}),E2:E{n},N(+F2:F{n}))/SUMPRODUCT(E2:E{n},N(+F2:F{n}))'); x.font = B; x.number_format = '0.0%'
    wr.cell(t + 2, 1, 'Precio, otros costos, ZOG1, costos y márgenes se leen de la hoja Detalle (columna sugerida para precio y otros costos). Costo total = costo fórmula + otros costos + ZOG1.').font = IT
    wr.conditional_formatting.add(f'N2:N{n}', CellIsRule(operator='lessThan', formula=['0.05'], fill=PatternFill('solid', fgColor='F8CBAD')))
    wr.freeze_panes = 'E2'; wr.auto_filter.ref = f'A1:U{n}'
    _w(wr, [8, 10, 9, 40, 10, 9, 9, 9, 9, 8, 11, 9, 8, 8, 8, 12, 8, 8, 45, 7, 16])
    # Programa diario
    wp = wb.create_sheet('Programa diario', 1)
    _hdr(wp, 1, ['Fecha', 'Día', 'Planta', 'Pedido', 'Cliente', 'Material', 'Producto', 'Kg', 'Envase', 'Línea capacidad',
                 'Precio', 'Margen informado', 'Margen sugerido', 'Nota'], h=30)
    rows = sorted([x for x in sem.program if x['kg'] > 0], key=lambda x: (str(x['fecha']), x['planta'], x['producto']))
    for r, x in enumerate(rows, 2):
        dia = DIAS[x['fecha'].weekday()] if x['fecha'] else 'Sin fecha'
        for j, v in enumerate([x['fecha'], dia, x['planta'], x['pedido'], x['cliente'], x['material'], x['producto'], x['kg'],
                               x['envase'], linea_capacidad(x), x['precio'], x['margen_inf']], 1):
            wp.cell(r, j, v).font = NR
        wp.cell(r, 1).number_format = 'dd-mm-yyyy'; wp.cell(r, 8).number_format = '#,##0'; wp.cell(r, 12).number_format = '0.0%;[Red]-0.0%'
        wp.cell(r, 13, f'=IFERROR(INDEX(Resumen!$N$2:$N${n},MATCH(C{r}&"|"&F{r},Resumen!$U$2:$U${n},0)),"")').number_format = '0.0%;[Red]-0.0%'
        wp.cell(r, 14, x.get('nota') or '').font = IT
    PR = len(rows) + 1; wp.freeze_panes = 'H2'; wp.auto_filter.ref = f'A1:N{PR}'
    _w(wp, [11, 10, 9, 10, 28, 9, 40, 9, 9, 22, 9, 9, 9, 40])
    # Capacidad
    if capacidad:
        wc = wb.create_sheet('Capacidad', 2)
        _hdr(wc, 1, ['Línea', 'Concepto'] + DIAS[:6] + ['Total'], h=28); r = 2
        for key, vals in capacidad.items():
            wc.cell(r, 1, key).font = B; wc.cell(r, 2, 'Capacidad')
            for j, v in enumerate(vals): c = wc.cell(r, 3 + j, v); c.font = INP; c.number_format = '#,##0'
            wc.cell(r, 9, f'=SUM(C{r}:H{r})').number_format = '#,##0'; wc.cell(r + 1, 2, 'Programado')
            for j, d in enumerate(DIAS[:6]):
                wc.cell(r + 1, 3 + j, f"=SUMIFS('Programa diario'!$H$2:$H${PR},'Programa diario'!$J$2:$J${PR},$A{r},'Programa diario'!$B$2:$B${PR},\"{d}\")").number_format = '#,##0'
            wc.cell(r + 1, 9, f'=SUM(C{r + 1}:H{r + 1})').number_format = '#,##0'; wc.cell(r + 2, 2, 'Uso %')
            for j in range(7):
                cl = L(3 + j)
                wc.cell(r + 2, 3 + j, f'=IF({cl}{r}=0,IF({cl}{r + 1}>0,"Sin capacidad",""),{cl}{r + 1}/{cl}{r})').number_format = '0%'
            r += 4
        wc.conditional_formatting.add(f'C2:I{r}', FormulaRule(formula=['AND($B2="Uso %",ISNUMBER(C2),C2>1)'], font=RED, fill=PatternFill('solid', fgColor='F8CBAD')))
        _w(wc, [24, 12] + [11] * 7)
    # Uso vs stock
    wu = wb.create_sheet('Uso vs stock', 3)
    _hdr(wu, 1, ['Planta', 'SKU', 'Ingrediente', 'Stock (kg)', 'Uso actual (kg)', 'Uso sugerido (kg)', 'Saldo (kg)', 'Estado'], h=30)
    u0, u1 = sem.uso_ingredientes(); r = 2
    for (pl, s) in sorted(k for k in set(u0) | set(u1) if u0[k] > 0.5 or u1[k] > 0.5):
        g = ings[sem.idx[s]]
        for j, v in enumerate([pl, s, g['name'], sem.stock[pl].get(s, 0), u0[(pl, s)], u1[(pl, s)]], 1):
            c = wu.cell(r, j, v); c.font = INP if j >= 4 else NR
            if j >= 4: c.number_format = '#,##0'
        wu.cell(r, 7, f'=D{r}-F{r}').number_format = '#,##0;[Red]-#,##0'
        wu.cell(r, 8, f'=IF(G{r}>=0,"OK","{"Cubrir con traspaso (stock común)" if s in STOCK_COMUN else "FALTA STOCK"}")')
        r += 1
    wu.conditional_formatting.add(f'H2:H{r}', FormulaRule(formula=['H2="FALTA STOCK"'], font=RED))
    _w(wu, [9, 10, 40, 12, 12, 12, 12, 30]); wu.freeze_panes = 'D2'
    if sombra:
        r += 1; wu.cell(r, 1, 'Valor sombra del stock limitante').font = B; r += 1
        for j, h in enumerate(['Plantas', 'SKU', 'Ingrediente', 'Precio actual', 'Ahorro por kg adicional', 'Conviene comprar hasta ($/kg)'], 1):
            c = wu.cell(r, j, h); c.font = HF; c.fill = HDR
        r += 1
        for x in sombra:
            for j, v in enumerate([x['plantas'], x['sku'], x['ingrediente'], x['precio'], x['ahorro_por_kg']], 1):
                c = wu.cell(r, j, v); c.font = NR
                if j >= 4: c.number_format = '#,##0.0'
            wu.cell(r, 6, f'=D{r}+E{r}').number_format = '#,##0'; r += 1
    from . import extras
    terc = extras.terceros_desde_programa(sem.program)
    extras.hojas_formulas_por_planta(wb, sem, pos=1)
    extras.hoja_compras(wb, sem, pos=3, dias_default=dias_resguardo)
    extras.hoja_sensibilizacion(wb, sem, terc, n, pos=4)
    if rangos is not None:
        extras.hoja_valor_sombra(wb, rangos, sombra, curvas, pos=len(wb.sheetnames) - 4)
    extras.hoja_terceros(wb, sem.program, terc, pos=len(wb.sheetnames) - 4)
    extras.relink_uso(wb, sem)
    extras.hoja_alertas(wb, sem, pos=1)
    extras.marcar_alertas(wb, sem)
    buf = io.BytesIO(); wb.save(buf); return buf.getvalue()
