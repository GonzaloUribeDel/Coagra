"""Motor: arma el problema semanal, reformula a mínimo costo con stock común y calcula márgenes."""
import collections
import numpy as np
from scipy.optimize import milp, LinearConstraint, Bounds
from .loaders import NUT, PLANTAS_PROPIAS, GRUPOS_DEFAULT, STOCK_COMUN

DIAS = ['Lunes', 'Martes', 'Miércoles', 'Jueves', 'Viernes', 'Sábado', 'Domingo']


class Semana:
    def __init__(self, ings, forms, program, stock, params, grupos=GRUPOS_DEFAULT, flete_default=14,
                 min_inclusion=0.01, uso_stock=0.99):
        self.ings, self.forms, self.program, self.params = ings, forms, program, params
        self.grupos, self.mininc, self.uso_stock = grupos, min_inclusion, uso_stock
        self.sku = [g['sku'] for g in ings]; self.idx = {s: i for i, s in enumerate(self.sku)}
        self.N = np.array([[g['nut'][n] for n in NUT] for g in ings], float)
        self.price, self.stock = {}, {}
        for pl in PLANTAS_PROPIAS:
            self.price[pl] = np.array([(stock.get((pl, s)) or {}).get('precio') or g['price'] for s, g in zip(self.sku, ings)])
            self.stock[pl] = {s: (stock.get((pl, s)) or {}).get('kg', 0.0) for s in self.sku}
        self.cons = [(n, '>=', lo) for n, (lo, hi) in params['tol'].items() if lo is not None] + \
                    [(n, '<=', hi) for n, (lo, hi) in params['tol'].items() if hi is not None]
        self.flete_default = flete_default
        self.avisos = []
        self._armar_items()

    # ---------- programa -> productos a formular
    def _armar_items(self):
        byform = collections.defaultdict(list)
        for k, f in enumerate(self.forms):
            if f['formula']:
                byform[f['formula']].append(k)
        precios = collections.defaultdict(list)
        modo = collections.defaultdict(list)
        for x in self.program:
            if x['precio']:
                precios[x['producto']].append(x['precio'])
            if x['planta'] in PLANTAS_PROPIAS and x['servicio']:
                modo[(x['planta'], x['tipo'])].append((x['servicio'], x['flete'] or 0))
        agg = collections.OrderedDict()
        for x in self.program:
            x['k'] = None; x['nota'] = ''
            if x['planta'] not in PLANTAS_PROPIAS or x['kg'] <= 0:
                continue
            ks = [k for k, f in enumerate(self.forms) if f.get('aprobada') and f['planta'] == x['planta'] and f['codigo'] == x['material']]
            notas = [f"Fórmula aprobada en CAMBIOS (programa N° {x['form']})"] if ks else []
            if not ks:
                ks = [k for k in byform.get(x['form'], []) if self.forms[k]['planta'] == x['planta']]
            if not ks:
                ks = [k for k, f in enumerate(self.forms) if f['planta'] == x['planta'] and f['codigo'] == x['material'] and not f.get('aprobada')]
                if ks:
                    notas.append(f"Fórmula N° {x['form'] or 's/n'} no está en la planilla maestra; se usó la N° {self.forms[ks[0]]['formula'] or 's/n'} del mismo código y planta")
            if not ks:
                x['nota'] = 'Sin fórmula en la planilla maestra'; continue
            k = ks[0]
            if abs(self.forms[k]['suma'] - 1) > 0.005:
                x['nota'] = f"Fórmula incompleta en la planilla maestra (suma {self.forms[k]['suma']:.1%})"; continue
            if not x['precio']:
                alt = precios.get(x['producto'])
                x['precio'] = alt[0] if alt else None
                notas.append('Precio tomado de otro pedido del mismo producto' if alt else 'Sin precio de pedido')
            if not x['servicio']:
                m = collections.Counter(modo.get((x['planta'], x['tipo']), [(45, self.flete_default)])).most_common(1)[0][0]
                x['servicio'], x['flete'] = m
                x['saco'] = 6 if 'SACO' in x['producto'].upper() else 0
                notas.append(f'Servicio/flete sin dato: se usó el habitual ({m[0]}/{m[1]})')
            x['k'] = k; x['nota'] = '; '.join(notas)
            a = agg.setdefault((x['planta'], k), dict(planta=x['planta'], k=k, producto=x['producto'], codigo=x['material'],
                                                      formula=self.forms[k]['formula'], form_prog=set(), kg=0, rev=0, kgp=0,
                                                      cv=0, zogkg=0, minf=[], pedidos=0, clientes=[], notas=set()))
            a['kg'] += x['kg']; a['pedidos'] += 1; a['form_prog'].add(str(x['form']))
            if x['cliente'] not in a['clientes']:
                a['clientes'].append(x['cliente'])
            if x['precio']:
                a['rev'] += x['kg'] * x['precio']; a['kgp'] += x['kg']
            a['cv'] += x['kg'] * sum((x.get(c) or 0) for c in ('servicio', 'flete', 'saco', 'extra'))
            a['zogkg'] += x['kg'] * (x.get('zog') or 0)
            if x['margen_inf'] is not None and x['cform']:
                a['minf'].append((x['kg'], x['margen_inf']))
            if x['nota']:
                a['notas'].add(x['nota'])
        self.items = []
        for a in agg.values():
            a['precio'] = a['rev'] / a['kgp'] if a['kgp'] else None
            a['cv'] /= a['kg']; a['zog'] = a['zogkg'] / a['kg']
            a['margen_inf'] = sum(k * v for k, v in a['minf']) / sum(k for k, _ in a['minf']) if a['minf'] else None
            a['notas'] = sorted(a['notas']); a['form_prog'] = sorted(a['form_prog'])
            self.items.append(a)
        self._bloques()

    def _bloques(self):
        P = self.params; self.blocks = []; nv = 0
        for it in self.items:
            pl = it['planta']; x0 = np.array(self.forms[it['k']]['pct'], float)
            V = [s for s in P['var'][pl] if s in self.idx]; vi = [self.idx[s] for s in V]
            fixed = x0.copy(); fixed[vi] = 0
            u = np.array([max(P['maxf'][(pl, s)], x0[self.idx[s]]) for s in V])
            grupos = []
            for name, gs, lim in self.grupos:
                cur = sum(x0[self.idx[s]] for s in gs if s in self.idx)
                grupos.append((name, gs, max(lim, cur + 1e-9), cur > lim + 1e-9))
            self.blocks.append(dict(it=it, pl=pl, V=V, vi=vi, x0=x0, fixed=fixed, nut0=x0 @ self.N, nfix=fixed @ self.N,
                                    rem=1 - fixed.sum(), u=u, grupos=grupos, off=nv, safe=0.0))
            nv += 2 * len(V)
        self.NV = nv

    # ---------- optimización
    def _resolver(self, pr_over=None, stk_over=None, con_stock=True):
        pr_over = pr_over or {}; stk_over = stk_over or {}
        NV, N, idx = self.NV, self.N, self.idx
        rows, L, H = [], [], []
        c = np.zeros(NV); LB = np.zeros(NV); UB = np.zeros(NV); IN = np.zeros(NV)
        for b in self.blocks:
            n = len(b['V']); o = b['off']; pl = b['pl']; kg = b['it']['kg']
            c[o:o + n] = [pr_over.get((pl, s), self.price[pl][idx[s]]) * kg for s in b['V']]
            UB[o:o + n] = b['u']; UB[o + n:o + 2 * n] = 1; IN[o + n:o + 2 * n] = 1
            e = np.zeros(NV); e[o:o + n] = 1; rows.append(e); L.append(b['rem']); H.append(b['rem'])
            for nm, t, d in self.cons:
                j = NUT.index(nm); e = np.zeros(NV); e[o:o + n] = N[b['vi'], j]
                tgt = b['nut0'][j] + d - b['nfix'][j] + b['safe'] * max(1, abs(b['nut0'][j])) * 0.01 * (1 if t == '>=' else -1)
                rows.append(e)
                if t == '>=':
                    L.append(tgt); H.append(np.inf)
                else:
                    L.append(-np.inf); H.append(tgt)
            for name, gs, cap, _ in b['grupos']:
                e = np.zeros(NV); fx = sum(b['fixed'][idx[s]] for s in gs if s in idx); hit = False
                for t, s in enumerate(b['V']):
                    if s in gs:
                        e[o + t] = 1; hit = True
                if hit:
                    rows.append(e); L.append(-np.inf); H.append(cap - fx)
            for t in range(n):
                e = np.zeros(NV); e[o + t] = 1; e[o + n + t] = -self.mininc; rows.append(e); L.append(0); H.append(np.inf)
                e = np.zeros(NV); e[o + t] = 1; e[o + n + t] = -b['u'][t]; rows.append(e); L.append(-np.inf); H.append(0)
        slk = []
        if con_stock:
            claves = [(PLANTAS_PROPIAS, s) for s in STOCK_COMUN] + \
                     [((pl,), s) for pl in PLANTAS_PROPIAS for s in self.params['var'].get(pl, []) if s not in STOCK_COMUN]
            for pls, s in claves:
                e = np.zeros(NV); hit = False
                for b in self.blocks:
                    if b['pl'] in pls and s in b['V']:
                        e[b['off'] + b['V'].index(s)] = b['it']['kg']; hit = True
                if hit:
                    cap = sum(stk_over.get((p, s), self.stock[p].get(s, 0) * self.uso_stock) for p in pls)
                    slk.append((pls, s, e, cap))
        ns = len(slk)
        ext = lambda v, x=0.0: np.concatenate([v, np.full(ns, x)])
        rows = [ext(r) for r in rows]
        for i, (pls, s, e, cap) in enumerate(slk):
            r = ext(e); r[NV + i] = -1; rows.append(r); L.append(-np.inf); H.append(cap)
        LB = ext(LB); UB = np.concatenate([UB, np.full(ns, np.inf)]); IN = ext(IN)
        A = LinearConstraint(np.array(rows), L, H)
        if ns:   # etapa 1: minimizar faltantes de stock
            s1 = milp(np.concatenate([np.zeros(NV), np.ones(ns)]), constraints=A, bounds=Bounds(LB, UB),
                      integrality=IN, options={'time_limit': 60})
            if s1.x is None:
                return None, []
            rows.append(np.concatenate([np.zeros(NV), np.ones(ns)])); L.append(-np.inf); H.append(s1.fun * 1.001 + 1)
            A = LinearConstraint(np.array(rows), L, H)
        sol = milp(ext(c), constraints=A, bounds=Bounds(LB, UB), integrality=IN,
                   options={'time_limit': 120, 'mip_rel_gap': 1e-6})
        if sol.x is None:
            return None, []
        falt = [(pls, s, float(sol.x[NV + i]), cap) for i, (pls, s, e, cap) in enumerate(slk)]
        return sol, falt

    def _cumple(self, xf, b):
        nt = xf @ self.N
        for nm, t, d in self.cons:
            j = NUT.index(nm); lim = b['nut0'][j] + d
            if (t == '>=' and nt[j] < lim - 1e-9) or (t == '<=' and nt[j] > lim + 1e-9):
                return False
        return True

    def optimizar(self, progreso=None):
        """Optimización conjunta; redondea a 0,1% y ajusta márgenes de seguridad hasta que todo cumpla."""
        for it in range(8):
            if progreso:
                progreso(it)
            sol, falt = self._resolver()
            if sol is None:
                raise RuntimeError('El problema no tiene solución con las restricciones actuales.')
            res, malos = [], []
            for b in self.blocks:
                n = len(b['V']); xv = sol.x[b['off']:b['off'] + n]
                xr = np.round(xv, 3); j = int(np.argmax(xv)); xr[j] = round(b['rem'] - (xr.sum() - xr[j]), 6)
                xf = b['fixed'].copy(); xf[b['vi']] = xr; res.append(xf)
                if not self._cumple(xf, b):
                    malos.append(b)
            if not malos:
                break
            for b in malos:
                b['safe'] += 0.05
        self.sol, self.faltantes = sol, falt
        for b, xf in zip(self.blocks, res):
            pr = self.price[b['pl']]
            b['x1'] = xf; b['cost0'] = float(b['x0'] @ pr); b['cost1'] = float(xf @ pr)
            b['n0'] = b['x0'] @ self.N; b['n1'] = xf @ self.N; b['cumple'] = self._cumple(xf, b)
        return self.resumen()

    def resumen(self):
        out = []
        for b in self.blocks:
            it = b['it']; p = it['precio']
            otros = it['cv'] + it.get('zog', 0)
            m0 = (p - b['cost0'] - otros) / p if p else None
            m1 = (p - b['cost1'] - otros) / p if p else None
            out.append(dict(planta=it['planta'], codigo=it['codigo'], formula=it['formula'], producto=it['producto'],
                            kg=it['kg'], precio=p, margen_informado=it['margen_inf'], costo_actual=b['cost0'],
                            costo_sugerido=b['cost1'], ahorro_kg=b['cost0'] - b['cost1'], otros_costos=it['cv'], zog1=it.get('zog', 0),
                            margen_actual=m0, margen_sugerido=m1, ahorro_semana=(b['cost0'] - b['cost1']) * it['kg'],
                            cumple=b['cumple'], notas='; '.join(it['notas'])))
        return out

    def uso_ingredientes(self):
        u0 = collections.defaultdict(float); u1 = collections.defaultdict(float)
        for b in self.blocks:
            for i, s in enumerate(self.sku):
                u0[(b['pl'], s)] += b['x0'][i] * b['it']['kg']; u1[(b['pl'], s)] += b['x1'][i] * b['it']['kg']
        return u0, u1

    def valor_sombra_stock(self, kg_extra=1000):
        """Ahorro por kg adicional de cada stock que limita la solución."""
        base = self.sol.fun; out = []
        for pls, s, short, cap in self.faltantes:
            uso = sum(self.uso_ingredientes()[1][(p, s)] for p in pls)
            if uso >= cap * 0.995:
                over = {(p, s): self.stock[p].get(s, 0) * self.uso_stock for p in pls}; over[(pls[0], s)] += kg_extra
                sol, _ = self._resolver(stk_over=over)
                if sol is not None:
                    out.append(dict(plantas='+'.join(pls), sku=s, ingrediente=self.ings[self.idx[s]]['name'],
                                    precio=float(self.price[pls[0]][self.idx[s]]), ahorro_por_kg=(base - sol.fun) / kg_extra))
        return out
