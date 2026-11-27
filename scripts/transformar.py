"""Convierte PasadenaRegistro.xlsx en los datos que usa el tablero (datos/datos.json y datos/datos.js)."""
import openpyxl, collections, datetime, re

def _iso(d): return d.strftime('%Y-%m-%d')
def _r2(x): return round(x + 1e-9, 2)
def _num(x): return float(x) if isinstance(x, (int, float)) else 0.0

def _buscar(ws, texto, max_r=80, max_c=60):
    t = texto.upper()
    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            v = ws.cell(r, c).value
            if isinstance(v, str) and v.strip().upper() == t:
                return r, c
    return None

def transformar(ruta):
    wb = openpyxl.load_workbook(ruta, data_only=True)
    hoy = datetime.datetime.now()
    e = wb['EDR']
    # --- periodos del EDR (fila DESDE/HASTA) ---
    pos = _buscar(e, 'DESDE')
    rd, cd = pos if pos else (3, 2)
    per = []
    c = cd + 1
    while c < 80:
        a, b = e.cell(rd, c).value, e.cell(rd + 1, c).value
        if isinstance(a, datetime.datetime) and isinstance(b, datetime.datetime):
            if not per or a > per[-1]['fin']:  # columnas de total (rango acumulado) se ignoran
                per.append(dict(ini=a, fin=b, col=c, trm=None))
        elif per and a is None and e.cell(rd, c + 1).value is None:
            break
        c += 1
    # --- TRM de ingreso por periodo ---
    pt = _buscar(e, 'TRM INGRESO')
    if pt:
        r, cc = pt
        for x in range(cc + 1, cc + 40):
            d = e.cell(1, x).value
            v = e.cell(r, x).value
            if isinstance(d, datetime.datetime) and isinstance(v, (int, float)):
                for p in per:
                    if p['ini'] == d: p['trm'] = float(v)
    vals = [p['trm'] for p in per if p['trm']]
    trm_def = sum(vals) / len(vals) if vals else 4000.0
    for p in per:
        if not p['trm']: p['trm'] = trm_def
    def per_de(d):
        for p in per:
            if p['ini'] <= d <= p['fin']: return p
        return per[-1] if per else dict(trm=trm_def)
    # --- filas por etiqueta en el EDR ---
    def fila(etq):
        for r in range(1, 120):
            for cc in (1, 2):
                v = e.cell(r, cc).value
                if isinstance(v, str) and v.strip().upper().replace('Ó', 'O') == etq: return r
        return None
    # --- costos por pedido ---
    cost = {}
    for r in wb['COSTOS'].iter_rows(min_row=2, values_only=True):
        if isinstance(r[0], (int, float)):
            cost[int(r[0])] = dict(cIca=_num(r[4]), cCo=_num(r[5]), cAduana=_num(r[6]), cDex=_num(r[7]), cFlete=_num(r[8]), cCultivo=_num(r[10]))
    # --- cartera ---
    left, pay = {}, {}
    for r in wb['CARTERA'].iter_rows(min_row=2, values_only=True):
        if isinstance(r[0], (int, float)): left[int(r[0])] = r[:7]
        if len(r) > 8 and isinstance(r[8], (int, float)): pay[int(r[8])] = r[8:15]
    # --- pedidos ---
    orders = collections.OrderedDict()
    for r in wb['PEDIDOS'].iter_rows(min_row=2, values_only=True):
        if not isinstance(r[0], (int, float)) or not isinstance(r[2], datetime.datetime): continue
        n = int(r[0])
        o = orders.setdefault(n, dict(lines=[], fecha=r[2], cliente=(r[3] or '').strip(), pais=r[4] or '', com=0.0, ing=0.0, caja=0.0, cc=0.0))
        cajas = float(r[6] or 0); tc = int(r[8] or 0); nopaga = float(r[10] or 0)
        tipo = r[7] if r[7] in ('QB', 'EB') else 'QB'
        o['lines'].append(dict(flor=(r[5] or '').strip(), cajas=round(cajas, 4), tipo=tipo, tallosCaja=tc, noPaga=round(nopaga, 4), precio=float(r[12] or 0)))
        o['cc'] += _num(r[17]); o['com'] += _num(r[19]); o['ing'] += _num(r[15]); o['caja'] += _num(r[20])
    sales = []
    for n, o in orders.items():
        usd = 0; cajas = 0; tallos = 0
        for l in o['lines']:
            env = l['cajas'] * l['tallosCaja']; pag = max(0, env - l['noPaga'])
            usd += _r2(pag * l['precio']); cajas += l['cajas']; tallos += env
        usd = _r2(usd)
        nombres = []
        for l in o['lines']:
            if l['flor'] and l['flor'] not in nombres: nombres.append(l['flor'])
        trm = per_de(o['fecha'])['trm']; pagos = []
        lf = left.get(n)
        if lf and lf[4] and int(lf[4]) in pay:
            p = pay[int(lf[4])]; trm = float(lf[5] or p[4] or trm); dif = _num(lf[6])
            if isinstance(p[2], datetime.datetime):
                pagos = [dict(fecha=_iso(p[2]), usd=usd, trm=round(trm, 4), comision=int(round(max(dif, 0) * trm)))]
        d = dict(id='v%03d' % n, n=n, tipo='export', fecha=_iso(o['fecha']), cliente=o['cliente'], pais=o['pais'],
                 producto=', '.join(nombres)[:80], cajas=round(cajas, 4), tallos=int(round(tallos)), pagos=pagos,
                 usd=usd, trm=round(trm, 4), lineas=o['lines'],
                 comisionPct=round(o['com'] / o['ing'] * 100, 4) if o['ing'] else 0, costoCajas=int(round(o['caja'])))
        d.update({k: int(round(v)) for k, v in cost.get(n, {}).items()})
        sales.append(d)
    # --- compras de flor externa (agrupadas por remisión) ---
    def gasto(id_, fecha, prov, cat, desc, base, factura=''):
        return dict(id=id_, fecha=fecha, proveedor=prov, categoria=cat, descripcion=desc, factura=factura, base=int(round(base)))
    exps = []; grp = collections.OrderedDict()
    for r in wb['COMPRA_FLOR_EXT'].iter_rows(min_row=2, values_only=True):
        if not (r[0] and r[3] and r[2]) or not isinstance(r[3], datetime.datetime): continue
        cop = r[11] if isinstance(r[11], (int, float)) and r[11] else _num(r[10]) * _num(r[12])
        k = (str(r[1]).strip() if r[1] is not None else '', str(r[2]).strip(), r[3])
        g = grp.setdefault(k, dict(base=0.0, vars=[])); g['base'] += cop
        v = str(r[0]).strip()
        if v not in g['vars']: g['vars'].append(v)
    for i, (k, g) in enumerate(grp.items()):
        rem, ven, fec = k
        if g['base'] <= 0: continue
        desc = ('Remisión %s · ' % rem if rem else 'Compra de flor · ') + ', '.join(g['vars'][:3]) + (' y %d más' % (len(g['vars']) - 3) if len(g['vars']) > 3 else '')
        exps.append(gasto('c%03d' % i, _iso(fec), ven, 'Material vegetal', desc, g['base'], rem))
    # --- flor propia (AgroEsperanza) por periodo ---
    ae = []
    w = wb['COMPRA_FLOR_INT']; pi = _buscar(w, 'INICIO', 120, 80)
    if pi:
        r0, c0 = pi
        for r in range(r0 + 1, r0 + 60):
            a, b, v, m = [w.cell(r, c0 + j).value for j in range(4)]
            if isinstance(a, datetime.datetime) and m == 'COP' and isinstance(v, (int, float)): ae.append((a, v))
    cap = lambda d: d if d <= hoy else hoy
    rows_fijos = [('Arriendo', 'Arriendo', fila('ARRIENDO')), ('Nómina', 'Mano de obra', fila('NOMINA')), ('Jornal', 'Mano de obra', fila('JORNAL'))]
    r_flor = fila('COSTOS FLOR')
    for i, p in enumerate(per):
        fd = _iso(cap(p['fin']))
        for a, v in ae:
            if a == p['ini'] and v:
                exps.append(gasto('a%d' % (i + 1), fd, 'AE (flor propia)', 'Material vegetal', 'Flor de producción propia · periodo %d' % (i + 1), v))
        for nm, cat, r in rows_fijos:
            v = e.cell(r, p['col']).value if r else None
            if isinstance(v, (int, float)) and v:
                exps.append(gasto('f%d%s' % (i + 1, nm[0]), fd, nm, cat, '%s · periodo %d' % (nm, i + 1), v))
        # ajuste: cuando el EDR calcula la flor con el costo de compra de los pedidos (sin remisiones)
        if r_flor:
            target = e.cell(r_flor, p['col']).value
            if isinstance(target, (int, float)) and target > 0:
                ya = sum(x['base'] for x in exps if x['categoria'] == 'Material vegetal' and _iso(p['ini']) <= x['fecha'] <= _iso(p['fin']))
                adj = target - ya
                if adj > max(50000, 0.01 * target):
                    exps.append(gasto('p%d' % (i + 1), fd, 'Costo de compra de flor de los pedidos', 'Material vegetal',
                                      'Costo de compra de los pedidos del periodo %d no cubierto por remisiones' % (i + 1), adj))
    edr = leer_edr(e)
    return dict(generado=hoy.strftime('%Y-%m-%dT%H:%M:%S'), sales=sales, expenses=exps, edr=edr,
                cfg=dict(comisionPct=5), resumen=dict(pedidos=len(sales), gastos=len(exps), periodos=len(per)))


EDR_FILAS = [
    ('exportaciones', 'EXPORTACIONES'), ('despachos', 'DESPACHOS'), ('cajas', 'CAJAS'), ('tallos', 'TALLOS'),
    ('ingresos', 'INGRESOS BRUTO'), ('deduccion', 'DEDUCCION POR GIRO'), ('ingreso_neto', 'INGRESO USD'),
    ('costo_venta', 'COSTO DE VENTA'), ('flor', 'COSTOS FLOR'), ('flor_ext', 'COSTO FLOR EXT'), ('flor_ae', 'COSTO FLOR AE'),
    ('comision', 'COMISION DE VENTA'), ('exportacion', 'COSTO DE EXPORTACION'), ('c_cajas', 'COSTO CAJAS'),
    ('c_ica', 'COSTO ICA'), ('c_co', 'COSTO C.O'), ('c_aduana', 'COSTO DUANA'), ('c_dex', 'COSTO DEX'),
    ('flete_bog', 'COSTO FLETE A BOG'), ('flete_rio', 'COSTO FLETE A RIO'), ('utilidad_bruta', 'UTILIDAD BRUTA'),
    ('arriendo', 'ARRIENDO'), ('nomina', 'NOMINA'), ('jornal', 'JORNAL'), ('utilidad_operativa', 'UTILIDAD OPERATIVA'),
    ('impuestos', 'IMPUESTOS'), ('uodi', 'UODI'),
]


def _norm(t):
    import unicodedata
    t = unicodedata.normalize('NFD', str(t)).encode('ascii', 'ignore').decode()
    return ' '.join(t.upper().split())


def leer_edr(ws):
    """Lee el Estado de Resultados tal como está en la hoja EDR (COP en la columna del periodo y USD en la siguiente)."""
    filas = {}
    for r in range(1, 150):
        v = ws.cell(r, 2).value
        if not isinstance(v, str):
            continue
        n = _norm(v)
        for k, etq in EDR_FILAS:
            if k not in filas and (n == etq or n == etq + ' USD' or n == etq + ' COP'):
                filas[k] = r
                break
    pos = _buscar(ws, 'DESDE')
    rd, cd = pos if pos else (3, 2)
    periodos = []
    ultimo_fin = None
    for c in range(cd + 1, 120):
        a, b = ws.cell(rd, c).value, ws.cell(rd + 1, c).value
        if not (isinstance(a, datetime.datetime) and isinstance(b, datetime.datetime)):
            continue
        es_total = ultimo_fin is not None and a <= ultimo_fin
        cop, usd = {}, {}
        for k, r in filas.items():
            v1, v2 = ws.cell(r, c).value, ws.cell(r, c + 1).value
            cop[k] = float(v1) if isinstance(v1, (int, float)) else 0.0
            usd[k] = float(v2) if isinstance(v2, (int, float)) else 0.0
        periodos.append(dict(k='TOTAL' if es_total else 'P%d' % (len([p for p in periodos if p['k'] != 'TOTAL']) + 1),
                             ini=_iso(a), fin=_iso(b), cop=cop, usd=usd))
        if not es_total:
            ultimo_fin = b
    faltan = [etq for k, etq in EDR_FILAS if k not in filas]
    con_datos = any(p['cop'].get('ingresos') for p in periodos)
    return dict(periodos=periodos, faltan=faltan, ok=bool(periodos) and con_datos)
