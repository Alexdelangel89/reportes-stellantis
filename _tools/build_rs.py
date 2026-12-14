"""Arma data.json de los reportes Renault y Stellantis.

RAW: carpeta con
  control.xlsx               export del Sheet "Control Presupuesto y Metas Stellantis 2026"
  renault*.json              Meta, nivel anuncio, diario (cuenta Renault Chihuahua 415955232803601)
  altamotriz*.json ram*.json jeep*.json seminuevos*.json leapmotor*.json   Meta Stellantis
  *_campaigns.json           opcional: lista [fecha, id_campaña, nombre, gasto, leads, impresiones, clics]
OUT_RENAULT / OUT_STELLANTIS: rutas a data.json; UPDATED: texto de la hora.
Las metas salen de la pestaña "<MES> <AÑO> Bintent" de cada mes con datos. Cada línea de meta
se liga a su campaña por el ID de la columna AH, igual que el control.
"""
import json, os, re, glob, collections
import openpyxl

MES = ['ENE','FEB','MAR','ABR','MAY','JUN','JUL','AGO','SEP','OCT','NOV','DIC']
RAW = os.environ.get('RAW', 'raw')
ACCOUNTS = {'renault': ['renault'], 'stellantis': ['altamotriz', 'ram', 'jeep', 'seminuevos', 'leapmotor']}

def num(v):
    if isinstance(v, dict): v = v.get('value')
    try: return float(v or 0)
    except: return 0.0

def load_entities(p):
    d = json.load(open(p))
    if isinstance(d, list) and d and isinstance(d[0], dict) and 'text' in d[0]: d = json.loads(d[0]['text'])
    if isinstance(d, list): return None
    return json.loads(d['ad_entities'])

RES = collections.defaultdict(float); RIND = {}
IND = {'actions:onsite_conversion.messaging_conversation_started_7d': 'conversaciones', 'reach': 'personas alcanzadas',
       'actions:link_click': 'clics', 'actions:leadgen.other': 'leads'}
def add_result(d, cid, r):
    if not isinstance(r, dict): return
    vals = r.get('values') or []
    v = sum(num(x.get('value')) for x in vals) if vals else 0
    RES[(d, cid)] += v
    if r.get('indicator'): RIND[cid] = IND.get(r['indicator'], 'resultados')

def campaign_days(brand):
    """Suma anuncios (o campañas) por campaña y día."""
    agg = collections.defaultdict(lambda: [0.0, 0, 0, 0]); names = {}
    for pre in ACCOUNTS[brand]:
        for p in sorted(glob.glob(os.path.join(RAW, pre + '*.json'))):
            if p.endswith('_results.json'):
                continue
            if p.endswith('_campaigns.json'):
                for d, cid, n, sp, ld, im, cl in json.load(open(p)):
                    names[cid] = n; a = agg[(d, cid)]; a[0] += sp; a[1] += ld; a[2] += im; a[3] += cl
                continue
            ents = load_entities(p) or []
            for e in ents:
                cid = e.get('campaign_id') or e['id']; names[cid] = e.get('campaign_name') or e['name']
                if 'results' in e: add_result(e['date_start'], cid, e['results'])
                a = agg[(e['date_start'], cid)]
                a[0] += num(e['amount_spent']); a[1] += int(num(e['onsite_conversion_lead_grouped'] if 'onsite_conversion_lead_grouped' in e else e.get('lead'))); a[2] += int(num(e.get('impressions'))); a[3] += int(num(e.get('clicks')))
    return agg, names

def region(s, brand):
    u = ' ' + s.upper().replace('_', ' ') + ' '
    has = lambda t: re.search(r'(?<![A-Z])' + t + r'(?![A-Z])', u)
    if has('CUU') and has('FOR'): return 'Chihuahua + Foráneas'
    if has('CUU') and has('JRZ'): return 'Chihuahua + Juárez'
    if 'PARRAL' in u or has('NCG'): return 'Parral y NCG'
    if has('FOR'): return 'Foráneas'
    if has('JRZ'): return 'Juárez'
    if has('CUH'): return 'Cuauhtémoc'
    if has('CUU'): return 'Chihuahua'
    if 'CHIHUAHUA' in u and 'JRZ' in u: return 'Chihuahua + Juárez'
    return ''

def dep_of(name, hdr):
    u = (name + ' ' + hdr).upper()
    if 'B2B' in u: return 'B2B'
    if 'SEMINUEVOS' in u or re.search(r'(^|_)SEM(_|$)', u): return 'Seminuevos'
    if any(k in u for k in ('SERV', 'WSP', 'EVENTO', 'POSTVENTA')): return 'Postventa'
    return 'Nuevos'

def parse_goals(path, tab):
    """Devuelve {'stellantis': [...], 'renault': [...]} con las líneas de meta del mes."""
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    if tab not in wb.sheetnames: return None
    out = {'stellantis': [], 'renault': []}; brand = 'stellantis'; cols = None; hdr = ''; make = ''
    for r in wb[tab].iter_rows(min_row=1, max_row=300, max_col=34, values_only=True):
        r = list(r) + [None] * (34 - len(r))
        cells = [str(x).strip() if x is not None else '' for x in r]
        if any(c.upper().startswith('CUU - JRZ') for c in cells): brand = 'renault'; make = ''; continue
        if 'INVERSIÓN' in cells and ('LEADS META' in cells):
            cols = dict(inv=cells.index('INVERSIÓN'), leads=cells.index('LEADS META'), cpl=cells.index('CPL META'))
            hdr = ' '.join(cells[:cols['cpl']]); make = ''; continue
        if not cols or str(cells[0]).upper().startswith('INVERSIÓN BM'): continue
        ni = cols['cpl'] - 1; name = cells[ni]; cid = re.sub(r'\D', '', cells[33])
        if ni - 1 >= 0 and cells[ni - 1] and cells[ni - 1].upper() not in ('TRUE', 'FALSE') and not cells[ni - 1].upper() == 'TOTAL':
            make = cells[ni - 1]
        try: inv = float(r[cols['inv']] or 0)
        except: inv = 0
        if not name or inv <= 0 or (name.upper() == 'TOTAL' and not cid): continue
        try: leads = int(round(float(r[cols['leads']] or 0)))
        except: leads = 0
        dep = dep_of(name + ' ' + make, hdr)
        if dep == 'Seminuevos': name = 'Seminuevos'
        out[brand].append(dict(id=cid, m=name, make=make, dep=dep, leads=leads, inv=round(inv, 2), cpl=round(inv / leads, 2) if leads else 0))
    return out

MODELS = [('RAM 1200', 'RAM 1200'), ('RAM 1500', 'RAM 1500'), ('RAM 700', 'RAM 700'), ('ATTITUDE', 'Attitude 2026'), ('WRANGLER', 'Wrangler'),
          ('COMPASS', 'Compass'), ('RENEGADE', 'Renegade'), ('COMMANDER', 'Commander'), ('CHEROKEE', 'Cherokee'), ('GCH', 'GCH'), ('_JT_', 'JT'),
          ('B10', 'B10'), ('KWID', 'Kwid'), ('KOLEOS', 'Koleos 26'), ('ARKANA', 'Arkana'), ('BOREAL', 'Boreal'), ('OROCH', 'B2B'), ('B2B', 'B2B')]
MAKE = {'Attitude 2026': 'Dodge', 'RAM 700': 'RAM', 'RAM 1200': 'RAM', 'RAM 1500': 'RAM', 'B10': 'Leapmotor'}

def make_of(model, brand):
    if brand == 'renault': return model
    return MAKE.get(model, 'Jeep')

def guess(name, brand):
    """Clasifica una campaña que no está ligada a ninguna línea del control."""
    u = '_' + name.upper() + '_'; dep = dep_of(name, '')
    model = next((v for k, v in MODELS if k in u), None)
    r = region(name, brand)
    if dep == 'Seminuevos': return r, 'Seminuevos', dep, 'Seminuevos'
    if dep == 'Postventa':
        kind = 'Servicio (WhatsApp)' if name.upper().startswith('CONV') else 'Servicio (Alcance)' if name.upper().startswith('ALC') else 'Servicio (Interacción)' if name.upper().startswith('INT') else 'Servicio'
        return r, 'Postventa', dep, kind
    model = model or name
    a = make_of(model, brand)
    return r, a, dep, (model + ' ' + r).strip() if r else model

def build(brand, goals_by_month):
    RES.clear(); RIND.clear()
    agg, names = campaign_days(brand)
    for pre in ACCOUNTS[brand]:
        for p in glob.glob(os.path.join(RAW, pre + '*_results.json')):
            if RES and any(k[1] in {c for _, c, *_ in json.load(open(p))} for k in RES): continue
            for d, cid, ind, v in json.load(open(p)):
                RES[(d, cid)] += v; RIND[cid] = IND.get(ind, 'resultados')
    gmap = {}; goals = {}
    for mon, lines in goals_by_month.items():
        gl = []
        for g in lines:
            camp = names.get(g['id'], '')
            r = region(g['m'], brand) or region(camp, brand) or ('Chihuahua + Foráneas' if brand == 'stellantis' else 'Chihuahua + Juárez')
            if g['dep'] == 'Nuevos':
                model = next((v for k, v in MODELS if k in '_' + g['m'].upper().replace(' ', '_') + '_'), g['m'])
                a = g['make'].title() if g['make'] and brand == 'stellantis' else make_of(model, brand)
                if a.upper() == 'RAM': a = 'RAM'
            else:
                a = g['dep']
            row = dict(r=r, a=a, dep=g['dep'], m=g['m'], cpl=g['cpl'], leads=g['leads'], inv=g['inv'])
            gl.append(row)
            if g['id']: gmap[(mon, g['id'])] = row
        goals[mon] = gl
    rows = []
    for (d, cid), (sp, ld, im, cl) in agg.items():
        if sp <= 0 and im <= 0: continue
        g = gmap.get((d[:7], cid))
        if g: r, a, dep, m = g['r'], g['a'], g['dep'], g['m']
        else:
            r, a, dep, m = guess(names[cid], brand)
            pv = [x for x in goals.get(d[:7], []) if x['dep'] == 'Postventa' and x['m'] != 'Eventos']
            if dep == 'Postventa' and len(pv) == 1:  # una sola línea de servicio en el control: ahí cuenta
                r, a, dep, m = pv[0]['r'], pv[0]['a'], pv[0]['dep'], pv[0]['m']
        row = dict(d=d, ch='Meta', r=r or 'Todas', a=a, dep=dep, m=m, c=names[cid], sp=round(sp, 2), ld=ld, im=im, cl=cl)
        if dep == 'Postventa' and RIND.get(cid):
            row['rs'] = int(round(RES.get((d, cid), 0))); row['ri'] = RIND[cid]
        rows.append(row)
    return rows, goals, names, gmap

def merge(old, new):
    days = {x['d'] for x in new}
    return sorted([x for x in old if x['d'] not in days] + new, key=lambda x: (x['d'], x['a'], x['c']))

CFG = {
    'stellantis': dict(name='Stellantis Chihuahua', labels=dict(r='Ciudad', a='Marca', agency='Resultados por marca',
                       agencySub='Nuevos y seminuevos en el periodo elegido.', reach='Campañas de postventa',
                       reachSub='Campañas de servicio: conversaciones de WhatsApp, alcance y clics.'),
                       deps=['Nuevos', 'Seminuevos', 'Postventa'], nonlead=['Postventa', 'Alcance'], goalLabelModel=True, activeOnly=True),
    'renault': dict(name='Renault Chihuahua', labels=dict(r='Ciudad', a='Vehículo', agency='Resultados por vehículo',
                    agencySub='Autos nuevos y seminuevos en el periodo elegido.', reach='Campañas de postventa',
                    reachSub='Servicio: alcance e interacción.'),
                    deps=['Nuevos', 'Seminuevos', 'B2B', 'Postventa'], nonlead=['Postventa', 'Alcance'], goalLabelModel=True, activeOnly=True),
}

if __name__ == '__main__':
    outs = {'renault': os.environ.get('OUT_RENAULT', 'renault.json'), 'stellantis': os.environ.get('OUT_STELLANTIS', 'stellantis.json')}
    ctl = os.path.join(RAW, 'control.xlsx')
    for brand in ('stellantis', 'renault'):
        _, names = campaign_days(brand)
        months = sorted({d[:7] for (d, _) in _})
        prev = json.load(open(outs[brand])) if os.path.exists(outs[brand]) else {}
        gbm = {}
        for mon in months:
            y, m = mon.split('-'); tab = f'{MES[int(m) - 1]} {y} Bintent'
            g = parse_goals(ctl, tab) if os.path.exists(ctl) else None
            if g: gbm[mon] = g[brand]
        rows, goals, names, gmap = build(brand, gbm)
        allg = dict(prev.get('goals', {})); allg.update(goals)
        rows = merge(prev.get('rows', []), rows)
        json.dump(dict(brand=brand, cfg=CFG[brand], updated=os.environ.get('UPDATED', ''), goals_month=max(allg) if allg else '', goals=allg, rows=rows),
                  open(outs[brand], 'w'), ensure_ascii=False, separators=(',', ':'))
        linked = {cid for (_, cid) in gmap}; loose = sorted({names[c] for (_, c) in campaign_days(brand)[0] if c not in linked})
        print(brand, len(rows), 'filas', {k: len(v) for k, v in allg.items()}, 'metas ->', outs[brand])
        if loose: print('  campañas sin línea en el control:', loose)
