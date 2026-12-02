#!/usr/bin/env python3
"""Baut tally_food.db aus Open Food Facts (DACH-Auszug) und dem BLS 4.0.
Aufruf: python pipeline/build_db.py
"""
import csv, sys, os, re, math, html, sqlite3, time, collections
sys.path.insert(0, os.path.dirname(__file__))
from foldlib import fold, tokens
import openpyxl

ROOT = os.environ.get('TALLY_ROOT') or os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OFF_TSV = f'{ROOT}/data/off_dach.tsv'
BLS_XLSX = f'{ROOT}/data/bls/BLS_4_0_2025_DE/BLS_4_0_Daten_2025_DE.xlsx'
OUT = os.environ.get('TALLY_OUT') or f'{ROOT}/data/tally_food.db'  # update_db.sh baut in eine Temp-Datei
STAGE = f'{ROOT}/data/stage.db'
csv.field_size_limit(10**8)

F_UNSURE, F_DERIVED, F_INCOMPLETE, F_COMPLETE = 1, 2, 4, 8

# Mikronaehrstoffe: Schluessel -> (OFF-Spalte, Faktor von g nach Zieleinheit)  (mg: 1e3, ug: 1e6)
MICRO_OFF = {
    'vita': ('vitamin-a_100g', 1e6), 'vitd': ('vitamin-d_100g', 1e6), 'vite': ('vitamin-e_100g', 1e3),
    'vitk': ('vitamin-k_100g', 1e6), 'vitc': ('vitamin-c_100g', 1e3), 'b1': ('vitamin-b1_100g', 1e3),
    'b2': ('vitamin-b2_100g', 1e3), 'niacin': ('vitamin-pp_100g', 1e3), 'b6': ('vitamin-b6_100g', 1e3),
    'folat': ('vitamin-b9_100g', 1e6), 'b12': ('vitamin-b12_100g', 1e6), 'ca': ('calcium_100g', 1e3),
    'fe': ('iron_100g', 1e3), 'mg': ('magnesium_100g', 1e3), 'k': ('potassium_100g', 1e3),
    'zn': ('zinc_100g', 1e3), 'p': ('phosphorus_100g', 1e3), 'iod': ('iodine_100g', 1e6),
    'chol': ('cholesterol_100g', 1e3),
}
# BLS-Code -> (Schluessel, Faktor auf Zieleinheit)
MICRO_BLS = {
    'VITA': ('vita', 1), 'VITD': ('vitd', 1), 'VITE': ('vite', 1), 'VITK': ('vitk', 1), 'VITC': ('vitc', 1),
    'THIA': ('b1', 1), 'RIBF': ('b2', 1), 'NIA': ('niacin', 1), 'VITB6': ('b6', 0.001), 'FOL': ('folat', 1),
    'VITB12': ('b12', 1), 'CA': ('ca', 1), 'FE': ('fe', 1), 'MG': ('mg', 1), 'K': ('k', 1), 'ZN': ('zn', 1),
    'P': ('p', 1), 'ID': ('iod', 1), 'CHORL': ('chol', 1),
}
MICRO_MAX = {'vita': 20000, 'vitd': 200, 'vite': 300, 'vitk': 3000, 'vitc': 3000, 'b1': 50, 'b2': 50,
             'niacin': 200, 'b6': 50, 'folat': 3000, 'b12': 500, 'ca': 3000, 'fe': 100, 'mg': 1500,
             'k': 6000, 'zn': 100, 'p': 3000, 'iod': 5000, 'chol': 3000}


def num(s):
    if s is None:
        return None
    if isinstance(s, (int, float)):
        return float(s)
    s = str(s).strip().replace(',', '.')
    m = re.match(r'^[<>~\s]*(-?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?)', s)
    if not m:
        return None
    try:
        return float(m.group(1))
    except Exception:
        return None


def clean_name(s):
    s = html.unescape(s or '')
    s = re.sub(r'\s+', ' ', s).strip(' \t"\'.,;:-_/')
    if len(s) > 3 and s.isupper():
        s = s.title()
    if s and s[0].islower():
        s = s[0].upper() + s[1:]
    return s


DRINK_RE = re.compile(r'(\d)\s*(ml|cl|dl|l|liter)\b', re.I)
G_RE = re.compile(r'(\d+(?:[.,]\d+)?)\s*(kg|g|ml|cl|dl|l)\b', re.I)


def parse_qty(q):
    """-> (menge_in_g_oder_ml, einheit g|ml) oder (None, None)"""
    if not q:
        return None, None
    m = G_RE.search(q.replace('\u00a0', ' '))
    if not m:
        return None, None
    v = float(m.group(1).replace(',', '.'))
    u = m.group(2).lower()
    if u == 'kg':
        return v * 1000, 'g'
    if u == 'g':
        return v, 'g'
    if u == 'ml':
        return v, 'ml'
    if u == 'cl':
        return v * 10, 'ml'
    if u == 'dl':
        return v * 100, 'ml'
    return v * 1000, 'ml'


def pop_score(row):
    scans = num(row['unique_scans_n']) or 0
    scan_norm = min(1.0, math.log2(1 + scans) / math.log2(1 + 300))
    bde = 0.0
    for t in row['popularity_tags'].split(','):
        m = re.match(r'top-(\d+)-de-scans-(\d{4})', t)
        if m:
            n = int(m.group(1))
            yr = int(m.group(2))
            v = 1 - math.log10(max(n, 10)) / 6.0
            v *= 0.85 + 0.15 * (yr - 2019) / 7.0
            bde = max(bde, v)
        elif t.startswith('top-country-de-scans'):
            bde = max(bde, 0.30)
    return scan_norm, bde


def off_record(row):
    name = clean_name(row['product_name']) or clean_name(row['generic_name'])
    if not name or len(name) < 2 or len(name) > 110:
        return None
    if re.search(r'https?://|www\.', name) or not re.search(r'[A-Za-zÄÖÜäöüß]', name):
        return None
    brand = clean_name(row['brands'].split(',')[0]) if row['brands'] else ''
    allbrands = ' '.join(clean_name(b) for b in row['brands'].split(',')[:3]) if row['brands'] else ''
    kcal = num(row['energy-kcal_100g'])
    kj = num(row['energy-kj_100g'])
    fat, sat = num(row['fat_100g']), num(row['saturated-fat_100g'])
    carb, sugar = num(row['carbohydrates_100g']), num(row['sugars_100g'])
    fiber, prot = num(row['fiber_100g']), num(row['proteins_100g'])
    salt = num(row['salt_100g'])
    if salt is None and num(row['sodium_100g']) is not None:
        salt = num(row['sodium_100g']) * 2.5
    alc = num(row['alcohol_100g']) or 0.0
    if kcal is None and kj is not None:
        kcal = kj / 4.184
    if kcal is None and None in (fat, carb, prot):
        return None
    flags = 0
    for v, lo, hi in ((fat, 0, 100), (carb, 0, 100), (prot, 0, 100), (fiber, 0, 100), (salt, 0, 100)):
        if v is not None and not (lo <= v <= hi):
            return None
    if sat is not None and fat is not None and sat > fat + 0.5:
        sat = fat
    if sugar is not None and carb is not None and sugar > carb + 0.5:
        sugar = carb
    mass = sum(v or 0 for v in (fat, carb, prot, fiber, salt)) + alc
    if mass > 108:
        return None
    calc = None
    if None not in (fat, carb, prot):
        calc = 4 * prot + 4 * carb + 9 * fat + 2 * (fiber or 0) + 7 * alc
    if kcal is None:
        kcal = calc
        flags |= F_DERIVED
    elif calc is not None and abs(kcal - calc) > max(0.30 * calc, 45):
        alt = kj / 4.184 if kj is not None else None
        if alt is not None and abs(alt - calc) <= max(0.30 * calc, 45):
            kcal = alt
        else:
            flags |= F_UNSURE
    if kcal is None or not (0 <= kcal <= 950):
        return None
    if None in (fat, carb, prot):
        flags |= F_INCOMPLETE
    if 'en:nutrition-facts-completed' in row['states_tags']:
        flags |= F_COMPLETE
    qty = row['quantity'].strip()
    qv, qu = parse_qty(qty)
    cats = row['categories_tags'].lower()
    drink = (qu == 'ml') or any(k in cats for k in ('en:beverages', 'en:waters', 'en:juices', 'en:sodas'))
    unit = 'ml' if (drink and qu != 'g') else 'g'
    portions = []
    sq = num(row['serving_quantity'])
    if sq and 1 <= sq <= 2000:
        portions.append(('Portion', sq))
    if qv and 5 <= qv <= 2500 and not any(abs(qv - p[1]) < 0.5 for p in portions):
        portions.append(('Packung', qv))
    micro = []
    for k, (col, fac) in MICRO_OFF.items():
        v = num(row[col])
        if v is not None and v > 0:
            v *= fac
            if v <= MICRO_MAX[k]:
                micro.append(f'{k}={v:.4g}')
    scan_norm, bde = pop_score(row)
    comp = min(1.0, num(row['completeness']) or 0.0)
    ger = 'en:germany' in row['countries_tags']
    prior = 12 + 38 * scan_norm + 32 * bde + (7 if ger else 0) + 8 * comp
    if flags & F_UNSURE:
        prior *= 0.55
    if flags & F_INCOMPLETE:
        prior *= 0.8
    if not (flags & F_COMPLETE):
        prior -= 2
    if len(name) > 70:
        prior -= 3
    if name == name.lower() and len(name) > 12:
        prior -= 1
    aliases = []
    for t in row['categories_tags'].split(','):
        if t.startswith('de:'):
            aliases.append(t[3:].replace('-', ' '))
    gname = clean_name(row['generic_name'])
    if gname and fold(gname) != fold(name) and len(gname) < 70:
        aliases.append(gname)
    key = '|'.join([fold(name), fold(brand), f'{round(kcal)}', f'{round(prot or 0)}', f'{round(fat or 0)}', f'{round(carb or 0)}'])
    return dict(code=row['code'], name=name, brand=brand, allbrands=allbrands, qty=qty if len(qty) < 25 else '',
                unit=unit, kcal=kcal, fat=fat, sat=sat, carb=carb, sugar=sugar, fiber=fiber, prot=prot, salt=salt,
                portions=';'.join(f'{a}:{b:g}' for a, b in portions), micro=';'.join(micro), flags=flags,
                prior=prior, aliases=' '.join(aliases), key=key, src=2)


# ---------------------------------------------------------------- BLS
LIQ = re.compile(r'(milch|saft|wasser|bier|wein|cola|limonade|kaffee|tee\b|brühe|bruhe|nektar|schorle|likor|sekt|sahne|drink|getränk|getrank|smoothie)', re.I)
PORTION_RULES = [
    (r'^banane roh$', 'Stück', 120), (r'^apfel (geschalt )?roh$', 'Stück', 170), (r'^birne', 'Stück', 160),
    (r'^orange roh', 'Stück', 150), (r'^mandarine', 'Stück', 70), (r'^zitrone', 'Stück', 60), (r'^kiwi', 'Stück', 75),
    (r'^pfirsich roh', 'Stück', 150), (r'^nektarine', 'Stück', 140), (r'^pflaume', 'Stück', 35),
    (r'^tomate.* roh', 'Stück', 100), (r'^salatgurke', 'Stück', 400), (r'^gemusepaprika', 'Stück', 150),
    (r'^speisezwiebel roh', 'Stück', 80), (r'^knoblauch roh', 'Zehe', 5), (r'^karotte|^mohre', 'Stück', 80),
    (r'^kartoffel (ungeschalt|geschalt)', 'Stück', 90), (r'^avocado roh', 'Stück', 150),
    (r'^huhnerei roh$', 'Stück', 60), (r'^huhnerei eigelb roh', 'Stück', 20), (r'^huhnerei eiklar roh', 'Stück', 35),
    (r'^(roggenvollkornbrot|roggenmischbrot|weizenbrot|weizenmischbrot|vollkornbrot|dinkelbrot)', 'Scheibe', 45),
    (r'^weizentoastbrot', 'Scheibe', 25), (r'^(weizenbrotchen|semmel|brotchen)', 'Stück', 55),
    (r'^butter ', 'Portion', 10), (r'^olivenol', 'EL', 10), (r'^(sonnenblumenol|rapsol|speiseol)', 'EL', 10),
    (r'^hafer flocken$', 'Portion', 40), (r'^reis (poliert|parboiled|unpoliert).* roh', 'Portion', 80),
    (r'^(zucker|haushaltszucker)', 'TL', 4), (r'^honig', 'EL', 20),
    (r'^(gouda|edamer|emmentaler|tilsiter|schnittkase|butterkase)', 'Scheibe', 30),
    (r'^(kochschinken|schinken)', 'Scheibe', 20), (r'^salami', 'Scheibe', 10),
    (r'^speisequark', 'EL', 25), (r'^joghurt', 'Becher', 150), (r'^(kaffee|tee)\b', 'Tasse', 200),
    (r'^(erdnussbutter|erdnusscreme)', 'EL', 15), (r'^mandel', 'Handvoll', 30), (r'^(walnuss|haselnuss|cashew|erdnuss)', 'Handvoll', 30),
]
ALIASES = {
    'teigwaren': 'nudeln pasta', 'huhnerei': 'ei eier', 'speisequark': 'quark', 'kuhmilch': 'milch',
    'hahnchen': 'huhn huhnchen chicken', 'pute': 'truthahn', 'schwein': 'schweinefleisch', 'rind': 'rindfleisch',
    'kalb': 'kalbfleisch', 'mohre': 'karotte karotten', 'karotte': 'mohre mohren', 'kartoffel': 'kartoffeln erdapfel',
    'tomate': 'tomaten', 'gurke': 'gurken', 'zwiebel': 'zwiebeln', 'speisezwiebel': 'zwiebel zwiebeln',
    'weizenmehl': 'mehl', 'roggenmehl': 'mehl', 'dinkelmehl': 'mehl', 'olivenol': 'olive oliven ol',
    'sonnenblumenol': 'ol', 'rapsol': 'ol', 
    'joghurt': 'jogurt yoghurt', 'sahne': 'schlagsahne rahm', 'quarkzubereitung': 'quark',
    'frischkase': 'frischkase', 'mozzarella': 'mozarella', 'zucchini': 'zucchini courgette',
    'aubergine': 'eierfrucht', 'erdbeere': 'erdbeeren', 'himbeere': 'himbeeren', 'heidelbeere': 'blaubeere blaubeeren heidelbeeren',
    'blaubeere': 'heidelbeere', 'banane': 'bananen', 'apfel': 'apfel aepfel', 'mandel': 'mandeln',
    'walnuss': 'walnusse walnuss', 'cashew': 'cashewkerne cashews', 'erdnuss': 'erdnusse',
    'hirtenkase': 'feta schafskase', 'salzlakenkase': 'feta', 'nudel': 'nudeln', 'spagetti': 'spaghetti',
    'ketchup': 'ketschup tomatenketchup', 'pils': 'bier', 'pilsener': 'bier', 'kolsch': 'bier', 'weizenbier': 'bier', 'helles': 'bier', 'altbier': 'bier', 'bockbier': 'bier', 'radler': 'bier', 'weissbier': 'bier', 'weisswein': 'wein', 'rotwein': 'wein', 'rosewein': 'wein', 'sekt': 'schaumwein', 'cola': 'cola', 'cappuccino': 'kaffee', 'espresso': 'kaffee', 'latte': 'kaffee', 'schwarztee': 'tee', 'grunertee': 'tee', 'krautertee': 'tee', 'gemusepaprika': 'paprika', 'spitzpaprika': 'paprika', 'salatgurke': 'gurke', 'kopfsalat': 'salat', 'eisbergsalat': 'salat', 'feldsalat': 'salat', 'rotkohl': 'kohl', 'weisskohl': 'kohl', 'blumenkohl': 'kohl blumenkohl', 'rosenkohl': 'kohl', 'gouda': 'kase', 'edamer': 'kase', 'emmentaler': 'kase', 'tilsiter': 'kase', 'camembert': 'kase', 'parmesan': 'kase', 'brie': 'kase', 'bergkase': 'kase', 'leberwurst': 'wurst', 'mettwurst': 'wurst', 'bratwurst': 'wurst', 'cervelatwurst': 'wurst', 'schweinefleisch': 'schwein', 'rindfleisch': 'rind', 'putenbrust': 'pute truthahn', 'hahnchenbrust': 'huhn huhnchen', 'thunfisch': 'tunfisch', 'zwiebeln': 'zwiebel', 'vollmilch': 'milch kuhmilch', 'milch': 'milch', 'mineralwasser': 'wasser', 'leitungswasser': 'wasser', 'hirse': 'hirse', 'rinderhack': 'hackfleisch', 'hackfleisch': 'hack', 'vollkornbrot': 'brot', 'weizenbrot': 'weissbrot brot', 'roggenbrot': 'brot', 'toastbrot': 'toast brot', 'mayonnaise': 'majonaise mayo', 'brotchen': 'semmel schrippe weckle',
}


def load_bls():
    wb = openpyxl.load_workbook(BLS_XLSX, read_only=True)
    ws = wb[wb.sheetnames[0]]
    it = ws.iter_rows(values_only=True)
    hdr = next(it)
    cols = {}
    for i, h in enumerate(hdr):
        if h and i >= 3 and 'Datenherkunft' not in h and 'Referenz' not in h:
            cols[h.split(' ')[0]] = i
    out = []
    for r in it:
        if not r or not r[0] or not r[1]:
            continue
        def g(code):
            i = cols.get(code)
            return num(r[i]) if i is not None else None
        name = clean_name(str(r[1]))
        nf = fold(name)
        kcal = g('ENERCC')
        if kcal is None:
            kj = g('ENERCJ')
            kcal = kj / 4.184 if kj is not None else None
        if kcal is None:
            continue
        salt = g('NACL')
        if salt is None and g('NA') is not None:
            salt = g('NA') * 2.5 / 1000
        micro = []
        for code, (k, fac) in MICRO_BLS.items():
            v = g(code)
            if v is not None and v > 0:
                v *= fac
                if v <= MICRO_MAX[k]:
                    micro.append(f'{k}={v:.4g}')
        unit = 'ml' if LIQ.search(name) and not re.search(r'pulver|kase|kuchen|torte|brot|eis\b|pudding|suppe', name, re.I) else 'g'
        portions = []
        for rx, lab, gr in PORTION_RULES:
            if re.search(rx, nf):
                portions.append((lab, gr))
                break
        if unit == 'ml':
            portions.append(('Glas', 200))
        ncomma = name.count(',')
        prior = 66 + (6 if ncomma == 0 else 0) - 1.2 * ncomma - 0.25 * max(0, len(name.split()) - 3)
        if re.search(r'\broh\b', name):
            prior += 2.5
        if re.search(r'tiefgefroren|gebraten|gegrillt|frittiert|gebacken|geschmort|gedunstet|konserve|getrocknet', name):
            prior -= 3
        al = []
        for tkn in nf.split():
            if tkn in ALIASES:
                al.append(ALIASES[tkn])
        out.append(dict(code=str(r[0]), name=name, brand='', allbrands='', qty='', unit=unit, kcal=kcal,
                        fat=g('FAT'), sat=g('FASAT'), carb=g('CHO'), sugar=g('SUGAR'), fiber=g('FIBT'),
                        prot=g('PROT625'), salt=salt, portions=';'.join(f'{a}:{b:g}' for a, b in portions),
                        micro=';'.join(micro), flags=F_COMPLETE, prior=prior, aliases=' '.join(al),
                        key='bls|' + str(r[0]), src=1))
    return out


HEADS = ['brot', 'brotchen', 'kase', 'wurst', 'salat', 'suppe', 'kuchen', 'torte', 'saft', 'tee', 'kaffee', 'milch', 'joghurt',
         'quark', 'eis', 'nuss', 'nusse', 'reis', 'mehl', 'nudeln', 'pizza', 'creme', 'sosse', 'pudding', 'schokolade', 'keks',
         'kekse', 'riegel', 'pulver', 'flocken', 'muesli', 'brei', 'drink', 'bier', 'wein', 'likor', 'schnitzel', 'steak', 'filet',
         'braten', 'schinken', 'salami', 'fleisch', 'gemuse', 'obst', 'fisch', 'lachs', 'chips', 'bonbon', 'honig', 'marmelade',
         'aufstrich', 'dressing', 'burger', 'kartoffeln', 'kartoffel', 'zwieback', 'knackebrot', 'wasser', 'limonade', 'schorle',
         'nektar', 'gebaeck', 'plätzchen', 'platzchen', 'waffeln', 'brezel', 'semmel', 'zucker', 'senf', 'essig', 'butter',
         'sahne', 'frischkase', 'schmalz', 'speck', 'hack', 'gulasch', 'eintopf', 'auflauf', 'pfanne', 'bowl', 'snack',
         'crunchy', 'mus', 'kompott', 'konfiture', 'gelee', 'sirup', 'bohnen', 'linsen', 'erbsen', 'pilze', 'tomaten',
         'gurke', 'zwiebel', 'knoblauch', 'paprika', 'kohl', 'rubel', 'spinat', 'salz', 'pfeffer', 'ol', 'wrap', 'toast']


BOOST = [
    (r'^joghurt dip', -16), (r'^joghurt dressing', -16), (r'^joghurt sahnesauce', -16), (r'plunder', -12), (r'^kase brotchen', -4),
    (r'^vollmilch frisch', 24), (r'^h vollmilch', 22), (r'^milch fettarm frisch', 22), (r'^h milch fettarm', 20), (r'^milch entrahmt frisch', 16),
    (r'^speisequark magerstufe', 14), (r'^speisequark halbfettstufe', 8), (r'^huhnerei roh$', 8), (r'^hafer flocken$', 10),
    (r'^kartoffel (geschalt|ungeschalt) roh', 8), (r'^reis poliert.* roh', 18), (r'^reis parboiled.* roh', 12), (r'^gemusepaprika.* roh', 8), (r'^gouda', 6), (r'^edamer', 6), (r'^emmentaler', 6), (r'^weizenmehl', 4), (r'^olivenol$', 6),
    (r'^butter (mild|gesalzen)', 6), (r'^joghurt mild.* mind 3 5 fett$', 8), (r'^joghurt fettarm', 6),
    (r'^hahnchen (brustfilet|brust) .*roh', 6), (r'^rind (hack|hackfleisch)', 4), (r'^vollkornbrot$', 8), (r'^roggenvollkornbrot$', 6),
]


def heads_of(toks):
    out = []
    for t in toks:
        if len(t) < 7:
            continue
        for h in HEADS:
            if len(t) >= len(h) + 3 and t.endswith(h):
                out.append(h)
                break
    return out


def joined_pairs(toks):
    out = []
    for a, b in zip(toks, toks[1:]):
        if len(a) >= 3 and len(b) >= 3 and len(a) + len(b) <= 24:
            out.append(a + b)
    return out


def main():
    t0 = time.time()
    if os.path.exists(STAGE):
        os.remove(STAGE)
    st = sqlite3.connect(STAGE)
    st.execute('PRAGMA journal_mode=OFF')
    st.execute('PRAGMA synchronous=OFF')
    st.execute("""CREATE TABLE s(rid INTEGER PRIMARY KEY, code, name, brand, allbrands, qty, unit, kcal, fat, sat, carb,
        sugar, fiber, prot, salt, portions, micro, flags, prior, aliases, key, src)""")
    cols = ['code', 'name', 'brand', 'allbrands', 'qty', 'unit', 'kcal', 'fat', 'sat', 'carb', 'sugar', 'fiber',
            'prot', 'salt', 'portions', 'micro', 'flags', 'prior', 'aliases', 'key', 'src']
    ins = f"INSERT INTO s({','.join(cols)}) VALUES({','.join('?' * len(cols))})"
    n = kept = 0
    with open(OFF_TSV, encoding='utf-8', newline='') as f:
        rd = csv.DictReader(f, delimiter='\t', quoting=csv.QUOTE_NONE)
        batch = []
        for row in rd:
            n += 1
            if not row['code'] or not row['code'].isdigit():
                continue
            rec = off_record(row)
            if rec:
                batch.append([rec[c] for c in cols])
                kept += 1
            if len(batch) >= 20000:
                st.executemany(ins, batch)
                batch = []
        if batch:
            st.executemany(ins, batch)
    print(f'OFF gelesen={n} behalten={kept} ({time.time()-t0:.0f}s)', flush=True)
    bls = load_bls()
    st.executemany(ins, [[r[c] for c in cols] for r in bls])
    print(f'BLS={len(bls)}', flush=True)
    st.execute('CREATE INDEX sk ON s(key)')
    counts_nf = collections.Counter()
    counts_first = collections.Counter()
    for (k,) in st.execute('SELECT key FROM s WHERE src=2'):
        nfk = k.split('|')[0]
        counts_nf[nfk] += 1
        if nfk:
            counts_first[nfk.split(' ')[0]] += 1
    upd = []
    rid_code = {r: c for r, c in st.execute('SELECT rid, code FROM s WHERE src=1')}
    for rid, name, aliases, prior in st.execute('SELECT rid, name, aliases, prior FROM s WHERE src=1').fetchall():
        nfk = fold(name)
        core = re.sub(r' roh$', '', nfk)
        al = fold(aliases).split()
        c1 = max([counts_nf.get(core, 0)] + [counts_nf.get(a, 0) for a in al])
        first = core.split(' ')[0] if core else ''
        c2 = max([counts_first.get(first, 0)] + [counts_first.get(a, 0) for a in al])
        ncomma = name.count(',')
        cooked = bool(re.search(r'tiefgefroren|gebraten|gegrillt|frittiert|gebacken|geschmort|gedunstet|konserve|getrocknet', name))
        np_ = 50 + 20 * min(1.0, math.log1p(c1) / math.log1p(30)) + 12 * min(1.0, math.log1p(c2) / math.log1p(3000))
        np_ += (4 if ncomma == 0 and len(core.split()) <= 2 else 0) + (2.5 if re.search(r'\broh\b', name) else 0)
        np_ -= (3 if cooked else 0) + 1.2 * ncomma + 0.25 * max(0, len(name.split()) - 3)
        code = rid_code.get(rid, '')
        if code[-2:] == '00':
            np_ += 7
        if code[:1] in ('X', 'Y'):
            np_ -= 5
        for rx, pts in BOOST:
            if re.search(rx, nfk):
                np_ += pts
                break
        upd.append((np_, rid))
    st.executemany('UPDATE s SET prior=? WHERE rid=?', upd)
    st.execute("""CREATE TABLE w AS SELECT rid FROM (SELECT rid, ROW_NUMBER() OVER (PARTITION BY key ORDER BY prior DESC, rid) rn FROM s) WHERE rn=1""")
    st.execute('CREATE UNIQUE INDEX wi ON w(rid)')
    st.commit()
    print(f'nach Dubletten: {st.execute("SELECT count(*) FROM w").fetchone()[0]} ({time.time()-t0:.0f}s)', flush=True)

    if os.path.exists(OUT):
        os.remove(OUT)
    db = sqlite3.connect(OUT)
    db.execute('PRAGMA journal_mode=OFF')
    db.execute('PRAGMA synchronous=OFF')
    db.execute("""CREATE TABLE food(id INTEGER PRIMARY KEY, src INTEGER, code TEXT, name TEXT, brand TEXT, qty TEXT,
        unit TEXT, kcal REAL, fat REAL, sat REAL, carb REAL, sugar REAL, fiber REAL, prot REAL, salt REAL,
        portions TEXT, micro TEXT, flags INTEGER, prior REAL, nf TEXT, al TEXT)""")
    db.execute('CREATE TABLE barcode(code TEXT PRIMARY KEY, fid INTEGER) WITHOUT ROWID')
    db.execute("CREATE VIRTUAL TABLE food_fts USING fts4(content="", n, b, x, tokenize=simple, prefix='2,3,4', matchinfo=fts3)")
    db.execute('CREATE TABLE vocab(t TEXT PRIMARY KEY, df INTEGER) WITHOUT ROWID')
    db.execute('CREATE TABLE meta(k TEXT PRIMARY KEY, v TEXT) WITHOUT ROWID')

    ci = {c: i + 1 for i, c in enumerate(cols)}
    keymap = {}
    vocab = collections.Counter()
    fb, bb, ftb = [], [], []
    nfood = nbar = 0
    cur = st.execute('SELECT s.rid, ' + ','.join('s.' + c for c in cols) + ' FROM s JOIN w ON w.rid=s.rid ORDER BY s.src ASC, s.prior DESC, s.rid')
    for fid, r in enumerate(cur, 1):
        name, brand = r[ci['name']], r[ci['brand']]
        nf = fold(name)
        ntoks = nf.split()
        fb.append((fid, r[ci['src']], r[ci['code']], name, brand, r[ci['qty']], r[ci['unit']],
                   round(r[ci['kcal']], 1), r[ci['fat']], r[ci['sat']], r[ci['carb']], r[ci['sugar']],
                   r[ci['fiber']], r[ci['prot']], r[ci['salt']], r[ci['portions']], r[ci['micro']],
                   r[ci['flags']], round(r[ci['prior']], 2), nf, (fold(r[ci['aliases']]) + '|' + ' '.join(heads_of(ntoks))) if r[ci['src']] == 1 else ''))
        ntoks = nf.split()
        for t in set(ntoks):
            if len(t) >= 3 and not t.isdigit():
                vocab[t] += 1
        alias = fold(r[ci['aliases']])
        x = ' '.join([alias] + joined_pairs(ntoks) + heads_of(ntoks))
        ftb.append((fid, nf, fold(r[ci['allbrands']] or brand), x.strip()))
        keymap[r[ci['key']]] = fid
        if r[ci['src']] == 2:
            bb.append((r[ci['code']], fid))
        if len(fb) >= 20000:
            db.executemany('INSERT INTO food VALUES(' + ','.join('?' * 21) + ')', fb)
            db.executemany('INSERT INTO food_fts(docid,n,b,x) VALUES(?,?,?,?)', ftb)
            db.executemany('INSERT OR IGNORE INTO barcode VALUES(?,?)', bb)
            nfood += len(fb)
            nbar += len(bb)
            fb, ftb, bb = [], [], []
    db.executemany('INSERT INTO food VALUES(' + ','.join('?' * 21) + ')', fb)
    db.executemany('INSERT INTO food_fts(docid,n,b,x) VALUES(?,?,?,?)', ftb)
    db.executemany('INSERT OR IGNORE INTO barcode VALUES(?,?)', bb)
    nfood += len(fb)
    nbar += len(bb)
    print(f'foods geschrieben={nfood} ({time.time()-t0:.0f}s)', flush=True)
    bb = []
    for code, key in st.execute('SELECT s.code, s.key FROM s WHERE s.src=2 AND s.rid NOT IN (SELECT rid FROM w)'):
        fid = keymap.get(key)
        if fid:
            bb.append((code, fid))
        if len(bb) >= 50000:
            db.executemany('INSERT OR IGNORE INTO barcode VALUES(?,?)', bb)
            nbar += len(bb)
            bb = []
    db.executemany('INSERT OR IGNORE INTO barcode VALUES(?,?)', bb)
    nbar += len(bb)
    db.executemany('INSERT INTO vocab VALUES(?,?)', [(t, c) for t, c in vocab.items() if c >= 2])
    db.execute('CREATE INDEX food_nf ON food(nf)')
    db.execute('CREATE INDEX food_bls ON food(code) WHERE src=1')
    nbls = st.execute('SELECT count(*) FROM s JOIN w ON w.rid=s.rid WHERE s.src=1').fetchone()[0]
    meta = {'nbls': str(nbls), 'version': '1', 'built': time.strftime('%Y-%m-%d'), 'foods': str(nfood), 'barcodes': str(nbar),
            'sources': 'Open Food Facts (ODbL, Stand ' + time.strftime('%d.%m.%Y') + '); Bundeslebensmittelschlüssel 4.0, Max Rubner-Institut (CC BY 4.0)'}
    db.executemany('INSERT INTO meta VALUES(?,?)', list(meta.items()))
    db.commit()
    db.execute('VACUUM')
    db.close()
    print(f'FERTIG foods={nfood} barcodes~={nbar} groesse={os.path.getsize(OUT)/1e6:.0f}MB ({time.time()-t0:.0f}s)', flush=True)


if __name__ == '__main__':
    main()
