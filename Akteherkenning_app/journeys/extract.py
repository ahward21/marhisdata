"""Visual Journey: build ship voyages from an Akteherkenning project database.

One journey = one deed with an AI-extracted route (deed_ai_analysis.reisroute) and/or a ship incident.
Stops are found in the order they appear in the route text, using gazetteer.PLACES; legs between
stops follow the precomputed sea lanes in routing.py.
"""
import re, sqlite3, unicodedata
from pathlib import Path
from .gazetteer import PLACES, STOP_CONTEXT
from . import routing
from .story import ship_size, cargo_events, incident_kind, LOSS_KINDS


_COMBINING = re.compile(r'[\u0300-\u036f\u1ab0-\u1aff\u20d0-\u20ff]')


def fold(s):
    s = s or ''
    if s.isascii():
        return s.lower()
    return _COMBINING.sub('', unicodedata.normalize('NFKD', s)).lower()


ALIASES = []  # (folded alias, key)
for key, (_n, _la, _lo, _k, aliases) in PLACES.items():
    for a in aliases:
        ALIASES.append((fold(a), key))
ALIASES.sort(key=lambda x: -len(x[0]))
PATTERNS = [(re.compile(r'(?<![\w])' + re.escape(a) + r'(?![\w])'), a, k) for a, k in ALIASES]


ALIAS_KEY = {}
for _a, _k in ALIASES:
    ALIAS_KEY.setdefault(_a, _k)
# one alternation, longest alias first, so each position takes the longest name (as the per-alias loop did)
ALL_PLACES = re.compile(r'(?<![\w])(' + '|'.join(re.escape(a) for a, _k in ALIASES) + r')(?![\w])')


def find_places(text):
    t = fold(text)
    hits = []
    for m in ALL_PLACES.finditer(t):
        s, e = m.span()
        alias = m.group(1)
        ctx = t[max(0, s - 20):e + 20]
        if any(bad in ctx for bad in STOP_CONTEXT.get(alias, [])):
            continue
        hits.append((s, e, ALIAS_KEY[alias]))
    hits.sort()
    return t, hits


def route_stops(text):
    t, hits = find_places(text)
    stops = []
    prev_end = None
    prev_kind = None
    for s, e, key in hits:
        name, lat, lon, kind, _ = PLACES[key]
        gap = t[prev_end:s] if prev_end is not None else ''
        # "Riga in Lijfland", "Nantes (Bretagne)": the region only qualifies the port before it
        if kind == 'region' and prev_kind in ('port', 'sea') and re.fullmatch(r'\s*(in|\(|,)\s*(het|de)?\s*', gap):
            prev_end = e
            continue
        # "dit land (waarschijnlijk Amsterdam)", "Oost-Indië (Batavia ...)": keep the concrete place
        if stops and stops[-1]['kind'] in ('home', 'region') and kind not in ('home', 'region') \
                and re.fullmatch(r'\s*[\(,:]?\s*(waarschijnlijk|vermoedelijk|namelijk|te|in|bij)?\s*', gap):
            stops.pop()
        alt = bool(stops) and bool(re.search(r'(^|\s|/)(of|ofte|oft)\s', gap)) and len(gap) < 25
        if stops and stops[-1]['key'] == key:
            prev_end, prev_kind = e, kind
            continue
        if alt:
            # "Danzig, Koningsbergen, Riga of Reval": every item after the first is an alternative
            i = len(stops) - 1
            while i > 0 and re.fullmatch(r'\s*[,/]\s*', stops[i]['_gap']):
                stops[i]['alt'] = True
                i -= 1
        stops.append({'key': key, 'name': name, 'lat': lat, 'lon': lon, 'kind': kind,
                      'approx': kind in ('region', 'home'), 'alt': alt, '_gap': gap})
        prev_end, prev_kind = e, kind
    # whaling deeds: "Mauritius" is the Mauritsbaai on Jan Mayen, not the island in the Indian Ocean
    keys = {s['key'] for s in stops}
    if 'mauritius' in keys and keys & {'janmayen', 'spitsbergen', 'greenland'} or ('mauritius' in keys and re.search(r'walvis|traan|groenland', t)):
        for s in stops:
            if s['key'] == 'mauritius':
                s.update(name='Mauritsbaai (Jan Mayen)', lat=71.03, lon=-8.29, key='janmayen_mb')
    return stops


CARGO_CATS = [
    ('grain', r'rogge|gerst|tarwe|koren|graan|haver|boekweit|erwten|bonen|mout'),
    ('wine', r'wijn|wijnen|brandewijn|azijn|bier'),
    ('salt', r'\bzout'),
    ('tar', r'teer|pek|hars|potas|as\b'),
    ('timber', r'hout|balken|delen|masten|planken|wagenschot|klaphout|sparren'),
    ('weapons', r'geschut|munitie|kanon|gotelingen|musket|kruit|wapen|oorlog|kogels'),
    ('fish', r'haring|vis|kabeljauw|walvis|traan|spek'),
    ('cloth', r'laken|linnen|zijde|wol|garen|vlas|hennep|touw'),
    ('metal', r'ijzer|koper|lood|tin|staal'),
    ('gold', r'goud|gouden|zilver|zilveren|baren|staven|dukaten|juwelen|parels|edelgesteenten|realen|piasters'),
    ('money', r'gulden|geld|daalders|stuivers|wissel|contanten'),
    ('colonial', r'suiker|peper|specerij|tabak|kruidnagel|nootmuskaat|indigo|katoen|brazielhout|huiden'),
]
SKIP_CARGO = re.compile(r'anker|\bzeil(en)?\b|fokken|blind|kabels?\b|takel|toebehoor|gereedschap|schip genaamd|victual|kost en|scheepsbehoeften|'
                        r'\bvracht(geld|loon)?\b|gage|maandgeld|huur|avarij|haverij|pilotage|lootsgeld|schade|betaling|boete', re.I)


def cargo_cat(name):
    n = fold(name)
    for cat, pat in CARGO_CATS:
        if re.search(pat, n):
            return cat
    return 'goods'


def year_of(*vals):
    for v in vals:
        m = re.search(r'\b(1[5-7]\d\d)\b', str(v or ''))
        if m:
            y = int(m.group(1))
            return 1600 + y % 100 if y < 1580 else y  # "1537" in a 1637 register is a misread
    return None


PLANNED_TYPES = ('bevrachting', 'charter', 'overeenkomst', 'huur', 'bodemerij')


def build(db, notary_no, notary_name):
    c = sqlite3.connect(Path(db).resolve().as_uri() + "?mode=ro", uri=True, timeout=30)
    q = lambda sql, *a: c.execute(sql, a).fetchall()
    ships = {}
    for inv, dno, s, m in q("select inventory_id,deed_no,scheepsnaam,moderne_scheepsnaam from deed_ai_ships order by ship_no"):
        ships.setdefault((str(inv), str(dno)), []).append((m or s or '').strip())
    skippers = {}
    for inv, dno, n, m in q("select inventory_id,deed_no,naam,moderne_naam from deed_ai_skippers order by skipper_no"):
        skippers.setdefault((str(inv), str(dno)), []).append((m or n or '').strip())
    goods = {}
    for inv, dno, n, m in q("select inventory_id,deed_no,naam,moderne_naam from deed_ai_goods order by goods_no"):
        g = (m or n or '').strip()
        if g and len(g) < 70 and not SKIP_CARGO.search(g):
            goods.setdefault((str(inv), str(dno)), []).append(g)
    wdate = {(str(a), str(b)): (d, s, p) for a, b, d, s, p in q("select inventory_id,deed_no,work_date,start_scan,start_page_id from deeds")}
    tables = {r[0] for r in q("select name from sqlite_master where type='table'")}
    if 'deed_ai_analysis' not in tables:
        return {'notary': notary_no, 'notary_name': notary_name, 'journeys': [], 'segs': [],
                'stats': {'deeds': 0, 'with_route': 0, 'mapped': 0, 'unmapped_route': 0},
                'note': 'This project has no AI deed analysis yet, so there are no routes to draw.', 'routes': []}

    acols = {r[1] for r in q("PRAGMA table_info(deed_ai_analysis)")}
    opt = lambda c: c if c in acols else "NULL"
    rows = q(f"""select inventory_id,deed_no,datum,type_akte,reisroute,lasten,scheepsincident,incident_locatie,ai_wrak,samenvatting,
                {opt('type_schip')},{opt('modern_nederlands')} from deed_ai_analysis""")
    people = {}
    if 'deed_ai_persons' in tables:
        for inv, dno, n in q("select inventory_id,deed_no,count(*) from deed_ai_persons group by 1,2"):
            people[(str(inv), str(dno))] = n
    journeys, stats = [], {'deeds': len(rows), 'with_route': 0, 'mapped': 0, 'unmapped_route': 0}
    for inv, dno, datum, typ, route, lasten, inc, incloc, wrak, summ, type_schip, modern in rows:
        k = (str(inv), str(dno))
        route = (route or '').strip()
        inc = (inc or '').strip()
        is_wreck = str(wrak or '').upper() == 'Y'
        has_inc = bool(inc) and fold(inc) not in ('geen', 'nee', '-', 'n.v.t.', 'onbekend')
        if len(route) < 4 and not is_wreck:
            continue
        if route:
            stats['with_route'] += 1
        stops = route_stops(route) if route else []
        incident = None
        kind = incident_kind(inc, is_wreck) if (is_wreck or has_inc) else None
        if kind:
            loc = route_stops(incloc or '') or route_stops(inc)
            p = loc[0] if loc else None
            incident = {'text': inc[:300], 'place_text': (incloc or '').strip()[:80], 'wreck': kind in LOSS_KINDS, 'kind': kind,
                        'lat': p['lat'] if p else None, 'lon': p['lon'] if p else None,
                        'name': p['name'] if p else None, 'approx': p['approx'] if p else True}
        real = [s for s in stops if s['kind'] != 'home'] if stops else []
        if len({(s['lat'], s['lon']) for s in stops}) < 2 and not (incident and incident['lat'] is not None):
            if route:
                stats['unmapped_route'] += 1
            continue
        if not real and not (incident and incident['lat'] is not None):
            continue
        stats['mapped'] += 1
        t = fold(typ or '')
        mode = 'planned' if any(p in t for p in PLANNED_TYPES) else 'reported'
        wd = wdate.get(k, (None, None, None))
        cargo = [{'name': g, 'cat': cargo_cat(g)} for g in goods.get(k, [])[:12]]
        size = ship_size(lasten, type_schip, modern)
        events = cargo_events(modern or summ or '', stops, cargo, find_places)
        journeys.append({
            'id': f'{notary_no}-{inv}-{dno}', 'notary': notary_no, 'notary_name': notary_name,
            'inv': str(inv), 'deed': str(dno), 'date': (datum or wd[0] or '').strip()[:40],
            'year': year_of(datum, wd[0]), 'type': (typ or '').strip()[:60], 'mode': mode,
            'ship': (ships.get(k) or [''])[0], 'skipper': (skippers.get(k) or [''])[0],
            'lasten': (lasten or '').strip()[:120], 'route_text': route[:400],
            'stops': [{x: s[x] for x in ('name', 'lat', 'lon', 'kind', 'approx', 'alt')} for s in stops],
            'cargo': cargo, 'size': size, 'events': events, 'people': people.get(k, 0),
            'incident': incident, 'summary': (summ or '').strip()[:500], 'scan': wd[1], 'page_id': wd[2],
        })
    c.close()
    segs, seg_index = [], {}

    def seg(a, b):
        if (a, b) not in seg_index:
            seg_index[(a, b)] = len(segs)
            segs.append([[round(x, 2), round(y, 2)] for x, y in routing.path(a, b)])
        return seg_index[(a, b)]

    for j in journeys:
        legs, alts, last = [], [], None
        for i, s in enumerate(j['stops']):
            pt = (s['lat'], s['lon'])
            if s['alt']:
                if last is not None and last != pt:
                    alts.append({'seg': seg(last, pt), 'stop': i})
                continue
            if last is not None and last != pt:
                legs.append({'seg': seg(last, pt), 'to': i})
            last = pt
        j['legs'], j['alt_legs'] = legs, alts
    return {'notary': notary_no, 'notary_name': notary_name, 'stats': stats, 'journeys': journeys, 'segs': segs,
            'routes': group_routes(journeys)}


def group_routes(journeys):
    """Voyages that follow the same ports in the same order, most common first."""
    from collections import Counter, defaultdict
    groups = defaultdict(list)
    for j in journeys:
        main = [s for s in j['stops'] if not s['alt']]
        names = []
        for s in main:
            n = 'Amsterdam' if s['kind'] == 'home' else s['name']
            if not names or names[-1] != n:
                names.append(n)
        if len(names) >= 2 and j['legs']:
            groups[' → '.join(names)].append(j)
    out = []
    for label, js in groups.items():
        years = sorted(int(j['year']) for j in js if str(j.get('year') or '').isdigit())
        cats = Counter(c['cat'] for j in js for c in j['cargo'])
        kinds = Counter(j['incident']['kind'] for j in js if j['incident'])
        lasten = [j['size']['lasten'] for j in js if j.get('size') and j['size'].get('lasten')]
        segs = Counter(l['seg'] for j in js for l in j['legs'])
        out.append({'label': label, 'count': len(js), 'ids': [j['id'] for j in js],
                    'years': years, 'cats': cats.most_common(6), 'kinds': kinds.most_common(),
                    'lasten_avg': round(sum(lasten) / len(lasten)) if lasten else None, 'sized': len(lasten),
                    'planned': sum(j['mode'] == 'planned' for j in js), 'segs': segs.most_common()})
    out.sort(key=lambda r: (-r['count'], r['label']))
    return out
