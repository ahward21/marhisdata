"""Ship size and cargo events for Visual Journey.

Ship size: from `lasten` (1 last ~ 2 tonnes), written in the deeds as numbers or as 17th-century number words
("hondert ende veertich lasten" = 140), else from the ship type (fluit, jacht, oorlogsschip ...).

Cargo events: where the deed says cargo is loaded or unloaded. The AI's modern Dutch rendering of the deed
("... daar laten afladen tot de volle lading ... terugkeren naar Amsterdam en de goederen aldaar lossen")
is split into sentences; a load or unload verb belongs to the nearest place named before it in the same
sentence ("daar", "aldaar" point back to that place). Without such a sentence the event is marked assumed.
"""
import bisect
import re
import unicodedata


def fold(s):
    s = s or ''
    if s.isascii():
        return s.lower()
    return unicodedata.normalize('NFKD', s).encode('ascii', 'ignore').decode().lower()


# ---------- 17th-century and modern Dutch number words ----------
_UNITS = {
    'een': 1, 'eene': 1, 'twee': 2, 'drie': 3, 'vier': 4, 'vijf': 5, 'ses': 6, 'zes': 6, 'seven': 7, 'zeven': 7,
    'acht': 8, 'negen': 9, 'tien': 10, 'elf': 11, 'elve': 11, 'twaalf': 12, 'twalf': 12, 'dertien': 13,
    'veertien': 14, 'vijftien': 15, 'sestien': 16, 'zestien': 16, 'seventien': 17, 'zeventien': 17,
    'achttien': 18, 'negentien': 19,
}
_TENS = {'twintig': 20, 'dertig': 30, 'veertig': 40, 'vijftig': 50, 'sestig': 60, 'zestig': 60,
         'seventig': 70, 'zeventig': 70, 'tachtig': 80, 'negentig': 90}


def _norm_word(w):
    w = fold(w).replace('ij', 'y').replace('ff', 'f').replace('th', 't').replace('ae', 'aa')
    w = re.sub(r'ch$', 'g', w)              # twintich -> twintig
    w = w.replace('tses', 'zes').replace('tsest', 'zest').replace('tsev', 'zev').replace('y', 'ij')
    w = w.replace('hondert', 'honderd').replace('duysent', 'duizend').replace('duijsent', 'duizend').replace('duysend', 'duizend')
    w = w.replace('twael', 'twaal').replace('vyf', 'vijf')
    return w


def _word_value(w):
    """Value of one word such as 'vijfentwintig' or 'honderd', else None."""
    if w in _UNITS:
        return _UNITS[w]
    if w in _TENS:
        return _TENS[w]
    if w in ('honderd', 'hondert'):
        return 100
    if w in ('duizend',):
        return 1000
    m = re.fullmatch(r'(\w+?)en(\w+ig)', w)       # vijfentwintig
    if m and m.group(1) in _UNITS and m.group(2) in _TENS:
        return _UNITS[m.group(1)] + _TENS[m.group(2)]
    m = re.fullmatch(r'(\w+?)honderd(\w*)', w)     # tweehonderd(vijftig)
    if m:
        head = _UNITS.get(m.group(1), 1 if m.group(1) == '' else None)
        tail = _word_value(m.group(2)) if m.group(2) else 0
        if head is not None and tail is not None:
            return head * 100 + tail
    return None


def dutch_number(text):
    """First number in text, as digits or (old) Dutch words: 'hondert ende veertich' -> 140, 'ongeveer 150' -> 150."""
    t = fold(text)
    words = [(m.start(), m.group(0)) for m in re.finditer(r'[a-z]+', t)]
    total = cur = 0
    start = None
    for pos, raw in words:
        w = _norm_word(raw)
        v = _word_value(w)
        if v is None:
            if start is not None and w not in ('ende', 'en'):
                break
            continue
        if start is None:
            start = pos
        if v == 100:
            cur = (cur or 1) * 100
        elif v == 1000:
            total, cur = total + (cur or 1) * 1000, 0
        else:
            cur += v
    word_value = total + cur if start is not None else None
    d = re.search(r'\d{1,4}', t)
    if d and (start is None or d.start() < start):
        return int(d.group(0))
    return word_value


# ---------- ship size ----------
SIZE_CLASSES = [(60, 'small'), (150, 'medium'), (300, 'large'), (10**9, 'very large')]
TYPE_SIZE = [  # (pattern in type_schip, class, warship?)
    (r'oorlog|fregat|convooi|bewapend', 'large', True), (r'oostindi|retourschip|spiegelschip', 'very large', False),
    (r'fluit|fluyt|fluijt', 'medium', False), (r'pinas', 'large', False), (r'jacht|galjoot|kof|boeier|smak|hoeker', 'small', False),
    (r'botter|schuit|veer|pink|buis|buys|praam|scheepgen|schuyt', 'small', False), (r'hoeker|vrachtschip|koopvaardij', 'medium', False),
]


def ship_size(lasten, type_schip, modern):
    """{'lasten': int|None, 'cls': str|None, 'source': 'lasten'|'type'|None, 'type': str, 'warship': bool}"""
    typ = (type_schip or '').strip()
    tf = fold(typ)
    war = bool(re.search(r'oorlog|bewapend|fregat|convooi|kanon|gotelingen|geschut', tf))
    n = None
    for src in (lasten or '', ):
        if re.search(r'last', fold(src)) or re.search(r'\d', src) or src.strip():
            n = dutch_number(src)
    if n is None and modern:
        m = re.search(r'groot\s+(?:ongeveer\s+|omtrent\s+|circa\s+)?([\w\s-]{2,40}?)\s+lasten', fold(modern))
        if m:
            n = dutch_number(m.group(1))
    if n is not None and not (5 <= n <= 2000):
        n = None
    if n is not None:
        cls = next(c for lim, c in SIZE_CLASSES if n < lim)
        return {'lasten': n, 'cls': cls, 'source': 'lasten', 'type': typ[:60], 'warship': war}
    for pat, cls, w in TYPE_SIZE:
        if re.search(pat, tf):
            return {'lasten': None, 'cls': cls, 'source': 'type', 'type': typ[:60], 'warship': war or w}
    return {'lasten': None, 'cls': None, 'source': None, 'type': typ[:60], 'warship': war}


# ---------- cargo events ----------
LOAD = re.compile(r'\b(in)?laden\b|\blaadt\b|geladen|afladen|af te laden|inschepen|innemen|in te nemen|vol(?:le)? lading|vol (?:te )?(?:laten )?schepen|bevracht met', re.I)
UNLOAD = re.compile(r'\blossen\b|gelost|ontladen|uit te leveren|uitleveren|afleveren|af te leveren|leveren|ontschepen|op te leveren', re.I)


def cargo_events(text, stops, cargo, find_places):
    """[{'stop': i, 'kind': 'load'|'unload', 'goods': [...], 'source': 'deed'|'assumed', 'quote': str}]"""
    main = [i for i, s in enumerate(stops) if not s['alt']]
    events = []
    if text and main:
        keys = {}
        for i in main:  # every main-stop index per place key (and per coordinate, for home/Amsterdam)
            keys.setdefault(stops[i]['key'], []).append(i)
            keys.setdefault((stops[i]['lat'], stops[i]['lon']), []).append(i)
        t, hits = find_places(text)
        src = text if len(text) == len(t) else t           # for quotes: original wording when positions line up
        ends = [m.end() for m in re.finditer(r'[.;:!?]\s+', t)] + [len(t)]
        verbs = sorted([(m, 'load') for m in LOAD.finditer(t)] + [(m, 'unload') for m in UNLOAD.finditer(t)], key=lambda x: x[0].start())
        starts = [v[0].start() for v in verbs]
        from .gazetteer import PLACES
        for m, kind in verbs:
            i = bisect.bisect_right(ends, m.start())
            s0 = ends[i - 1] if i else 0
            s1 = ends[i] if i < len(ends) else len(t)
            places = [(x, k) for x, _e, k in hits if s0 <= x < s1]
            before = [(x, k) for x, k in places if x < m.start()]
            after = [(x, k) for x, k in places if x > m.end() and x - m.end() < 40]
            cand = before[-1] if before else (after[0] if after else None)
            if not cand:
                continue
            p = PLACES[cand[1]]
            visits = keys.get(cand[1]) or keys.get((p[1], p[2]))
            if not visits:
                continue
            # a port visited twice (Amsterdam out and back): load on the way out, unload at the end
            idx = visits[0] if kind == 'load' and len(visits) > 1 and visits[0] != main[-1] else visits[-1] if kind == 'unload' else visits[0]
            # goods named near this verb: from a little before it up to the next place or verb in the sentence
            nxt = [x for x, _k in places if x > m.end()] + [x for x in starts if x > m.end()] + [m.end() + 160, s1]
            win = t[max(s0, m.start() - 60):min(nxt)]
            goods = [c['name'] for c in cargo if c['name'] != UNNAMED and fold(c['name']).split(' ')[0][:5] in win]
            q0 = max(s0, m.start() - 70)
            events.append({'stop': idx, 'kind': kind, 'goods': goods[:6], 'named': bool(goods), 'source': 'deed',
                           'quote': ('…' if q0 else '') + src[q0:m.end() + 40].strip() + '…'})
    # one load and one unload per stop at most; loading before unloading never at the same stop twice
    seen, uniq = set(), []
    for e in sorted(events, key=lambda e: (e['stop'], e['kind'] != 'unload')):
        k = (e['stop'], e['kind'])
        if k not in seen:
            seen.add(k)
            uniq.append(e)
    events = uniq
    loads = [e['stop'] for e in events if e['kind'] == 'load']
    if loads:
        events = [e for e in events if e['kind'] == 'load' or e['stop'] > min(loads)] or events
    if cargo and len(main) >= 2 and not any(e['kind'] == 'load' for e in events):
        # nothing stated: assume loaded at the first port that is not the home port, or at departure
        first_foreign = next((i for i in main[1:-1] if stops[i]['kind'] in ('port', 'region')), main[0])
        events.append({'stop': first_foreign, 'kind': 'load', 'goods': [c['name'] for c in cargo][:6],
                       'source': 'assumed', 'quote': ''})
    if cargo and len(main) >= 2 and not any(e['kind'] == 'unload' for e in events):
        load_at = min(e['stop'] for e in events if e['kind'] == 'load')
        later = [i for i in main if i > load_at]
        if later:
            events.append({'stop': later[-1], 'kind': 'unload', 'goods': [c['name'] for c in cargo][:6],
                           'source': 'assumed', 'quote': ''})
    events = sorted(events, key=lambda e: (e['stop'], e['kind'] != 'unload'))
    # clauses that name no goods: a load is "goods not named" when another load names the cargo, else the whole cargo;
    # an unload takes off whatever is on board at that point
    all_goods = [c['name'] for c in cargo][:6]
    other_named = any(e['kind'] == 'load' and e.get('named') for e in events)
    hold = []
    for e in events:
        if not e['goods']:
            if e['kind'] == 'load':
                e['goods'] = [UNNAMED] if other_named or not all_goods else all_goods
            else:
                e['goods'] = list(hold) or all_goods or [UNNAMED]
        if e['kind'] == 'load':
            hold += [g for g in e['goods'] if g not in hold]
        else:
            hold = [g for g in hold if g not in e['goods']]
        e.pop('named', None)
    return events


UNNAMED = 'unknown goods'


# ---------- what kind of incident ----------
# Many deeds only repeat standard risk clauses ("no specific incident; provisions about damage by the enemy,
# fire, weather..."). Those are not events and are dropped. The rest get one kind, most severe first.
BOILERPLATE = re.compile(r'^\s*(\[\]|geen\b|bepaling|mogelijk|mogelijkheid|indien|voorwaardelijk|alle perikelen|niet van toepassing)|'
                         r'geen (specifiek|concreet)\w* (scheeps)?incident', re.I)
INCIDENT_KINDS = [  # (kind, pattern) in order of severity
    ('sunk', r'gezonken|zonk\b|zinken|ondergegaan|vergaan\b(?! of)|moest(en)? verlaten|schip (moest|moesten) .*verlaten|lek\b.*verlaten'),
    ('lost', r'verongelukt|schipbreuk|reddeloos|wrak\b|gebleven\b|bleef op de kust|verloren gegaan'),
    ('captured', r'genomen (door|en opgebracht)|door .{0,40}genomen|(is|werd|zijn|worden) .{0,40}genomen\b(?! te)|gekaapt|veroverd|opgebracht'),
    ('battle', r'gevecht|zeeslag|beschiet|beschoten|kanonschoten|schoten (met|door) |grof kanon|vervolgd door'),
    ('aground', r'aan de grond|gestrand|op de kust|droogte'),
    ('collision', r'aanvaring|stootte|aangevaren|voer .* tegen'),
    ('death', r'overleden|overlijden|omgekomen|gedood|verdronken'),
    ('cargo', r'lading|nat\b|vochtig|bedorven|heet geworden|uitgelopen|te diep geladen'),
    ('seized', r'arrest|beslag'),
    ('delay', r'bleef .* liggen|blijft .* liggen|vertraagd|niet uitvaren|niet vertrekken|ongereed|in plaats van|zonder medeweten|niet binnen'),
]
LOSS_KINDS = {'sunk', 'lost', 'captured'}


def incident_kind(text, wreck_flag):
    """'sunk', 'lost', 'captured', 'battle', 'aground', 'collision', 'death', 'cargo', 'seized', 'delay', 'other', or None."""
    t = (text or '').strip()
    if not t or BOILERPLATE.search(t):
        return 'lost' if wreck_flag and not t else None
    f = fold(t)
    for kind, pat in INCIDENT_KINDS:
        if re.search(pat, f):
            return kind
    return 'lost' if wreck_flag else 'other'
