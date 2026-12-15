"""English for Visual Journey: deed quotes, summaries, routes and cargo names.

Translations come from the DeepSeek key the app already uses and are kept in journey_translations.sqlite,
so every text is translated once. Cargo names also have an offline glossary of common 17th-century goods.
"""
import json
import re
import sqlite3
import threading
import urllib.request
from pathlib import Path

CACHE = Path(__file__).resolve().parent.parent / 'journey_translations.sqlite'
_lock = threading.Lock()

GLOSSARY = {
    'goederen': 'goods', 'koopmanschappen': 'merchandise', 'koopmanschap': 'merchandise', 'waren': 'wares', 'en': 'and',
    'rogge': 'rye', 'tarwe': 'wheat', 'gerst': 'barley', 'haver': 'oats', 'graan': 'grain', 'koren': 'grain', 'boekweit': 'buckwheat',
    'zout': 'salt', 'wijn': 'wine', 'wijnen': 'wines', 'brandewijn': 'brandy', 'bier': 'beer', 'azijn': 'vinegar', 'olie': 'oil',
    'teer': 'tar', 'pek': 'pitch', 'hout': 'timber', 'houtwaren': 'timber goods', 'balken': 'beams', 'planken': 'planks', 'delen': 'deals (planks)',
    'masten': 'masts', 'hennep': 'hemp', 'vlas': 'flax', 'touw': 'rope', 'potas': 'potash', 'as': 'ash',
    'haring': 'herring', 'vis': 'fish', 'stokvis': 'stockfish', 'kabeljauw': 'cod', 'traan': 'train oil', 'walvis': 'whale', 'spek': 'blubber',
    'laken': 'cloth', 'lakens': 'cloths', 'linnen': 'linen', 'zijde': 'silk', 'wol': 'wool', 'huiden': 'hides', 'leer': 'leather',
    'ijzer': 'iron', 'koper': 'copper', 'lood': 'lead', 'tin': 'tin', 'staal': 'steel',
    'goud': 'gold', 'zilver': 'silver', 'gouden': 'gold', 'zilveren': 'silver', 'baren': 'bars', 'realen': 'reals', 'dukaten': 'ducats', 'juwelen': 'jewels',
    'geld': 'money', 'gulden': 'guilders', 'carolusgulden': 'Carolus guilders', 'kanonnen': 'cannon', 'geschut': 'guns', 'buskruit': 'gunpowder', 'kruit': 'powder',
    'suiker': 'sugar', 'peper': 'pepper', 'specerijen': 'spices', 'tabak': 'tobacco', 'rijst': 'rice', 'kaas': 'cheese', 'boter': 'butter',
    'vaten': 'casks', 'vat': 'cask', 'tonnen': 'barrels', 'ton': 'barrel', 'last': 'last', 'lasten': 'lasts', 'pijpen': 'pipes', 'okshoofden': 'hogsheads',
    'steen': 'stone', 'stenen': 'bricks', 'kalk': 'lime', 'turf': 'peat', 'kolen': 'coal', 'steenkolen': 'coal', 'ballast': 'ballast',
    'vrachtgoederen': 'freight goods', 'lading': 'cargo', 'volle': 'full', 'bekwame': 'proper', 'van': 'of', 'met': 'with', 'de': 'the', 'het': 'the',
}


def glossary(name):
    """Word-by-word English for a cargo name, or None when a word is not in the glossary."""
    words = re.findall(r"[\wÀ-ÿ'-]+|[^\w\s]", name.lower())
    out = []
    for w in words:
        if w in GLOSSARY:
            out.append(GLOSSARY[w])
        elif re.fullmatch(r'\d+|[^\w\s]', w):
            out.append(w)
        else:
            return None
    s = ' '.join(out).replace(' ,', ',')
    return s[:1].upper() + s[1:] if name[:1].isupper() else s


def _db():
    c = sqlite3.connect(CACHE)
    c.execute('create table if not exists tr(src text primary key, en text)')
    return c


def cached(texts):
    with _lock, _db() as c:
        out = {}
        for i in range(0, len(texts), 400):
            part = texts[i:i + 400]
            q = 'select src,en from tr where src in (%s)' % ','.join('?' * len(part))
            out.update(dict(c.execute(q, part).fetchall()))
        return out


def _store(pairs):
    with _lock, _db() as c:
        c.executemany('insert or replace into tr values (?,?)', pairs)


def _ask(texts, key, models, content_fn):
    prompt = ('Translate each item from (early-modern or modern) Dutch into clear modern English. These are phrases from '
              '17th-century Amsterdam notarial deeds about ships, voyages and cargo. Keep ship names, personal names and '
              'place names as they are; keep "lasten" as "lasts". Return JSON {"t": [...]} with exactly one translation per '
              'item, in the same order.\n' + json.dumps(texts, ensure_ascii=False))
    last = None
    for model in models:
        try:
            payload = {'model': model, 'messages': [{'role': 'user', 'content': prompt}], 'temperature': 0.1,
                       'max_tokens': 4000, 'stream': False, 'thinking': {'type': 'disabled'}, 'response_format': {'type': 'json_object'}}
            req = urllib.request.Request('https://api.deepseek.com/chat/completions', method='POST',
                                         data=json.dumps(payload, ensure_ascii=False).encode('utf-8'),
                                         headers={'Content-Type': 'application/json', 'Authorization': 'Bearer ' + key})
            with urllib.request.urlopen(req, timeout=60) as r:
                data = json.loads(r.read().decode('utf-8'))
            raw = content_fn(data) or '{}'
            start = raw.find('{')
            z, _ = json.JSONDecoder().raw_decode(raw[start:])
            t = z.get('t') or []
            if len(t) == len(texts):
                return [str(x) for x in t]
            last = RuntimeError('translation count mismatch')
        except Exception as e:  # try the next model
            last = e
    raise last or RuntimeError('translation failed')


def translate(texts, key=None, models=(), content_fn=None):
    """{text: english}. Cargo names the glossary covers never need the AI; the rest is cached after one call."""
    texts = [t for t in dict.fromkeys(x.strip() for x in texts if x and x.strip())][:120]
    out = cached(texts)
    todo = []
    for t in texts:
        if t in out:
            continue
        g = glossary(t) if len(t) < 60 else None
        if g:
            out[t] = g
        else:
            todo.append(t)
    if todo and key:
        new = []
        for i in range(0, len(todo), 25):
            part = todo[i:i + 25]
            en = _ask(part, key, models, content_fn)
            new += list(zip(part, en))
        _store(new)
        out.update(dict(new))
    return out, [t for t in texts if t not in out]
