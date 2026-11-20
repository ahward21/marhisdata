# -*- coding: utf-8 -*-
"""
Probabilistic Name Matching & Graph Triangulation Engine (MarHisData)
======================================================================
Matches and links spelling, prefix, HTR-typo, and Old/New Dutch entity variants
across all 4 notary SQLite databases (55, 59, 85, 119) for:
  - Ship
  - Skipper
  - Location (Port / Place)
  - Person

Decision Gate:
  - AUTO-CONFIRMED (All Good):
      (total_score >= 80 OR triangulation_count >= 3 with name_score >= 48)
      AND NOT has_conflict
  - COULD USE HUMAN REVIEW:
      (55 <= total_score < 80) OR (has_conflict AND total_score >= 55)
  - KEPT SEPARATE:
      total_score < 55

Stores non-destructive results and human review overrides in:
  <BASE_DIR>/entity_resolution.sqlite
so ingest_kuzu_graph.py preserves raw archival spellings on deed edges while
merging confirmed aliases cleanly in the Kùzu Knowledge Graph.
"""

import collections
import csv
import datetime
import difflib
import json
import os
import re
import sqlite3
import sys
import time
import unicodedata
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
ER_DB_FILENAME = "entity_resolution.sqlite"

NOTARY_DBS = [
    ("55", "Frans Bruijningh", "55_frans_bruijningh"),
    ("59", "Pieter Capoen", "59_pieter_capoen"),
    ("85", "Jacob van Loosdrecht", "85_jacob_van_loosdrecht"),
    ("119", "Vincent Swanenburgh", "119_vincent_swanenburgh"),
]

ENTITY_TYPES = ("Ship", "Skipper", "Location", "Person")

GENERIC_SHIP_NOISE = {
    "schip", "schuit", "schuijt", "smak", "smack", "bark", "barck", "kaegh",
    "kaag", "fluit", "fluijt", "fluitschip", "galjoen", "jacht", "pinas",
    "fregat", "kof", "hoeker", "boot", "sloep", "beurtschip", "onbekend",
    "onbekent", "niet duidelijk", "geurt schip", "het voornoemde schip",
    "voornoemde schip", "voorss. schip", "voorn. schip", "het schip",
    "de voornoemde schip", "schip of damschuit",
}

GENERIC_LOCATION_NOISE = {
    "onbekend", "onbekent", "niet duidelijk", "alhier", "hier", "aldaar",
    "aldaer", "deze stede", "dezer stede", "testament", "acte waer",
    "eerste huwelijkspartner", "huijden den maij", "witte", "dreijght",
    "hemelen", "van", "in", "te", "tot", "op",
}

GENERIC_PERSON_NOISE = {
    "onbekend", "onbekent", "niet duidelijk", "getuige", "koopman",
    "coopman", "notaris", "schipper", "weduwe", "comparant", "requirant",
    "erven", "kinderen", "partij", "n.v.t.", "geen",
}

GENERIC_LOCATIONS_FOR_TRIANGULATION = {
    "amsterdam", "holland", "nederland", "zee", "indien", "spanje",
}

NOTARY_SURNAMES = ("bruijningh", "capoen", "loosdrecht", "swanenburgh", "swanenburch", "swenenburch")

PORT_GAZETTEER_CANONICAL = {
    "amsterdam", "rotterdam", "texel", "vlieland", "terschelling", "enkhuizen",
    "hoorn", "medemblik", "edam", "monnickendam", "zaandam", "saardam",
    "middelburg", "vlissingen", "dordrecht", "rotterdam", "maassluis",
    "harlingen", "staveren", "stavoren", "hindeloopen", "kampen", "zwolle",
    "duinkerken", "duinkerk", "ostende", "antwerpen", "londen", "london",
    "portland", "plymouth", "dover", "bristol", "hull", "newcastle",
    "cadix", "cadiks", "sevilla", "malaga", "alikante", "alicante", "sanlukar",
    "lissabon", "lisbon", "porto", "setubal", "bordeaux", "nantes",
    "larochelle", "rochelle", "saintmalo", "stmalo", "rouaan", "rouen",
    "havre", "lehavre", "marseille", "genua", "livorno", "venetie",
    "venice", "napels", "messina", "hamburg", "bremen", "lubeck", "danzig",
    "koningsbergen", "riga", "reval", "stockholm", "gothenburg", "kopenhagen",
    "elseneur", "bergen", "drontheim", "trondheim", "archangel", "smyrna",
    "aleppo", "alexandrie", "batavia", "bantam", "malakka", "cuba",
    "curacao", "suriname", "savannah", "brasilie", "brazilie", "noorwegen",
    "zweden", "denemarken", "frankrijk", "portugal", "engeland", "italie",
    "rusland", "oostindie", "westindie",
}

SHIP_DESCRIPTIVE_MODIFIERS = {
    "vergulde", "verguelt", "witte", "wit", "zwarte", "swarte", "zwart",
    "roode", "rode", "rood", "blauwe", "blauw", "groene", "groen",
    "grote", "groote", "kleine", "kleijne", "jonge", "oude", "oud",
    "gekroonde", "gecroonde", "nieuwe", "nieuw", "halve", "bonte",
    "st", "sint", "sinte", "wapen", "hof", "koning", "koninck",
    "prins", "huis", "stad", "vliegende", "hoop",
}

GIVEN_NAME_FOLDS = {
    "claes": "klaas", "claas": "klaas", "klaas": "klaas", "claesz": "klaasz",
    "adriaen": "adriaan", "adriaan": "adriaan", "ariaen": "adriaan", "ariaan": "adriaan",
    "hendrick": "hendrik", "hendrik": "hendrik", "hendrickx": "hendriks",
    "heindrick": "hendrik", "heinrick": "hendrik",
    "dirck": "dirk", "dirk": "dirk", "dircx": "dirks", "derck": "dirk",
    "sijmon": "simon", "simon": "simon", "symon": "simon",
    "cornelis": "kornelis", "kornelis": "kornelis", "corneelis": "kornelis",
    "fredrick": "frederik", "frederik": "frederik", "frederick": "frederik",
    "juriaen": "juriaan", "juriaan": "juriaan",
    "meijndert": "meindert", "meindert": "meindert",
    "reijndert": "reindert", "reindert": "reindert",
    "volckert": "volkert", "volkert": "volkert",
    "teunis": "teunis", "theunis": "teunis", "thonis": "teunis",
    "willem": "willem", "guilliam": "willem",
    "pieter": "pieter", "peter": "pieter",
    "johannes": "johannes", "joannes": "johannes",
    "jacob": "jakob", "jakob": "jakob", "jacobus": "jakobus",
    "bastiaen": "bastiaan", "bastiaan": "bastiaan",
    "laurens": "laurens", "lourens": "laurens",
    "maerten": "marten", "marten": "marten", "martijn": "marten",
    "gilles": "gilles", "gillis": "gilles",
    "barent": "barend", "barend": "barend",
}


# ---------------------------------------------------------------------------
# String Normalization, Historical Dutch Folding & Phonetics
# ---------------------------------------------------------------------------
def clean_str(s):
    if not s:
        return ""
    return str(s).replace("\n", " ").replace("\r", " ").replace('"', "'").strip()


def _strip_accents(text):
    norm = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in norm if not unicodedata.combining(ch))


def is_noise_entity(name, entity_type):
    raw = clean_str(name)
    if not raw:
        return True
    low = _strip_accents(raw).lower().strip(" .,;:()[]{}\"'")
    if len(low) < 3:
        return True
    if raw.isdigit():
        return True
    if entity_type == "Ship":
        if low in GENERIC_SHIP_NOISE or len(low) > 55:
            return True
        if low.startswith(("schip waarin ", "het schip waarin ", "schip daerin ")):
            return True
    elif entity_type == "Location":
        if low in GENERIC_LOCATION_NOISE or len(low) > 48:
            return True
    elif entity_type in ("Skipper", "Person"):
        if low in GENERIC_PERSON_NOISE or len(low) > 55:
            return True
    return False


_RE_LOC_PREPS = re.compile(
    r"^(?:op\s+de\s+rede\s+van|in\s+de\s+rede\s+van|de\s+rede\s+van|rede\s+van|"
    r"in\s+de\s+regio|aan\s+de\s+kust\s+van|kust\s+van|rivier\s+van|kil\s+van|"
    r"omtrent|ontrent|tegenover|voor|bij|aan|aen|naar|naer|tot|te|op|in|van|uit|uijt)\s+",
    re.IGNORECASE,
)

_RE_SHIP_PREFIX = re.compile(
    r"^(?:het\s+schip\s+genaamd|het\s+schip|schip\s+genaamd|genaamd|genaemt|schip)\s+",
    re.IGNORECASE,
)

_RE_PERSON_PREFIX = re.compile(
    r"^(?:schipper|schiffer|capiteijn|capitein|kapitein|stuurman|stuijrman|bootsman|"
    r"heer|hr\.?|sr\.?|mr\.?|d\.?hr\.?|don|juffr\.?|juffrouw|vrouwe|weduwe|wed\.?)\s+",
    re.IGNORECASE,
)

_RE_ARTICLES = re.compile(
    r"^(?:de|het|den|der|des|dde|een|ene|d'|'t|t'|`t|’t)\s+|^(?:d'|'t|t')",
    re.IGNORECASE,
)

_RE_TRAIL_LOC = re.compile(r"(?:,\s*nederland|\(nederland\)|\s+dezer\s+stede)$", re.IGNORECASE)


def _fold_token_dutch(tok, entity_type):
    if not tok:
        return ""
    t = tok
    # Standardize Saint abbreviations before punctuation folding
    if t in ("sint", "sinte", "st", "ste", "sta", "s:t", "san", "santa", "saint", "sainct"):
        return "st"

    # Historical Dutch digraph & consonant equivalents
    t = t.replace("ae", "aa")
    t = t.replace("uij", "ui").replace("uy", "ui")
    t = t.replace("eij", "ei").replace("ey", "ei")
    t = t.replace("oij", "oi").replace("oy", "oi")
    t = t.replace("aij", "ai").replace("ay", "ai")
    t = t.replace("ij", "i").replace("y", "i")
    t = t.replace("cx", "ks").replace("kx", "ks").replace("x", "ks")
    t = t.replace("ck", "k")
    t = t.replace("qu", "kw")
    t = t.replace("ph", "f")
    t = t.replace("th", "t")
    t = t.replace("gh", "g")
    t = t.replace("ch", "g") if entity_type in ("Ship", "Location") and not t.startswith("christ") else t
    t = re.sub(r"c([aoulr])", r"k\1", t)
    t = re.sub(r"c$", "k", t)

    # Collapse doubled consonants (catches Cattharina/Catharina, Lieffde/Liefde, Starr/Star)
    t = re.sub(r"([bcdfghjklmnpqrstvwxz])\1+", r"\1", t)

    # Final dt -> t; historical -burch/-burgh -> -burg; -lant -> -land; devoicing t -> d on stems >= 5
    if t.endswith("dt") and len(t) >= 4:
        t = t[:-1]
    if t.endswith("burgh") and len(t) >= 6:
        t = t[:-5] + "burg"
    elif t.endswith("burch") and len(t) >= 6:
        t = t[:-5] + "burg"
    elif t.endswith("lant") and len(t) >= 5:
        t = t[:-4] + "land"
    if entity_type in ("Ship", "Location") and len(t) >= 5 and t.endswith("t") and not t.endswith(("st", "kt", "ft", "gt", "d")):
        t = t[:-1] + "d"

    if entity_type in ("Skipper", "Person"):
        if t in GIVEN_NAME_FOLDS:
            t = GIVEN_NAME_FOLDS[t]
        elif len(t) >= 5:
            # Patronymic endings: -ssoon / -soon / -zoon / -sen / -sz -> -sz
            t = re.sub(r"(?:szoon|soon|ssoon|zoon|sen|szen|se)$", "sz", t)

    return t


def _phonetic_key(folded):
    if not folded:
        return ""
    s = folded.replace(" ", "")
    s = s.replace("v", "f").replace("z", "s").replace("b", "p").replace("d", "t")
    s = s.replace("c", "k").replace("q", "k")
    s = re.sub(r"([a-z])\1+", r"\1", s)
    if len(s) <= 3:
        return s
    head = s[0]
    tail = re.sub(r"[aeiou]", "", s[1:])
    return (head + tail)[:12]


def normalize_entity(raw_name, entity_type):
    raw = clean_str(raw_name)
    s = _strip_accents(raw).lower()
    # Clean stray punctuation while preserving internal apostrophes cleanly
    s = re.sub(r"[,.;:!?()\[\]{}\"“”`]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    clean_base = s

    rules = []
    # Strip trailing boilerplate tags for Locations
    if entity_type == "Location":
        trimmed = _RE_TRAIL_LOC.sub("", s).strip()
        if trimmed != s:
            rules.append("strip_trailing_tag")
            s = trimmed

    # Strip prepositions / domain prefixes
    prev = None
    while prev != s:
        prev = s
        if entity_type == "Location":
            m = _RE_LOC_PREPS.match(s)
            if m and len(s[m.end():].strip()) >= 3:
                rules.append(f"strip_prep('{m.group(0).strip()}')")
                s = s[m.end():].strip()
        elif entity_type == "Ship":
            m = _RE_SHIP_PREFIX.match(s)
            if m and len(s[m.end():].strip()) >= 3:
                rules.append(f"strip_ship_prefix('{m.group(0).strip()}')")
                s = s[m.end():].strip()
            else:
                m2 = _RE_LOC_PREPS.match(s)
                if m2 and m2.group(0).strip().lower() in ("te", "tot", "op", "in") and len(s[m2.end():].strip()) >= 3:
                    rules.append(f"strip_prep('{m2.group(0).strip()}')")
                    s = s[m2.end():].strip()
        elif entity_type in ("Skipper", "Person"):
            m = _RE_PERSON_PREFIX.match(s)
            if m and len(s[m.end():].strip()) >= 3:
                rules.append(f"strip_title('{m.group(0).strip()}')")
                s = s[m.end():].strip()
            else:
                m2 = re.match(r"^(?:te|tot)\s+", s, re.IGNORECASE)
                if m2 and len(s[m2.end():].strip()) >= 3:
                    rules.append(f"strip_prep('{m2.group(0).strip()}')")
                    s = s[m2.end():].strip()

    no_prep = s

    # Strip leading Dutch articles ('t, het, de, den, d') -> no_prefix
    m_art = _RE_ARTICLES.match(s)
    if m_art and len(s[m_art.end():].strip()) >= 3:
        rules.append(f"strip_article('{m_art.group(0).strip()}')")
        no_prefix = s[m_art.end():].strip()
    else:
        no_prefix = s

    # Normalize saint forms fused or dashed cleanly before tokenizing
    tok_src = re.sub(r"[-/]+", " ", no_prefix)
    raw_tokens = [t.strip("'") for t in tok_src.split() if t.strip("'")]
    folded_tokens = []
    for tk in raw_tokens:
        ft = _fold_token_dutch(tk, entity_type)
        if ft:
            folded_tokens.append(ft)

    # Merge "st" + name? Keep space-joined and collapsed forms both accessible
    folded = " ".join(folded_tokens) if folded_tokens else no_prefix
    collapsed = "".join(folded_tokens) if folded_tokens else no_prefix.replace(" ", "")
    phon = _phonetic_key(collapsed)

    return {
        "raw": raw,
        "clean": clean_base,
        "no_prep": no_prep,
        "no_prefix": no_prefix,
        "folded": folded,
        "collapsed": collapsed,
        "phonetic": phon,
        "tokens": folded_tokens,
        "rules": rules,
    }


def jaro_winkler(s1, s2):
    if s1 == s2:
        return 1.0
    len1, len2 = len(s1), len(s2)
    if not len1 or not len2:
        return 0.0
    max_dist = max(0, (max(len1, len2) // 2) - 1)
    match1 = [False] * len1
    match2 = [False] * len2
    matches = 0
    for i in range(len1):
        start = max(0, i - max_dist)
        end = min(i + max_dist + 1, len2)
        for j in range(start, end):
            if not match2[j] and s1[i] == s2[j]:
                match1[i] = True
                match2[j] = True
                matches += 1
                break
    if matches == 0:
        return 0.0
    k = 0
    trans = 0
    for i in range(len1):
        if match1[i]:
            while not match2[k]:
                k += 1
            if s1[i] != s2[k]:
                trans += 1
            k += 1
    jaro = (matches / len1 + matches / len2 + (matches - trans / 2.0) / matches) / 3.0
    prefix = 0
    for a, b in zip(s1, s2):
        if a == b:
            prefix += 1
        else:
            break
        if prefix == 4:
            break
    return jaro + 0.1 * prefix * (1.0 - jaro)


def edit_distance_bounded(a, b, max_dist=2):
    if a == b:
        return 0
    la, lb = len(a), len(b)
    if abs(la - lb) > max_dist:
        return max_dist + 1
    prev = list(range(lb + 1))
    for i, ca in enumerate(a, 1):
        curr = [i] + [max_dist + 1] * lb
        lo = max(1, i - max_dist)
        hi = min(lb, i + max_dist)
        row_min = i
        for j in range(lo, hi + 1):
            cost = 0 if ca == b[j - 1] else 1
            v = min(prev[j] + 1, curr[j - 1] + 1, prev[j - 1] + cost)
            curr[j] = v
            if v < row_min:
                row_min = v
        if row_min > max_dist:
            return max_dist + 1
        prev = curr
    return prev[lb]


# ---------------------------------------------------------------------------
# Entity Profile Extraction Directly From the 4 SQLite Databases
# ---------------------------------------------------------------------------
class EntityProfile:
    __slots__ = (
        "entity_type", "raw_name", "norm", "mentions", "deeds",
        "notaries", "years", "linked_ships", "linked_skippers",
        "linked_locations", "linked_cargos", "linked_persons",
        "roles", "sample_deeds",
    )

    def __init__(self, entity_type, raw_name, norm):
        self.entity_type = entity_type
        self.raw_name = raw_name
        self.norm = norm
        self.mentions = 0
        self.deeds = set()
        self.notaries = set()
        self.years = []
        self.linked_ships = set()
        self.linked_skippers = set()
        self.linked_locations = set()
        self.linked_cargos = set()
        self.linked_persons = set()
        self.roles = collections.Counter()
        self.sample_deeds = []


def _extract_year(date_str, fallback_year):
    if date_str:
        m = re.search(r"(\d{4})", str(date_str))
        if m:
            y = int(m.group(1))
            if 1500 <= y <= 1900:
                return y
    try:
        y = int(fallback_year or 0)
        return y if 1500 <= y <= 1900 else 0
    except Exception:
        return 0


def _resolve_db_path(base_dir: Path, folder: str):
    cand = base_dir / "projecten" / folder / "project.db"
    if cand.exists():
        return cand
    return None


def extract_entity_profiles(base_dir: Path = BASE_DIR):
    deed_info = {}  # did -> (notary_no, inv_id, deed_no, year, work_date, summary)
    deed_entities = {t: collections.defaultdict(set) for t in ENTITY_TYPES}
    deed_cargos = collections.defaultdict(set)
    deed_merchant_persons = collections.defaultdict(set)

    raw_counts = {t: collections.Counter() for t in ENTITY_TYPES}
    raw_roles = collections.defaultdict(collections.Counter)
    cmd_pairs = []  # (deed_id, skipper_name, ship_name)

    for not_no, not_name, folder in NOTARY_DBS:
        db_path = _resolve_db_path(base_dir, folder)
        if not db_path:
            continue
        conn = sqlite3.connect(f"file:{db_path}?mode=ro", uri=True)
        cur = conn.cursor()
        tables = {r[0] for r in cur.execute("SELECT name FROM sqlite_master WHERE type='table'")}

        ai_map = {}
        if "deed_ai_analysis" in tables:
            for inv_id, d_no, summ in cur.execute("SELECT inventory_id, deed_no, samenvatting FROM deed_ai_analysis"):
                ai_map[(str(inv_id), str(d_no))] = clean_str(summ)[:110]

        has_ai_ships = "deed_ai_ships" in tables
        deed_sql = (
            "SELECT inventory_id, deed_no, work_date, source_year, substr(coalesce(first_text,''), 1, 140) FROM deeds"
            if has_ai_ships
            else "SELECT inventory_id, deed_no, work_date, source_year, first_text FROM deeds"
        )
        for inv_id, d_no, w_date, s_year, first_txt in cur.execute(deed_sql):
            inv_s, dno_s = str(inv_id), str(d_no)
            did = f"AMS_5075_{inv_s}_{dno_s}"
            year = _extract_year(w_date, s_year)
            summ = ai_map.get((inv_s, dno_s)) or clean_str(first_txt)[:100]
            deed_info[did] = {
                "deed_id": did,
                "notary_no": not_no,
                "year": year,
                "summary": summ,
            }

            if not has_ai_ships and first_txt:
                raw_sk = None
                raw_sh = None
                sk_m = re.search(r"\bschipper\s+([A-Z][a-z]+(?:\s+[A-Z][a-z]+)*)", first_txt)
                if sk_m:
                    cand_sk = clean_str(sk_m.group(1))
                    if 3 < len(cand_sk) < 40:
                        raw_sk = cand_sk
                        deed_entities["Skipper"][did].add(raw_sk)
                        raw_counts["Skipper"][raw_sk] += 1
                sh_m = re.search(r"\bschip\s+(?:genaamd\s+)?(?:de|het)?\s*([A-Z][a-z]+(?:\s+[A-Z][a-z]+)?)", first_txt)
                if sh_m:
                    cand_sh = clean_str(sh_m.group(1))
                    if 2 < len(cand_sh) < 40 and cand_sh.lower() not in ("notaris", "amsterdam", "heer"):
                        raw_sh = cand_sh
                        deed_entities["Ship"][did].add(raw_sh)
                        raw_counts["Ship"][raw_sh] += 1
                if raw_sk and raw_sh:
                    cmd_pairs.append((did, raw_sk, raw_sh))

        if "deed_ai_ships" in tables:
            for inv_id, d_no, s_raw, s_mod in cur.execute(
                "SELECT inventory_id, deed_no, scheepsnaam, moderne_scheepsnaam FROM deed_ai_ships WHERE scheepsnaam IS NOT NULL AND trim(scheepsnaam) != ''"
            ):
                did = f"AMS_5075_{inv_id}_{d_no}"
                nm = clean_str(s_mod or s_raw)
                if nm and len(nm) > 1:
                    deed_entities["Ship"][did].add(nm)
                    raw_counts["Ship"][nm] += 1

        if "deed_ai_skippers" in tables:
            for inv_id, d_no, sk_raw, sk_mod, sh_name in cur.execute(
                "SELECT inventory_id, deed_no, naam, moderne_naam, scheepsnaam FROM deed_ai_skippers WHERE naam IS NOT NULL AND trim(naam) != ''"
            ):
                did = f"AMS_5075_{inv_id}_{d_no}"
                nm = clean_str(sk_mod or sk_raw)
                if nm and len(nm) > 2:
                    deed_entities["Skipper"][did].add(nm)
                    raw_counts["Skipper"][nm] += 1
                    sh_clean = clean_str(sh_name)
                    if sh_clean:
                        deed_entities["Ship"][did].add(sh_clean)
                        raw_counts["Ship"][sh_clean] += 1
                        cmd_pairs.append((did, nm, sh_clean))

        if "deed_ai_persons" in tables:
            for inv_id, d_no, p_raw, p_role, p_mod, p_mod_role in cur.execute(
                "SELECT inventory_id, deed_no, naam, rol, moderne_naam, moderne_rol FROM deed_ai_persons WHERE naam IS NOT NULL AND trim(naam) != ''"
            ):
                did = f"AMS_5075_{inv_id}_{d_no}"
                nm = clean_str(p_mod or p_raw)
                role = clean_str(p_mod_role or p_role or "Partij")
                if nm and 2 < len(nm) < 60:
                    deed_entities["Person"][did].add(nm)
                    raw_counts["Person"][nm] += 1
                    raw_roles[nm][role] += 1
                    rlow = role.lower()
                    if "notaris" not in rlow and not any(ns in nm.lower() for ns in NOTARY_SURNAMES):
                        deed_merchant_persons[did].add(nm)

        if "deed_ai_locations" in tables:
            for inv_id, d_no, l_raw, l_mod in cur.execute(
                "SELECT inventory_id, deed_no, naam, moderne_naam FROM deed_ai_locations WHERE naam IS NOT NULL AND trim(naam) != ''"
            ):
                did = f"AMS_5075_{inv_id}_{d_no}"
                nm = clean_str(l_mod or l_raw)
                if nm and 1 < len(nm) < 50:
                    deed_entities["Location"][did].add(nm)
                    raw_counts["Location"][nm] += 1

        if "deed_ai_goods" in tables:
            for inv_id, d_no, g_raw, g_mod in cur.execute(
                "SELECT inventory_id, deed_no, naam, moderne_naam FROM deed_ai_goods WHERE naam IS NOT NULL AND trim(naam) != ''"
            ):
                did = f"AMS_5075_{inv_id}_{d_no}"
                nm = clean_str(g_mod or g_raw)
                if nm and 1 < len(nm) < 50:
                    deed_cargos[did].add(nm.lower())

        conn.close()

    # Pre-normalize each unique entity string ONCE into norm_cache
    norm_cache = {}
    noise_cache = {}

    def get_norm(etype, raw_nm):
        k = (etype, raw_nm)
        v = norm_cache.get(k)
        if v is None:
            v = normalize_entity(raw_nm, etype)
            norm_cache[k] = v
        return v

    def is_noise_cached(etype, raw_nm):
        k = (etype, raw_nm)
        v = noise_cache.get(k)
        if v is None:
            v = is_noise_entity(raw_nm, etype)
            noise_cache[k] = v
        return v

    loc_folded_cache = {}
    for raw_loc in raw_counts["Location"]:
        f = get_norm("Location", raw_loc)["folded"]
        loc_folded_cache[raw_loc] = f if (f and f not in GENERIC_LOCATIONS_FOR_TRIANGULATION) else ""

    # Build EntityProfile objects (excluding noise, capping mega-hub context sets at 100 entries)
    profiles = {t: {} for t in ENTITY_TYPES}
    for etype in ENTITY_TYPES:
        pmap = profiles[etype]
        for did, names in deed_entities[etype].items():
            dmeta = deed_info.get(did)
            if not dmeta:
                continue
            ships_here = {x.lower() for x in deed_entities["Ship"].get(did, ())} if etype != "Ship" else ()
            skippers_here = {x.lower() for x in deed_entities["Skipper"].get(did, ())} if etype != "Skipper" else ()
            locs_here = (
                {loc_folded_cache.get(x, "") for x in deed_entities["Location"].get(did, ())} - {""}
                if etype != "Location" else ()
            )
            cargos_here = deed_cargos.get(did, ())
            pers_here = {x.lower() for x in deed_merchant_persons.get(did, ())} if etype != "Person" else ()

            for raw_nm in names:
                if is_noise_cached(etype, raw_nm):
                    continue
                prof = pmap.get(raw_nm)
                if prof is None:
                    prof = EntityProfile(etype, raw_nm, get_norm(etype, raw_nm))
                    if etype == "Person":
                        prof.roles = raw_roles.get(raw_nm, collections.Counter())
                    pmap[raw_nm] = prof
                prof.deeds.add(did)
                prof.mentions = len(prof.deeds)
                prof.notaries.add(dmeta["notary_no"])
                if dmeta["year"] > 0:
                    prof.years.append(dmeta["year"])
                if len(prof.sample_deeds) < 4:
                    prof.sample_deeds.append(dmeta)
                if ships_here and len(prof.linked_ships) < 100:
                    prof.linked_ships.update(ships_here)
                if skippers_here and len(prof.linked_skippers) < 100:
                    prof.linked_skippers.update(skippers_here)
                if locs_here and len(prof.linked_locations) < 100:
                    prof.linked_locations.update(locs_here)
                if cargos_here and len(prof.linked_cargos) < 100:
                    prof.linked_cargos.update(cargos_here)
                if pers_here and len(prof.linked_persons) < 100:
                    prof.linked_persons.update(pers_here)

    for prof_map in profiles.values():
        for prof in prof_map.values():
            prof.years = sorted(set(prof.years))

    return profiles, deed_info, cmd_pairs


# ---------------------------------------------------------------------------
# Candidate Pair Blocking & Probabilistic Dual Scoring
# ---------------------------------------------------------------------------
def _generate_candidate_pairs(prof_map, etype):
    items = sorted(prof_map.values(), key=lambda p: (-p.mentions, p.raw_name.lower()))
    seen_pairs = set()

    def add_pair(a, b):
        if a.raw_name == b.raw_name:
            return
        k = (a.raw_name, b.raw_name) if a.raw_name < b.raw_name else (b.raw_name, a.raw_name)
        seen_pairs.add(k)

    # 1. Exact folded & no_prefix buckets (hub-and-spoke guarantees O(N))
    by_folded = collections.defaultdict(list)
    by_noprep = collections.defaultdict(list)
    by_phon = collections.defaultdict(list)
    by_affix = collections.defaultdict(list)
    by_tok_first_last = collections.defaultdict(list)
    by_tok_last_phon = collections.defaultdict(list)

    for p in items:
        nm = p.norm
        if nm["folded"]:
            by_folded[nm["folded"]].append(p)
        if nm["no_prefix"]:
            by_noprep[nm["no_prefix"]].append(p)
        if nm["phonetic"] and len(nm["phonetic"]) >= 3:
            by_phon[nm["phonetic"]].append(p)
        col = nm["collapsed"]
        if len(col) >= 5 and etype != "Person":
            by_affix[(col[:3], col[-2:])].append(p)
            if etype in ("Ship", "Location"):
                by_affix[(col[:4], col[0])].append(p)
        toks = nm["tokens"]
        if etype in ("Skipper", "Person") and len(toks) >= 2:
            f0, l0 = toks[0], toks[-1]
            if len(f0) >= 2 and len(l0) >= 3:
                by_tok_first_last[(f0, l0[:4])].append(p)
                by_tok_last_phon[(_phonetic_key(l0), f0[:2])].append(p)
        elif etype in ("Ship", "Location") and len(toks) >= 2:
            # Share longest distinctive token for multi-word ships/ports
            long_tok = max(toks, key=len)
            if len(long_tok) >= 5 and long_tok not in SHIP_DESCRIPTIVE_MODIFIERS:
                by_tok_first_last[long_tok[:5]].append(p)

    for bucket in list(by_folded.values()) + list(by_noprep.values()):
        if len(bucket) > 1:
            hub = bucket[0]
            for other in bucket[1:]:
                add_pair(hub, other)

    def expand_fuzzy_bucket(bucket):
        n = len(bucket)
        if n < 2:
            return
        if n <= 20:
            for i in range(n):
                for j in range(i + 1, n):
                    a, b = bucket[i], bucket[j]
                    ca, cb = a.norm["collapsed"], b.norm["collapsed"]
                    if abs(len(ca) - len(cb)) <= 5 and (ca[:2] == cb[:2] or ca[-2:] == cb[-2:]):
                        add_pair(a, b)
        else:
            # Compare against top 4 hubs + sorted window of 6 neighbors on folded string
            hubs = bucket[:4]
            for h in hubs:
                ch = h.norm["collapsed"]
                for x in bucket[1:]:
                    cx = x.norm["collapsed"]
                    if abs(len(ch) - len(cx)) <= 4 and (ch[:2] == cx[:2] or ch[-2:] == cx[-2:]):
                        add_pair(h, x)
            sb = sorted(bucket, key=lambda p: p.norm["folded"])
            for i in range(n):
                a = sb[i]
                ca = a.norm["collapsed"]
                for j in range(i + 1, min(n, i + 7)):
                    b = sb[j]
                    cb = b.norm["collapsed"]
                    if abs(len(ca) - len(cb)) <= 4 and (ca[:2] == cb[:2] or ca[-2:] == cb[-2:]):
                        add_pair(a, b)

    for bmap in (by_phon, by_affix, by_tok_first_last, by_tok_last_phon):
        for bucket in bmap.values():
            expand_fuzzy_bucket(bucket)

    # 2. Graph-cooccurrence blocking for Ship & Skipper (catches severe HTR splits like Otto Clamsbacker)
    if etype == "Ship":
        by_skip = collections.defaultdict(list)
        for p in items:
            for sk in p.linked_skippers:
                by_skip[sk].append(p)
        for bucket in by_skip.values():
            if 2 <= len(bucket) <= 20:
                for i in range(len(bucket)):
                    for j in range(i + 1, len(bucket)):
                        a, b = bucket[i], bucket[j]
                        if a.norm["collapsed"][:1] == b.norm["collapsed"][:1] or a.norm["collapsed"][-3:] == b.norm["collapsed"][-3:]:
                            add_pair(a, b)
    elif etype == "Skipper":
        by_sh = collections.defaultdict(list)
        for p in items:
            for sh in p.linked_ships:
                by_sh[sh].append(p)
        for bucket in by_sh.values():
            if 2 <= len(bucket) <= 20:
                for i in range(len(bucket)):
                    for j in range(i + 1, len(bucket)):
                        a, b = bucket[i], bucket[j]
                        if a.norm["collapsed"][:2] == b.norm["collapsed"][:2]:
                            add_pair(a, b)

    return [(prof_map[a], prof_map[b]) for (a, b) in seen_pairs]


def _pick_canonical_display(prof_a: EntityProfile, prof_b: EntityProfile):
    def rank_key(p: EntityProfile):
        s = p.raw_name
        low = s.lower()
        penalty = 0
        if low.startswith(("te ", "tot ", "van ", "op ", "in ", "de rede ", "schipper ")):
            penalty -= 100
        if low.startswith(("'t ", "d'", "dde ")):
            penalty -= 20
        if s[0].isupper():
            penalty += 10
        if "." in s:
            penalty -= 3
        return (penalty, p.mentions, -len(s), s)

    return prof_a.raw_name if rank_key(prof_a) >= rank_key(prof_b) else prof_b.raw_name


def score_candidate_pair(a: EntityProfile, b: EntityProfile):
    na, nb = a.norm, b.norm
    etype = a.entity_type
    rules_fired = []
    evidence = []

    name_score = 0
    rule_bonus = 0
    penalty = 0

    toks_a, toks_b = na["tokens"], nb["tokens"]
    col_a, col_b = na["collapsed"], nb["collapsed"]
    min_len = min(len(col_a), len(col_b))

    # --- Distinct-Head / Bare-Initial Guards (applied cleanly on fuzzy paths) ---
    is_bare_initial_mismatch = False
    if etype in ("Person", "Skipper") and len(toks_a) >= 2 and len(toks_b) >= 2:
        if (len(toks_a[0]) == 1 and len(toks_b[0]) > 1) or (len(toks_b[0]) == 1 and len(toks_a[0]) > 1):
            is_bare_initial_mismatch = True

    if na["clean"] == nb["clean"]:
        name_score = 70
        rule_bonus = 15
        rules_fired.append("exact_clean_match")
    elif na["no_prep"] == nb["no_prep"] and na["no_prep"]:
        name_score = 67
        rule_bonus = 15
        rules_fired.extend(na["rules"] + nb["rules"] or ["strip_preposition_exact"])
    elif na["no_prefix"] == nb["no_prefix"] and na["no_prefix"]:
        name_score = 69
        rule_bonus = 16
        rules_fired.extend(na["rules"] + nb["rules"] or ["strip_article_exact"])
    elif na["folded"] == nb["folded"] and na["folded"]:
        name_score = 68
        rule_bonus = 15
        rules_fired.extend(na["rules"] + nb["rules"])
        rules_fired.append("historical_dutch_orthography_fold")
    elif col_a == col_b and col_a:
        name_score = 66
        rule_bonus = 15
        rules_fired.extend(na["rules"] + nb["rules"])
        rules_fired.append("space_split_htr_fold")
    else:
        # Fuzzy / HTR edit scoring
        jw = jaro_winkler(na["folded"], nb["folded"])
        jw_col = jaro_winkler(col_a, col_b)
        best_jw = max(jw, jw_col)
        seq_raw = difflib.SequenceMatcher(None, na["folded"], nb["folded"]).ratio()
        seq_col = difflib.SequenceMatcher(None, col_a, col_b).ratio()
        best_seq = max(seq_raw, seq_col)

        set_a, set_b = set(toks_a), set(toks_b)
        tj = (len(set_a & set_b) / len(set_a | set_b)) if (set_a and set_b) else 0.0

        ed = edit_distance_bounded(col_a, col_b, 2)
        if len(toks_a) == 1 and len(toks_b) == 1:
            sim = 0.58 * best_jw + 0.42 * best_seq
        else:
            sim = 0.46 * best_jw + 0.34 * best_seq + 0.20 * tj

        name_score = round(min(64, sim * 66))

        if ed == 1 and min_len >= 7:
            rule_bonus += 6
            rules_fired.append("single_char_htr_typo")
        elif ed == 2 and min_len >= 10 and best_seq >= 0.84:
            rule_bonus += 4
            rules_fired.append("minor_htr_spelling_diff")
        if na["phonetic"] == nb["phonetic"] and min_len >= 5:
            rule_bonus += 4
            rules_fired.append("dutch_phonetic_match")

        # Guards so distinct entities sharing a common prefix word never collide
        if etype in ("Skipper", "Person"):
            if len(toks_a) >= 2 and len(toks_b) >= 2:
                last_sim = difflib.SequenceMatcher(None, toks_a[-1], toks_b[-1]).ratio()
                first_sim = difflib.SequenceMatcher(None, toks_a[0], toks_b[0]).ratio()
                if is_bare_initial_mismatch:
                    if last_sim >= 0.88:
                        rule_bonus = min(rule_bonus, 4)
                        name_score = min(name_score, 66)
                        rules_fired.append("bare_initial_needs_corroboration")
                    else:
                        penalty += 30
                        rules_fired.append("initial_and_surname_mismatch")
                elif last_sim < 0.72 and best_seq < 0.85:
                    penalty += 32
                    rules_fired.append("different_surname_patronymic")
                elif len(toks_a[0]) >= 3 and len(toks_b[0]) >= 3 and first_sim < 0.65 and last_sim >= 0.85:
                    penalty += 35
                    rules_fired.append("different_given_name_same_surname")
            elif len(toks_a) != len(toks_b) and max(len(toks_a), len(toks_b)) >= 2:
                # e.g. "Jan Jansz" vs "Jan Jansz Crop" -> uncertain!
                name_score = min(name_score, 64)
                rule_bonus = 0
                rules_fired.append("partial_name_vs_full_name")

        elif etype == "Ship":
            distinct_a = [t for t in toks_a if t not in SHIP_DESCRIPTIVE_MODIFIERS and len(t) >= 3]
            distinct_b = [t for t in toks_b if t not in SHIP_DESCRIPTIVE_MODIFIERS and len(t) >= 3]
            if distinct_a and distinct_b and not (set(distinct_a) & set(distinct_b)):
                best_head_sim = max(
                    difflib.SequenceMatcher(None, ha, hb).ratio()
                    for ha in distinct_a
                    for hb in distinct_b
                )
                if best_head_sim < 0.72:
                    penalty += 30
                    rules_fired.append("different_ship_head_noun")

        elif etype == "Location":
            if toks_a and toks_b and toks_a[0] != toks_b[0]:
                head_sim = difflib.SequenceMatcher(None, toks_a[0], toks_b[0]).ratio()
                if head_sim < 0.70 and best_seq < 0.82:
                    penalty += 25
                    rules_fired.append("different_place_stem")

    # Early fast prune: if base name score minus penalty is way too weak
    base_name_total = name_score + rule_bonus - penalty
    if base_name_total < 36:
        return None

    # --- Graph Triangulation Signals ---
    graph_score = 0
    triangulation_count = 0
    has_command_link = False

    if etype == "Ship":
        shared_sk = a.linked_skippers & b.linked_skippers
        if shared_sk:
            graph_score += 20
            triangulation_count += 1
            has_command_link = True
            evidence.append(f"shared_skipper: {', '.join(sorted(shared_sk)[:2])}")
    elif etype == "Skipper":
        shared_sh = a.linked_ships & b.linked_ships
        if shared_sh:
            graph_score += 20
            triangulation_count += 1
            has_command_link = True
            evidence.append(f"shared_ship: {', '.join(sorted(shared_sh)[:2])}")

    same_deed = a.deeds & b.deeds
    if same_deed:
        graph_score += 18
        triangulation_count += 1
        evidence.append(f"co_occur_in_deed: {sorted(same_deed)[0]}")

    # Require credible base name similarity (>= 46) unless strong command/deed identity link exists
    if rule_bonus < 14 and base_name_total < 46 and not has_command_link and not same_deed:
        return None

    # Year proximity
    min_year_gap = None
    if a.years and b.years:
        min_year_gap = min(abs(ya - yb) for ya in a.years for yb in b.years)
        if min_year_gap <= 3:
            graph_score += 10
            triangulation_count += 1
            evidence.append(f"same_timeframe: gap {min_year_gap}y ({a.years[0]} vs {b.years[0]})")
        elif min_year_gap <= 8:
            graph_score += 6
            triangulation_count += 1
            evidence.append(f"close_timeframe: gap {min_year_gap}y")

    # Shared non-generic Ports or Cargo
    shared_locs = a.linked_locations & b.linked_locations
    shared_cargo = a.linked_cargos & b.linked_cargos
    if shared_locs:
        graph_score += 10
        triangulation_count += 1
        evidence.append(f"shared_port: {', '.join(sorted(shared_locs)[:2])}")
    if shared_cargo:
        graph_score += 8
        triangulation_count += 1
        evidence.append(f"shared_cargo: {', '.join(sorted(shared_cargo)[:2])}")

    # Shared non-notary merchant / witness person
    shared_pers = a.linked_persons & b.linked_persons
    if shared_pers:
        graph_score += 10
        triangulation_count += 1
        evidence.append(f"shared_person: {len(shared_pers)}")

    # Shared Notary or Cross-Notary corroboration (only when name match is credible)
    shared_notaries = a.notaries & b.notaries
    all_notaries = a.notaries | b.notaries
    if shared_notaries and base_name_total >= 55:
        graph_score += 6
        triangulation_count += 1
        evidence.append(f"same_notary: {','.join(sorted(shared_notaries))}")
    elif len(all_notaries) >= 2 and na["folded"] == nb["folded"] and (min_year_gap is None or min_year_gap <= 15):
        graph_score += 8
        triangulation_count += 1
        evidence.append(f"cross_notary_corroboration: {','.join(sorted(all_notaries))}")

    if etype == "Location" and col_a in PORT_GAZETTEER_CANONICAL and col_b in PORT_GAZETTEER_CANONICAL:
        graph_score += 12
        triangulation_count += 1
        evidence.append(f"gazetteer_port_match: {col_a}")

    # Conflict Check: wide year gap (> 25 years) without shared captain/ship/person
    has_conflict = False
    if (
        min_year_gap is not None
        and min_year_gap > 25
        and not same_deed
        and not shared_pers
        and not (etype == "Ship" and (a.linked_skippers & b.linked_skippers))
        and not (etype == "Skipper" and (a.linked_ships & b.linked_ships))
    ):
        has_conflict = True
        penalty += 25
        evidence.append(f"CONFLICT: mentions are {min_year_gap} years apart ({a.years[0]} vs {b.years[0]})")

    # Mega-hub discount: prevent 3,000-deed hubs (e.g. Amsterdam, Vincent Swanenburgh) from auto-inflating weak fuzzy typos via generic overlaps
    is_mega_hub = (a.mentions >= 80 or b.mentions >= 80)
    if is_mega_hub and rule_bonus < 14 and not has_command_link and not same_deed:
        capped_graph = min(16, graph_score)
        triang_auto_eligible = False
    else:
        capped_graph = min(30, graph_score)
        triang_auto_eligible = (triangulation_count >= 3 and name_score >= 52 and penalty == 0)

    total_score = max(0, min(100, (name_score + rule_bonus) + capped_graph - penalty))

    # --- Exact User Decision Gate ---
    # Auto-Confirmed: >= 80% OR >= 3 triangulated signals (with credible text >= 52), and NO conflict
    # Note: bare initials (e.g. "H. Jaspersz" vs "Hendrick Jaspersz") require >= 3 triangulated signals to auto-merge
    if (
        (total_score >= 80 or triang_auto_eligible)
        and not has_conflict
        and not (is_bare_initial_mismatch and triangulation_count < 3)
    ):
        tier = "auto_confirmed"
        status = "auto_merged"
    elif (55 <= total_score < 80) or (has_conflict and total_score >= 55):
        tier = "needs_review"
        status = "pending_review"
    else:
        tier = "separate"
        status = "kept_separate"

    canonical_name = _pick_canonical_display(a, b)
    n1, n2 = (a.raw_name, b.raw_name) if a.raw_name < b.raw_name else (b.raw_name, a.raw_name)
    m1, m2 = (a.mentions, b.mentions) if a.raw_name < b.raw_name else (b.mentions, a.mentions)

    return {
        "pair_key": f"{etype}::{n1}||{n2}",
        "entity_type": etype,
        "name_a": n1,
        "name_b": n2,
        "canonical_name": canonical_name,
        "mentions_a": m1,
        "mentions_b": m2,
        "name_score": int(name_score),
        "rule_bonus": int(rule_bonus),
        "graph_score": int(capped_graph),
        "penalty": int(penalty),
        "total_score": int(total_score),
        "triangulation_count": int(triangulation_count),
        "has_conflict": 1 if has_conflict else 0,
        "tier": tier,
        "status": status,
        "rules": list(dict.fromkeys(rules_fired)),
        "evidence": evidence,
    }


# ---------------------------------------------------------------------------
# SQLite Storage & Union-Find Canonical Alias Cluster Builder
# ---------------------------------------------------------------------------
def _er_db_path(base_dir: Path = BASE_DIR) -> Path:
    return Path(base_dir) / ER_DB_FILENAME


def _init_er_schema(conn: sqlite3.Connection, create_pair_index=True):
    conn.executescript(
        """
        CREATE TABLE IF NOT EXISTS er_runs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            created_at TEXT NOT NULL,
            duration_sec REAL NOT NULL,
            stats_json TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS er_decisions (
            pair_key TEXT PRIMARY KEY,
            entity_type TEXT NOT NULL,
            name_a TEXT NOT NULL,
            name_b TEXT NOT NULL,
            decision TEXT NOT NULL,
            note TEXT DEFAULT '',
            updated_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS er_pairs (
            pair_id INTEGER PRIMARY KEY AUTOINCREMENT,
            pair_key TEXT UNIQUE NOT NULL,
            entity_type TEXT NOT NULL,
            name_a TEXT NOT NULL,
            name_b TEXT NOT NULL,
            canonical_name TEXT NOT NULL,
            mentions_a INTEGER DEFAULT 0,
            mentions_b INTEGER DEFAULT 0,
            name_score INTEGER DEFAULT 0,
            rule_bonus INTEGER DEFAULT 0,
            graph_score INTEGER DEFAULT 0,
            penalty INTEGER DEFAULT 0,
            total_score INTEGER DEFAULT 0,
            triangulation_count INTEGER DEFAULT 0,
            has_conflict INTEGER DEFAULT 0,
            tier TEXT NOT NULL,
            status TEXT NOT NULL,
            rules_json TEXT DEFAULT '[]',
            evidence_json TEXT DEFAULT '[]',
            updated_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS er_entity_deeds (
            entity_type TEXT NOT NULL,
            raw_name TEXT NOT NULL,
            deeds_json TEXT NOT NULL,
            PRIMARY KEY (entity_type, raw_name)
        );
        CREATE TABLE IF NOT EXISTS er_aliases (
            entity_type TEXT NOT NULL,
            raw_name TEXT NOT NULL,
            canonical_name TEXT NOT NULL,
            confidence INTEGER DEFAULT 100,
            source TEXT NOT NULL,
            updated_at TEXT NOT NULL,
            PRIMARY KEY (entity_type, raw_name)
        );
        """
    )
    if create_pair_index:
        conn.execute(
            "CREATE INDEX IF NOT EXISTS idx_er_pairs_filter ON er_pairs(status, tier, entity_type, total_score DESC)"
        )


def rebuild_aliases(conn: sqlite3.Connection):
    """Build transitive canonical clusters via Union-Find across auto_merged & human-approved pairs."""
    now = datetime.datetime.now().isoformat(timespec="seconds")
    rows = conn.execute(
        """
        SELECT entity_type, name_a, name_b, canonical_name, mentions_a, mentions_b, total_score, status
        FROM er_pairs
        WHERE status IN ('auto_merged', 'approved')
        ORDER BY total_score DESC, pair_id ASC
        """
    ).fetchall()

    # Connected components per entity type
    by_type = collections.defaultdict(list)
    for r in rows:
        by_type[r[0]].append(r)

    alias_rows = []
    cluster_counts = {}
    for etype, items in by_type.items():
        parent = {}
        mentions = {}
        max_conf = {}
        src_map = {}

        def find(x):
            while parent[x] != x:
                parent[x] = parent[parent[x]]
                x = parent[x]
            return x

        def union(a, b):
            ra, rb = find(a), find(b)
            if ra != rb:
                parent[rb] = ra

        for _, na, nb, _, ma, mb, sc, st in items:
            if na not in parent:
                parent[na] = na
            if nb not in parent:
                parent[nb] = nb
            mentions[na] = max(mentions.get(na, 0), int(ma or 0))
            mentions[nb] = max(mentions.get(nb, 0), int(mb or 0))
            max_conf[na] = max(max_conf.get(na, 0), int(sc or 0))
            max_conf[nb] = max(max_conf.get(nb, 0), int(sc or 0))
            src_map[na] = st if st == "approved" else src_map.get(na, st)
            src_map[nb] = st if st == "approved" else src_map.get(nb, st)
            union(na, nb)

        groups = collections.defaultdict(list)
        for node in parent:
            groups[find(node)].append(node)

        def _disp_rank(s):
            low = s.lower()
            pen = 0
            if low.startswith(("te ", "tot ", "van ", "op ", "in ", "de rede ", "schipper ")):
                pen -= 100
            if low.startswith(("'t ", "d'", "dde ")):
                pen -= 20
            if s and s[0].isupper():
                pen += 10
            return (pen, mentions.get(s, 0), -len(s), s)

        merged_variants = 0
        for root_node, members in groups.items():
            best = max(members, key=_disp_rank)
            for raw in members:
                if raw != best:
                    alias_rows.append((etype, raw, best, max_conf.get(raw, 80), src_map.get(raw, "auto_merged"), now))
                    merged_variants += 1
        cluster_counts[etype] = {"clusters": len(groups), "aliases_mapped": merged_variants}

    conn.execute("DELETE FROM er_aliases")
    if alias_rows:
        conn.executemany(
            """
            INSERT INTO er_aliases(entity_type, raw_name, canonical_name, confidence, source, updated_at)
            VALUES(?,?,?,?,?,?)
            """,
            alias_rows,
        )
    conn.commit()
    return cluster_counts


def run_entity_resolution(base_dir: Path = BASE_DIR):
    t0 = time.time()
    base = Path(base_dir)
    print(f"=== Probabilistic Name Matching & Graph Triangulation ({base}) ===")
    profiles, deed_info, cmd_pairs = extract_entity_profiles(base)
    print(
        "  Extracted clean entity profiles: "
        + ", ".join(f"{t}={len(profiles[t]):,}" for t in ENTITY_TYPES)
    )

    er_db = _er_db_path(base)
    tmp_db = base / (ER_DB_FILENAME + ".tmp")

    # Preserve human decisions & prior runs from existing DB (if present) before fresh atomic build
    saved_decisions = {}
    decision_rows = []
    if er_db.exists():
        old_conn = sqlite3.connect(f"file:{er_db}?mode=ro", uri=True, timeout=60)
        try:
            decision_rows = old_conn.execute(
                "SELECT pair_key, entity_type, name_a, name_b, decision, note, updated_at FROM er_decisions"
            ).fetchall()
            saved_decisions = {r[0]: r[4] for r in decision_rows}
        except Exception:
            decision_rows = []
            saved_decisions = {}
        finally:
            old_conn.close()

    for suffix in ("", "-wal", "-shm"):
        cand_tmp = Path(str(tmp_db) + suffix)
        if cand_tmp.exists():
            try:
                cand_tmp.unlink()
            except Exception:
                pass

    now = datetime.datetime.now().isoformat(timespec="seconds")
    kept_pairs = []
    kept_entity_keys = set()
    tier_counts = collections.Counter()
    status_counts = collections.Counter()
    by_type_stats = {
        t: {"entities": len(profiles[t]), "auto_confirmed": 0, "needs_review": 0, "separate": 0, "approved": 0, "rejected": 0}
        for t in ENTITY_TYPES
    }

    for etype in ENTITY_TYPES:
        cands = _generate_candidate_pairs(profiles[etype], etype)
        near_misses = []
        for a, b in cands:
            res = score_candidate_pair(a, b)
            if not res:
                continue
            pk = res["pair_key"]
            if pk in saved_decisions:
                dec = saved_decisions[pk]
                if dec in ("approved", "rejected"):
                    res["status"] = dec
            if res["tier"] in ("auto_confirmed", "needs_review") or res["status"] in ("approved", "rejected"):
                kept_pairs.append(res)
                kept_entity_keys.add((etype, res["name_a"]))
                kept_entity_keys.add((etype, res["name_b"]))
            else:
                if res["total_score"] >= 45:
                    near_misses.append(res)

            tier_counts[res["tier"]] += 1
            status_counts[res["status"]] += 1
            by_type_stats[etype][res["tier"]] += 1
            if res["status"] == "approved":
                by_type_stats[etype]["approved"] += 1
            elif res["status"] == "rejected":
                by_type_stats[etype]["rejected"] += 1

        near_misses.sort(key=lambda r: -r["total_score"])
        for nm_row in near_misses[:120]:
            kept_pairs.append(nm_row)
            kept_entity_keys.add((etype, nm_row["name_a"]))
            kept_entity_keys.add((etype, nm_row["name_b"]))
        print(
            f"  {etype:8s}: candidates={len(cands):,} | auto_confirmed={by_type_stats[etype]['auto_confirmed']:,} "
            f"| needs_review={by_type_stats[etype]['needs_review']:,} | separate={by_type_stats[etype]['separate']:,}"
        )

    conn = sqlite3.connect(str(tmp_db), timeout=60)
    conn.execute("PRAGMA journal_mode=OFF")
    conn.execute("PRAGMA synchronous=OFF")
    conn.execute("PRAGMA temp_store=MEMORY")
    _init_er_schema(conn, create_pair_index=False)

    if decision_rows:
        conn.executemany(
            "INSERT INTO er_decisions(pair_key, entity_type, name_a, name_b, decision, note, updated_at) VALUES (?,?,?,?,?,?,?)",
            decision_rows,
        )

    conn.executemany(
        """
        INSERT INTO er_pairs (
            pair_key, entity_type, name_a, name_b, canonical_name,
            mentions_a, mentions_b, name_score, rule_bonus, graph_score, penalty,
            total_score, triangulation_count, has_conflict, tier, status,
            rules_json, evidence_json, updated_at
        ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
        """,
        [
            (
                r["pair_key"], r["entity_type"], r["name_a"], r["name_b"], r["canonical_name"],
                r["mentions_a"], r["mentions_b"], r["name_score"], r["rule_bonus"], r["graph_score"], r["penalty"],
                r["total_score"], r["triangulation_count"], r["has_conflict"], r["tier"], r["status"],
                json.dumps(r["rules"], ensure_ascii=False),
                json.dumps(r["evidence"], ensure_ascii=False),
                now,
            )
            for r in kept_pairs
        ],
    )

    deed_rows = []
    for etype, raw_nm in kept_entity_keys:
        prof = profiles[etype].get(raw_nm)
        if prof and prof.sample_deeds:
            deed_rows.append((etype, raw_nm, json.dumps(prof.sample_deeds, ensure_ascii=False)))
    if deed_rows:
        conn.executemany(
            "INSERT INTO er_entity_deeds(entity_type, raw_name, deeds_json) VALUES (?,?,?)",
            deed_rows,
        )

    conn.execute("CREATE INDEX IF NOT EXISTS idx_er_pairs_filter ON er_pairs(status, tier, entity_type, total_score DESC)")
    cluster_counts = rebuild_aliases(conn)
    dur = round(time.time() - t0, 2)

    alias_total = conn.execute("SELECT COUNT(*) FROM er_aliases").fetchone()[0]
    run_stats = {
        "created_at": now,
        "duration_sec": dur,
        "total_entities": sum(len(profiles[t]) for t in ENTITY_TYPES),
        "auto_confirmed": int(tier_counts["auto_confirmed"]),
        "needs_review": int(tier_counts["needs_review"]),
        "separate": int(tier_counts["separate"]),
        "approved": int(status_counts["approved"]),
        "rejected": int(status_counts["rejected"]),
        "aliases_mapped": int(alias_total),
        "by_type": by_type_stats,
        "clusters": cluster_counts,
    }
    conn.execute(
        "INSERT INTO er_runs(created_at, duration_sec, stats_json) VALUES (?,?,?)",
        (now, dur, json.dumps(run_stats, ensure_ascii=False)),
    )
    conn.commit()
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute("PRAGMA synchronous=NORMAL")
    conn.close()

    for suffix in ("-wal", "-shm"):
        old_aux = Path(str(er_db) + suffix)
        if old_aux.exists():
            try:
                old_aux.unlink()
            except Exception:
                pass
    os.replace(tmp_db, er_db)
    print(f"Completed in {dur:.2f}s -> {alias_total:,} active aliases saved in {er_db.name} ({er_db.stat().st_size / 1048576:.2f} MB)")
    return run_stats


# ---------------------------------------------------------------------------
# Fast Read / Review API Helpers (Used by app.py REST endpoints)
# ---------------------------------------------------------------------------
def _open_er_conn(base_dir: Path = BASE_DIR, read_only=False):
    dbp = _er_db_path(base_dir)
    if not dbp.exists():
        return None
    if read_only:
        c = sqlite3.connect(f"file:{dbp}?mode=ro", uri=True, timeout=30)
    else:
        c = sqlite3.connect(str(dbp), timeout=30)
    c.row_factory = sqlite3.Row
    return c


def get_er_summary(base_dir: Path = BASE_DIR):
    c = _open_er_conn(base_dir, read_only=True)
    if c is None:
        return {"available": False, "error": "entity_resolution.sqlite not built yet."}
    try:
        row = c.execute("SELECT created_at, duration_sec, stats_json FROM er_runs ORDER BY id DESC LIMIT 1").fetchone()
        base_stats = json.loads(row["stats_json"]) if row else {}

        live_counts = collections.Counter()
        by_type = {t: {"auto_merged": 0, "pending_review": 0, "approved": 0, "rejected": 0, "kept_separate": 0} for t in ENTITY_TYPES}
        for r in c.execute("SELECT entity_type, status, COUNT(*) AS n FROM er_pairs GROUP BY entity_type, status"):
            live_counts[r["status"]] += r["n"]
            if r["entity_type"] in by_type:
                by_type[r["entity_type"]][r["status"]] = r["n"]

        aliases_by_type = {t: 0 for t in ENTITY_TYPES}
        for r in c.execute("SELECT entity_type, COUNT(*) AS n FROM er_aliases GROUP BY entity_type"):
            aliases_by_type[r["entity_type"]] = r["n"]

        total_actionable = live_counts["auto_merged"] + live_counts["pending_review"] + live_counts["approved"] + live_counts["rejected"]
        auto_pct = round(100.0 * (live_counts["auto_merged"] + live_counts["approved"]) / max(1, total_actionable), 1)

        return {
            "available": True,
            "created_at": base_stats.get("created_at", ""),
            "duration_sec": base_stats.get("duration_sec", 0),
            "total_entities": base_stats.get("total_entities", 0),
            "auto_merged": live_counts["auto_merged"],
            "pending_review": live_counts["pending_review"],
            "approved": live_counts["approved"],
            "rejected": live_counts["rejected"],
            "kept_separate_stored": live_counts["kept_separate"],
            "separate_evaluated": base_stats.get("separate", live_counts["kept_separate"]),
            "auto_pct": auto_pct,
            "aliases_total": sum(aliases_by_type.values()),
            "aliases_by_type": aliases_by_type,
            "by_type": by_type,
            "run_by_type": base_stats.get("by_type", {}),
        }
    finally:
        c.close()


def query_er_pairs(
    base_dir: Path = BASE_DIR,
    entity_type="all",
    bucket="needs_review",
    q="",
    min_score=0,
    limit=80,
    offset=0,
):
    c = _open_er_conn(base_dir, read_only=True)
    if c is None:
        return {"available": False, "rows": [], "total": 0}
    try:
        where = ["1=1"]
        args = []
        if entity_type and entity_type != "all":
            where.append("entity_type=?")
            args.append(entity_type)

        if bucket == "needs_review":
            where.append("status='pending_review'")
        elif bucket == "auto_confirmed":
            where.append("status='auto_merged'")
        elif bucket == "approved":
            where.append("status='approved'")
        elif bucket == "rejected":
            where.append("status='rejected'")
        elif bucket == "separate":
            where.append("status='kept_separate'")
        elif bucket == "all_merged":
            where.append("status IN ('auto_merged', 'approved')")

        if int(min_score or 0) > 0:
            where.append("total_score >= ?")
            args.append(int(min_score))

        q_clean = str(q or "").strip()
        if q_clean:
            where.append("(name_a LIKE ? OR name_b LIKE ? OR canonical_name LIKE ? OR rules_json LIKE ? OR evidence_json LIKE ?)")
            pat = f"%{q_clean}%"
            args.extend([pat, pat, pat, pat, pat])

        wsql = " AND ".join(where)
        total = c.execute(f"SELECT COUNT(*) FROM er_pairs WHERE {wsql}", args).fetchone()[0]
        lim = max(1, min(200, int(limit or 80)))
        off = max(0, int(offset or 0))
        rows = c.execute(
            f"""
            SELECT pair_id, pair_key, entity_type, name_a, name_b, canonical_name,
                   mentions_a, mentions_b, name_score, rule_bonus, graph_score, penalty,
                   total_score, triangulation_count, has_conflict, tier, status,
                   rules_json, evidence_json
            FROM er_pairs
            WHERE {wsql}
            ORDER BY total_score DESC, (mentions_a + mentions_b) DESC, pair_id ASC
            LIMIT ? OFFSET ?
            """,
            args + [lim, off],
        ).fetchall()

        out_rows = []
        for r in rows:
            out_rows.append({
                "pair_id": r["pair_id"],
                "pair_key": r["pair_key"],
                "entity_type": r["entity_type"],
                "name_a": r["name_a"],
                "name_b": r["name_b"],
                "canonical_name": r["canonical_name"],
                "mentions_a": r["mentions_a"],
                "mentions_b": r["mentions_b"],
                "name_score": r["name_score"],
                "rule_bonus": r["rule_bonus"],
                "graph_score": r["graph_score"],
                "penalty": r["penalty"],
                "total_score": r["total_score"],
                "triangulation_count": r["triangulation_count"],
                "has_conflict": bool(r["has_conflict"]),
                "tier": r["tier"],
                "status": r["status"],
                "rules": json.loads(r["rules_json"] or "[]"),
                "evidence": json.loads(r["evidence_json"] or "[]"),
            })
        return {"available": True, "total": total, "rows": out_rows, "limit": lim, "offset": off}
    finally:
        c.close()


def get_er_pair_detail(pair_id: int, base_dir: Path = BASE_DIR):
    c = _open_er_conn(base_dir, read_only=True)
    if c is None:
        return None
    try:
        r = c.execute("SELECT * FROM er_pairs WHERE pair_id=?", (int(pair_id),)).fetchone()
        if not r:
            return None
        da = c.execute(
            "SELECT deeds_json FROM er_entity_deeds WHERE entity_type=? AND raw_name=?",
            (r["entity_type"], r["name_a"]),
        ).fetchone()
        db = c.execute(
            "SELECT deeds_json FROM er_entity_deeds WHERE entity_type=? AND raw_name=?",
            (r["entity_type"], r["name_b"]),
        ).fetchone()
        return {
            "pair_id": r["pair_id"],
            "pair_key": r["pair_key"],
            "entity_type": r["entity_type"],
            "name_a": r["name_a"],
            "name_b": r["name_b"],
            "canonical_name": r["canonical_name"],
            "mentions_a": r["mentions_a"],
            "mentions_b": r["mentions_b"],
            "name_score": r["name_score"],
            "rule_bonus": r["rule_bonus"],
            "graph_score": r["graph_score"],
            "penalty": r["penalty"],
            "total_score": r["total_score"],
            "triangulation_count": r["triangulation_count"],
            "has_conflict": bool(r["has_conflict"]),
            "tier": r["tier"],
            "status": r["status"],
            "rules": json.loads(r["rules_json"] or "[]"),
            "evidence": json.loads(r["evidence_json"] or "[]"),
            "deeds_a": json.loads(da["deeds_json"] if da else "[]"),
            "deeds_b": json.loads(db["deeds_json"] if db else "[]"),
        }
    finally:
        c.close()


def set_er_decision(pair_id: int, decision: str, note: str = "", base_dir: Path = BASE_DIR):
    dec = str(decision or "").strip().lower()
    if dec not in ("approved", "rejected", "reset"):
        raise ValueError("Decision must be 'approved', 'rejected', or 'reset'.")
    c = _open_er_conn(base_dir, read_only=False)
    if c is None:
        raise RuntimeError("entity_resolution.sqlite not found.")
    try:
        r = c.execute("SELECT * FROM er_pairs WHERE pair_id=?", (int(pair_id),)).fetchone()
        if not r:
            raise ValueError("Candidate pair not found.")
        now = datetime.datetime.now().isoformat(timespec="seconds")
        pk = r["pair_key"]
        if dec == "reset":
            c.execute("DELETE FROM er_decisions WHERE pair_key=?", (pk,))
            new_status = (
                "auto_merged" if r["tier"] == "auto_confirmed"
                else ("pending_review" if r["tier"] == "needs_review" else "kept_separate")
            )
        else:
            c.execute(
                """
                INSERT INTO er_decisions(pair_key, entity_type, name_a, name_b, decision, note, updated_at)
                VALUES (?,?,?,?,?,?,?)
                ON CONFLICT(pair_key) DO UPDATE SET decision=excluded.decision, note=excluded.note, updated_at=excluded.updated_at
                """,
                (pk, r["entity_type"], r["name_a"], r["name_b"], dec, clean_str(note), now),
            )
            new_status = dec

        c.execute("UPDATE er_pairs SET status=?, updated_at=? WHERE pair_id=?", (new_status, now, int(pair_id)))
        clusters = rebuild_aliases(c)
        c.commit()
        return {"ok": True, "pair_id": int(pair_id), "status": new_status, "clusters": clusters}
    finally:
        c.close()


def load_active_alias_map(base_dir: Path = BASE_DIR):
    """Return {(entity_type, raw_name): canonical_name} for Kùzu ingestion."""
    c = _open_er_conn(base_dir, read_only=True)
    if c is None:
        return {}
    try:
        return {
            (r["entity_type"], r["raw_name"]): r["canonical_name"]
            for r in c.execute("SELECT entity_type, raw_name, canonical_name FROM er_aliases").fetchall()
        }
    finally:
        c.close()


if __name__ == "__main__":
    if "--summary" in sys.argv:
        print(json.dumps(get_er_summary(BASE_DIR), indent=2, ensure_ascii=False))
    else:
        run_entity_resolution(BASE_DIR)
