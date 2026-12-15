"""Shared helpers for the cross-notary tools (entity_resolution.py, ingest_kuzu_graph.py, query_graph.py).

1. discover_projects(): every notary project under projecten/, instead of a fixed list.
2. Appie's canonical names (Akteherkenning v29.712+, Patch > "Canonieke namen en rollabels berekenen"):
   per-mention canonical person and skipper names from each project's own name-linking results.

Within one notary, Appie's canonical name says which mentions are the same person. The cross-notary
matching in entity_resolution.py then only has to link those canonical names across notaries.
"""
import json
import re
import sqlite3
from pathlib import Path

FINAL_NAME = "Canonieke_naam_inclusief_zeldzame_naamvormen"
RELIABILITY = "Naamkoppeling_betrouwbaarheid"
# Links Appie rates as low reliability keep their own spelling rather than the canonical name.
UNRELIABLE = {"laag"}
SKIPPER_LINKED = {"gekoppeld"}
_SKIP_FOLDER = re.compile(r"(backup|_oud|old|kopie|copy)", re.I)


def discover_projects(base_dir):
    """[(notary_no, notary_name, folder, db_path)] for every projecten/<folder>/project.db.

    The notary number and name come from project.json (falling back to the folder name, e.g. 55_frans_bruijningh).
    If two folders hold the same notary (e.g. 119_vincent_swanenburgh and 119_vincent_swanenburghsplit),
    the one with the most deeds is used (the most recently changed one if they hold the same number)."""
    root = Path(base_dir) / "projecten"
    found = {}
    if not root.is_dir():
        return []
    for folder in sorted(p for p in root.iterdir() if p.is_dir()):
        db = folder / "project.db"
        if not db.is_file() or _SKIP_FOLDER.search(folder.name):
            continue
        no, name = None, None
        pj = folder / "project.json"
        if pj.is_file():
            try:
                meta = json.loads(pj.read_text(encoding="utf-8"))
                no, name = str(meta.get("notary_no") or "").strip() or None, (meta.get("notary_name") or "").strip() or None
            except Exception:
                pass
        if not no:
            m = re.match(r"(\d+)_?(.*)", folder.name)
            if not m:
                continue
            no = m.group(1)
            name = name or m.group(2).replace("_", " ").title()
        name = name or folder.name
        rank = (_deed_count(db), db.stat().st_mtime)
        if no not in found or rank > found[no][4]:
            found[no] = (no, name, folder.name, str(db), rank)
    return [v[:4] for v in sorted(found.values(), key=lambda v: (int(v[0]) if v[0].isdigit() else 10**9, v[0]))]


def _deed_count(db):
    """Deeds in a project database (0 if it cannot be read). A newer but empty copy of a notary must never
    replace the real one: the folder with the most deeds wins, the newest only breaks a tie."""
    try:
        con = sqlite3.connect(Path(db).resolve().as_uri() + "?mode=ro", uri=True, timeout=5)
        try:
            return con.execute("SELECT count(*) FROM deeds").fetchone()[0]
        finally:
            con.close()
    except Exception:
        return 0


def _tables(cur):
    return {r[0] for r in cur.execute("SELECT name FROM sqlite_master WHERE type='table'")}


def _clean(s):
    return re.sub(r"\s+", " ", str(s or "")).strip()


def appie_person_names(cur):
    """{(inv, deed, person_no): (canonical_name, original_spelling, reliability)} or {} if not computed.

    A row is only used when its stored original spelling still equals the mention's spelling
    (the same check Akteherkenning itself does, because person numbers are reused after re-splitting)."""
    if "person_name_results" not in _tables(cur):
        return {}
    cols = {r[1] for r in cur.execute("PRAGMA table_info(person_name_results)")}
    if FINAL_NAME not in cols:
        return {}
    rel = f', "{RELIABILITY}"' if RELIABILITY in cols else ", NULL"
    out = {}
    for inv, dno, pno, orig, canon, reliab in cur.execute(
        f"""SELECT Inventarisnummer, Aktenummer, Persoonsnummer,
                   coalesce(nullif(Historische_naam_origineel,''), Historische_naam), "{FINAL_NAME}"{rel}
            FROM person_name_results"""):
        canon = _clean(canon)
        if canon:
            out[(str(inv), str(dno), str(pno))] = (canon, _clean(orig).lower(), _clean(reliab).lower())
    return out


def canonical_person(appie, inv, deed_no, person_no, raw_name):
    """Appie's canonical name for one person mention, or None (no result, spelling changed, or low reliability)."""
    hit = appie.get((str(inv), str(deed_no), str(person_no)))
    if not hit:
        return None
    canon, orig, reliab = hit
    if orig != _clean(raw_name).lower() or reliab in UNRELIABLE:
        return None
    return canon


def appie_skipper_names(cur):
    """{(inv, deed, skipper_no): canonical_name} for skippers Appie linked to a canonical person name."""
    if "skipper_name_links" not in _tables(cur):
        return {}
    out = {}
    for inv, dno, sno, canon, status in cur.execute(
            "SELECT inventory_id, deed_no, skipper_no, canonical_name, status FROM skipper_name_links"):
        canon = _clean(canon)
        if canon and _clean(status).lower() in SKIPPER_LINKED:
            out[(str(inv), str(dno), str(sno))] = canon
    return out


DEED_NUMBER_OFFSET = 1000000000


def deed_id_resolver(cur):
    """Function (inventory_id, deed_no) -> graph deed id 'AMS_5075_<inv>_<deed_no>', or None.

    AI rows of a deed that was split with Akteherkenning's scissors can carry a temporary number
    -1000000000 - deed_uid; they belong to the deed with that deed_uid (same rule as Akteherkenning)."""
    cols = {r[1] for r in cur.execute("PRAGMA table_info(deeds)")}
    uid = ", deed_uid" if "deed_uid" in cols else ", NULL"
    ids = {}
    for inv, dno, du in cur.execute(f"SELECT inventory_id, deed_no{uid} FROM deeds"):
        did = f"AMS_5075_{inv}_{dno}"
        ids[(str(inv), str(dno))] = did
        if du not in (None, ""):
            try:
                ids.setdefault((str(inv), str(-DEED_NUMBER_OFFSET - int(du))), did)
            except (TypeError, ValueError):
                pass
    return lambda inv, dno: ids.get((str(inv), str(dno)))
