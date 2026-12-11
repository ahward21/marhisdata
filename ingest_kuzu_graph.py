import os
import sys
import csv
import re
import time
import shutil
import sqlite3
import kuzu
from pathlib import Path

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE_DIR)
from projects import discover_projects, appie_person_names, canonical_person, appie_skipper_names, deed_id_resolver
GRAPH_DB_FILE = os.path.join(BASE_DIR, "maritime_knowledge_graph.kuzu")
TEMP_CSV_DIR = os.path.join(BASE_DIR, "graph_staging_csv")

# Every notary project in projecten/ (see projects.py); a notary in two folders uses the newest database.
dbs = [(no, name, path) for no, name, _folder, path in discover_projects(BASE_DIR)]
# Set MARHIS_IGNORE_APPIE_CANONICAL=1 to build the graph from raw spellings only.
USE_APPIE_CANONICAL = os.environ.get("MARHIS_IGNORE_APPIE_CANONICAL", "") != "1"

WRECK_TERMS = ['verongeluck', 'verongeluk', 'gestrand', 'stranding', 'vermist', 'vergaan', 'vergaen', 'gesoncken', 'gesonken', 'schipbreuck', 'schipbreuk']

def clean_str(s):
    if not s: return ""
    return str(s).replace("\n", " ").replace("\r", " ").replace('"', "'").strip()

def _load_er_aliases():
    """Load confirmed & human-approved canonical aliases from entity_resolution.sqlite."""
    er_db = os.path.join(BASE_DIR, "entity_resolution.sqlite")
    if not os.path.exists(er_db):
        return {}
    try:
        c = sqlite3.connect(f"file:{er_db}?mode=ro", uri=True)
        rows = c.execute("SELECT entity_type, raw_name, canonical_name FROM er_aliases").fetchall()
        c.close()
        return {(r[0], r[1]): r[2] for r in rows}
    except Exception as e:
        print(f"  Warning loading ER aliases: {e}")
        return {}

def extract_year(date_str, fallback_year):
    if date_str:
        m = re.search(r'(\d{4})', str(date_str))
        if m: return int(m.group(1))
    try:
        return int(fallback_year) if fallback_year else 0
    except:
        return 0

def run_ingestion():
    t0 = time.time()
    print("=== Maritime Knowledge Graph Ingestion (Kùzu) ===")
    
    # Clean old graph files
    for ext in ["", ".wal", ".lock"]:
        f = GRAPH_DB_FILE + ext
        if os.path.exists(f):
            try:
                os.remove(f)
            except Exception as e:
                print(f"  Warning removing {f}: {e}")

    # Remove legacy directory if present
    legacy_dir = os.path.join(BASE_DIR, "maritime_knowledge_graph")
    if os.path.isdir(legacy_dir):
        try:
            shutil.rmtree(legacy_dir)
        except Exception:
            pass

    os.makedirs(TEMP_CSV_DIR, exist_ok=True)
    
    # Load non-destructive canonical aliases if entity_resolution.sqlite exists
    alias_map = _load_er_aliases()
    aliases_applied = 0

    def canon(etype, raw_val):
        nonlocal aliases_applied
        mapped = alias_map.get((etype, raw_val))
        if mapped and mapped != raw_val:
            aliases_applied += 1
            return mapped
        return raw_val

    if alias_map:
        print(f"  Loaded {len(alias_map):,} canonical name aliases from entity_resolution.sqlite")

    # In-memory entity deduplication sets
    notaries = set()
    deeds = {}
    ships = {}
    skippers = {}
    persons = {}
    locations = set()
    cargos = set()
    
    # Relationships
    rel_recorded_by = [] # deed_id, notary_no
    rel_mentions_ship = [] # deed_id, ship_name, raw_name
    rel_mentions_skipper = [] # deed_id, skipper_name, raw_name
    seen_deed_ship = set()
    seen_deed_skipper = set()
    rel_commanded = set() # skipper_name, ship_name
    rel_mentions_person = [] # deed_id, person_name, role
    seen_deed_person = set()
    rel_involves_location = set() # deed_id, location_name
    rel_carried_cargo = set() # deed_id, cargo_name

    appie_used = 0
    for not_no, not_name, db_path in dbs:
        print(f"\nProcessing Notary {not_no}: {not_name}...")
        notaries.add((not_no, not_name))
        if not os.path.exists(db_path):
            print(f"  Warning: {db_path} not found")
            continue
            
        conn = sqlite3.connect(Path(db_path).resolve().as_uri() + "?mode=ro", uri=True)
        cur = conn.cursor()
        # Appie's per-notary canonical names (person and skipper mentions), if this project has them
        appie_p = appie_person_names(cur) if USE_APPIE_CANONICAL else {}
        appie_s = appie_skipper_names(cur) if USE_APPIE_CANONICAL else {}
        if appie_p:
            print(f"  Using Appie's canonical names: {len(appie_p):,} person mentions, {len(appie_s):,} skippers")
        resolve_deed = deed_id_resolver(cur)  # also finds deeds split with the scissors (temporary deed numbers)
        orphans = 0
        
        # Check available tables
        cur.execute("SELECT name FROM sqlite_master WHERE type='table';")
        tables = set([r[0] for r in cur.fetchall()])
        
        # 1. Ingest Deeds
        cur.execute("SELECT inventory_id, deed_no, work_date, source_year, first_text, search_text FROM deeds")
        deed_rows = cur.fetchall()
        print(f"  Ingesting {len(deed_rows)} deeds...")
        
        ai_analysis_map = {}
        if 'deed_ai_analysis' in tables:
            cur.execute("SELECT inventory_id, deed_no, samenvatting, ai_wrak FROM deed_ai_analysis")
            for r in cur.fetchall():
                did_ai = resolve_deed(r[0], r[1])
                if did_ai:
                    ai_analysis_map[did_ai] = (r[2], r[3])
                
        for inv_id, d_no, w_date, s_year, first_txt, s_txt in deed_rows:
            inv_str = str(inv_id)
            dno_str = str(d_no)
            deed_id = f"AMS_5075_{inv_str}_{dno_str}"
            year = extract_year(w_date, s_year)
            
            summary = ""
            is_wreck = False
            
            if deed_id in ai_analysis_map:
                summ, ai_w = ai_analysis_map[deed_id]
                summary = summ or ""
                is_wreck = (str(ai_w).upper() == 'Y')
            
            # Wreck keyword check if not already marked
            if not is_wreck:
                txt_check = (str(first_txt or '') + ' ' + str(s_txt or '')).lower()
                for term in WRECK_TERMS:
                    if term in txt_check:
                        is_wreck = True
                        break
                        
            deeds[deed_id] = (deed_id, not_no, inv_str, int(float(dno_str or 0)), clean_str(w_date), year, clean_str(summary)[:250], is_wreck, clean_str(first_txt)[:120])
            rel_recorded_by.append((deed_id, not_no))
            
            # Regex extraction for ships/skippers in deeds without AI tables
            if 'deed_ai_ships' not in tables and first_txt:
                raw_sk = None
                raw_sh = None
                # e.g. "schipper Jan Pietersz"
                sk_match = re.search(r'\bschipper\s+([A-Z][a-z]+(?:\s+[A-Z][a-z]+)*)', first_txt)
                if sk_match:
                    cand_sk = clean_str(sk_match.group(1))
                    if len(cand_sk) > 3 and len(cand_sk) < 40:
                        raw_sk = cand_sk
                        canon_sk = canon("Skipper", raw_sk)
                        skippers[canon_sk] = canon_sk
                        if (deed_id, canon_sk) not in seen_deed_skipper:
                            seen_deed_skipper.add((deed_id, canon_sk))
                            rel_mentions_skipper.append((deed_id, canon_sk, raw_sk))
                        raw_sk = canon_sk
                
                # e.g. "schip (genaamd) (de|het)? X"
                sh_match = re.search(r'\bschip\s+(?:genaamd\s+)?(?:de|het)?\s*([A-Z][a-z]+(?:\s+[A-Z][a-z]+)?)', first_txt)
                if sh_match:
                    cand_sh = clean_str(sh_match.group(1))
                    if len(cand_sh) > 2 and len(cand_sh) < 40 and cand_sh.lower() not in ['notaris', 'amsterdam', 'heer']:
                        raw_sh = cand_sh
                        canon_sh = canon("Ship", raw_sh)
                        ships[canon_sh] = canon_sh
                        if (deed_id, canon_sh) not in seen_deed_ship:
                            seen_deed_ship.add((deed_id, canon_sh))
                            rel_mentions_ship.append((deed_id, canon_sh, raw_sh))
                        raw_sh = canon_sh

                if raw_sk and raw_sh:
                    rel_commanded.add((raw_sk, raw_sh))

        # 2. Ingest AI Ships (if present)
        if 'deed_ai_ships' in tables:
            cur.execute("SELECT inventory_id, deed_no, scheepsnaam, moderne_scheepsnaam FROM deed_ai_ships WHERE scheepsnaam IS NOT NULL AND trim(scheepsnaam) != ''")
            for inv_id, d_no, s_raw, s_mod in cur.fetchall():
                deed_id = resolve_deed(inv_id, d_no)
                if deed_id is None:
                    orphans += 1
                    continue
                raw_label = clean_str(s_mod or s_raw)
                if raw_label and len(raw_label) > 1:
                    norm_name = canon("Ship", raw_label)
                    ships[norm_name] = norm_name
                    if (deed_id, norm_name) not in seen_deed_ship:
                        seen_deed_ship.add((deed_id, norm_name))
                        rel_mentions_ship.append((deed_id, norm_name, clean_str(s_raw)))

        # 3. Ingest AI Skippers (if present)
        if 'deed_ai_skippers' in tables:
            cur.execute("SELECT inventory_id, deed_no, skipper_no, naam, moderne_naam, scheepsnaam FROM deed_ai_skippers WHERE naam IS NOT NULL AND trim(naam) != ''")
            for inv_id, d_no, sk_no, sk_raw, sk_mod, sh_name in cur.fetchall():
                deed_id = resolve_deed(inv_id, d_no)
                if deed_id is None:
                    orphans += 1
                    continue
                raw_sk_label = clean_str(sk_mod or sk_raw)
                sk_canon = appie_s.get((str(inv_id), str(d_no), str(sk_no)))
                if sk_canon:
                    raw_sk_label = clean_str(sk_canon)
                    appie_used += 1
                if raw_sk_label and len(raw_sk_label) > 2:
                    norm_sk = canon("Skipper", raw_sk_label)
                    skippers[norm_sk] = norm_sk
                    if (deed_id, norm_sk) not in seen_deed_skipper:
                        seen_deed_skipper.add((deed_id, norm_sk))
                        rel_mentions_skipper.append((deed_id, norm_sk, clean_str(sk_raw)))
                    if sh_name and clean_str(sh_name):
                        norm_sh = canon("Ship", clean_str(sh_name))
                        ships[norm_sh] = norm_sh
                        rel_commanded.add((norm_sk, norm_sh))

        # 4. Ingest AI Persons (if present)
        if 'deed_ai_persons' in tables:
            cur.execute("SELECT inventory_id, deed_no, person_no, naam, rol, moderne_naam, moderne_rol FROM deed_ai_persons WHERE naam IS NOT NULL AND trim(naam) != ''")
            for inv_id, d_no, p_no, p_raw, p_role, p_mod, p_mod_role in cur.fetchall():
                deed_id = resolve_deed(inv_id, d_no)
                if deed_id is None:
                    orphans += 1
                    continue
                raw_p_label = clean_str(p_mod or p_raw)
                p_canon = canonical_person(appie_p, inv_id, d_no, p_no, p_raw) if appie_p else None
                if p_canon:
                    raw_p_label = clean_str(p_canon)
                    appie_used += 1
                role = clean_str(p_mod_role or p_role or "Partij")
                if raw_p_label and len(raw_p_label) > 2 and len(raw_p_label) < 60:
                    norm_p = canon("Person", raw_p_label)
                    persons[norm_p] = (norm_p, role)
                    if (deed_id, norm_p) not in seen_deed_person:
                        seen_deed_person.add((deed_id, norm_p))
                        rel_mentions_person.append((deed_id, norm_p, role, clean_str(p_raw)))

        # 5. Ingest AI Locations (if present)
        if 'deed_ai_locations' in tables:
            cur.execute("SELECT inventory_id, deed_no, naam, moderne_naam FROM deed_ai_locations WHERE naam IS NOT NULL AND trim(naam) != ''")
            for inv_id, d_no, loc_raw, loc_mod in cur.fetchall():
                deed_id = resolve_deed(inv_id, d_no)
                if deed_id is None:
                    orphans += 1
                    continue
                raw_loc_label = clean_str(loc_mod or loc_raw)
                if raw_loc_label and len(raw_loc_label) > 1 and len(raw_loc_label) < 50:
                    norm_loc = canon("Location", raw_loc_label)
                    locations.add(norm_loc)
                    rel_involves_location.add((deed_id, norm_loc))

        # 6. Ingest AI Goods / Cargo (if present)
        if 'deed_ai_goods' in tables:
            cur.execute("SELECT inventory_id, deed_no, naam, moderne_naam FROM deed_ai_goods WHERE naam IS NOT NULL AND trim(naam) != ''")
            for inv_id, d_no, g_raw, g_mod in cur.fetchall():
                deed_id = resolve_deed(inv_id, d_no)
                if deed_id is None:
                    orphans += 1
                    continue
                norm_g = clean_str(g_mod or g_raw)
                if norm_g and len(norm_g) > 1 and len(norm_g) < 50:
                    cargos.add(norm_g)
                    rel_carried_cargo.add((deed_id, norm_g))

        if orphans:
            print(f"  Skipped {orphans:,} AI rows whose deed no longer exists")
        conn.close()

    print("\n=== Summary of Extracted Graph Elements ===")
    print(f"  Notary Nodes:  {len(notaries)}")
    print(f"  Deed Nodes:    {len(deeds):,}")
    print(f"  Ship Nodes:    {len(ships):,}")
    print(f"  Skipper Nodes: {len(skippers):,}")
    print(f"  Person Nodes:  {len(persons):,}")
    print(f"  Location Nodes:{len(locations):,}")
    print(f"  Cargo Nodes:   {len(cargos):,}")
    print(f"  Edges (MENTIONS_SHIP):    {len(rel_mentions_ship):,}")
    print(f"  Edges (MENTIONS_SKIPPER): {len(rel_mentions_skipper):,}")
    print(f"  Edges (COMMANDED):        {len(rel_commanded):,}")
    print(f"  Edges (MENTIONS_PERSON):  {len(rel_mentions_person):,}")
    print(f"  Edges (INVOLVES_LOCATION):{len(rel_involves_location):,}")
    print(f"  Edges (CARRIED_CARGO):    {len(rel_carried_cargo):,}")
    print(f"  Appie canonical names used: {appie_used:,} mentions")
    if alias_map:
        print(f"  Entity aliases applied:   {aliases_applied:,}")

    # Write Staging CSVs
    print("\nWriting staging CSVs...")
    
    def write_csv(filename, header, rows):
        path = os.path.join(TEMP_CSV_DIR, filename)
        with open(path, "w", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            w.writerow(header)
            w.writerows(rows)
        return path.replace("\\", "/")

    csv_notary = write_csv("notary.csv", ["number", "name"], list(notaries))
    csv_deed = write_csv("deed.csv", ["id", "notary_no", "inventory_id", "deed_no", "work_date", "year", "summary", "is_wreck", "first_text"], list(deeds.values()))
    csv_ship = write_csv("ship.csv", ["name"], [[s] for s in ships.keys()])
    csv_skipper = write_csv("skipper.csv", ["name"], [[sk] for sk in skippers.keys()])
    csv_person = write_csv("person.csv", ["name", "role"], list(persons.values()))
    csv_location = write_csv("location.csv", ["name"], [[loc] for loc in locations])
    csv_cargo = write_csv("cargo.csv", ["name"], [[c] for c in cargos])

    csv_rec_by = write_csv("rel_recorded_by.csv", ["from", "to"], rel_recorded_by)
    csv_m_ship = write_csv("rel_mentions_ship.csv", ["from", "to", "raw_name"], rel_mentions_ship)
    csv_m_skipper = write_csv("rel_mentions_skipper.csv", ["from", "to", "raw_name"], rel_mentions_skipper)
    csv_cmd = write_csv("rel_commanded.csv", ["from", "to"], list(rel_commanded))
    csv_m_person = write_csv("rel_mentions_person.csv", ["from", "to", "role", "raw_name"], rel_mentions_person)
    csv_inv_loc = write_csv("rel_involves_location.csv", ["from", "to"], list(rel_involves_location))
    csv_c_cargo = write_csv("rel_carried_cargo.csv", ["from", "to"], list(rel_carried_cargo))

    print("Staging CSVs generated successfully.")

    # Initialize Kùzu DB
    print(f"\nInitializing Kùzu Database at: {GRAPH_DB_FILE}...")
    db = kuzu.Database(GRAPH_DB_FILE)
    conn = kuzu.Connection(db)

    print("Creating Node Tables...")
    conn.execute("CREATE NODE TABLE Notary(number STRING, name STRING, PRIMARY KEY(number))")
    conn.execute("CREATE NODE TABLE Deed(id STRING, notary_no STRING, inventory_id STRING, deed_no INT64, work_date STRING, year INT64, summary STRING, is_wreck BOOLEAN, first_text STRING, PRIMARY KEY(id))")
    conn.execute("CREATE NODE TABLE Ship(name STRING, PRIMARY KEY(name))")
    conn.execute("CREATE NODE TABLE Skipper(name STRING, PRIMARY KEY(name))")
    conn.execute("CREATE NODE TABLE Person(name STRING, role STRING, PRIMARY KEY(name))")
    conn.execute("CREATE NODE TABLE Location(name STRING, PRIMARY KEY(name))")
    conn.execute("CREATE NODE TABLE Cargo(name STRING, PRIMARY KEY(name))")

    print("Creating Rel Tables...")
    conn.execute("CREATE REL TABLE RECORDED_BY(FROM Deed TO Notary)")
    conn.execute("CREATE REL TABLE MENTIONS_SHIP(FROM Deed TO Ship, raw_name STRING)")
    conn.execute("CREATE REL TABLE MENTIONS_SKIPPER(FROM Deed TO Skipper, raw_name STRING)")
    conn.execute("CREATE REL TABLE COMMANDED(FROM Skipper TO Ship)")
    conn.execute("CREATE REL TABLE MENTIONS_PERSON(FROM Deed TO Person, role STRING, raw_name STRING)")
    conn.execute("CREATE REL TABLE INVOLVES_LOCATION(FROM Deed TO Location)")
    conn.execute("CREATE REL TABLE CARRIED_CARGO(FROM Deed TO Cargo)")

    print("Bulk copying data into Kùzu...")
    conn.execute(f"COPY Notary FROM '{csv_notary}' (HEADER=true, QUOTE='\"')")
    conn.execute(f"COPY Deed FROM '{csv_deed}' (HEADER=true, QUOTE='\"')")
    conn.execute(f"COPY Ship FROM '{csv_ship}' (HEADER=true, QUOTE='\"')")
    conn.execute(f"COPY Skipper FROM '{csv_skipper}' (HEADER=true, QUOTE='\"')")
    conn.execute(f"COPY Person FROM '{csv_person}' (HEADER=true, QUOTE='\"')")
    conn.execute(f"COPY Location FROM '{csv_location}' (HEADER=true, QUOTE='\"')")
    conn.execute(f"COPY Cargo FROM '{csv_cargo}' (HEADER=true, QUOTE='\"')")

    conn.execute(f"COPY RECORDED_BY FROM '{csv_rec_by}' (HEADER=true, QUOTE='\"')")
    conn.execute(f"COPY MENTIONS_SHIP FROM '{csv_m_ship}' (HEADER=true, QUOTE='\"')")
    conn.execute(f"COPY MENTIONS_SKIPPER FROM '{csv_m_skipper}' (HEADER=true, QUOTE='\"')")
    conn.execute(f"COPY COMMANDED FROM '{csv_cmd}' (HEADER=true, QUOTE='\"')")
    conn.execute(f"COPY MENTIONS_PERSON FROM '{csv_m_person}' (HEADER=true, QUOTE='\"')")
    conn.execute(f"COPY INVOLVES_LOCATION FROM '{csv_inv_loc}' (HEADER=true, QUOTE='\"')")
    conn.execute(f"COPY CARRIED_CARGO FROM '{csv_c_cargo}' (HEADER=true, QUOTE='\"')")

    print(f"\nKnowledge Graph build completed in {time.time()-t0:.1f}s!")
    
    # Run test queries
    print("\n--- Running Test Benchmark Cypher Queries ---")
    
    q1 = "MATCH (d:Deed) RETURN count(d)"
    res1 = conn.execute(q1).get_next()[0]
    print(f"1. Total Deeds in Graph: {res1:,}")

    q2 = "MATCH (s:Ship)<-[r:MENTIONS_SHIP]-(d:Deed) RETURN s.name, count(d) AS mentions ORDER BY mentions DESC LIMIT 5"
    print("2. Top 5 Most Mentioned Ships:")
    res2 = conn.execute(q2)
    while res2.has_next():
        row = res2.get_next()
        print(f"   Ship '{row[0]}': mentioned in {row[1]} deeds")

    q3 = "MATCH (sk:Skipper)-[:COMMANDED]->(s:Ship) RETURN sk.name, s.name LIMIT 5"
    print("3. Sample Skipper -> Ship Command Relationships:")
    res3 = conn.execute(q3)
    while res3.has_next():
        row = res3.get_next()
        print(f"   Skipper '{row[0]}' commanded '{row[1]}'")

    q4 = "MATCH (d:Deed {is_wreck: true})-[:MENTIONS_SHIP]->(s:Ship) RETURN s.name, d.id, d.year LIMIT 5"
    print("4. Shipwreck Deeds Linked to Ships:")
    res4 = conn.execute(q4)
    while res4.has_next():
        row = res4.get_next()
        print(f"   Ship '{row[0]}' in wreck deed {row[1]} (Year: {row[2]})")

if __name__ == "__main__":
    run_ingestion()
