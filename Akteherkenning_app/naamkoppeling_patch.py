import json
from collections import Counter, defaultdict
from functools import lru_cache
from threading import Lock
from time import monotonic

from openpyxl import Workbook

from canonieke_namen import (
    add_role_report, distance, fill_unmatched_names, given_abbreviation, given_match_keys, given_variant_key, name_initials,
    merge_one_letter_end_names, name_without_sieur_prefix, process_people_sheet,
    rare_name_evidence, rare_name_parts, role_tags, split_canonical_name, summarize_role_observations, tokens,
)

from vergelijk_canonieke_namen_akten import (
    check_deed_context, has_procedural_role,
)


SOURCE_FIELDS = (
    ("inventory_id", "Inventarisnummer"), ("deed_no", "Aktenummer"),
    ("person_no", "Persoonsnummer"), ("naam", "Historische_naam"),
    ("initialen", "Initialen"), ("rol", "Rol"), ("moderne_naam", "Moderne_naam"),
    ("moderne_initialen", "Moderne_initialen"), ("moderne_rol", "Moderne_rol"),
)
RESULT_FIELDS = (
    "Observaties_per_naamvorm", "Voornaam", "Achternaam", "Historische_naam_origineel", "Plaats",
    "Canonieke_naam", "Naamkoppeling", "Toelichting_naamkoppeling", "Canonieke_initialen",
    "Canonieke_naam_ronde_2", "Naamkoppeling_ronde_2", "Toelichting_naamkoppeling_ronde_2",
    "Voornamen_ronde_2", "Tussenvoegsel_ronde_2", "Achternaam_ronde_2",
    "Canonieke_naam_na_beoordeling", "Toelichting_beoordeling", "Naamkoppeling_na_beoordeling",
    "Voornamen_na_beoordeling", "Tussenvoegsel_na_beoordeling", "Achternaam_na_beoordeling",
    "Canonieke_naam_inclusief_zeldzame_naamvormen", "Koppeling_zeldzame_naamvorm",
    "Toelichting_zeldzame_naamvorm", "Voorkeursnaam_interne_groep",
)
MENTION_RESULT_FIELDS = (*(name for _, name in SOURCE_FIELDS), *RESULT_FIELDS)
FINAL_NAME_STATS = {"Observaties_per_canonieke_naam": "INTEGER", "Canonieke_initialen_eindnaam": "TEXT"}
QUALITY_FIELDS = (
    "Canonieke_gelijk_aan_historische_naam", "Canonieke_gelijk_aan_opgeschoonde_naam",
    "Aktecontext", "Naamkoppeling_betrouwbaarheid", "Canonieke_naam_voor_aktecontext",
    "Aktecontext_toelichting", "Toelichting_betrouwbaarheid",
)
DERIVED_FIELDS = {**FINAL_NAME_STATS, **dict.fromkeys(QUALITY_FIELDS, "TEXT")}
MENTION_FIELDS = (*MENTION_RESULT_FIELDS, *DERIVED_FIELDS)
ROLE_FIELDS = ("Canonieke_naam", "Vermeldingen", "Rol_onbekend",
               *(name for i in range(1, 5) for name in (f"Label_{i}", f"Aantal_{i}")))
DEED_NUMBER_OFFSET = 1000000000


def _live_deed_join(alias):
    return f"""JOIN deeds d ON d.inventory_id={alias}.inventory_id
        AND d.deed_no={alias}.deed_no AND d.deed_no>0
        AND ({alias}.deed_uid IS NULL OR {alias}.deed_uid=d.deed_uid)"""


# Het opgeslagen nummer is de bronverwijzing. Het huidige nummer komt uit deeds.
# Kies bij meerdere analyses eerst de bron die dezelfde aktetekst heeft.
PERSON_SOURCE_CTE = f"""
    WITH person_candidates AS (
        SELECT p.rowid AS person_rowid,d.id AS deed_id,p.person_no,
               CASE WHEN a.analysis_source_hash=d.content_hash AND d.content_hash<>'' THEN 1 ELSE 0 END AS verified,
               p.deed_no=d.deed_no AS current_number,a.analyzed_at
        FROM deed_ai_persons p
        JOIN deeds d ON d.id=CASE
          WHEN p.deed_no < -{DEED_NUMBER_OFFSET}
            AND (p.deed_uid IS NULL OR CAST(p.deed_uid AS INTEGER)=-{DEED_NUMBER_OFFSET}-p.deed_no)
            THEN (SELECT a.id FROM deeds a WHERE a.inventory_id=p.inventory_id
                   AND a.deed_uid=-{DEED_NUMBER_OFFSET}-p.deed_no)
          WHEN p.deed_no>0 AND p.deed_uid IS NOT NULL
            THEN (SELECT a.id FROM deeds a WHERE a.inventory_id=p.inventory_id AND a.deed_uid=p.deed_uid)
          WHEN p.deed_no>0
            THEN (SELECT a.id FROM deeds a WHERE a.inventory_id=p.inventory_id AND a.deed_no=p.deed_no)
        END AND d.deed_no>0
        LEFT JOIN deed_ai_analysis a ON (a.inventory_id,a.deed_no)=(p.inventory_id,p.deed_no)
          AND (a.deed_uid IS NULL OR a.deed_uid=d.deed_uid)
    ),
    ranked_people AS (
        SELECT person_rowid,deed_id,person_no,verified,
               max(verified) OVER (PARTITION BY deed_id) AS has_verified,
               row_number() OVER (PARTITION BY deed_id,person_no
                                  ORDER BY verified DESC,current_number DESC,analyzed_at DESC,person_rowid DESC) AS priority
        FROM person_candidates
    ),
    selected_people AS (
        SELECT person_rowid,deed_id,person_no FROM ranked_people
        WHERE priority=1 AND verified=has_verified
    )
"""
PERSON_SOURCE_FROM = """
    FROM selected_people src
    JOIN deed_ai_persons p ON p.rowid=src.person_rowid
    JOIN deeds d ON d.id=src.deed_id
"""

SOURCE_SQL = (
    PERSON_SOURCE_CTE + " SELECT d.inventory_id, d.deed_no, "
    + ", ".join(f"p.{column}" for column, _ in SOURCE_FIELDS[2:])
    + ", d.deed_uid " + PERSON_SOURCE_FROM + " ORDER BY d.inventory_id, d.deed_no, p.person_no"
)
SKIPPER_FIELDS = ("inventory_id", "deed_no", "skipper_no", "naam", "initialen", "moderne_naam",
                  "moderne_initialen", "deed_uid")
FINAL_NAME = "Canonieke_naam_inclusief_zeldzame_naamvormen"
REPORT_NAME_COLUMNS = {
    "personen": ("Canonieke_naam", "Historische_naam_opgeschoond", *QUALITY_FIELDS),
    "naamkoppeling": (FINAL_NAME, "Historische_naam_origineel", "Historische_naam_opgeschoond", *QUALITY_FIELDS),
    "schepen": ("Canonieke_schipper", "Historische_naam_opgeschoond", *QUALITY_FIELDS),
}
SHIP_FIELDS = ("inventory_id", "deed_no", "ship_no", "scheepsnaam", "moderne_scheepsnaam")
PERSON_JOIN = """
    CROSS JOIN person_name_patch_state st
    LEFT JOIN person_name_results m ON m.Inventarisnummer=p.inventory_id
      AND m.Aktenummer=p.deed_no AND m.Persoonsnummer=p.person_no
      AND st.source_revision=st.result_revision
"""
# Een persoonsnummer wordt opnieuw gebruikt bij het hernummeren van akten.
# Controleer daarom zowel de bron als de oorspronkelijke naam.
PERSON_RESULT_JOIN = f"""
    LEFT JOIN person_name_results m ON m.rowid=coalesce(
        (SELECT n.rowid FROM person_name_results n
         WHERE (n.Inventarisnummer,n.Aktenummer,n.Persoonsnummer)=(p.inventory_id,p.deed_no,p.person_no)
           AND lower(trim(coalesce(nullif(n.Historische_naam_origineel,''),n.Historische_naam,'')))=lower(trim(coalesce(p.naam,'')))),
        (SELECT n.rowid FROM person_name_results n
         WHERE (n.Inventarisnummer,n.Aktenummer,n.Persoonsnummer)=(d.inventory_id,d.deed_no,p.person_no)
           AND lower(trim(coalesce(nullif(n.Historische_naam_origineel,''),n.Historische_naam,'')))=lower(trim(coalesce(p.naam,'')))),
        (SELECT n.rowid FROM person_name_results n
         WHERE (n.Inventarisnummer,n.Aktenummer,n.Persoonsnummer)=
               (d.inventory_id,-{DEED_NUMBER_OFFSET}-d.deed_uid,p.person_no)
           AND lower(trim(coalesce(nullif(n.Historische_naam_origineel,''),n.Historische_naam,'')))=lower(trim(coalesce(p.naam,''))))
    )
"""
PERSON_REPORT = PERSON_SOURCE_CTE + f"""
    SELECT d.inventory_id AS Inventarisnummer,d.deed_no AS Aktenummer,
           p.naam AS Historische_naam,m.Historische_naam AS Historische_naam_opgeschoond,
           m.{FINAL_NAME} AS Canonieke_naam,
           {", ".join(f'm."{field}"' for field in QUALITY_FIELDS)},
           m.Observaties_per_canonieke_naam,m.Canonieke_initialen_eindnaam,
           p.initialen AS Initialen,p.rol AS Rol,
           p.moderne_naam AS Moderne_naam,p.moderne_initialen AS Moderne_initialen,
           p.moderne_rol AS Moderne_rol,
           p.person_no AS _Naamdetailnummer
    {PERSON_SOURCE_FROM}
    {PERSON_RESULT_JOIN}
"""
SKIPPER_JOIN = """
    CROSS JOIN person_name_patch_state st
    LEFT JOIN skipper_name_links l ON l.inventory_id=k.inventory_id
      AND l.deed_no=k.deed_no AND l.skipper_no=k.skipper_no
      AND st.source_revision=st.result_revision
"""
SKIPPER_STATUS = """CASE
    WHEN k.skipper_no IS NULL THEN NULL
    WHEN st.result_revision IS NOT NULL AND st.source_revision<>st.result_revision
      THEN 'Opnieuw uitvoeren'
    ELSE coalesce(l.status,'Nog niet berekend') END"""
SKIPPER_REPORT = f"""
    WITH ships_and_skippers AS (
        SELECT s.inventory_id,s.deed_no,s.scheepsnaam AS historical_ship,
               s.moderne_scheepsnaam AS modern_ship,k.skipper_no
        FROM deed_ai_ships s LEFT JOIN deed_ai_skippers k
          ON (s.inventory_id,s.deed_no,s.ship_no)=(k.inventory_id,k.deed_no,k.ship_no)
        UNION ALL
        SELECT k.inventory_id,k.deed_no,k.scheepsnaam,NULL,k.skipper_no
        FROM deed_ai_skippers k WHERE NOT EXISTS (
            SELECT 1 FROM deed_ai_ships s
            WHERE (s.inventory_id,s.deed_no,s.ship_no)=(k.inventory_id,k.deed_no,k.ship_no))
    )
    SELECT s.inventory_id AS Inventarisnummer,s.deed_no AS Aktenummer,
           s.historical_ship AS Historische_scheepsnaam,s.modern_ship AS Moderne_scheepsnaam,
           k.naam AS Schipper,k.initialen AS Schipper_initialen,k.moderne_naam AS Moderne_schipper,
           k.moderne_initialen AS Moderne_initialen,l.canonical_name AS Canonieke_schipper,
           {SKIPPER_STATUS} AS Schipper_koppelstatus,l.reason AS Toelichting_schipperkoppeling,
           l.person_no AS Persoonsnummer,m.Historische_naam AS Historische_naam_opgeschoond,
           {", ".join(f'm."{field}"' for field in QUALITY_FIELDS)},
           k.skipper_no AS _Naamdetailnummer
    FROM ships_and_skippers s
    LEFT JOIN deed_ai_skippers k ON (s.inventory_id,s.deed_no,s.skipper_no)=(k.inventory_id,k.deed_no,k.skipper_no)
    {SKIPPER_JOIN}
    LEFT JOIN person_name_results m ON (m.Inventarisnummer,m.Aktenummer,m.Persoonsnummer)
      =(l.inventory_id,l.deed_no,l.person_no) AND l.status='Gekoppeld'
"""
LATEST = "CASE WHEN s.source_revision=s.result_revision THEN 'Actueel' ELSE 'Opnieuw uitvoeren' END"
# De rapportvolgorde staat los van de opslagvolgorde in bestaande projectdatabases.
MENTION_REPORT_LEADING_FIELDS = (
    "Inventarisnummer", "Aktenummer", "Persoonsnummer", FINAL_NAME, *FINAL_NAME_STATS,
    "Naamkoppeling_na_beoordeling", *QUALITY_FIELDS, "Observaties_per_naamvorm",
)
MENTION_REPORT_TRAILING_FIELDS = (
    "Koppeling_zeldzame_naamvorm", "Toelichting_zeldzame_naamvorm",
)
MENTION_DEED_FIELDS = ("Scheepscategorie", "Type_contract", "Maritiem")
MENTION_EXTRA_DEED_FIELDS = (
    "Akte_hoofdgroep", "Akte_type_genormaliseerd", "Aantal_unieke_scheepsnamen", "Aantal_unieke_schippers",
)
MULTIPLE_SHIP_FIELDS = ("Multiple_ship_names", "Multiple_skippers")

# Gebruik de kolommen van de buitenste query in WHERE. Oudere SQLite-versies
# laten die verwijzingen niet toe in ORDER BY van een gecorreleerde subquery.
def _mention_analysis_join(table, alias):
    uid_rows = f"SELECT x.rowid FROM {table} x WHERE x.inventory_id=d.inventory_id AND x.deed_uid=d.deed_uid"
    current_number = " AND x.deed_no=d.deed_no"
    same_hash = " AND x.analysis_source_hash=d.content_hash"
    newest = " ORDER BY x.rowid DESC LIMIT 1"
    return f"""
        LEFT JOIN {table} {alias} ON {alias}.rowid=coalesce(
            ({uid_rows}{current_number}{same_hash}),
            ({uid_rows}{same_hash}{newest}),
            ({uid_rows}{current_number}),
            ({uid_rows}{newest}),
            (SELECT x.rowid FROM {table} x
             WHERE x.inventory_id=d.inventory_id AND x.deed_no=d.deed_no AND x.deed_uid IS NULL)
        )
    """


MENTION_REPORT = (
    PERSON_SOURCE_CTE + f""",
    report_mentions AS (
        SELECT m.rowid AS result_id,d.id AS deed_id
        {PERSON_SOURCE_FROM}
        {PERSON_RESULT_JOIN}
        WHERE m.rowid IS NOT NULL
        UNION ALL
        SELECT m.rowid,d.id
        FROM person_name_results m JOIN deeds d
          ON (d.inventory_id,d.deed_no)=(m.Inventarisnummer,m.Aktenummer) AND d.deed_no>0
        WHERE NOT EXISTS (SELECT 1 FROM deed_ai_persons p
            WHERE (p.inventory_id,p.deed_no,p.person_no)=(m.Inventarisnummer,m.Aktenummer,m.Persoonsnummer))
          AND NOT EXISTS (SELECT 1 FROM selected_people p
            WHERE p.deed_id=d.id AND p.person_no=m.Persoonsnummer)
    )
    SELECT """
    + ", ".join('d.deed_no AS Aktenummer' if field == 'Aktenummer' else f'm."{field}"'
                for field in MENTION_REPORT_LEADING_FIELDS)
    + """
      , d.scheepscategorie AS Scheepscategorie
      , coalesce(nullif(trim(d.akte_type_genormaliseerd), ''), nullif(trim(a.type_akte), ''),
                 nullif(trim(k.akte_soort_analyse), '')) AS Type_contract
      , CASE upper(trim(k.maritiem_analyse))
          WHEN 'Y' THEN 'Y' WHEN 'N' THEN 'N'
        END AS Maritiem
      , d.akte_hoofdgroep AS Akte_hoofdgroep
      , d.akte_type_genormaliseerd AS Akte_type_genormaliseerd
      , d.aantal_unieke_scheepsnamen AS Aantal_unieke_scheepsnamen
      , d.aantal_unieke_schippers AS Aantal_unieke_schippers
      , d.multiple_ship_names AS Multiple_ship_names
      , d.multiple_skippers AS Multiple_skippers
      , d.deed_uid AS Akte_UID
      , m.Historische_naam AS Historische_naam_opgeschoond
      , """
    + ", ".join(
        f'm."{field}"' for field in MENTION_FIELDS
        if field not in (*MENTION_REPORT_LEADING_FIELDS, *MENTION_REPORT_TRAILING_FIELDS)
    )
    + ", s.finished_at AS Patch_datum_UTC, " + LATEST + " AS Patchstatus, "
    + ", ".join(f'm."{field}"' for field in MENTION_REPORT_TRAILING_FIELDS)
    + """
      FROM report_mentions linked
      JOIN deeds d ON d.id=linked.deed_id
      JOIN person_name_results m ON m.rowid=linked.result_id
      CROSS JOIN person_name_patch_state s
    """
    + _mention_analysis_join("deed_ai_analysis", "a")
    + _mention_analysis_join("deed_keyword_analysis", "k")
)
ROLE_REPORT = (
    "SELECT r.*, s.finished_at AS Patch_datum_UTC, " + LATEST
    + " AS Patchstatus FROM person_name_roles r CROSS JOIN person_name_patch_state s"
)
PATCH_LOCK = Lock()
_PROGRESS_LOCK = Lock()
_PROGRESS = {}
_STEPS = (
    "Persoonsvermeldingen en schippers uit de projectdatabase lezen",
    "Historische namen normaliseren en tellen",
    "Canonieke namen bepalen binnen initialen",
    "Canonieke namen over de groepen heen vergelijken",
    "Naamvarianten en context van de akte beoordelen",
    "Zeldzame naamvormen koppelen",
    "Voornamen en achternamen vergelijken",
    "Losse kandidaten groeperen",
    "Rollabels en uitkomsten verzamelen",
    "Eindnamen vergelijken op spelling en gedeelde aktecontext",
    "Schippers aan canonieke persoonsnamen koppelen",
    "Resultaten in de projectdatabase opslaan",
)


def begin_progress(target):
    with _PROGRESS_LOCK:
        _PROGRESS[target] = {"state": "running", "started": monotonic(), "step": 1}


def update_progress(target, step, **counts):
    with _PROGRESS_LOCK:
        run = _PROGRESS[target]
        if step != run["step"]:
            run.pop("pairs_done", None)
            run.pop("pairs_total", None)
        run.update(step=step, **counts)


def finish_progress(target, *, result=None, error=None):
    with _PROGRESS_LOCK:
        run = _PROGRESS[target]
        run.update(state="failed" if error is not None else "done", result=result, error=error,
                   elapsed_seconds=int(monotonic() - run["started"]))


def get_progress(target):
    with _PROGRESS_LOCK:
        run = _PROGRESS.get(target)
        if run is None:
            return {"state": "idle"}
        status = dict(run)
    started = status.pop("started")
    if status["state"] == "running":
        status["elapsed_seconds"] = int(monotonic() - started)
    status.update(steps=len(_STEPS), detail=_STEPS[status["step"] - 1])
    return status


def ensure_schema(connection):
    if connection.execute("SELECT 1 FROM sqlite_master WHERE type='index' AND name='person_name_results_final_name'").fetchone():
        columns = {row[1] for row in connection.execute("PRAGMA table_info(person_name_results)")}
        if DERIVED_FIELDS.keys() <= columns and connection.execute("""
            SELECT 1 FROM sqlite_master WHERE type='trigger' AND name='person_name_ship_source_update'
        """).fetchone():
            return
    with connection:
        connection.execute("BEGIN IMMEDIATE")
        connection.execute("""CREATE TABLE IF NOT EXISTS person_name_patch_state (
            id INTEGER PRIMARY KEY CHECK(id=1), source_revision INTEGER NOT NULL DEFAULT 0,
            result_revision INTEGER, finished_at TEXT, summary_json TEXT)""")
        connection.execute("INSERT OR IGNORE INTO person_name_patch_state(id) VALUES(1)")
        integers = {"Persoonsnummer", "Observaties_per_naamvorm", "Observaties_per_canonieke_naam"}
        columns = [f'"{field}" ' + ("INTEGER" if field in integers else "NUMERIC" if field == "Aktenummer" else "TEXT")
                   for field in MENTION_FIELDS]
        connection.execute("CREATE TABLE IF NOT EXISTS person_name_results ("
                           + ", ".join(columns) + ", PRIMARY KEY (Inventarisnummer, Aktenummer, Persoonsnummer))")
        # Bestaande resultaten blijven leesbaar tot de patch opnieuw draait.
        existing = {row[1] for row in connection.execute("PRAGMA table_info(person_name_results)")}
        for field, column_type in DERIVED_FIELDS.items():
            if field not in existing:
                connection.execute(f'ALTER TABLE person_name_results ADD COLUMN "{field}" {column_type}')
        if not set(QUALITY_FIELDS) <= existing:
            connection.execute("UPDATE person_name_patch_state SET source_revision=source_revision+1 "
                               "WHERE id=1 AND source_revision=result_revision")
        role_columns = [f'"{field}" ' + ("TEXT" if field == "Canonieke_naam" or field.startswith("Label_") else "INTEGER")
                        for field in ROLE_FIELDS]
        connection.execute("CREATE TABLE IF NOT EXISTS person_name_roles ("
                           + ", ".join(role_columns) + ", PRIMARY KEY (Canonieke_naam))")
        connection.execute("""CREATE TABLE IF NOT EXISTS person_name_diagnostics (
            name TEXT PRIMARY KEY, columns_json TEXT NOT NULL, rows_json TEXT NOT NULL)""")
        connection.execute("""CREATE TABLE IF NOT EXISTS skipper_name_links (
            inventory_id TEXT NOT NULL, deed_no NUMERIC NOT NULL, skipper_no INTEGER NOT NULL,
            person_no INTEGER, canonical_name TEXT, status TEXT NOT NULL, reason TEXT,
            PRIMARY KEY (inventory_id, deed_no, skipper_no))""")
        connection.execute("CREATE INDEX IF NOT EXISTS skipper_name_links_name ON skipper_name_links(canonical_name)")
        connection.execute(f"CREATE INDEX IF NOT EXISTS person_name_results_final_name ON person_name_results({FINAL_NAME})")
        _track_sources(connection, "deed_ai_persons", "person_name_source",
                       [column for column, _ in SOURCE_FIELDS])
        _track_sources(connection, "deed_ai_persons", "person_name_deed_uid", ("deed_uid",), update_only=True)
        _track_sources(connection, "deed_ai_skippers", "skipper_name_source", SKIPPER_FIELDS)
        _track_sources(connection, "deed_ai_ships", "person_name_ship_source", SHIP_FIELDS)
        for table, field in (("deeds", "content_hash"), ("deed_ai_analysis", "analysis_source_hash")):
            if field in {row[1] for row in connection.execute(f"PRAGMA table_info({table})")}:
                _track_sources(connection, table, f"person_context_{table}", ("inventory_id", "deed_no", field))



def refresh_after_inventory_removal(connection, tables):
    """Verwijder afgeleide tellingen van de gewiste inventaris."""
    columns = tables["person_name_results"]
    required = {FINAL_NAME.casefold(), "moderne_rol", "rol"}
    if required <= columns.keys() and "person_name_roles" in tables:
        roles = summarize_role_observations(connection.execute(f"""
            SELECT {FINAL_NAME},coalesce(nullif(Moderne_rol,''),Rol),1 FROM person_name_results
        """))
        connection.execute("DELETE FROM person_name_roles")
        connection.executemany("INSERT INTO person_name_roles VALUES (?,?,?,?,?,?,?,?,?,?,?)", roles)
        if "observaties_per_canonieke_naam" in columns:
            connection.execute(f"""
                UPDATE person_name_results AS p SET Observaties_per_canonieke_naam=(
                    SELECT r.Vermeldingen FROM person_name_roles r WHERE r.Canonieke_naam=p.{FINAL_NAME})
            """)
    if {"historische_naam", "observaties_per_naamvorm"} <= columns.keys():
        connection.execute("""
            WITH totals AS (SELECT Historische_naam,count(*) AS n FROM person_name_results GROUP BY Historische_naam)
            UPDATE person_name_results AS p SET Observaties_per_naamvorm=(
                SELECT n FROM totals WHERE totals.Historische_naam=p.Historische_naam)
        """)
    if "person_name_diagnostics" in tables:
        connection.execute("DELETE FROM person_name_diagnostics")
    if "person_name_patch_state" in tables:
        connection.execute("""
            UPDATE person_name_patch_state SET source_revision=source_revision+1,summary_json=NULL
        """)


def _track_sources(connection, table, prefix, columns, *, update_only=False):
    tracked = ", ".join(columns)
    changed = " OR ".join(f"OLD.{column} IS NOT NEW.{column}" for column in columns)
    operations = [("update", f"UPDATE OF {tracked}", f"WHEN {changed}")]
    if not update_only:
        operations.extend((("insert", "INSERT", ""), ("delete", "DELETE", "")))
    for name, operation, condition in operations:
        connection.execute(f"""CREATE TRIGGER IF NOT EXISTS {prefix}_{name}
            AFTER {operation} ON {table} {condition}
            BEGIN UPDATE person_name_patch_state SET source_revision=source_revision+1 WHERE id=1; END""")


def skipper_detail(connection, where, params):
    ensure_schema(connection)
    return connection.execute(f"""
        SELECT k.*,l.canonical_name AS canonieke_naam,{SKIPPER_STATUS} AS koppelstatus,
               l.reason AS toelichting_koppeling,l.person_no AS gekoppeld_persoonsnummer
        FROM (SELECT * FROM deed_ai_skippers WHERE {where}) k {SKIPPER_JOIN}
        ORDER BY k.skipper_no
    """, params).fetchall()


def person_detail(connection, where, params):
    ensure_schema(connection)
    return connection.execute(f"""
        SELECT p.*,m.{FINAL_NAME} AS canonieke_naam,
               m.Observaties_per_canonieke_naam AS observaties_per_canonieke_naam,
               m.Canonieke_initialen_eindnaam AS canonieke_initialen_eindnaam
        FROM (SELECT * FROM deed_ai_persons WHERE {where}) p {PERSON_JOIN}
        ORDER BY p.person_no
    """, params).fetchall()


def person_name_evidence(connection, inventory, deed, person_no):
    ensure_schema(connection)
    with connection:
        connection.execute("BEGIN")
        mention = connection.execute(f"""
            SELECT m.* FROM deed_ai_persons p {PERSON_JOIN}
            WHERE p.inventory_id=? AND p.deed_no=? AND p.person_no=?
              AND trim(coalesce(m.{FINAL_NAME},''))<>''
        """, (inventory, deed, person_no)).fetchone()
        return _mention_evidence(connection, mention) if mention else None


def skipper_name_evidence(connection, inventory, deed, skipper_no):
    ensure_schema(connection)
    with connection:
        connection.execute("BEGIN")
        link = connection.execute(f"""
            SELECT k.naam,k.moderne_naam,k.initialen,k.scheepsnaam,k.skipper_no,
                   l.canonical_name,l.status,l.reason,l.person_no
            FROM deed_ai_skippers k {SKIPPER_JOIN}
            WHERE k.inventory_id=? AND k.deed_no=? AND k.skipper_no=? AND l.status='Gekoppeld'
        """, (inventory, deed, skipper_no)).fetchone()
        if not link:
            return None
        canonical = link["canonical_name"]
        mention = connection.execute(f"""
            SELECT * FROM person_name_results
            WHERE Inventarisnummer=? AND Aktenummer=? AND Persoonsnummer=? AND {FINAL_NAME}=?
        """, (inventory, deed, link["person_no"], canonical)).fetchone()
        if not mention:
            return None
        return {**_mention_evidence(connection, mention), "schipper": dict(link)}


def _mention_evidence(connection, mention):
    canonical = mention[FINAL_NAME]
    role_row = connection.execute("SELECT * FROM person_name_roles WHERE Canonieke_naam=?",
                                  (canonical,)).fetchone()
    variants = defaultdict(Counter)
    deeds = set()
    for inv, act, raw, normalized in connection.execute(f"""
        SELECT Inventarisnummer,Aktenummer,Historische_naam_origineel,Historische_naam
        FROM person_name_results WHERE {FINAL_NAME}=?
    """, (canonical,)):
        label = " ".join((raw or normalized or "").split())
        if label:
            variants[label.casefold()][label] += 1
        deeds.add((inv, act))
    forms = [{"naam": min(spellings, key=lambda s: (-spellings[s], s)),
              "vermeldingen": spellings.total(), "is_eindnaam": key == " ".join(canonical.split()).casefold()}
             for key, spellings in variants.items()]
    forms.sort(key=lambda form: (not form["is_eindnaam"], -form["vermeldingen"], form["naam"].casefold()))
    roles = [{"rol": role_row[f"Label_{i}"], "vermeldingen": role_row[f"Aantal_{i}"]}
             for i in range(1, 5) if role_row and role_row[f"Label_{i}"]]
    return {"persoon": dict(mention), "naamvormen": forms,
            "rollabels": roles, "akten": len(deeds), "vermeldingen": sum(f["vermeldingen"] for f in forms)}


def _name_match(left, right):
    left, right = name_without_sieur_prefix(left), name_without_sieur_prefix(right)
    if not tokens(left) or not tokens(right):
        return 0, ""
    first_left, _, _ = split_canonical_name(left)
    first_right, _, _ = split_canonical_name(right)
    a, b = rare_name_parts(left), rare_name_parts(right)
    short_a, short_b = given_abbreviation(first_left), given_abbreviation(first_right)
    if (tokens(left) == tokens(right) and a[0] and not short_a and not short_b
            and not a[3] and any(len(word) > 2 for word in a[0].split())):
        return 20, "Volledige naam gelijk"
    if (a[0] and b[0] and not short_a and not short_b and a[1:3] == b[1:3]
            and given_variant_key(a[0]) == given_variant_key(b[0]) and a[0] != b[0]):
        return 12, "Bekende voornaamvariant met gelijke achternaam"
    score_a = rare_name_evidence(a, b, True, False, short_a)
    score_b = rare_name_evidence(b, a, True, False, short_b)
    score, reason = max(score_a, score_b, key=lambda match: match[0])
    if not (a[0] or b[0]):
        return (4, "Alleen de achternaam komt overeen") if a[2] == b[2] else (0, "")
    if not (a[0] and b[0]) and score:
        return 4, "Alleen de achternaam komt overeen"
    return score, reason


def _skipper_links(skippers, people, mentions):
    canonical_index = MENTION_FIELDS.index(FINAL_NAME)
    canonical_names = {row[:3]: row[canonical_index] for row in mentions}
    by_deed = defaultdict(list)
    for row in people:
        by_deed[row[:2]].append(row)

    for inv, deed, skipper, historical, initials, modern, modern_initials, uid in skippers:
        skipper_names = tuple(dict.fromkeys((historical, modern)))
        skipper_initials = {"".join(tokens(value)) for value in (initials, modern_initials)}
        candidates = []
        for person in by_deed.get((inv, deed), ()):
            _, _, person_no, name, ini, role, modern_name, modern_ini, modern_role, person_uid = person
            if uid is not None and person_uid is not None and str(uid) != str(person_uid):
                continue
            score, reason = max((_name_match(a, b) for a in skipper_names
                                 for b in dict.fromkeys((name, modern_name))), key=lambda match: match[0])
            if not score:
                continue
            person_initials = {"".join(tokens(value)) for value in (ini, modern_ini)}
            if score == 4 and any(len(value) > 1 for value in skipper_initials & person_initials):
                score, reason = 6, "Gelijke achternaam en opgegeven initialen"
            if "schipper" in role_tags(role, modern_role):
                score += 1
                reason += " · nautische rol in de akte"
            candidates.append((score, person_no, canonical_names[person[:3]], name or modern_name, reason))

        key = (inv, deed, skipper)
        if not candidates:
            yield (*key, None, None, "Geen kandidaat", "Geen passende persoonsvermelding in dezelfde akte")
            continue
        candidates.sort(key=lambda item: (-item[0], item[1]))
        score, person_no, canonical, _, reason = candidates[0]
        plausible = [item for item in candidates if item[0] >= score - 1]
        if score < 7 or not canonical or any(item[2] != canonical for item in plausible):
            options = ", ".join(f"{item[3]} (persoon {item[1]})" for item in plausible)
            yield (*key, None, None, "Te controleren", f"{reason} · Kandidaten: {options}")
        else:
            yield (*key, person_no, canonical, "Gekoppeld", reason)


def _sheet_data(sheet, header_row):
    rows = sheet.iter_rows(min_row=header_row, values_only=True)
    return next(rows), list(rows)


def calculate_results(source, *, progress=None):
    workbook = Workbook()
    try:
        sheet = workbook.active
        sheet.title = "Personen"
        sheet.append([name for _, name in SOURCE_FIELDS])
        for row in source:
            sheet.append(tuple(row))
        headers = {name: column for column, (_, name) in enumerate(SOURCE_FIELDS, 1)}
        process_people_sheet(workbook, sheet, headers, progress=progress)
        if progress:
            progress(9)
        fill_unmatched_names(sheet)
        merge_one_letter_end_names(sheet)
        add_role_report(workbook, sheet)
        columns, rows = _sheet_data(sheet, 1)
        _, roles = _sheet_data(workbook["Rollen per naam"], 1)
        # Het rollenrapport telt iedere persoonsvermelding eenmaal onder de definitieve naam.
        stats = {row[0]: (row[1], name_initials(row[0])) for row in roles}
        final_index = columns.index(FINAL_NAME)
        indices = [columns.index(field) if field in columns else None for field in MENTION_RESULT_FIELDS]
        mentions = [
            (*(row[i] if i is not None else None for i in indices),
             *stats.get(row[final_index], (None, None)), *(None,) * len(QUALITY_FIELDS))
            for row in rows
        ]
        diagnostics = []
        for name, header in (("Frequentieverdeling", 6), ("Lettervergelijking", 5)):
            names, values = _sheet_data(workbook[name], header)
            diagnostics.append((name, json.dumps(names, ensure_ascii=False), json.dumps(values, ensure_ascii=False)))
        return mentions, roles, diagnostics
    finally:
        workbook.close()


def _literal_name(value):
    return " ".join((value or "").casefold().split())


@lru_cache(maxsize=65536)
def _confidence_parts(name):
    given, particle, surname = split_canonical_name(name)
    return given, tokens(particle), tokens(surname), surname


def _initial_words_match(short, full):
    if not any(len(word) == 1 for word in short):
        return False
    # Verwijder extra initialen of koppel ze aan een volledig voornaamwoord.
    positions = {0}
    for word in short:
        positions = {
            next_pos for pos in positions
            for next_pos in (pos, pos + 1)
            if (next_pos == pos and len(word) == 1)
            or (next_pos == pos + 1 and pos < len(full)
                and (word == full[pos] or (len(word) == 1 and full[pos].startswith(word))))
        }
    return len(full) in positions


_INITIAL_MATCH_REASON = "Passende initiaal of extra initiaal bij een overeenkomende naam."


@lru_cache(maxsize=65536)
def _confidence_spelling(historical, canonical):
    given, particle, surname, last = _confidence_parts(historical)
    target_given, target_particle, target_surname, target_last = _confidence_parts(canonical)
    first, target_first = tokens(given), tokens(target_given)
    if not (first and target_first and surname and target_surname):
        return 0, "Een volledige voor- of achternaam ontbreekt."

    last_edits = distance("".join(surname), "".join(target_surname))
    abbreviation, target_abbreviation = given_abbreviation(given), given_abbreviation(target_given)
    abbreviated = (abbreviation or target_abbreviation or any(len(word) == 1 for word in (*first, *target_first))
                   or last.endswith((".", ":")) or target_last.endswith((".", ":")))
    if abbreviated:
        compatible_initial = (
            (abbreviation and abbreviation in given_match_keys(target_given))
            or (target_abbreviation and target_abbreviation in given_match_keys(given))
            or _initial_words_match(first, target_first)
            or _initial_words_match(target_first, first)
        )
        # Een extra initiaal kan ook ná het tussenvoegsel staan en daardoor
        # door de naamsplitser bij de voornamen zijn ingedeeld.
        extra_initial = _initial_words_match(tokens(historical), tokens(canonical)) or _initial_words_match(
            tokens(canonical), tokens(historical))
        if (compatible_initial and particle == target_particle and last_edits <= 1) or extra_initial:
            return 1, _INITIAL_MATCH_REASON
        return 0, "De initialen of overige naamdelen geven beperkte steun."

    if "".join(tokens(historical)) == "".join(tokens(canonical)):
        return 3, "De naam is gelijk na normalisatie van spaties en leestekens."

    if particle != target_particle:
        before_last = first + particle
        target_before_last = target_first + target_particle
        if not last_edits and (
            first == target_first
            or ((particle or target_particle) and len(before_last) == len(target_before_last)
                and before_last[:-1] == target_before_last[:-1]
                and distance(before_last[-1], target_before_last[-1]) == 1)
        ):
            return 1, "De volledige naam komt overeen op het tussenvoegsel na."
        return 0, "De naamdelen en het tussenvoegsel geven beperkte steun."

    if first != target_first and not last_edits and given_variant_key(given) == given_variant_key(target_given):
        return 1, "Herkende voornaamvariant bij dezelfde achternaam."
    if first == target_first and len(surname) == len(target_surname):
        changed = [(a, b) for a, b in zip(surname, target_surname) if a != b]
        part = "achternaam"
    elif surname == target_surname and len(first) == len(target_first):
        changed = [(a, b) for a, b in zip(first, target_first) if a != b]
        part = "voornaam"
    else:
        changed = []
    if len(changed) == 1:
        left, right = changed[0]
        edits = distance(left, right)
        same_initial = left[0] == right[0]
        if edits == 1 and same_initial and min(len(left), len(right)) >= 4:
            return 2, f"Eén letterbewerking in de {part}; de overige naamdelen komen overeen."
        if edits == 1 or (edits == 2 and same_initial and min(len(left), len(right)) >= 4):
            return 1, f"Kleine afwijking in de {part}; de overige naamdelen komen overeen."
    return 0, "De naamvorm wijkt af en geeft beperkte steun."


def _confidence(historical, canonical, status, reason, support, competitor=None):
    if not historical or not canonical:
        return None, None
    if status in {"Geen kandidaat", "Eénwoordige naam"}:
        return "Zelfstandig", "Eigen naamvorm behouden zonder bevestigde koppeling."

    spelling, explanation = _confidence_spelling(historical, canonical)
    weak = status in {"Te controleren", "Gegroepeerd losse kandidaten"} or any(
        phrase in reason.casefold() for phrase in ("alfabetisch gekozen", "beste kandidaat:", "wildcard")
    )
    initial_match = explanation == _INITIAL_MATCH_REASON
    if competitor:
        return "Middel", f"{explanation} Ook {competitor} heeft een passende, rechtstreeks waargenomen naamvorm."
    if weak:
        if support or initial_match:
            return "Middel", f"{explanation} De koppeling is voorlopig."
        return "Laag", f"{explanation} De koppeling is voorlopig."
    if spelling >= 2:
        return "Hoog", explanation
    if spelling == 1:
        if support == 2 and not initial_match:
            given, particle, surname, _ = _confidence_parts(historical)
            target_given, target_particle, target_surname, _ = _confidence_parts(canonical)
            if (particle == target_particle and (tokens(given) == tokens(target_given) or surname == target_surname)
                    and all(len(word) >= 3 for word in (*tokens(given), *tokens(target_given)))):
                return "Hoog", f"{explanation} Sterke context in andere akten ondersteunt de koppeling."
        return "Middel", explanation
    if support:
        return "Middel", f"{explanation} Andere akten ondersteunen de koppeling."
    return "Laag", explanation


def _candidate_keys(name):
    given, _, surname, _ = _confidence_parts(name)
    return (("voornaam", tokens(given)), ("achternaam", surname), ("volledig", "".join(tokens(name))))



def _check_aktecontext(connection, mentions, roles, skipper_links):
    indices = {field: i for i, field in enumerate(MENTION_FIELDS)}
    context_fields = tuple(indices[field] for field in (FINAL_NAME, "Inventarisnummer", "Aktenummer",
                                                        "Canonieke_initialen_eindnaam", "Rol", "Moderne_rol"))
    context_mentions = [tuple(row[i] for i in context_fields) for row in mentions]
    role_rows = sorted(((row[0], row[3], row[4]) for row in roles),
                       key=lambda row: (row[2] or 0, row[0]))
    canon_by_skipper = {(str(inv), deed, no): name for inv, deed, no, _, name, status, _ in skipper_links
                        if status == "Gekoppeld"}
    reference_acts, deeds_to_check = defaultdict(set), defaultdict(set)
    flags = []
    anchored_names = set()
    for (canonical, inv, deed, _, role, modern_role), row in zip(context_mentions, mentions):
        history = row[indices["Historische_naam"]]
        key = _literal_name(canonical)
        equal_clean = bool(key and key == _literal_name(history))
        eligible = bool(key and _literal_name(history) and not has_procedural_role(role, modern_role))
        act = str(inv), deed
        if equal_clean:
            anchored_names.add(canonical)
        if eligible:
            (reference_acts if equal_clean else deeds_to_check)[canonical].add(act)
        flags.append((eligible, equal_clean, act))
    support = check_deed_context(connection, (context_mentions, role_rows, canon_by_skipper),
                                 reference_acts, deeds_to_check)

    candidates = defaultdict(set)
    for canonical in anchored_names:
        for index_key in _candidate_keys(canonical):
            if index_key[1]:
                candidates[index_key].add(canonical)

    @lru_cache(maxsize=65536)
    def competing_name(historical, canonical):
        if not historical or not canonical or _literal_name(historical) == _literal_name(canonical):
            return None
        score, _ = _confidence_spelling(historical, canonical)
        if not score:
            return None
        alternatives = set().union(*(candidates.get(key, ()) for key in _candidate_keys(historical)))
        return min((other for other in alternatives
                    if _literal_name(other) != _literal_name(canonical)
                    and _confidence_spelling(historical, other)[0] >= score),
                   key=str.casefold, default=None)

    updated = []
    for row, (eligible, equal_clean, act) in zip(mentions, flags):
        values = list(row)
        canonical = row[indices[FINAL_NAME]]
        history = row[indices["Historische_naam"]]
        original = row[indices["Historische_naam_origineel"]]
        key = _literal_name(canonical)
        strength, note = support.get((canonical, act), (0, "")) if eligible and not equal_clean else (0, "")
        confidence, reason = _confidence(
            history, canonical, row[indices["Naamkoppeling_na_beoordeling"]],
            " ".join(filter(None, (row[indices["Toelichting_beoordeling"]],
                                  row[indices["Toelichting_zeldzame_naamvorm"]]))), strength,
            competing_name(history, canonical),
        )
        for field, value in zip(QUALITY_FIELDS, (
            "Y" if key and key == _literal_name(original) else "N",
            "Y" if equal_clean else "N",
            "Y" if strength else "N", confidence, canonical, note or None, reason,
        )):
            values[indices[field]] = value
        updated.append(tuple(values))
    return updated


def run_patch(connection, *, progress=None):
    """Bereken vanuit één bronsnapshot en vervang de uitkomsten in één transactie."""
    ensure_schema(connection)
    with connection:
        connection.execute("BEGIN")
        revision = connection.execute("SELECT source_revision FROM person_name_patch_state WHERE id=1").fetchone()[0]
        people = [tuple(row) for row in connection.execute(SOURCE_SQL)]
        skippers = connection.execute("SELECT " + ", ".join(f"k.{column}" for column in SKIPPER_FIELDS)
                                      + " FROM deed_ai_skippers k " + _live_deed_join("k")).fetchall()
    if progress:
        progress(2, source_rows=len(people))
    mentions, roles, diagnostics = calculate_results((row[:-1] for row in people), progress=progress)
    if progress:
        progress(10)
    provisional_skippers = list(_skipper_links(skippers, people, mentions))
    with connection:
        connection.execute("BEGIN IMMEDIATE")
        current = connection.execute("SELECT source_revision FROM person_name_patch_state WHERE id=1").fetchone()[0]
        if current != revision:
            raise ValueError("De gegevens voor de naamkoppeling zijn tijdens de berekening gewijzigd. Voer de patch opnieuw uit.")
        mentions = _check_aktecontext(connection, mentions, roles, provisional_skippers)
        if progress:
            progress(11)
        links = provisional_skippers
        status_index = MENTION_FIELDS.index("Naamkoppeling_na_beoordeling")
        summary = {
            "vermeldingen": len(mentions),
            "canonieke_namen": len(roles),
            "statussen": dict(Counter(row[status_index] or "Leeg" for row in mentions)),
            "schippers": dict(Counter(row[-2] for row in links)),
        }
        if progress:
            progress(12)
        for table, rows, width in (
            ("person_name_results", mentions, len(MENTION_FIELDS)),
            ("person_name_roles", roles, len(ROLE_FIELDS)),
            ("person_name_diagnostics", diagnostics, 3),
            ("skipper_name_links", links, 7),
        ):
            connection.execute(f"DELETE FROM {table}")
            columns = "(" + ",".join(MENTION_FIELDS) + ")" if table == "person_name_results" else ""
            connection.executemany(f"INSERT INTO {table}{columns} VALUES ({','.join('?' for _ in range(width))})", rows)
        connection.execute("""UPDATE person_name_patch_state
            SET result_revision=?, finished_at=CURRENT_TIMESTAMP, summary_json=? WHERE id=1""",
            (revision, json.dumps(summary, ensure_ascii=False)))
    return summary
