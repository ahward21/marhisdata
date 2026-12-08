"""Vergelijk canonieke persoonsnamen via de context in een Akteherkenning-project."""

import argparse
import re
import sqlite3
import sys
import unicodedata
from collections import Counter, defaultdict
from contextlib import closing
from datetime import datetime
from fnmatch import fnmatchcase
from itertools import chain, combinations, islice
from pathlib import Path
from time import perf_counter

from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


FINAL_NAME = "Canonieke_naam_inclusief_zeldzame_naamvormen"
PERSON, SHIP, SHIP_SKIPPER = "Persoon", "Scheepsnaam", "Schip + schipper"
EVIDENCE_TYPES = (SHIP_SKIPPER, SHIP, PERSON)
SKIPPER = "Schipper"
SURNAME_PARTICLES = {"van", "de", "der", "den", "vander", "vanden", "vande", "des", "du",
                     "la", "le", "les", "d", "l", "del", "von", "zu", "ten", "ter", "te", "t"}
EXCLUDED_MAIN_ROLES = {"notaris", "getuige", "ondertekenaar"}
PROCEDURAL_ROLE = re.compile(
    r"\b(?:mede[- ]*)?(?:no{1,2}tari\w*|nots?\b|getu(?:i|ij|y)g\w*|"
    r"get\.|onderteken\w*|onderteek\w*|ondergetekend\w*|signatar\w*|"
    r"attestant\w*|deposant\w*)"
)
ROLE_SEGMENTS = re.compile(r"[,;()/&\[\]]+|\s+(?:en|als|ende)\s+")
ROLE_DETAIL = re.compile(r"\b(?:van|voor|door|bij|met|te|tot|namens|betreffende)\b")
UNKNOWN_NAMES = {"onbekend", "niet vermeld", "geen", "n v t", "nvt", "unknown", "nn", "n n", "naam onbekend", "onbenoemd"}
UNKNOWN_ROLES = {"onbekend", "niet vermeld", "vermeld", "geen", "onduidelijk", "onbepaald", "unknown", "n v t", "nvt"}


def clean(value):
    return " ".join((value or "").split())


def name_key(value):
    """Vergelijk schrijfwijze zonder verschil in hoofdletters, accenten en leestekens."""
    decomposed = unicodedata.normalize("NFD", clean(value).casefold())
    plain = "".join(char for char in decomposed if not unicodedata.combining(char))
    return " ".join(re.findall(r"[^\W_]+", plain))


def known_name(*choices):
    for value in choices:
        key = name_key(value)
        if key and key not in UNKNOWN_NAMES:
            return key, clean(value)
    return "", ""


def has_procedural_role(*roles):
    segments = [ROLE_DETAIL.split(part, maxsplit=1)[0].strip()
                for role in roles for part in ROLE_SEGMENTS.split(clean(role).casefold())]
    return any(PROCEDURAL_ROLE.search(part) for part in segments)


def substantive_roles(historical, modern):
    roles = tuple(dict.fromkeys(clean(role) for role in (modern, historical) if clean(role)))
    if has_procedural_role(*roles):
        return ""
    return " / ".join(role for role in roles if name_key(role) not in UNKNOWN_ROLES)


def order_deed(deed):
    return deed[0].casefold(), float(deed[1])


def canonical_initials(name, saved):
    if saved and (letters := "".join(char for char in saved.casefold() if char.isalpha())):
        return letters
    return "".join(next((char for char in word.casefold() if char.isalpha()), "") for word in name.split())


def read_context(db_path, pattern=None):
    """Lees een consistente momentopname. Alleen de tijdelijke tabel wordt beschreven."""
    with closing(sqlite3.connect(db_path.resolve().as_uri() + "?mode=ro", uri=True)) as db:
        db.execute("BEGIN")
        db.execute("CREATE TEMP TABLE proefakten (inv TEXT, akte NUMERIC, PRIMARY KEY (inv, akte))")
        try:
            revision = db.execute(
                "SELECT source_revision, result_revision FROM person_name_patch_state WHERE id=1"
            ).fetchone()
        except sqlite3.OperationalError as error:
            if "no such table" not in str(error):
                raise
            raise ValueError("Deze database bevat geen naamkoppeling. Draai eerst de naamkoppelingspatch.") from error
        if not revision or revision[1] is None or revision[0] != revision[1]:
            raise ValueError("De naamkoppeling ontbreekt of is verouderd. Draai eerst de naamkoppelingspatch.")
        return read_connection_context(db, pattern)


def read_connection_context(db, pattern=None, *, provisional=None):
    tables = {row[0] for row in db.execute("SELECT name FROM sqlite_master WHERE type='table'")}
    if provisional is None and "person_name_roles" not in tables:
        raise ValueError("De opgeslagen hoofdrollen ontbreken. Draai eerst de naamkoppelingspatch.")
    role_rows = db.execute("""
        SELECT Canonieke_naam, Label_1, Aantal_1
        FROM person_name_roles ORDER BY Aantal_1, Canonieke_naam
    """) if provisional is None else provisional[1]
    main_roles = {}
    for name, role, count in role_rows:
        if name_key(role) in EXCLUDED_MAIN_ROLES:
            main_roles[name_key(name)] = name, role, count
    excluded_acts = defaultdict(set)
    key_pattern = clean(pattern).casefold() if pattern is not None else None
    counts, groups, saved_initials = Counter(), defaultdict(set), {}
    if provisional is None:
        mention_columns = {row[1] for row in db.execute("PRAGMA table_info(person_name_results)")}
        initials_field = "Canonieke_initialen_eindnaam" if "Canonieke_initialen_eindnaam" in mention_columns else "NULL"
        mention_rows = list(db.execute(f"""
            SELECT {FINAL_NAME}, Inventarisnummer, Aktenummer, {initials_field}, Rol, Moderne_rol
            FROM person_name_results WHERE trim(coalesce({FINAL_NAME}, '')) <> ''
        """))
    else:
        mention_rows = provisional[0]
    for name, inventory, deed, initials, role, modern_role in mention_rows:
        if not name or has_procedural_role(role, modern_role):
            continue
        name = clean(name)
        if key_pattern is None or fnmatchcase(name.casefold(), key_pattern):
            counts[name] += 1
            groups[name].add((str(inventory), deed))
            if initials:
                saved_initials[name] = initials
    if not groups and provisional is None:
        message = "Geen canonieke eindnamen gevonden" if pattern is None else f"Geen canonieke eindnamen gevonden voor {pattern!r}"
        raise ValueError(message + ".")
    initials = {name: canonical_initials(name, saved_initials.get(name)) for name in groups}

    wanted_acts = set().union(*groups.values())
    db.executemany("INSERT INTO proefakten VALUES (?,?)", wanted_acts)
    people, ships, skippers = defaultdict(dict), defaultdict(dict), defaultdict(dict)
    # Bestaande projecten zonder bronhash kunnen nog steeds worden geanalyseerd.
    stale = set()
    if {"deeds", "deed_ai_analysis"} <= tables:
        deed_columns = {row[1] for row in db.execute("PRAGMA table_info(deeds)")}
        ai_columns = {row[1] for row in db.execute("PRAGMA table_info(deed_ai_analysis)")}
        if "content_hash" in deed_columns and "analysis_source_hash" in ai_columns:
            stale = {(str(inv), deed) for inv, deed in db.execute("""
                SELECT d.inventory_id, d.deed_no
                FROM proefakten q JOIN deeds d ON d.inventory_id=q.inv AND d.deed_no=q.akte
                JOIN deed_ai_analysis a ON a.inventory_id=d.inventory_id AND a.deed_no=d.deed_no
                WHERE trim(coalesce(d.content_hash,'')) <> ''
                  AND trim(coalesce(a.analysis_source_hash,'')) <> ''
                  AND trim(d.content_hash) <> trim(a.analysis_source_hash)
            """)}
    subject_keys = {name_key(name) for name in groups} if pattern is not None else set()
    for name, inv, deed, _, role, modern_role in mention_rows:
        act = str(inv), deed
        if act not in wanted_acts:
            continue
        key, label = known_name(name)
        if act in stale or not key or key in subject_keys:
            continue
        if key in main_roles:
            excluded_acts[key].add(act)
            continue
        role_text = substantive_roles(role, modern_role)
        if role_text:
            people[act].setdefault(key, (label, set()))[1].add(role_text)
        elif provisional is not None and not has_procedural_role(role, modern_role):
            people[act].setdefault(key, (label, set()))

    ship_by_no = {}
    skipper_names = defaultdict(dict)
    if "deed_ai_ships" in tables:
        for inv, deed, number, historical, modern in db.execute("""
            SELECT s.inventory_id,s.deed_no,s.ship_no,s.scheepsnaam,s.moderne_scheepsnaam
            FROM proefakten q JOIN deed_ai_ships s ON s.inventory_id=q.inv AND s.deed_no=q.akte
        """):
            act = str(inv), deed
            key, label = known_name(modern, historical)
            if act not in stale and key:
                ship_by_no[act, number] = (key, label)
                ships[act].setdefault(key, (label, set()))

    if "deed_ai_skippers" in tables:
        if provisional is not None:
            canon_by_skipper = provisional[2]
        elif "skipper_name_links" in tables:
            canon_by_skipper = {(str(inv), deed, number): name for inv, deed, number, name in db.execute("""
                SELECT l.inventory_id,l.deed_no,l.skipper_no,l.canonical_name
                FROM proefakten q JOIN skipper_name_links l ON l.inventory_id=q.inv AND l.deed_no=q.akte
                WHERE l.status='Gekoppeld'
            """)}
        else:
            canon_by_skipper = {}
        for inv, deed, skipper_no, number, ship, historical, modern in db.execute("""
            SELECT k.inventory_id,k.deed_no,k.skipper_no,k.ship_no,k.scheepsnaam,k.naam,k.moderne_naam
            FROM proefakten q JOIN deed_ai_skippers k ON k.inventory_id=q.inv AND k.deed_no=q.akte
        """):
            act = str(inv), deed
            canon = canon_by_skipper.get((*act, skipper_no))
            if act in stale:
                continue
            key, label = ship_by_no.get((act, number)) or known_name(ship)
            if key:
                names = ships[act].setdefault(key, (label, set()))[1]
            skipper_key, skipper_label = known_name(canon, modern, historical)
            if skipper_key in main_roles:
                if key or provisional is not None:
                    excluded_acts[skipper_key].add(act)
                continue
            if skipper_key:
                if provisional is not None:
                    skipper_names[act].setdefault(skipper_key, (skipper_label, set()))
                if key:
                    names.add(skipper_label)
                    if skipper_key not in subject_keys:
                        provenance = "canoniek" if canon and skipper_label == clean(canon) else "modern/historisch"
                        skippers[act][key, skipper_key] = (f"{label} + {skipper_label}", {provenance})
    exclusions = sorted((*main_roles[key], len(acts)) for key, acts in excluded_acts.items())
    context = {SHIP_SKIPPER: skippers, SHIP: ships, PERSON: people}
    if provisional is not None:
        context[SKIPPER] = skipper_names
    return groups, counts, stale, context, exclusions, initials

def index_group(acts, context):
    index = {kind: defaultdict(dict) for kind in context}
    for act in acts:
        for kind in context:
            for key, evidence in context[kind].get(act, {}).items():
                index[kind][key][act] = evidence
    return index


def one_label(evidence):
    return min((label for label, _ in evidence.values()), key=lambda label: (label.casefold(), label))


def add_sheet(book, title, columns, rows, widths, *, wrap=False):
    """Schrijf bladen in delen wanneer de rijlimiet van Excel wordt bereikt."""
    max_data_rows = 1_048_575
    rows = iter(rows)
    part = 1
    while True:
        suffix = "" if part == 1 else f" {part}"
        sheet = book.create_sheet(title[:31 - len(suffix)] + suffix)
        sheet.freeze_panes = "C2"
        sheet.row_dimensions[1].height = 30
        for i, width in enumerate(widths, 1):
            sheet.column_dimensions[get_column_letter(i)].width = width
        header = []
        for label in columns:
            cell = WriteOnlyCell(sheet, value=label)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="24415A")
            cell.alignment = Alignment(wrap_text=True, vertical="center")
            header.append(cell)
        sheet.append(header)
        last_row = 1
        for last_row, row in enumerate(islice(rows, max_data_rows), start=2):
            values = list(row)
            if wrap:
                sheet.row_dimensions[last_row].height = 30
            for i, value in enumerate(values):
                is_formula = isinstance(value, str) and value.startswith("=")
                if is_formula or wrap:
                    cell = WriteOnlyCell(sheet, value=value)
                    if is_formula:
                        cell.data_type = "s"
                    if wrap:
                        cell.alignment = Alignment(wrap_text=True, vertical="top")
                    values[i] = cell
            sheet.append(values)
        sheet.auto_filter.ref = f"A1:{get_column_letter(len(columns))}{last_row}"
        sheet.close()
        if last_row <= max_data_rows:
            return
        try:
            rows = chain((next(rows),), rows)
        except StopIteration:
            return
        part += 1


def spelling_parts(name):
    words = name_key(name).split()
    if len(words) < 2:
        return (), "", ""
    # Behoud achtervoegsels zoals 'de Jonge' als onderdeel van de achternaam.
    suffix = " " + " ".join(words[-2:]) if len(words) >= 4 and tuple(words[-2:]) in {
        ("de", "jonge"), ("de", "oude"), ("den", "jongen"), ("den", "ouden")
    } else ""
    if suffix:
        words = words[:-2]
    surname = words.pop() + suffix
    particles = []
    while len(words) > 1 and words[-1] in SURNAME_PARTICLES:
        particles.insert(0, words.pop())
    return tuple(words), "".join(particles), surname


def spelling_distance(left, right):
    previous_two = None
    previous = list(range(len(right) + 1))
    for i, a in enumerate(left, 1):
        row = [i]
        for j, b in enumerate(right, 1):
            row.append(min(previous[j] + 1, row[j - 1] + 1, previous[j - 1] + (a != b)))
            if i > 1 and j > 1 and a == right[j - 2] and left[i - 2] == b:
                row[j] = min(row[j], previous_two[j - 2] + 1)
        previous_two, previous = previous, row
    return previous[-1]


def assess_spelling(left, right):
    given_a, particle_a, last_a = left
    given_b, particle_b, last_b = right
    if not given_a or not given_b:
        return None, None, "Onvolledige naam"
    if len(given_a) != len(given_b):
        return None, None, "Verschillend aantal voornamen"
    if particle_a != particle_b:
        return None, None, "Verschillend tussenvoegsel"
    if any(len(word) < 2 for word in (*given_a, *given_b)):
        return None, None, "Afgekorte voornaam"
    given_edits = 0
    for a, b in zip(given_a, given_b):
        if a != b:
            if min(len(a), len(b)) < 4:
                return None, None, "Korte voornamen verschillen"
            given_edits += spelling_distance(a, b)
            if given_edits > 1:
                return None, None, "Voornamen verschillen meer dan één letterbewerking"
    length = min(len(last_a), len(last_b))
    surname_limit = 3 if length >= 8 else 2 if length >= 6 else 1
    if abs(len(last_a) - len(last_b)) > surname_limit:
        return given_edits, None, f"Achternamen verschillen te veel in lengte (grens: {surname_limit})"
    surname_edits = spelling_distance(last_a, last_b)
    if surname_edits > surname_limit:
        return given_edits, surname_edits, f"Achternamen verschillen te veel (grens: {surname_limit})"
    if surname_edits + given_edits > 3:
        return given_edits, surname_edits, "Meer dan drie letterbewerkingen in de hele naam"
    return given_edits, surname_edits, ""


# Deze varianten geven een kandidaat voor beoordeling, geen identificatie.
GIVEN_VARIANTS = (
    {"gerrit", "gerard", "gerardus"},
    {"willem", "william", "guillaume", "guilliam", "guiljaam", "guiljelmo", "guillimo"},
    {"pieter", "peter", "petrus", "petro", "pierre", "pedro", "pietro"},
    {"hendrik", "hendrick", "henri", "henrico", "henry", "heinrich", "enrique"},
    {"jan", "joan", "johan", "johannes", "joannes", "jean", "john", "juan", "giovanni"},
    {"jacob", "jacobus", "jakob", "jacques", "james"},
)
PARTICLE_VARIANTS = {"vanden": "van", "vande": "van", "d": "de", "t": "te"}


def filter_spelling(name):
    given, part, last = spelling_parts(re.sub(r"\bvandr[.:]?(?=\s)", "vander", name, flags=re.IGNORECASE))
    return given, PARTICLE_VARIANTS.get(part, part), last


def compare_given(a, b):
    if a == b:
        return "gelijk"
    if any(a in variants and b in variants for variants in GIVEN_VARIANTS):
        return "voornaamvariant"
    short, long = sorted((a, b), key=len)
    if len(short) == 1 and long.startswith(short):
        return "initiaal"
    if len(short) >= 3 and len(long) > len(short) and long.startswith(short):
        return "afgekorte voornaam"
    if len(short) >= 4 and len(long) - len(short) >= 2 and long.startswith(short[:3]):
        letters = iter(long)
        if all(char in letters for char in short) or long.startswith(short[:-1]) and len(short) >= 5:
            return "samentrekking van voornaam"
    if len(short) >= 5 and a[:2] == b[:2] and spelling_distance(a, b) <= 2:
        return "spellingvariant voornaam"
    if len(short) >= 4 and a[0] == b[0] and spelling_distance(a, b) == 1:
        return "één letterverschil in voornaam"
    return ""


def assess_second_filter(left, right, parts_left, parts_right):
    given_a, particle_a, last_a = parts_left
    given_b, particle_b, last_b = parts_right
    if not given_a or not given_b:
        a, b = ("".join(name_key(name).split()) for name in (left, right))
        if min(len(a), len(b)) >= 8 and a[:5] == b[:5] and spelling_distance(a, b) <= 3:
            return True, "Compacte of aaneengeschreven naam met dezelfde aanloop en hoogstens drie letterbewerkingen"
        return False, "Onvoldoende overeenkomst tussen de compacte naamvormen"
    if len(given_a) != len(given_b) or particle_a != particle_b:
        return False, "Voornamen of tussenvoegsel blijven te verschillend"

    given_matches = [compare_given(a, b) for a, b in zip(given_a, given_b)]
    if not all(given_matches):
        return False, "Voornamen verschillen te veel, ook na vergelijking van varianten en afkortingen"

    short, long = sorted((last_a, last_b), key=len)
    edits = spelling_distance(short, long)
    if edits == 0:
        surname_match = "gelijke achternaam"
    elif len(short) >= 6 and len(long) - len(short) >= 2 and long.startswith(short):
        surname_match = "verkorte achternaam"
    elif edits == 1 or (edits == 2 and len(short) >= 4 and short[:3] == long[:3]):
        surname_match = f"achternaam met {edits} letterbewerking(en)"
    elif (edits <= 3 and len(short) >= 6 and short[:4] == long[:4]
          and len(short) / len(long) >= 0.65):
        surname_match = f"achternaam met dezelfde aanloop en {edits} letterbewerkingen"
    else:
        return False, "Achternamen blijven te verschillend"
    if "initiaal" in given_matches and edits > 1:
        return False, "Een enkele initiaal geeft onvoldoende steun bij deze achternaamafwijking"
    given_reason = ", ".join(dict.fromkeys(match for match in given_matches if match != "gelijk")) or "gelijke voornamen"
    return True, f"{given_reason.capitalize()} en {surname_match}"


def pairs_with_equal_initials(names, initials):
    buckets = defaultdict(list)
    for name in names:
        if initials[name]:
            buckets[initials[name]].append(name)
    for members in buckets.values():
        yield from combinations(members, 2)


def shared_keys(kind, left, right, subject_keys):
    keys = left.keys() & right.keys()
    if kind == PERSON:
        return keys - subject_keys
    if kind == SHIP_SKIPPER:
        return {key for key in keys if key[1] not in subject_keys}
    return keys


def filter_with_context(left, right, second_spellings, first_reason):
    if not first_reason:
        return 1, "Naamspelling voldoet aan filter 1"
    for name in (left, right):
        if name not in second_spellings:
            second_spellings[name] = filter_spelling(name)
    possible, reason = assess_second_filter(left, right, second_spellings[left], second_spellings[right])
    return (2 if possible else 0), reason


def check_deed_context(db, provisional, reference_acts, deeds_to_check):
    """Vergelijk iedere N-akte met andere Y-akten van dezelfde eindnaam."""
    if not deeds_to_check:
        return {}
    db.execute("CREATE TEMP TABLE proefakten (inv TEXT, akte NUMERIC, PRIMARY KEY (inv, akte))")
    try:
        _, _, stale, context, _, _ = read_connection_context(db, provisional=provisional)
    finally:
        db.execute("DROP TABLE temp.proefakten")

    support = {}
    for canonical, acts in deeds_to_check.items():
        anchors = reference_acts.get(canonical, set()) - stale
        if not anchors:
            continue
        reference = index_group(anchors, context)
        subject_key = name_key(canonical)
        for act in acts - stale:
            evidence = {}
            for kind, by_act in context.items():
                matches = []
                for key, (label, _) in by_act.get(act, {}).items():
                    if kind in (PERSON, SKIPPER) and key == subject_key:
                        continue
                    if kind == SHIP_SKIPPER and key[1] == subject_key:
                        continue
                    found_in = reference[kind].get(key)
                    if found_in and (len(found_in) > 1 or act not in found_in):
                        matches.append(label)
                if matches:
                    evidence[kind] = matches
            if evidence:
                strong = SHIP_SKIPPER in evidence or {SHIP, PERSON} <= evidence.keys()
                details = "; ".join(
                    f"{kind}: {len(labels)} ({', '.join(sorted(labels, key=str.casefold)[:3])})"
                    for kind, labels in evidence.items()
                )
                support[canonical, act] = (2 if strong else 1, f"Gedeeld met andere Y-akten: {details}.")
    return support


def make_report(db_path, pattern, groups, counts, stale, context, exclusions, initials):
    book = Workbook(write_only=True)
    names = sorted(groups, key=lambda name: (-counts[name], name.casefold(), name))
    indicators, matches, references, joint = [], [], [], []
    projectwide = pattern is None
    bucket_sizes = Counter(initials.values()) if projectwide else {}
    indexed = {name: index_group(acts, context) for name, acts in groups.items()
               if not projectwide or (initials[name] and bucket_sizes[initials[name]] > 1)}
    pairs = pairs_with_equal_initials(names, initials) if projectwide else combinations(names, 2)
    spellings = {name: spelling_parts(name) for name in indexed}
    identity_keys = {name: name_key(name) for name in indexed} if projectwide else {}
    second_spellings = {}
    for left, right in pairs:
        given_edits, surname_edits, reason = assess_spelling(spellings[left], spellings[right])
        subject_keys = {identity_keys[left], identity_keys[right]} if projectwide else set()
        jointly = groups[left] & groups[right]
        separate = Counter()
        common = Counter()
        for kind in EVIDENCE_TYPES:
            left_index, right_index = indexed[left][kind], indexed[right][kind]
            for key in sorted(shared_keys(kind, left_index, right_index, subject_keys)):
                left_acts, right_acts = left_index[key], right_index[key]
                independent_left, independent_right = left_acts.keys() - jointly, right_acts.keys() - jointly
                independent = bool(independent_left and independent_right)
                common[kind] += 1
                separate[kind] += independent
                label = one_label(left_acts)
                matches.append((left, right, kind, label, one_label(right_acts), len(left_acts), len(right_acts),
                                len(independent_left), len(independent_right), "Ja" if independent else "Nee"))
                for side, acts in (("A", left_acts), ("B", right_acts)):
                    for act in sorted(acts, key=order_deed):
                        act_label, notes = acts[act]
                        references.append((left, right, kind, label, side, *act, act_label,
                                           "Ja" if act in jointly else "Nee", " / ".join(sorted(notes))))
        for act in sorted(jointly, key=order_deed):
            joint.append((left, right, *act, "Ja" if act in stale else "Nee"))

        if separate[SHIP_SKIPPER] or (separate[SHIP] and separate[PERSON]):
            verdict = "Met meerdere kenmerken vergelijken" if jointly else "Sterke kandidaat voor controle"
        elif separate[SHIP] or separate[PERSON]:
            verdict = "Gedeelde context controleren"
        elif common:
            verdict = "Alleen overlap zonder aparte akten aan beide kanten"
        elif jointly:
            verdict = "Alleen akten met beide namen"
        else:
            verdict = "Geen gedeelde context gevonden"
        second_flag = second_reason = None
        if reason and common:
            stage, second_reason = filter_with_context(left, right, second_spellings, reason)
            second_flag = "Y" if stage else "N"
        indicators.append((left, right, "N" if reason else "Y", "Y" if common else "N",
                           counts[left], counts[right], len(groups[left]), len(groups[right]),
                           len(jointly), *(separate[kind] for kind in EVIDENCE_TYPES),
                           *(common[kind] for kind in EVIDENCE_TYPES), verdict, reason, given_edits, surname_edits,
                           second_flag, second_reason))

    indicators.sort(key=lambda row: (row[2] != "Y", row[3] != "Y", row[-2] != "Y", -row[9], -row[10], -row[11],
                                    row[8], row[0], row[1]))
    add_sheet(book, "Naamparen", ("Canonieke naam A", "Canonieke naam B", "Filter", "Overeenkomsten",
        "Vermeldingen A", "Vermeldingen B", "Akten A", "Akten B", "Akten met beide namen",
        "Schip + schipper in aparte akten", "Scheepsnamen in aparte akten", "Personen in aparte akten",
        "Schip + schipper totaal", "Scheepsnamen totaal", "Personen totaal", "Beoordeling",
        "Reden filter", "Letterafstand voornamen", "Letterafstand achternaam", "Filter 2", "Reden filter 2"), indicators,
        [28, 28, 11, 18, 15, 15, 13, 13, 16, 23, 23, 21, 20, 19, 17, 58, 68, 21, 21, 12, 72])
    add_sheet(book, "Overeenkomsten", ("Canonieke naam A", "Canonieke naam B", "Type", "Vorm A", "Vorm B",
        "Akten A", "Akten B", "Aparte akten A", "Aparte akten B", "Aparte akten aan beide kanten"),
        matches, [28, 28, 20, 36, 36, 14, 14, 18, 18, 22])
    add_sheet(book, "Vindplaatsen", ("Canonieke naam A", "Canonieke naam B", "Type", "Overeenkomst",
        "Kant", "Inventarisnummer", "Aktenummer", "Naam in aktegegevens", "Akte met beide namen",
        "Rollen, schippers of naambron"), references, [28, 28, 20, 34, 9, 18, 16, 34, 21, 55])
    add_sheet(book, "Akten met beide namen", ("Canonieke naam A", "Canonieke naam B", "Inventarisnummer",
        "Aktenummer", "Analyse verouderd"), joint, [30, 30, 20, 16, 22])
    add_sheet(book, "Gevonden namen", ("Canonieke naam", "Vermeldingen", "Akten",
        "Akten met verouderde analyse", "Canonieke initialen"),
        ((name, counts[name], len(groups[name]), len(groups[name] & stale),
          "".join(char + "." for char in initials[name])) for name in names), [34, 18, 15, 30, 21])
    add_sheet(book, "Uitgesloten hoofdrollen",
        ("Canonieke naam", "Opgeslagen hoofdrol", "Vermeldingen hoofdrol in project", "Uitgesloten in aantal akten"),
        exclusions, [35, 22, 24, 24])
    add_sheet(book, "Werkwijze", ("Onderdeel", "Toelichting"), (
        ("Projectdatabase", str(db_path)),
        ("Selectie", "Hele project, binnen gelijke canonieke initialen" if projectwide else pattern),
        ("Naamparen", len(indicators)),
        ("Filter", "Y als het paar door het spellingfilter komt, anders N. Een lege letterafstand betekent dat de berekening eerder stopte."),
        ("Overeenkomsten", "Y bij minstens één gedeelde persoon, scheepsnaam of combinatie van schip en schipper. Bij alleen dezelfde akte staat N. Die akten staan in een eigen kolom."),
        ("Filter 2", "Alleen uitgevoerd bij Filter=N en Overeenkomsten=Y. Y betekent dat de ruimere vergelijking een mogelijke naamvariant vindt. Controleer de akten vóór een samenvoeging. In andere gevallen blijft dit veld leeg."),
        ("Projectbrede vergelijking", "Alle paren binnen dezelfde canonieke initialen worden beoordeeld. Bij ontbrekende eindinitialen worden ze afgeleid uit de eindnaam."),
        ("Akten", "Aantal unieke combinaties van inventarisnummer en aktenummer. Aparte akten bevatten slechts één van de twee onderzochte namen."),
        ("Gedeelde akte", "Bekijk de tekst als beide eindnamen in dezelfde akte voorkomen. Het kunnen twee personen zijn, of twee vermeldingen van één persoon."),
        ("Personen", "Vergeleken op canonieke eindnaam, met een filter op de rol per akte. De onderzochte namen zelf zijn weggelaten."),
        ("Opgeslagen hoofdrollen", "Personen met notaris, getuige of ondertekenaar als projectbrede hoofdrol (Label_1) tellen nergens mee als persoon of schipper, ook als in de akte een andere rol staat. De scheepsnaam telt wel mee."),
        ("Schepen", "Moderne scheepsnaam indien beschikbaar, anders historische scheepsnaam. Dezelfde naam kan bij meerdere schepen horen."),
        ("Schip + schipper", "Gekoppeld via het scheepsnummer in dezelfde akte, zo nodig via de scheepsnaam bij de schipper. Canonieke schippersnaam indien gekoppeld, anders modern of historisch."),
        ("Spellingfilter", "Gelijk aantal voluit geschreven voornamen en hetzelfde tussenvoegsel. Maximaal één letterbewerking in de voornamen en maximaal drie in de hele naam."),
        ("Achternaam", "Maximaal één bewerking tot 5 tekens, twee bij 6–7 en drie vanaf 8. Een verwisseling van twee aangrenzende letters telt als één bewerking."),
        ("Contextnamen", "Gedeelde personen, schepen en schippers worden op genormaliseerde naam vergeleken. Hoofdletters, accenten en leestekens tellen niet mee."),
        ("Verouderde analyse", "Bij afwijkende, ingevulde bronhashes zijn de gegevens uit de akte niet meegeteld als bewijs."),
        ("Beoordeling", "De rangschikking ondersteunt handmatige controle. Geen wijzigingen in de projectdatabase."),
    ), [26, 105], wrap=True)
    return book, len(indicators)


def main():
    parser = argparse.ArgumentParser(description=__doc__ + " Standaard wordt het hele project binnen gelijke canonieke initialen vergeleken.")
    parser.add_argument("database", type=Path, help="Pad naar project.db")
    scope = parser.add_mutually_exclusive_group()
    scope.add_argument("--naam", help="Beperk de vergelijking tot een naam of wildcardpatroon")
    scope.add_argument("--alle-initialen", action="store_true", help="Vergelijk projectbreed binnen gelijke canonieke initialen (standaard)")
    parser.add_argument("--uitvoer", type=Path, help="Pad naar een nieuw .xlsx-bestand")
    args = parser.parse_args()
    started = perf_counter()
    pattern = args.naam
    output = args.uitvoer or Path(f"Naamvergelijking_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
    if output.suffix.lower() != ".xlsx":
        parser.error("--uitvoer moet eindigen op .xlsx")
    try:
        if not args.database.is_file():
            raise ValueError(f"Projectdatabase niet gevonden: {args.database}")
        groups, counts, stale, context, exclusions, initials = read_context(args.database, pattern)
        if pattern is None:
            print(f"{len(groups)} eindnamen geladen. Vergelijking per groep met gelijke initialen…", flush=True)
        with output.open("xb") as file:
            try:
                book, pair_count = make_report(args.database, pattern, groups, counts, stale, context, exclusions, initials)
                try:
                    book.save(file)
                finally:
                    book.close()
            except Exception:
                file.close()
                output.unlink()
                raise
    except (ValueError, sqlite3.Error, OSError) as error:
        print(f"Fout: {error}", file=sys.stderr)
        return 1
    print(f"{len(groups)} canonieke namen, {sum(counts.values())} vermeldingen, {pair_count} naamparen.")
    print(f"Looptijd: {perf_counter() - started:.1f} seconden. Rapport: {output.resolve()}")
    if len(groups) < 2:
        print("Er is maar één eindnaam gevonden. Er zijn geen naamparen te vergelijken.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
