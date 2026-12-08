"""Verwerk een Excel-rapport met persoonsvermeldingen.

Gebruik: python canonieke_namen.py invoer.xlsx [uitvoer.xlsx]
Vereist Python 3.10+ en openpyxl.

Het oorspronkelijke werkblad Personen volstaat. Het script zet historische
namen in kleine letters, berekent initialen en observatiefrequenties, splitst
de namen en schrijft twee rondes canonieke koppelingen en de frequentieverdeling
naar een nieuw Excel-bestand. Een eerder voorbereid werkblad werkt ook.
Naamvormen met minstens twee observaties gaan door de hoofdrondes.
Afsluitende rolaanduidingen worden vóór de telling uit de naam verwijderd.
De bronwaarde blijft beschikbaar in Historische_naam_origineel.
Na minstens twee naamwoorden gaat een afzonderlijk van met de rest naar Plaats.
De vergelijking gebruikt de naam zonder dit plaatsdeel.
De tweede ronde vergelijkt de canonieke namen uit alle statussen van de
eerste ronde, ook bij verschillende initialen. Ze gebruikt spelling en
de context van de onderliggende records. De nieuwe initialen blijven zichtbaar.
Bij gelijke koppelscores kiest ronde 2 de kandidaat met de meeste vermeldingen
uit ronde 1. Bij gelijke aantallen blijft de koppeling onzeker.
Bij een afgekorte of ontbrekende achternaam kiest ronde 2 als
referentiespelling de meest voorkomende volledige naamvorm uit de groep.
Na herstel van een afkorting vergelijkt ronde 2 die groep opnieuw met
grotere groepen op spelling, moderne namen, rol en inventaris.
Een extra controle kan een kleine achternaamvariant koppelen via een eerder
gekoppelde schrijfwijze van dezelfde persoonsnaam.
Volledige naamvarianten met één of twee letterafwijkingen kunnen in ronde 2
ook zonder identieke moderne naam aan dezelfde groep worden gekoppeld.
Een zwakke kandidaat met een korte achternaam, een andere beginletter
en twee of meer letterafwijkingen blijft alleen staan bij een gedeelde moderne naam.
Daarna splitst het script de canonieke namen uit ronde 2 en vergelijkt het
de voornamen en achternamen afzonderlijk. De vergelijking maakt voorstellen.
Na beoordeling krijgt elke uiteindelijke canonieke naam één groepsstatus.
Een voornaam van maximaal twee letters kan worden uitgebreid met een langere
naamvorm met dezelfde beginletters en een overeenkomende achternaam.
Pr. wordt gelezen als initiaal P en A.B. als de initialen van twee voornamen.
Bekende Nederlandse en buitenlandse voornaamvarianten worden per naamdeel
vergeleken, met achternaam en context als aanvullende aanwijzingen.
Een canonieke naam die uit één woord bestaat krijgt de status Eénwoordige naam.
De uiteindelijke naam wordt ook gesplitst in voornamen, tussenvoegsel en achternaam.
Naamvormen met precies één observatie worden daarna vergeleken met de
beoordeelde volledige namen en de reeds gekoppelde spellingvarianten.
Bij minstens één kandidaat wordt de hoogst gerangschikte naam gekoppeld.
Bij resterende namen vergelijkt het script ook de letters na de eerste
voornaam zonder spaties en kan het een groep van zeldzame vormen maken.
De status van de zeldzame naamvorm wordt overgenomen in Naamkoppeling_na_beoordeling zodra deze is ingevuld.
Met --alleen-lettervergelijking gebruikt het de bestaande ronde 2-kolom.
Het script leidt interne groepen en losse kandidaten af uit de resterende
vermeldingen met Geen kandidaat en vergelijkt ze met bestaande eindnamen.
Met --interne-naamgroepen kun je desgewenst bestaande voorstellen importeren.
Losse kandidaten krijgen de eindstatus Gegroepeerd losse kandidaten.
Rollen per naam toont maximaal vier genormaliseerde rollabels per eindnaam.
Na alle vergelijkingen krijgt Geen kandidaat de eigen naamvorm als eindnaam.

De vergelijking gebruikt historische en moderne naamvormen, initialen,
rollen en inventaris- en aktenummers. Overeenkomstige rollen leveren extra
bewijs. Dezelfde regels gelden voor iedere naam. Twijfelgevallen dragen
de status Te controleren.
"""

import argparse
from collections import Counter, defaultdict
from functools import lru_cache
from itertools import combinations
from pathlib import Path
import re
import unicodedata

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

MIN_MAIN_OBSERVATIONS = 2
LOOSE_CANDIDATES_STATUS = "Gegroepeerd losse kandidaten"
ROLE_REPORT_SHEET = "Rollen per naam"

def text(value):
    return " ".join((value or "").casefold().split())

@lru_cache(None)
def tokens(value):
    decomposed = unicodedata.normalize("NFD", text(value))
    return tuple(re.findall(r"[^\W\d_]+", "".join(c for c in decomposed if not unicodedata.combining(c))))

def fold_word(word):
    for old, new in (("ij", "y"), ("uy", "ui"), ("ck", "k"), ("ae", "aa"), ("gh", "g"), ("dt", "t")):
        word = word.replace(old, new)
    return word

def spelling(name):
    return tuple(map(fold_word, tokens(name)))


GIVEN_NAME_VARIANTS = {
    fold_word(name): group[0]
    for group in (
        ("jan", "joan", "johan", "johann", "johannes", "joannes", "jean", "john", "juan", "giovanni"),
        ("pieter", "peter", "petrus", "pierre", "pedro", "pietro"),
        ("hendrik", "hendrick", "henri", "henry", "heinrich", "enrique"),
        ("willem", "wilhelm", "guillaume", "william", "guillermo"),
        ("jacob", "jacobus", "jakob", "jacques", "james", "giacomo"),
    )
    for name in group
}


@lru_cache(maxsize=65536)
def given_variant_key(given):
    return tuple(GIVEN_NAME_VARIANTS.get(word, word) for word in spelling(given))

@lru_cache(maxsize=65536)
def distance(a, b):
    previous2 = None
    previous = list(range(len(b) + 1))
    for i, first in enumerate(a, 1):
        row = [i]
        for j, second in enumerate(b, 1):
            row.append(min(previous[j] + 1, row[j - 1] + 1, previous[j - 1] + (first != second)))
            if i > 1 and j > 1 and first == b[j - 2] and second == a[i - 2]:
                row[-1] = min(row[-1], previous2[j - 2] + 1)
        previous2, previous = previous, row
    return previous[-1]

ROLE_PATTERNS = {
    "notaris": r"\b(?:no{1,2}tari(?:s|us)|nots)\b",
    "getuige": r"\b(?:getu(?:ij|i|y)g\w*\b|get\.)",
    "ondertekenaar": r"\bonderteken\w*\b",
    "koopman": r"\b(?:koopman|coopman|kooplieden|merchant)\b",
    "schipper": r"\b(?:schipper|kapitein|stuurman|schipsmeester)\b",
    "procureur": r"\bprocureur\b",
    "advocaat": r"\badvoc(?:aat|aet)\b",
    "ambachtsheer": r"\b(?:erf)?ambachtsheer\b",
    "familie": r"\b(?:zoon|dochter|echtgenote|weduwe|huisvrouw)\b",
}

PROFESSIONAL_ROLES = ROLE_PATTERNS.keys() - {"familie"}
SPECIFIC_ROLES = {"procureur", "advocaat", "ambachtsheer"}

def role_tags(role, modern_role):
    value = text(role) + " " + text(modern_role)
    return {role for role, pattern in ROLE_PATTERNS.items() if re.search(pattern, value)}

class Form:
    def __init__(self, name, initials):
        self.name = name
        self.given_name, particle, surname = split_canonical_name(name)
        self.short_given = given_abbreviation(self.given_name)
        self.given_spelling = spelling(self.given_name)
        self.given_variant = given_variant_key(self.given_name)
        self.surname_parts = "".join(spelling(particle)), "".join(spelling(surname))
        self.initials = initials
        self.tokens = tokens(name)
        self.spelling = spelling(name)
        self.compact_spelling = "".join(self.spelling)
        self.letters = "".join(self.tokens)
        self.letter_mask = sum(1 << index for index in {ord(letter) % 64 for letter in self.letters})
        self.modern = Counter()
        self.roles = Counter()
        self.inventories = set()
        self.n = 0

    def add(self, row):
        self.n += 1
        self.modern[tokens(split_place(row[5])[0])] += 1
        tags = role_tags(row[4], row[7])
        self.roles.update(tags)
        self.inventories.add(row[0])

    def dominant(self, role):
        return self.roles[role] >= self.n * 0.60

def collect_groups(rows, *, across_initials=False):
    groups = defaultdict(dict)
    for row in rows:
        if (row[8] or 0) < MIN_MAIN_OBSERVATIONS:
            continue
        initials, name = row[3] or "", text(row[2])
        group = groups["" if across_initials else initials]
        if name not in group:
            group[name] = Form(name, initials)
        group[name].add(row)
    return groups


def first_relation(a, b):
    if a.tokens[0] == b.tokens[0]:
        return "gelijk"
    x, y = a.spelling[0], b.spelling[0]
    if x == y:
        return "spelling"
    short, long = sorted((x, y), key=len)
    raw_first = (a.name.split()[0], b.name.split()[0])
    if long.startswith(short) and (len(short) > 1 or any(w.endswith((".", ":")) for w in raw_first)):
        return "afkorting"
    if distance(x, y) <= 1 and min(len(x), len(y)) >= 4:
        return "nabij"
    return "verschillend"

def shared_modern(a, b):
    for value in a.modern.keys() & b.modern.keys():
        if len(value) < 2 or min(len(value[0]), len(value[-1])) < 3:
            continue
        if a.modern[value] >= max(2, a.n * 0.25) and b.modern[value] >= max(2, b.n * 0.25):
            return True
    return False

def lexical(a, b):
    first = first_relation(a, b)
    middle = a.spelling[1:-1] == b.spelling[1:-1]
    x, y = a.spelling[-1], b.spelling[-1]
    d = distance(x, y)
    similarity = 1 - d / max(len(x), len(y))
    short, long = sorted((x, y), key=len)
    last_abbrev = len(short) >= 4 and long.startswith(short) and any(f.name.endswith((".", ":")) for f in (a, b))
    return first, middle, d, similarity, last_abbrev

def shared_role_bonus(a, b):
    shared = {
        role for role in a.roles.keys() & b.roles.keys() & PROFESSIONAL_ROLES
        if a.dominant(role) and b.dominant(role)
    }
    if shared & SPECIFIC_ROLES:
        return 2
    if shared:
        return 1
    return 0


def with_role_bonus(score, reason, bonus):
    if bonus:
        return score + bonus, reason + " en overeenkomstige rol"
    return score, reason


def evidence(a, b):
    if not a.initials or min(len(a.tokens), len(b.tokens)) < 2:
        return 0, ""
    if not compatible_given_abbreviations(a, b):
        return 0, ""
    first, middle, d, similarity, last_abbrev = lexical(a, b)
    common = a.inventories & b.inventories
    modern = shared_modern(a, b)
    exact = a.tokens == b.tokens
    near = d <= 1 and min(len(a.spelling[-1]), len(b.spelling[-1])) >= 4
    bonus = shared_role_bonus(a, b)
    recurring = max(a.n, b.n) >= 35 and bool(common)
    same_context = bool(common) and bool(bonus)
    clear_fore = first in ("gelijk", "spelling")
    relation = first != "verschillend"
    plausible = (modern and (relation or (middle and d == 0))) or (middle and ((clear_fore and (similarity >= .58 or last_abbrev)) or (relation and (near or d == 0 or last_abbrev)) or (d == 0 and same_context)))
    if not plausible and not exact:
        return 0, ""
    if exact:
        return with_role_bonus(9, "Zelfde woorden, verschil in leestekens", bonus)
    if modern and common and middle and relation and (similarity >= .58 or last_abbrev):
        return with_role_bonus(8, "Overeenkomstige moderne naam en inventaris", bonus)
    if middle and clear_fore and d == 0 and (common or modern):
        return with_role_bonus(7, "Spellingvariant met overeenkomstige aktecontext", bonus)
    if middle and recurring and relation and (d == 0 or (clear_fore and (near or similarity >= .69 or last_abbrev)) or (first == "afkorting" and (near or last_abbrev))):
        return with_role_bonus(4, "Spellingvariant met gedeelde inventaris", bonus)
    if middle and common and clear_fore and near and min(len(a.spelling[-1]), len(b.spelling[-1])) >= 6:
        return with_role_bonus(4, "Klein spellingverschil met gedeelde inventaris", bonus)
    return 2, "Mogelijke spellingvariant, context onvoldoende"

def evidence_across_initials(a, b):
    if a.initials == b.initials:
        return evidence(a, b)
    if not a.tokens or not b.tokens:
        return 0, ""

    compact_match = a.compact_spelling == b.compact_spelling
    if min(len(a.tokens), len(b.tokens)) < 2 and not compact_match:
        return 0, ""

    first_a, first_b = a.spelling[0], b.spelling[0]
    last_a, last_b = a.spelling[-1], b.spelling[-1]
    last_distance = distance(last_a, last_b) if abs(len(last_a) - len(last_b)) <= 2 else 3
    modern = shared_modern(a, b)
    if not (compact_match or modern or last_distance <= 2):
        return 0, ""

    common = bool(a.inventories & b.inventories)
    recurring = common and max(a.n, b.n) >= 35
    same_middle = "".join(a.spelling[1:-1]) == "".join(b.spelling[1:-1])
    first_distance = distance(first_a, first_b) if abs(len(first_a) - len(first_b)) <= 2 else 3
    close_first = first_distance == 0 or min(len(first_a), len(first_b)) >= 5 and first_distance == 1
    close_last = last_distance == 0 or min(len(last_a), len(last_b)) >= 5 and last_distance == 1
    possible = (compact_match or
                (close_first and last_distance <= 2) or
                (last_distance == 0 and first_distance <= 2 and min(len(first_a), len(first_b)) >= 4) or
                (modern and (first_distance <= 2 or close_last)))
    if not possible:
        return 0, ""
    bonus = shared_role_bonus(a, b)
    if compact_match and common and (modern or min(len(a.tokens), len(b.tokens)) >= 2 or recurring and bonus):
        return with_role_bonus(9, "Dezelfde naam na normalisatie van spelling en spaties", bonus)
    if modern and common and close_last and (close_first or same_middle and first_distance <= 2):
        return with_role_bonus(8, "Overeenkomstige moderne naam en inventaris ondanks verschillende initialen", bonus)
    if recurring and same_middle and ((last_distance == 0 and close_first) or (first_distance == 0 and close_last)):
        return with_role_bonus(4, "Klein spellingverschil met gedeelde inventaris", bonus)
    return 2, "Mogelijke variant met andere initialen, context onvoldoende"

def short_surname_onset_differs(a, b):
    return bool(a and b and max(len(a), len(b)) <= 5 and a[0] != b[0])


def evidence_round_two(a, b):
    if not compatible_given_abbreviations(a, b):
        return 0, ""
    score, reason = score_name_pair(a, b)
    if a.given_variant and a.given_variant == b.given_variant and a.given_spelling != b.given_spelling:
        prefix, surname = a.surname_parts
        other_prefix, other_surname = b.surname_parts
        common = bool(a.inventories & b.inventories)
        if surname and other_surname and prefix == other_prefix:
            edits = surname_spelling_distance(surname, other_surname)
            modern = shared_modern(a, b)
            bonus = shared_role_bonus(a, b)
            if (edits == 0 and (common or modern)
                    or edits in (1, 2) and (modern or common and bonus)):
                variant = with_role_bonus(7 - edits, "Bekende voornaamvarianten met passende achternaam en context", bonus)
                if variant[0] > score:
                    return variant
    if score < 5 and min(a.n, b.n) == MIN_MAIN_OBSERVATIONS:
        compact = compact_rare_name(a.name)
        if compact[0] and compact == compact_rare_name(b.name):
            return with_role_bonus(8, "Naam gelijk na normalisatie zonder spaties", shared_role_bonus(a, b))
    if 0 < score < 5 and min(len(a.tokens), len(b.tokens)) >= 2:
        last_a, last_b = a.tokens[-1], b.tokens[-1]
        if (short_surname_onset_differs(last_a, last_b)
                and distance(last_a, last_b) >= 2 and not shared_modern(a, b)):
            return 0, ""
    return score, reason


def score_name_pair(a, b):
    existing = evidence_across_initials(a, b)
    if existing[0] >= 5:
        return existing
    if min(len(a.tokens), len(b.tokens)) < 2:
        return existing
    if abs(len(a.letters) - len(b.letters)) > 2 or (a.letter_mask ^ b.letter_mask).bit_count() > 4:
        return existing

    edits = distance(a.letters, b.letters)
    if edits not in (1, 2):
        return existing
    initial_a, initial_b = abbreviation(a.name.split()[0]), abbreviation(b.name.split()[0])
    if edits == 1 and initial_a and initial_a == initial_b and a.spelling[1:-1] == b.spelling[1:-1]:
        same_surname = a.spelling[-1] == b.spelling[-1]
        if (min(len(a.spelling[-1]), len(b.spelling[-1])) >= 4
                and (same_surname or (a.tokens[0] == b.tokens[0]
                                     and a.spelling[-1][0] == b.spelling[-1][0]))
                and len(a.inventories & b.inventories) >= 2):
            for role in ("notaris", "getuige", "ondertekenaar", "schipper"):
                if a.roles[role] >= 2 and b.roles[role] >= 2:
                    return 6 + same_surname, "Zelfde initiaal, één letterverschil en gedeelde rol in meerdere inventarissen"

    first_a, first_b = a.spelling[0], b.spelling[0]
    last_a, last_b = a.spelling[-1], b.spelling[-1]
    first_length = min(len(first_a), len(first_b))
    last_length = min(len(last_a), len(last_b))
    same_first = first_a == first_b
    same_last = last_a == last_b
    same_middle = a.spelling[1:-1] == b.spelling[1:-1]
    same_inventory = bool(a.inventories & b.inventories)
    modern = shared_modern(a, b)
    bonus = shared_role_bonus(a, b)
    changed_surname_start = (edits == 2 and len(last_a) == len(last_b) and last_length >= 5
                             and last_a[0] != last_b[0] and last_a[1] != last_b[1])

    surname_variant = same_first and same_middle and first_length >= 2 and (
        edits == 1 and last_length >= 3 and (first_length >= 4 or last_length >= 4 or modern)
        or edits == 2 and last_length >= 5 and (same_inventory or last_length >= 7 or modern)
    )
    given_variant = same_last and same_middle and last_length >= 3 and (
        first_length >= 4 and edits == 1
        or first_length >= 5 and edits == 2 and (same_inventory or modern)
    )
    two_parts_vary = (same_middle and same_inventory and first_length >= 4 and last_length >= 5
                      and distance(first_a, first_b) <= 1 and distance(last_a, last_b) <= 1)
    particle_variant = same_first and same_last and first_length >= 3 and last_length >= 4
    if not (modern or surname_variant or given_variant or two_parts_vary or particle_variant):
        return 2, f"{edits} letterafwijking(en), te weinig onderscheidende naamgegevens"

    score = 5 + (edits == 1) + bool(same_inventory) + 2 * bool(modern)
    if changed_surname_start and not modern:
        score = 4
    detail = "1 letterafwijking" if edits == 1 else "2 letterafwijkingen"
    if modern:
        detail += " en overeenkomstige moderne naam"
    elif same_inventory:
        detail += " en gedeelde inventaris"
    return with_role_bonus(score, detail, bonus)

def title(name):
    particles = {"van", "vander", "vanden", "vande", "der", "den", "de", "ten", "ter", "te", "la", "le", "du"}
    words = name.split()
    return " ".join(w if i and w in particles else re.sub(r"[^\W\d_]", lambda m: m[0].upper(), w, count=1) for i, w in enumerate(words))

def review_linked_variants(clusters, compare):
    variants_by_given = defaultdict(list)
    for cluster in clusters:
        anchor = cluster[0]
        for variant in cluster[1:]:
            if (len(variant.tokens) < 2 or len(anchor.tokens) < 2
                    or compare(variant, anchor)[0] < 7):
                continue
            if min(len(variant.spelling[-1]), len(anchor.spelling[-1])) < 5:
                continue
            if distance(variant.spelling[-1], anchor.spelling[-1]) <= 1:
                variants_by_given[variant.tokens[:-1]].append((cluster, variant))

    decisions = {}
    for cluster in clusters:
        if len(cluster) != 1:
            continue
        form = cluster[0]
        if len(form.tokens) < 2 or len(form.spelling[-1]) < 5:
            continue
        candidates = {}
        for target, variant in variants_by_given.get(form.tokens[:-1], ()):
            anchor = target[0]
            direct, _ = compare(form, anchor)
            through_variant, _ = compare(form, variant)
            variant_distance = distance(form.spelling[-1], variant.spelling[-1])
            anchor_distance = distance(form.spelling[-1], anchor.spelling[-1])
            max_distance = 2 if min(map(len, (form.spelling[-1], variant.spelling[-1],
                                               anchor.spelling[-1]))) >= 6 and through_variant >= 7 else 1
            if (direct < 2 or through_variant < 5
                    or max(variant_distance, anchor_distance) > max_distance):
                continue
            rank = (direct + 3, through_variant, anchor.n)
            previous = candidates.get(anchor.name)
            if previous is None or rank > previous[0]:
                candidates[anchor.name] = (rank, target, variant)
        ranked = sorted(candidates.values(), key=lambda item: item[0], reverse=True)
        if ranked and (len(ranked) == 1 or ranked[0][0] > ranked[1][0]):
            rank, target, variant = ranked[0]
            if not any(other is not target and other is not cluster
                       and compare(form, other[0])[0] >= rank[0] for other in clusters):
                decisions[form.name] = (target, form, variant)

    for target, form, _ in decisions.values():
        target.append(form)
    remaining = [cluster for cluster in clusters if cluster[0].name not in decisions]
    reasons = {
        name: f"Drie extra punten via gekoppelde schrijfwijze {title(variant.name)}; zelfde voornamen en kleine achternaamafwijking"
        for name, (_, _, variant) in decisions.items()
    }
    return remaining, reasons


def reference_key(form):
    first, _, last = split_canonical_name(form.name)
    complete = bool(first and last and not any(abbreviation(word) or word.endswith((".", ":"))
                                               for word in first.split())
                    and not last.endswith((".", ":")))
    has_title = len(name_words(form.name)) != len(form.name.split())
    return not complete, has_title, -form.n, form.name


def select_reference(cluster):
    anchor = cluster[0]
    _, _, last = split_canonical_name(anchor.name)
    if last and not last.endswith((".", ":")):
        return anchor
    candidate = min(cluster, key=reference_key)
    return anchor if reference_key(candidate)[0] else candidate


def review_restored_clusters(clusters, references):
    def modern_profile(cluster):
        profile = Counter()
        for member in cluster:
            profile.update(member.modern)
        return profile

    targets = []
    for cluster in clusters:
        anchor = cluster[0]
        if references[anchor.name] is not anchor or reference_key(anchor)[0]:
            continue
        total = sum(form.n for form in cluster)
        trusted_modern = {name for name, count in modern_profile(cluster).items()
                          if len(name) >= 2 and count >= max(2, total * 0.02)}
        targets.append((cluster, total, part_keys(split_canonical_name(anchor.name)), trusted_modern))

    moved = {}
    reasons = {}
    for cluster in clusters:
        anchor = cluster[0]
        reference = references[anchor.name]
        if reference is anchor:
            continue
        first, particle, last = part_keys(split_canonical_name(reference.name))
        profile = modern_profile(cluster)
        total = sum(profile.values())
        if len(first) < 4 or len(last) < 5:
            continue
        candidates = []
        for target, target_total, (given, prefix, surname), trusted_modern in targets:
            preferred = target[0]
            if (target_total <= total or particle != prefix or len(given) < 4 or len(surname) < 5
                    or abs(len(first) - len(given)) > 1 or abs(len(last) - len(surname)) > 1
                    or distance(first, given) > 1 or distance(last, surname) > 1):
                continue
            if not reference.inventories & preferred.inventories:
                continue
            bonus = shared_role_bonus(reference, preferred)
            reference_votes = sum(reference.modern[name] for name in trusted_modern)
            group_votes = sum(profile[name] for name in trusted_modern)
            if reference_votes >= 2 and 2 * reference_votes > reference.n and 3 * group_votes >= total:
                candidates.append((bonus, target, reference_votes, group_votes))
        candidates.sort(key=lambda candidate: -candidate[0])
        if candidates and (len(candidates) == 1 or candidates[0][0] > candidates[1][0]):
            bonus, target, reference_votes, group_votes = candidates[0]
            moved[anchor.name] = (target, cluster)
            note = (f"Opnieuw vergeleken via {title(reference.name)}: "
                    f"{reference_votes} van {reference.n} moderne namen van deze vorm "
                    f"en {group_votes} van {total} in de groep ondersteunen {title(target[0].name)}; "
                    "klein spellingverschil en gedeelde inventaris")
            if bonus:
                note += ", met overeenkomstige rol"
            reasons.update((form.name, note) for form in cluster)
    for target, source in moved.values():
        target.extend(source)
    return [cluster for cluster in clusters if cluster[0].name not in moved], reasons


def make_labels(groups, compare_names=evidence, *, prefer_frequency=False, review_variants=False,
                prefer_complete_reference=False):
    labels = {}
    summary = Counter()
    for initials, forms in groups.items():
        pairs = {}
        ranked = sorted(forms.values(), key=lambda f: (-f.n, f.name))
        for a, b in combinations(ranked, 2):
            result = compare_names(a, b)
            if result[0]:
                pairs[frozenset((a.name, b.name))] = result
        def compare(a, b):
            return pairs.get(frozenset((a.name, b.name)), (0, ""))
        clusters = []
        frequency_decisions = set()
        for form in ranked:
            candidates = []
            for cluster in clusters:
                a = cluster[0]
                score, reason = compare(form, a)
                if score >= 5:
                    candidates.append((score, a.n, reason, cluster))
            candidates.sort(key=lambda c: (-c[0], -c[1], c[3][0].name))
            frequency_decision = (
                prefer_frequency and len(candidates) > 1
                and candidates[0][0] == candidates[1][0]
                and candidates[0][1] > candidates[1][1]
            )
            if candidates and (len(candidates) == 1 or candidates[0][0] > candidates[1][0] or frequency_decision):
                candidates[0][3].append(form)
                if frequency_decision:
                    frequency_decisions.add(form.name)
            else:
                clusters.append([form])
        variant_reasons = {}
        if review_variants:
            clusters, variant_reasons = review_linked_variants(clusters, compare)
        references = {
            cluster[0].name: select_reference(cluster) if prefer_complete_reference else cluster[0]
            for cluster in clusters
        }
        if prefer_complete_reference:
            clusters, restored_reasons = review_restored_clusters(clusters, references)
            variant_reasons.update(restored_reasons)
        for cluster in clusters:
            anchor = cluster[0]
            reference = references[anchor.name]
            canonical = title(reference.name)
            for f in cluster:
                options = []
                for other in clusters:
                    if other is cluster:
                        continue
                    score, reason = max((compare(f, member) for member in other), key=lambda result: result[0])
                    if score:
                        options.append((score, other[0].n, title(references[other[0].name].name), reason))
                options.sort(key=lambda option: (-option[0], -option[1], option[2]))
                if len(cluster) == 1 and options:
                    status = "Te controleren"
                    detail = " / ".join(f"{c[2]} ({c[3]})" for c in options[:2])
                elif len(cluster) == 1:
                    status = "Eigen naamvorm"
                    detail = None
                else:
                    status = "Gegroepeerd"
                    if reference is anchor:
                        detail = ("Referentiespelling van de groep" if f is anchor
                                  else variant_reasons.get(f.name) or compare(f, anchor)[1])
                    else:
                        detail = "" if f is anchor else variant_reasons.get(f.name) or compare(f, anchor)[1]
                        detail = f"{detail}. " if detail else ""
                        detail += f"Volledige referentiespelling van de groep: {canonical}"
                    if f.name in frequency_decisions:
                        detail += f". Bij gelijke koppelscore: meeste vermeldingen in ronde 1 ({anchor.n})"
                if len(f.tokens) < 2 and len(cluster) == 1:
                    status = "Te controleren"
                    detail = "Onvolledige naamvorm of geen volledige voor- en achternaam"
                labels[(initials, f.name)] = (canonical, status, detail)
                summary[(status, "naamvormen")] += 1
                summary[(status, "records")] += f.n
    return labels, summary



INPUT_COLUMNS = (
    "Inventarisnummer", "Aktenummer", "Historische_naam", "Initialen", "Rol",
    "Moderne_naam", "Moderne_initialen", "Moderne_rol", "Observaties_per_naamvorm",
)
RESULT_COLUMNS = ("Canonieke_naam", "Naamkoppeling", "Toelichting_naamkoppeling")
SECOND_ROUND_COLUMNS = (
    ("Canonieke_initialen", 23),
    ("Canonieke_naam_ronde_2", 30),
    ("Naamkoppeling_ronde_2", 24),
    ("Toelichting_naamkoppeling_ronde_2", 92),
)
NAME_PART_COLUMNS = (
    ("Voornamen_ronde_2", 28),
    ("Tussenvoegsel_ronde_2", 23),
    ("Achternaam_ronde_2", 30),
)
PARTICLES = {
    "van", "vander", "vanden", "vande", "der", "den", "de", "des", "du",
    "la", "le", "les", "ten", "ter", "te", "t", "d", "l", "del", "della",
    "da", "di", "dos", "do", "von", "zu", "zum", "zur", "tot", "op", "in",
}
LEADING_TITLES = {"sr", "sieur", "heer", "mevrouw", "juffr", "juffrouw", "mons", "monsr", "mr"}
SURNAME_SUFFIXES = {("de", "jonge"), ("den", "jonge"), ("de", "oude"),
                    ("den", "oude"), ("de", "jongen"), ("den", "ouden")}
PREPARATION_COLUMNS = (
    ("Initialen", 15),
    ("Observaties_per_naamvorm", 27),
    ("Voornaam", 23),
    ("Achternaam", 36),
)
HEADER_FONT = Font(name="Arial", bold=True, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor="20374F")


def add_columns(sheet, headers, definitions):
    columns = []
    for name, width in definitions:
        if name not in headers:
            column = sheet.max_column + 1
            cell = sheet.cell(row=1, column=column, value=name)
            cell.font = HEADER_FONT
            cell.fill = HEADER_FILL
            cell.alignment = Alignment(horizontal="center")
            sheet.column_dimensions[get_column_letter(column)].width = width
            headers[name] = column
        columns.append(headers[name])
    return columns


def set_value(cell, value):
    cell.value = value
    if isinstance(value, str) and value.startswith("="):
        cell.data_type = "s"


def name_initials(name):
    return "".join(
        next((letter + "." for letter in word if letter.isalpha()), "")
        for word in (name or "").lower().split()
    )


TRAILING_NAME_ROLES = {"coopman", "koopman", "nots", "notaris"}


@lru_cache(maxsize=65536)
def name_without_trailing_roles(name):
    words = (name or "").split()
    count = len(words)
    while words and words[-1].casefold().strip(".,:;()[]") in TRAILING_NAME_ROLES:
        words.pop()
    if words and len(words) < count:
        words[-1] = words[-1].rstrip(",;")
    return " ".join(words)


# Deze formule kan vóór de aanspreektitel in getranscribeerde namen staan.
# Verwijder haar alleen in combinatie met de titel, aan het begin van de naam.
SIEUR_PREFIX = re.compile(
    r"^(?:(?:ste[.:]?\s+f[.:]?\s+d['’]e\s*:\s*)?(?:s[.:]?r|sieur)[.:]?\s+)+(?=\S)",
    re.IGNORECASE,
)


def name_without_sieur_prefix(name):
    return SIEUR_PREFIX.sub("", (name or "").lstrip())


@lru_cache(maxsize=65536)
def split_place(name):
    name = name_without_trailing_roles(name_without_sieur_prefix(name))
    words = name.split()
    start = 0
    while start < len(words) and words[start].casefold().rstrip(".:") in LEADING_TITLES:
        start += 1
    for i in range(start + 2, len(words) - 1):
        if words[i].casefold() == "van":
            return " ".join(words[:i]), " ".join(words[i:])
    return name, None


def name_words(name):
    words = split_place(name)[0].replace("’", "'").split()
    while len(words) > 1 and words[0].casefold().rstrip(".:") in LEADING_TITLES:
        words.pop(0)
    return words


def split_canonical_name(name):
    words = name_words(name)
    if len(words) < 2:
        return None, None, None

    suffix = []
    if len(words) >= 4 and tuple(word.casefold() for word in words[-2:]) in SURNAME_SUFFIXES:
        suffix, words = words[-2:], words[:-2]
    surname = words.pop()
    attached = re.match(r"(?i)^(d'|l'|vander|vanden|vande)([^\W\d_]{3,}.*)$", surname)
    particle = []
    if attached:
        particle.append(attached[1].lower())
        surname = attached[2]
    if len(words) >= 2 and words[-2].casefold() == "van" and re.fullmatch(r"(?i)d[.:]?r[.:]?", words[-1]):
        words[-1] = "der"
    while words and words[-1].casefold().rstrip(".:'") in PARTICLES:
        particle.insert(0, words.pop())
    first = " ".join(words) or None
    last = " ".join((surname, *suffix))
    return first, " ".join(particle).lower() or None, last


@lru_cache(maxsize=65536)
def given_abbreviation(first):
    value = text(first)
    if re.fullmatch(r"(?:[^\W\d_][.:]\s*){2,}", value):
        return "initials", "".join(tokens(value))
    if re.fullmatch(r"[^\W\d_]{1,2}[.:]", value):
        return "prefix", tokens(value)[0][0]
    return None


@lru_cache(maxsize=65536)
def given_match_keys(first):
    words = tokens(first)
    letters = "".join(words)
    initials = "".join(word[0] for word in words)
    return {("prefix", letters[:1]), ("prefix", letters[:2]),
            *(("initials", initials[:n]) for n in range(2, len(initials) + 1))}


def compatible_given_abbreviations(a, b):
    if a.short_given and b.short_given:
        return a.short_given == b.short_given
    if a.short_given:
        return a.short_given in given_match_keys(b.given_name)
    if b.short_given:
        return b.short_given in given_match_keys(a.given_name)
    return True


def add_reviewed_name_parts(people, headers):
    name_column = headers["Canonieke_naam_na_beoordeling"]
    part_columns = add_columns(people, headers, (
        ("Voornamen_na_beoordeling", 28),
        ("Tussenvoegsel_na_beoordeling", 32),
        ("Achternaam_na_beoordeling", 30),
    ))
    names = people.iter_rows(min_row=2, min_col=name_column, max_col=name_column, values_only=True)
    for row_number, (name,) in enumerate(names, start=2):
        for column, value in zip(part_columns, split_canonical_name(name)):
            set_value(people.cell(row=row_number, column=column), value)


def wildcard_tail_parts(surname):
    start = len(surname) - 3
    return {surname[i:i + size] for i in range(start, len(surname))
            for size in (1, 2) if i + size <= len(surname)}


def _ordered_letter_overlap(left, right):
    row = [0] * (len(right) + 1)
    for a in left:
        previous = row[:]
        for i, b in enumerate(right, 1):
            row[i] = previous[i - 1] + 1 if a == b else max(row[i - 1], previous[i])
    return row[-1]


def wildcard_surname_evidence(left, right):
    length = min(len(left), len(right))
    if length < 6 or left[0] != right[0]:
        return None
    max_edits = 2 if length < 8 else 3 if length < 10 else 4
    if abs(len(left) - len(right)) > max_edits:
        return None
    edits = distance(left, right)
    if edits > max_edits:
        return None
    candidates = []
    prefix_size = 2 if left[:2] == right[:2] else 1
    for tail in wildcard_tail_parts(left) & wildcard_tail_parts(right):
        fixed = prefix_size + len(tail)
        if fixed < 3:
            continue
        left_pos = left.rfind(tail, len(left) - 3)
        right_pos = right.rfind(tail, len(right) - 3)
        hidden = (_ordered_letter_overlap(left[prefix_size:left_pos], right[prefix_size:right_pos])
                  + _ordered_letter_overlap(left[left_pos + len(tail):], right[right_pos + len(tail):]))
        if hidden < (3 if length >= 11 else 2) or (fixed + hidden) * 5 < length * 3:
            continue
        mask = left[:prefix_size] + "*" + tail + ("*" if left_pos + len(tail) < len(left)
                                               or right_pos + len(tail) < len(right) else "")
        candidates.append((2 * (fixed + hidden) - 4 * edits, fixed, hidden, mask, edits))
    return max(candidates, key=lambda match: (match[0], match[1], match[2], not match[3].endswith("*"), match[3]),
               default=None)


def link_remaining_with_wildcards(people, headers):
    final = "Canonieke_naam_inclusief_zeldzame_naamvormen"
    reviewed = "Canonieke_naam_na_beoordeling"
    status = "Naamkoppeling_na_beoordeling"
    rare_status = "Koppeling_zeldzame_naamvorm"
    reason = "Toelichting_zeldzame_naamvorm"
    fields = (*INPUT_COLUMNS, final, reviewed, status, rare_status, reason, "Toelichting_beoordeling")
    if any(field not in headers for field in fields):
        return 0
    indices = [headers[field] - 1 for field in fields]
    established = {}
    unresolved = {}
    pending = defaultdict(list)
    for i, row in enumerate(people.iter_rows(min_row=2, values_only=True), 2):
        record = tuple(row[index] for index in indices)
        anchor, assessed, state = record[9:12]
        name = record[2] if state == "Geen kandidaat" else anchor or assessed
        if not name or state not in {"Geen kandidaat", "Gekoppeld", "Gegroepeerd", "Eigen naamvorm", LOOSE_CANDIDATES_STATUS}:
            continue
        profiles = unresolved if state == "Geen kandidaat" else established
        if name not in profiles:
            profiles[name] = Form(name, "")
        profiles[name].add(record)
        if state == "Geen kandidaat":
            pending[name].append(i)

    def candidate_keys(form):
        particle, surname = form.surname_parts
        if (not form.given_variant or form.short_given or len(form.given_variant[0]) < 3
                or len(surname) < 6 or form.name.endswith((".", ":"))):
            return ()
        return ((form.given_variant, particle, surname[0], tail) for tail in wildcard_tail_parts(surname))

    index = defaultdict(set)
    for name, form in established.items():
        if form.n >= 2:
            for key in candidate_keys(form):
                index[key].add(name)

    changes = 0
    for name, form in unresolved.items():
        options = set().union(*(index.get(key, ()) for key in candidate_keys(form)))
        ranked = []
        for target in options:
            other = established[target]
            match = wildcard_surname_evidence(form.surname_parts[1], other.surname_parts[1])
            if match:
                score, _, hidden, mask, edits = match
                ranked.append((score + min(1, shared_role_bonus(form, other)), target, hidden, mask, edits))
        ranked.sort(key=lambda result: (-result[0], text(result[1]), result[1]))
        if not ranked:
            continue
        score, target, hidden, mask, edits = ranked[0]
        if len(ranked) > 1 and score - ranked[1][0] < 2:
            explanation = "Wildcard: geen duidelijke voorkeur voor " + " / ".join(candidate[1] for candidate in ranked[:2])
            for i in pending[name]:
                cell = people.cell(i, headers[reason])
                if not cell.value:
                    set_value(cell, explanation)
            continue
        explanation = (f"Wildcard {mask}: {hidden} extra overeenkomende letters in afgeschermde delen, "
                       f"{edits} letterafwijking(en) in de volledige achternaam. Bestaande eindnaam: {target}.")
        for i in pending[name]:
            for field, value in ((final, target), (reviewed, target), (status, "Gekoppeld"),
                                 (rare_status, "Gekoppeld"), (reason, explanation), ("Toelichting_beoordeling", explanation)):
                set_value(people.cell(i, headers[field]), value)
            changes += 1
    if changes:
        add_reviewed_name_parts(people, headers)
    return changes


def rare_name_parts(name):
    first, particle, last = split_canonical_name(name)
    if not last:
        last = " ".join(name_words(name))
    return (" ".join(spelling(first)), "".join(spelling(particle)),
            "".join(spelling(last)), bool(last and last.endswith((".", ":"))))


def rare_name_key(parts):
    return "".join(parts[:3]).replace(" ", "")


def surname_spelling_distance(left, right):
    if left == right:
        return 0
    if min(len(left), len(right)) < 4 or abs(len(left) - len(right)) > 2:
        return None
    edits = distance(left, right)
    if edits == 1 or edits == 2 and min(len(left), len(right)) >= 6 and left[0] == right[0]:
        return edits
    return None


def rare_name_evidence(source, alias, same_act, modern_match, short_given=None):
    first, particle, last, shortened = source
    given, prefix, surname, _ = alias
    if not last:
        return 0, ""
    if short_given:
        if short_given not in given_match_keys(given) or particle and particle != prefix:
            return 0, ""
        edits = surname_spelling_distance(last, surname)
        if edits is not None:
            return 7 - edits, "Afgekorte voornaam uitgebreid op basis van passende beginletters en achternaam"
    initials = first and all(len(word) == 1 for word in first.split())
    if source[:3] == alias[:3] and first and not initials and len(last) >= 3:
        return 12, "Volledige naam gelijk na normalisatie"
    if (len(last) + len(first) >= 8 and rare_name_key(source) == rare_name_key(alias)
            and (first and not initials or same_act or modern_match)):
        return 10, "Volledige naam gelijk na herstel van spaties"
    if particle != prefix and particle and prefix:
        return 0, ""
    if 1 <= len(first) <= 2 < len(given) and given.startswith(first) and particle == prefix:
        edits = surname_spelling_distance(last, surname) if len(first) == 1 else (0 if last == surname else None)
        if edits is not None:
            return 7 - edits, "Korte voornaam uitgebreid op basis van passende beginletters en achternaam"
    if not first or initials or shortened and last != surname and surname.startswith(last):
        if initials and not name_initials(given).startswith(name_initials(first)):
            return 0, ""
        if first and not initials and first != given:
            return 0, ""
        if last != surname and not (shortened and len(last) >= 4 and surname.startswith(last)):
            return 0, ""
        if first and not initials:
            return 8, "Volledige voornamen met afgekorte achternaam"
        if same_act or modern_match:
            if initials:
                return 7, "Passende initialen en achternaam"
            if len(last) >= 4:
                return 6, "Passende losse achternaam"
        return 0, ""

    if last == surname and len(first) >= 3 and given.startswith(first + " ") and (same_act or modern_match):
        return 7, "Gelijke achternaam en kortere vorm van de voornamen"
    if abs(len(first) - len(given)) > 2 or abs(len(last) - len(surname)) > 2:
        return 0, ""
    first_edits = distance(first, given)
    last_edits = distance(last, surname)
    edits = first_edits + last_edits
    if first_edits and min(len(first), len(given)) < 4:
        return 0, ""
    if last_edits and (min(len(last), len(surname)) < (4 if last_edits == 1 else 6)
                       or last_edits == 2 and last[0] != surname[0]):
        return 0, ""
    if edits == 0:
        return 8, "Gelijke voornamen en achternaam met afwijkend tussenvoegsel"
    if edits <= 2:
        score = (8 if edits == 1 else 6) - (particle != prefix)
        return score, f"{edits} letterafwijking(en) in voornamen en achternaam"
    return 0, ""


def deletion_keys(value):
    return {value, *(value[:i] + value[i+1:] for i in range(len(value)))}


@lru_cache(maxsize=65536)
def compact_rare_name(name):
    words = name_words(name)
    if len(words) < 2 or words[-1].endswith((".", ":")):
        return "", ""
    first = "".join(spelling(words[0]))
    surname = fold_word("".join(tokens(" ".join(words[1:]))))
    if len(first) < 3 or words[0].endswith((".", ":")) or len(surname) < 5:
        return "", ""
    # Normalize the historical wt-prefix in joined spellings.
    surname = re.sub(r"^wt(?=t?en)", "uit", surname)
    if len(surname) >= 8:
        surname = re.sub(r"(.)\1+", r"\1", surname)
    return {"johannes": "johan"}.get(first, first), surname


def compact_rare_candidates(index, key, record, deed, deeds, profiles):
    first, surname = key
    if not first:
        return []
    matches = {}
    for length in range(len(surname) - 2, len(surname) + 3):
        for candidate, reference, name in index.get((first, surname[:2], length), ()):
            edits = distance(surname, candidate)
            if edits > 2 or edits and min(len(surname), length) < (6 if edits == 1 else 8):
                continue
            score = (3 - edits) * 4
            if name in deeds.get(deed, ()):
                score += 3
            elif record[0] is not None and record[0] in profiles[name].inventories:
                score += 1
            matches[name] = max(matches.get(name, (0, 0, "")), (score, -edits, reference))
    return sorted(matches.items(), key=lambda item: (-item[1][0], text(item[0]), item[0]))


def add_rare_name_links(people, headers, *, target_allowed=None):
    fields = (*INPUT_COLUMNS, "Canonieke_naam_na_beoordeling", "Naamkoppeling_na_beoordeling")
    if any(field not in headers for field in fields):
        return Counter()
    indices = [headers[field] - 1 for field in fields]
    aliases = defaultdict(dict)
    deeds = defaultdict(set)
    profiles = {}
    rare = []
    for number, row in enumerate(people.iter_rows(min_row=2, values_only=True), start=2):
        record = tuple(row[i] for i in indices)
        inventory, act = record[:2]
        canonical, status = record[9:]
        deed = (inventory, act) if inventory is not None and act is not None else None
        if record[8] == 1 and record[2] and not canonical:
            rare.append((number, record, deed))
        if not canonical:
            continue
        canonical_parts = rare_name_parts(canonical)
        first, _, last, shortened = canonical_parts
        if given_abbreviation(split_canonical_name(canonical)[0]) or not first or all(len(word) == 1 for word in first.split()) or len(last) < 3 or shortened:
            continue
        if canonical not in profiles:
            profiles[canonical] = Form(canonical, "")
        profiles[canonical].add(record)
        if deed:
            deeds[deed].add(canonical)
        aliases[canonical][canonical_parts] = canonical
        if status == "Gegroepeerd":
            variant = rare_name_parts(record[2])
            if (not given_abbreviation(split_canonical_name(record[2])[0])
                    and any(len(word) > 1 for word in variant[0].split()) and len(variant[2]) >= 3 and not variant[3]):
                aliases[canonical].setdefault(variant, record[2])

    by_full, by_first, by_last, compact_index, by_abbreviation = (defaultdict(set) for _ in range(5))
    for canonical, variants in aliases.items():
        for variant, reference in variants.items():
            first, _, last, _ = variant
            entry = canonical, variant
            by_full[rare_name_key(variant)].add(entry)
            by_first[first].add(entry)
            for key in given_match_keys(first):
                by_abbreviation[key].add(entry)
            for key in deletion_keys(last) if len(last) >= 4 else {last}:
                by_last[key].add(entry)
            given, surname = compact_rare_name(reference)
            if given:
                compact_index[given, surname[:2], len(surname)].add((surname, reference, canonical))

    columns = add_columns(people, headers, (
        ("Canonieke_naam_inclusief_zeldzame_naamvormen", 46),
        ("Koppeling_zeldzame_naamvorm", 28),
        ("Toelichting_zeldzame_naamvorm", 88),
    ))
    canonical_column = headers["Canonieke_naam_na_beoordeling"]
    for number in range(2, people.max_row + 1):
        set_value(people.cell(number, columns[0]), people.cell(number, canonical_column).value)
        for column in columns[1:]:
            people.cell(number, column).value = None

    summary = Counter()
    unmatched = defaultdict(list)
    for number, record, deed in rare:
        source = rare_name_parts(record[2])
        first, _, last, _ = source
        short_given = given_abbreviation(split_canonical_name(record[2])[0])
        full = rare_name_key(source)
        modern_key = rare_name_key(rare_name_parts(record[5]))
        modern_targets = {name for name, _ in by_full.get(modern_key, ())} if modern_key != full else set()
        candidates = set(by_full.get(full, ()))
        if short_given:
            candidates.update(by_abbreviation.get(short_given, ()))
        if len(first) >= 2:
            candidates.update(by_first.get(first, ()))
        for key in deletion_keys(last) if len(last) >= 4 and first else {last}:
            candidates.update(by_last.get(key, ()))
        same_deed = deeds.get(deed, ())
        for name in modern_targets | set(same_deed):
            candidates.update((name, alias) for alias in aliases[name])
        form = Form(record[2], record[3])
        form.add(record)
        given_variant = given_variant_key(first)
        matches = {}
        for name, alias in candidates:
            same_act = name in same_deed
            modern_match = name in modern_targets
            score, reason = rare_name_evidence(source, alias, same_act, modern_match, short_given)
            given, prefix, surname, _ = alias
            variant_match = (not short_given and first != given and source[1] == prefix and last and surname
                             and given_variant and given_variant == given_variant_key(given))
            if not score and not variant_match:
                continue
            shared_inventory = record[0] is not None and record[0] in profiles[name].inventories
            bonus = shared_role_bonus(form, profiles[name])
            if variant_match:
                edits = surname_spelling_distance(last, surname)
                if (edits == 0 and (same_act or shared_inventory or modern_match or bonus)
                        or edits in (1, 2) and (same_act or modern_match)):
                    if 9 - edits > score:
                        score, reason = 9 - edits, "Bekende voornaamvarianten met passende achternaam"
            if not score or target_allowed and not target_allowed(record[2], name):
                continue
            if not first and last in by_first and not modern_match:
                score -= 2
            if same_act:
                score += 3
                reason += ", dezelfde akte"
            elif shared_inventory:
                score += 1
                reason += ", gedeelde inventaris"
            if modern_match:
                score += 2
                reason += ", passende moderne naam"
            score, reason = with_role_bonus(score, reason, bonus)
            reference = aliases[name][alias]
            direct = reference == name
            if not direct:
                reason += f", via spellingvariant {reference}"
            if name not in matches or (score, direct, reason) > matches[name]:
                matches[name] = (score, direct, reason)
        ranked = sorted(matches, key=lambda name: (-matches[name][0], text(name), name))
        tied = len(ranked) > 1 and matches[ranked[0]][0] == matches[ranked[1]][0]
        key = compact_rare_name(record[2]) if not ranked or tied else ("", "")
        compact_matches = compact_rare_candidates(compact_index, key, record, deed, deeds, profiles)
        if target_allowed:
            compact_matches = [(name, result) for name, result in compact_matches if target_allowed(record[2], name)]
        if tied:
            top_score = matches[ranked[0]][0]
            compact_matches = [
                (name, result) for name, result in compact_matches
                if result[1] == 0 and name in matches and matches[name][0] == top_score
            ]
        if compact_matches:
            name, (score, negative_edits, reference) = compact_matches[0]
            status = "Gekoppeld"
            reason = f"Vergelijking zonder spaties, {-negative_edits} letterafwijking(en), referentie {reference}"
            if tied:
                reason += " (gelijke oorspronkelijke score)"
            if len(compact_matches) > 1 and score == compact_matches[1][1][0]:
                reason += f" (gelijke score met {compact_matches[1][0]}, alfabetisch gekozen)"
        elif ranked:
            name, status = ranked[0], "Gekoppeld"
            score, _, reason = matches[name]
            if score < 10 or len(ranked) > 1 and score < matches[ranked[1]][0] + 2:
                reason = "Beste kandidaat: " + " / ".join(
                    f"{candidate} ({matches[candidate][2]})" for candidate in ranked[:2]
                )
                if tied:
                    reason += " (gelijke score, alfabetisch gekozen)"
        else:
            name, status, reason = None, "Geen kandidaat", None
            if key[0]:
                unmatched[key].append((number, record))
        for column, value in zip(columns, (name, status, reason)):
            set_value(people.cell(number, column), value)
        summary[(record[8], status)] += 1

    for rows in unmatched.values():
        names = Counter(text(record[2]) for _, record in rows)
        if len(names) < 2:
            continue
        reference = min(names, key=lambda name: (-names[name], name))
        canonical = title(reference)
        for number, record in rows:
            for column, value in zip(columns, (canonical, "Gekoppeld", "Groep van zeldzame naamvormen gelijk na normalisatie zonder spaties")):
                set_value(people.cell(number, column), value)
            summary[(record[8], "Geen kandidaat")] -= 1
            summary[(record[8], "Gekoppeld")] += 1

    for number, record, _ in rare:
        if len(record[2].split()) != 1:
            continue
        name_cell, status_cell, reason_cell = (people.cell(number, col) for col in columns)
        summary[(record[8], status_cell.value)] -= 1
        if not name_cell.value:
            set_value(name_cell, title(record[2]))
            set_value(reason_cell, "Historische naamvorm bestaat uit één woord")
        set_value(status_cell, "Eénwoordige naam")
        summary[(record[8], "Eénwoordige naam")] += 1
    return summary


def apply_rare_link_status(people, headers):
    source = headers.get("Koppeling_zeldzame_naamvorm")
    if source is None:
        return
    target = headers["Naamkoppeling_na_beoordeling"]
    statuses = people.iter_rows(min_row=2, min_col=source, max_col=source, values_only=True)
    for number, (status,) in enumerate(statuses, start=2):
        if status:
            set_value(people.cell(number, target), status)


def read_internal_name_groups(path):
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        if "Naamvormen" not in workbook.sheetnames:
            raise ValueError("Het groepsbestand heeft geen tabblad Naamvormen.")
        rows = workbook["Naamvormen"].iter_rows(min_row=5, values_only=True)
        headers = next(rows, ())
        fields = ("Historische_naam_origineel", "Historische_naam", "Groep", "Voorgestelde canonieke naam",
                  "Losse kandidaten")
        if not all(field in headers for field in fields):
            raise ValueError("Het groepsbestand mist de kolommen voor de naamvorm, groep of voorkeursnaam.")
        indices = [headers.index(field) for field in fields]
        proposed = {}
        loose = {}
        for row in rows:
            original, historical, group, name, candidates = (row[i] for i in indices)
            key = text(original), text(split_place(historical)[0])
            if group and name:
                value = group, split_place(name)[0]
                if key in proposed and proposed[key] != value:
                    raise ValueError(f"Tegenstrijdige groepsvoorstellen voor {original}.")
                proposed[key] = value
            elif candidates:
                loose[key] = tuple(split_place(candidate)[0] for candidate in candidates.split("|") if candidate.strip())
        return proposed, loose
    finally:
        workbook.close()


@lru_cache(maxsize=65536)
def compatible_internal_target(preferred, target):
    first, prefix, surname, _ = rare_name_parts(preferred)
    given, other_prefix, other_surname, _ = rare_name_parts(target)
    if not (first and given and surname and other_surname):
        return False
    if first == given and prefix + surname == other_prefix + other_surname:
        return True
    if prefix != other_prefix:
        return False
    if surname == other_surname:
        if given_variant_key(first) == given_variant_key(given):
            return True
        return (min(len(first), len(given)) >= 4 and len(surname) >= 5 and first[0] == given[0]
                and surname_spelling_distance(first, given) == 1)
    return (first == given and min(len(surname), len(other_surname)) >= 5
            and surname[0] == other_surname[0] and surname_spelling_distance(surname, other_surname) == 1)


def internal_pair_score(a, b):
    given_a, prefix_a, surname_a, raw_a = a
    given_b, prefix_b, surname_b, raw_b = b
    if prefix_a != prefix_b or len(given_a) != len(given_b):
        return 0
    length = min(len(surname_a), len(surname_b))
    if surname_a == surname_b and given_a != given_b:
        if length >= 4 and given_variant_key(raw_a) == given_variant_key(raw_b):
            return 94
        changes = [(x, y) for x, y in zip(given_a, given_b) if x != y]
        if length >= 5 and len(changes) == 1:
            x, y = changes[0]
            if min(len(x), len(y)) >= 4 and x[0] == y[0] and distance(x, y) == 1:
                return 78
    if given_a == given_b and abs(len(surname_a) - len(surname_b)) <= 2:
        edits = distance(surname_a, surname_b)
        if edits == 1 and length >= 5:
            return 84
        if edits == 2 and length >= 8 and surname_a[:3] == surname_b[:3]:
            return 71
    return 0


def infer_internal_name_groups(people, headers):
    fields = ("Historische_naam_origineel", "Historische_naam", "Naamkoppeling_na_beoordeling")
    if not all(field in headers for field in fields):
        return {}, {}
    indices = [headers[field] - 1 for field in fields]
    remaining = set()
    for row in people.iter_rows(min_row=2, values_only=True):
        original, name, status = (row[i] for i in indices)
        if status == "Geen kandidaat" and text(name):
            remaining.add((text(original), text(name)))
    records = sorted(remaining)
    profiles, initials, complete = {}, {}, set()
    exact = defaultdict(list)
    for i, (_, name) in enumerate(records):
        first, particle, last = split_canonical_name(name)
        given = spelling(first)
        prefix, surname = ("".join(spelling(part)) for part in (particle, last))
        profiles[i] = given, prefix, surname, first or ""
        short = given_abbreviation(first)
        if not short and len("".join(given)) == 1:
            short = ("prefix", given[0])
        if short:
            initials[i] = short
        if (given and len(given[0]) >= 3 and len(surname) >= 3 and not short and not name.endswith((".", ":"))
                and not re.match(r"^(?:zoon|dochter|weduw\w*|echtgenoot|huisvrouw|naam|onbekend)\b", name)):
            complete.add(i)
            exact["".join(given), prefix, surname].append(i)

    def preference(i):
        name = records[i][1]
        given, _, surname, _ = profiles[i]
        return (len(name_words(name)) != len(name.split()), -len(given), len("".join(given)), -len(surname), name, i)

    members, roots = {}, {}
    for group in exact.values():
        root = min(group, key=preference)
        members[root] = set(group)
        roots.update(dict.fromkeys(group, root))

    def merge(root, other):
        group = members.pop(other)
        members[root].update(group)
        roots.update(dict.fromkeys(group, root))

    blocks = defaultdict(list)
    for root in members:
        given, prefix, surname, _ = profiles[root]
        first = "".join(given)
        if len(first + prefix + surname) >= 10:
            blocks[first, prefix + surname].append(root)
    for options in blocks.values():
        root = min(options, key=preference)
        for other in options:
            if root != other:
                merge(root, other)

    blocks.clear()
    for i in members:
        given, prefix, surname, _ = profiles[i]
        blocks["surname", prefix, surname].append(i)
        if len(surname) >= 5:
            for key in deletion_keys(surname):
                blocks["edit", given, prefix, key].append(i)
        if len(surname) >= 8:
            blocks["long", given, prefix, surname[:3]].append(i)

    scores = defaultdict(dict)
    seen = set()
    for block in blocks.values():
        for a, b in combinations(sorted(block), 2):
            if (a, b) not in seen:
                seen.add((a, b))
                score = internal_pair_score(profiles[a], profiles[b])
                if score:
                    scores[a][b] = scores[b][a] = score

    def best(i):
        options = scores.get(i, {})
        high = max(options.values(), default=0)
        winners = [j for j, score in options.items() if score == high]
        return winners[0] if len(winners) == 1 else None

    for a in sorted(members):
        b = best(a)
        if b is not None and b > a and best(b) == a:
            root, other = sorted((a, b), key=preference)
            merge(root, other)

    by_last, by_joined = defaultdict(set), defaultdict(set)
    for i in complete:
        given, prefix, surname, _ = profiles[i]
        by_last[prefix, surname].add(i)
        by_joined["".join(given) + prefix + surname].add(roots[i])
    suggestions = {}
    for i, (_, name) in enumerate(records):
        if i in roots:
            continue
        _, prefix, surname, _ = profiles[i]
        candidates = set()
        if i in initials and len(surname) >= 4:
            candidates = {roots[j] for j in by_last[prefix, surname] if initials[i] in given_match_keys(profiles[j][3])}
        elif len(tokens(name)) == 1 and not re.search(r"[^\w\-]", name):
            joined = "".join(spelling(name))
            if len(joined) >= 10:
                candidates = by_joined[joined]
        if len(candidates) == 1:
            root = next(iter(candidates))
            members[root].add(i)
            roots[i] = root
        elif candidates:
            suggestions[i] = candidates

    def display(i):
        return title(records[i][1])

    groups = sorted((root for root, group in members.items() if len(group) >= 2),
                    key=lambda root: (-len(members[root]), display(root), root))
    proposals = {records[i]: (f"G{number:04}", display(root)) for number, root in enumerate(groups, 1)
                 for i in members[root]}
    loose = {}
    for i, record in enumerate(records):
        if record in proposals:
            continue
        root = roots.get(i)
        options = suggestions.get(i, set())
        if root in scores:
            ranked = sorted(scores[root], key=lambda j: (-scores[root][j], display(j)))
            options = {roots[j] for j in ranked[:3]}
        if options:
            loose[record] = tuple(sorted(display(j) for j in options)[:3])
    return proposals, loose


def apply_internal_name_groups(people, headers, group_path=None):
    if group_path is None:
        proposed, loose = infer_internal_name_groups(people, headers)
    else:
        print(f"Bestand interne naamgroepen: {group_path}")
        proposed, loose = read_internal_name_groups(group_path)
    changed = apply_group_proposals(people, headers, proposed)
    changed.update(apply_group_proposals(people, headers, select_loose_names(loose), loose=True))
    return changed


def select_loose_names(loose):
    names = {}
    mentions = defaultdict(set)
    incoming = defaultdict(set)
    for key, candidates in loose.items():
        mentions[key[1]].add(key)
        for candidate in candidates:
            normalized = text(candidate)
            names.setdefault(normalized, candidate)
            incoming[normalized].add(key)

    def name_distance(source, target):
        return distance("".join(spelling(source)), "".join(spelling(target)))

    remaining = set(loose)
    preferred = {}
    while remaining:
        available = []
        for candidate, sources in incoming.items():
            members = sources & remaining
            reference_rows = mentions[candidate]
            if not members or reference_rows and not reference_rows & remaining:
                continue
            rank = (-len(members), sum(name_distance(source[1], candidate) for source in members), candidate)
            available.append((rank, members | (reference_rows & remaining)))
        if not available:
            break
        (_, _, candidate), members = min(available, key=lambda option: option[0])
        for key in members:
            preferred[key] = names[candidate]
        remaining.difference_update(members)

    for key in sorted(remaining):
        if key in preferred:
            continue
        candidate = min(loose[key], key=lambda name: (name_distance(key[1], name), text(name)))
        reference_rows = mentions[text(candidate)]
        roots = {preferred[row] for row in reference_rows if row in preferred}
        if len(roots) == 1 and compatible_internal_target(key[1], next(iter(roots))):
            preferred[key] = next(iter(roots))
        else:
            preferred[key] = candidate
            for row in reference_rows:
                preferred[row] = candidate
    identifiers = {name: f"L{number:04}" for number, name in enumerate(sorted(set(preferred.values()), key=text), 1)}
    return {key: (identifiers[name], name) for key, name in preferred.items()}


def apply_group_proposals(people, headers, proposed, *, loose=False):
    if not proposed:
        return Counter()
    canonical_field = "Canonieke_naam_na_beoordeling"
    status_field = "Naamkoppeling_na_beoordeling"
    combined_field = "Canonieke_naam_inclusief_zeldzame_naamvormen"
    rare_status_field = "Koppeling_zeldzame_naamvorm"
    rare_reason_field = "Toelichting_zeldzame_naamvorm"
    fields = (*INPUT_COLUMNS, canonical_field, status_field, combined_field, "Historische_naam_origineel",
              rare_status_field, rare_reason_field, "Toelichting_beoordeling")
    if any(field not in headers for field in fields):
        raise ValueError("Het personenrapport mist kolommen uit de naamkoppeling.")
    indices = [headers[field] - 1 for field in fields]
    comparison = Workbook()
    sheet = comparison.active
    comparison_fields = (*INPUT_COLUMNS, canonical_field, status_field)
    sheet.append(comparison_fields)
    comparison_headers = {field: i for i, field in enumerate(comparison_fields, 1)}
    queries = []
    anchors = set()
    for number, row in enumerate(people.iter_rows(min_row=2, values_only=True), start=2):
        record = tuple(row[i] for i in indices)
        canonical, status, combined, original = record[9:13]
        group = proposed.get((text(original), text(record[2])))
        if status == "Geen kandidaat" and group:
            ident, preferred = group
            sheet.append((*record[:2], preferred, name_initials(preferred), *record[4:8], 1, None, None))
            queries.append((number, sheet.max_row, ident, preferred))
        elif status != "Geen kandidaat" and (combined or canonical):
            anchor = combined or canonical
            anchors.add(anchor)
            anchor_status = "Gegroepeerd" if status in ("Gegroepeerd", "Gekoppeld") else status
            sheet.append((*record[:9], anchor, anchor_status))
    if not queries:
        comparison.close()
        return Counter()

    add_rare_name_links(sheet, comparison_headers, target_allowed=compatible_internal_target)
    votes = defaultdict(Counter)
    targets = comparison_headers[combined_field]
    reasons = comparison_headers[rare_reason_field]
    for _, row, ident, _ in queries:
        target = sheet.cell(row, targets).value
        reason = sheet.cell(row, reasons).value or ""
        if target in anchors and not reason.startswith("Groep van zeldzame naamvormen"):
            votes[ident][target] += 1
    comparison.close()

    preferred_column, = add_columns(people, headers, (("Voorkeursnaam_interne_groep", 34),))
    changed = Counter()
    for number, _, ident, preferred in queries:
        candidates = votes[ident].most_common()
        canonical, status = preferred, "Gegroepeerd"
        reason = (f"Losse kandidaten {ident} gegroepeerd als {preferred}" if loose
                  else f"Intern groepsvoorstel {ident} geaccepteerd als {preferred}")
        if candidates and (len(candidates) == 1 or candidates[0][1] > candidates[1][1]):
            canonical, support = candidates[0]
            status = "Gekoppeld"
            reason += f". Match met bestaande categorieën: {canonical} ({support} ondersteunende vermeldingen)"
        elif candidates:
            reason += ". Gedeelde hoogste steun voor " + " / ".join(name for name, _ in candidates[:2])
        if loose:
            status = LOOSE_CANDIDATES_STATUS
        for field, value in ((canonical_field, canonical), (combined_field, canonical), (status_field, status),
                             (rare_status_field, status), (rare_reason_field, reason), ("Toelichting_beoordeling", reason)):
            set_value(people.cell(number, headers[field]), value)
        set_value(people.cell(number, preferred_column), preferred)
        changed[status] += 1
    add_reviewed_name_parts(people, headers)
    return changed


def abbreviation(word):
    key = "".join(tokens(word))
    if key and (len(key) == 1 or word.endswith((".", ":")) and len(set(key)) == 1):
        return key[0]
    return None


def part_keys(parts):
    return tuple("".join(tokens(part)) for part in parts)


def equivalent_names(counts, parts):
    groups = defaultdict(list)
    for name, (first, particle, last) in parts.items():
        if first and last:
            mode = given_abbreviation(first)
            groups[part_keys((first, particle, last)), bool(mode and mode[0] == "initials")].append(name)
    equivalents = {}
    for names in groups.values():
        if len(names) > 1:
            preferred = min(names, key=lambda n: (
                len(n.split()) - len(name_words(n)), -counts[n], text(n), n,
            ))
            equivalents.update((name, preferred) for name in names if name != preferred)
    return equivalents


def review_by_deed(people, headers, names, parts, equivalents, joined_reviews):
    fields = ("Inventarisnummer", "Aktenummer", "Historische_naam", "Moderne_naam", "Rol", "Moderne_rol")
    if any(field not in headers for field in fields):
        return {}
    indices = [headers[field] - 1 for field in fields]
    full_names = defaultdict(list)
    incomplete = []
    names_by_key = {text(name): equivalents.get(name, name) for name in parts}
    for number, (row, name) in enumerate(zip(people.iter_rows(min_row=2, values_only=True), names), start=2):
        inventory, deed, historical, modern, role, modern_role = (row[index] for index in indices)
        tags = role_tags(role, modern_role) & PROFESSIONAL_ROLES
        if inventory is None or deed is None:
            continue
        act = inventory, deed
        candidate = (joined_reviews.get(name, (equivalents.get(name, name), None))[0] if name
                     else split_place(modern or historical)[0])
        first, particle, last = split_canonical_name(candidate)
        first_key, particle_key, last_key = part_keys((first, particle, last))
        initial = abbreviation(first) if first else None
        short_given = given_abbreviation(first)
        words = name_words(candidate)
        if first_key and last_key and not (initial or short_given) and not (last or "").endswith((".", ":")):
            target = names_by_key.get(text(candidate))
            surnames = {last_key}
            for variant in (historical, modern):
                variant_first, variant_particle, variant_last = part_keys(split_canonical_name(variant))
                if (variant_first and variant_last and variant_particle == particle_key
                        and variant_first[0] == first_key[0] and distance(variant_last, last_key) <= 2):
                    surnames.add(variant_last)
            full_names[act].append((target, first, first_key, particle_key, surnames, tags))
        elif name and (initial or short_given or len(words) == 1 or not first or (last or "").endswith((".", ":"))):
            surname = last or (words[-1] if words else "")
            surname_key = "".join(tokens(surname))
            if len(surname_key) >= 4:
                incomplete.append((number, act, initial or first_key, short_given, particle_key, surname_key,
                                   surname.endswith((".", ":")), tags))

    reviews = {}
    for number, act, first, short_given, particle, last, abbreviated, tags in incomplete:
        candidates = {}
        for candidate, given_words, given, prefix, surnames, roles in full_names[act]:
            fits_given = short_given in given_match_keys(given_words) if short_given else given.startswith(first)
            if not fits_given or particle and particle != prefix:
                continue
            if not any(surname == last or fold_word(surname) == fold_word(last)
                       or abbreviated and surname.startswith(last) for surname in surnames):
                continue
            shared = tags & roles
            bonus = 2 if shared & SPECIFIC_ROLES else int(bool(shared))
            candidates[candidate] = max(candidates.get(candidate, 0), bonus)
        if candidates:
            best_bonus = max(candidates.values())
            best = [candidate for candidate, bonus in candidates.items() if bonus == best_bonus]
            if len(best) == 1 and best[0] is not None:
                reason = "Unieke passende volledige naam in dezelfde akte"
                if best_bonus:
                    reason += " en overeenkomstige rol"
                reviews[number] = (best[0], reason)
    return reviews


def recover_joined_names(people, headers, names, parts, equivalents):
    fields = ("Inventarisnummer", "Aktenummer", "Rol", "Moderne_naam", "Moderne_rol")
    if any(field not in headers for field in fields):
        return {}
    joined = {
        name: "".join(tokens(name))
        for name in parts if len(name.split()) == 1 and len(tokens(name)) == 1
    }
    full = {}
    for name, (first, particle, last) in parts.items():
        if name in equivalents or not first or not last:
            continue
        given, prefix, surname = part_keys((first, particle, last))
        initial = abbreviation(first)
        if (len(given) >= 3 or initial) and len(surname) >= 3 and not last.endswith((".", ":")):
            full[name] = (given + prefix, surname, bool(initial))

    candidates = defaultdict(list)
    for name, letters in joined.items():
        for target, (prefix, surname, initial) in full.items():
            if not letters.startswith(prefix):
                continue
            remainder = letters[len(prefix):]
            if min(len(remainder), len(surname)) < 3 or abs(len(remainder) - len(surname)) > 2:
                continue
            edits = distance(remainder, surname)
            if edits == 0 or not initial and edits <= 2 and min(len(remainder), len(surname)) >= 4:
                candidates[name].append((target, edits))
    if not joined:
        return {}

    forms = {
        name: Form(name, name_initials(name))
        for name in joined.keys() | {target for pairs in candidates.values() for target, _ in pairs}
    }
    indices = [headers[field] - 1 for field in fields]
    for row, name in zip(people.iter_rows(min_row=2, values_only=True), names):
        form = forms.get(equivalents.get(name, name))
        if form is None:
            continue
        inventory, deed, role, modern, modern_role = (row[i] for i in indices)
        form.add((inventory, deed, name, None, role, modern, None, modern_role))

    matches = {}
    for name, options in candidates.items():
        source = forms[name]
        supported = []
        for target, edits in options:
            anchor = forms[target]
            common = (source.inventories & anchor.inventories) - {None, ""}
            if not common:
                continue
            modern = shared_modern(source, anchor) or (
                full[target][2] and source.modern[tokens(target)] >= max(2, source.n / 2)
            )
            bonus = shared_role_bonus(source, anchor)
            base = 5 if edits == 0 else 4 if len(common) >= 2 else 3
            score = base + 2 * modern + bonus
            if score >= 5:
                supported.append((score, modern, -edits, target, bonus))
        supported.sort(reverse=True)
        if supported and (len(supported) == 1 or supported[0][:3] > supported[1][:3]):
            _, modern, negative_edits, target, bonus = supported[0]
            basis = "overeenkomende moderne naam" if modern else "gedeelde inventaris"
            if bonus:
                basis += " en overeenkomstige rol"
            matches[name] = (target, f"Spatie hersteld, {-negative_edits} letterafwijking(en) in de achternaam, {basis}")
    for name, letters in joined.items():
        if name in matches or name in candidates:
            continue
        form = forms[name]
        variants = [
            modern for modern, n in form.modern.items()
            if len(modern) == 2 and len(modern[0]) == 1 and "".join(modern) == letters
            and n >= 2 and n > form.n / 2
        ]
        if variants:
            initial, surname = variants[0]
            matches[name] = (f"{initial.upper()} {surname.capitalize()}",
                             "Spatie tussen initiaal en achternaam hersteld op basis van de moderne naam")
    return matches


def name_part_score(points, edits, a, b):
    return points * max(0.0, 1 - edits / max(len(a), len(b)))


def compare_name_parts(counts, parts, reviewed_names, roles, *, progress=None):
    names = []
    for name, (first, particle, last) in parts.items():
        first_key, last_key = "".join(tokens(first)), "".join(tokens(last))
        if first_key and last_key:
            names.append((name, first, particle, last, first_key, last_key, "".join(tokens(particle))))
    names.sort(key=lambda item: (-counts[item[0]], text(item[0]), item[0]))
    pairs = []
    total = len(names) * (len(names) - 1) // 2
    if progress:
        progress(7, pairs_done=0, pairs_total=total)
    for index, (a, b) in enumerate(combinations(names, 2), start=1):
        if progress and index % 50_000 == 1 and index > 1:
            progress(7, pairs_done=index - 1, pairs_total=total)
        if abs(len(a[4]) - len(b[4])) > 2 or abs(len(a[5]) - len(b[5])) > 2:
            continue
        first_distance = distance(a[4], b[4])
        if first_distance > 2:
            continue
        last_distance = distance(a[5], b[5])
        if last_distance > 2:
            continue
        if (last_distance == 2 and short_surname_onset_differs(a[5], b[5])
                and not shared_modern(roles[a[0]], roles[b[0]])):
            continue
        particles_equal = a[6] == b[6]
        has_particle = bool(a[6] or b[6])
        given_points = name_part_score(20 if has_particle else 25, first_distance, a[4], b[4])
        surname_points = name_part_score(75, last_distance, a[5], b[5])
        particle_points = (
            name_part_score(5, distance(a[6], b[6]), a[6], b[6]) if has_particle else None
        )
        score = given_points + surname_points + (particle_points or 0)
        bonus = shared_role_bonus(roles[a[0]], roles[b[0]])
        reviewed = len(reviewed_names[a[0]]) == 1 and reviewed_names[a[0]] == reviewed_names[b[0]]
        pairs.append((
            a[0], b[0], first_distance, last_distance, first_distance + last_distance,
            "Gelijk" if particles_equal else "Verschillend", counts[a[0]], counts[b[0]],
            a[1], b[1], a[2], b[2], a[3], b[3],
            score, given_points, particle_points, surname_points,
            "Samengevoegd" if reviewed else None,
            bonus,
        ))
    if progress:
        progress(7, pairs_done=total, pairs_total=total)
    pairs.sort(key=lambda row: (-row[14], -row[19], row[4], -row[6], -row[7], text(row[0]), text(row[1])))
    return pairs, len(names)


def final_link_status(name, source_names, source_statuses):
    if len(name.split()) == 1:
        return "Eénwoordige naam"
    first, _, last = split_canonical_name(name)
    complete = bool(first and last and not (abbreviation(first) or given_abbreviation(first)) and not last.endswith((".", ":")))
    grouped = "Gegroepeerd" in source_statuses or len(source_names) > 1
    if complete and grouped:
        return "Gegroepeerd"
    if "Te controleren" in source_statuses or (not complete and not source_statuses):
        return "Te controleren"
    if "Gegroepeerd" in source_statuses:
        return "Gegroepeerd"
    return "Eigen naamvorm"


def review_short_given_names(roles, parts, equivalents, joined_reviews):
    longer_names = defaultdict(set)
    for name, (first, particle, last) in parts.items():
        given, prefix, surname = part_keys((first, particle, last))
        if len(given) > 2 and not given_abbreviation(first) and surname and not last.endswith((".", ":")):
            target = joined_reviews.get(name, (equivalents.get(name, name), None))[0]
            for key in given_match_keys(first):
                longer_names[key, prefix].add((fold_word(surname), target))

    reviews = {}
    for name, (first, particle, last) in parts.items():
        given, prefix, surname = part_keys((first, particle, last))
        short_given = given_abbreviation(first)
        if not ((short_given or 1 <= len(given) <= 2) and surname and not last.endswith((".", ":"))):
            continue
        surname = fold_word(surname)
        candidates = {}
        for variant, target in longer_names.get((short_given or ("prefix", given), prefix), ()):
            edits = surname_spelling_distance(surname, variant) if short_given or len(given) == 1 else (0 if surname == variant else None)
            if edits is not None:
                candidates[target] = min(edits, candidates.get(target, edits))
        source = roles[name]
        if candidates:
            def evidence(target):
                profile = roles.get(target)
                if profile is None:
                    return (-candidates[target], 0, 0, 0)
                return (-candidates[target], len(source.inventories & profile.inventories),
                        shared_role_bonus(source, profile), profile.n)

            ranked = sorted(candidates, key=lambda target: (*(-value for value in evidence(target)), text(target), target))
            target = ranked[0]
            reason = "Korte voornaam uitgebreid op basis van passende beginletters en achternaam"
            if candidates[target]:
                reason += f" ({candidates[target]} letterafwijking(en) in de achternaam)"
            if len(ranked) > 1 and evidence(target) == evidence(ranked[1]):
                reason += f" (gelijke score met {ranked[1]}, alfabetisch gekozen)"
            reviews[name] = target, reason
    return reviews


def add_letter_comparison(workbook, people, headers, canonical_names, *, progress=None):
    counts = Counter(name for name in canonical_names if name)
    parts = {name: split_canonical_name(name) for name in counts}
    equivalents = equivalent_names(counts, parts)
    joined_reviews = recover_joined_names(people, headers, canonical_names, parts, equivalents)
    deed_reviews = review_by_deed(people, headers, canonical_names, parts, equivalents, joined_reviews)
    reviewed_names = defaultdict(set)
    roles = {name: Form(name, "") for name in counts}
    role_columns = [headers.get(field) for field in ("Rol", "Moderne_rol")]
    modern_column = headers.get("Moderne_naam")
    inventory_column = headers.get("Inventarisnummer")
    for row, name in zip(people.iter_rows(min_row=2, values_only=True), canonical_names):
        if name:
            profile = roles[name]
            profile.n += 1
            profile.roles.update(role_tags(*(row[col - 1] if col else None for col in role_columns)))
            if modern_column:
                profile.modern[tokens(split_place(row[modern_column - 1])[0])] += 1
            if inventory_column and row[inventory_column - 1] is not None:
                profile.inventories.add(row[inventory_column - 1])
    short_given_reviews = review_short_given_names(roles, parts, equivalents, joined_reviews)
    columns = add_columns(people, headers, (
        *NAME_PART_COLUMNS, ("Canonieke_naam_na_beoordeling", 33),
        ("Toelichting_beoordeling", 77),
    ))
    status_column, = add_columns(people, headers, (("Naamkoppeling_na_beoordeling", 32),))
    round_two_status = headers.get("Naamkoppeling_ronde_2")
    final_rows = defaultdict(list)
    final_source_names = defaultdict(set)
    final_source_statuses = defaultdict(set)
    for row_number, name in enumerate(canonical_names, start=2):
        reviewed, reason = deed_reviews.get(row_number, joined_reviews.get(name, (name, None)))
        if reason is None and name in equivalents:
            reviewed, reason = equivalents[name], "Naamdelen gelijk na normalisatie van titel, leestekens en spaties"
        reviewed, reason = short_given_reviews.get(reviewed, (reviewed, reason))
        if name:
            reviewed_names[name].add(reviewed)
        values = (*parts.get(name, (None, None, None)), reviewed, reason)
        for column, value in zip(columns, values):
            set_value(people.cell(row=row_number, column=column), value)
        status_cell = people.cell(row=row_number, column=status_column)
        if not reviewed:
            status_cell.value = None
            continue
        key = text(reviewed)
        final_rows[key].append(status_cell)
        if name:
            final_source_names[key].add(text(name))
        if round_two_status:
            status = people.cell(row=row_number, column=round_two_status).value
            if status:
                final_source_statuses[key].add(status)

    for name, cells in final_rows.items():
        status = final_link_status(name, final_source_names[name], final_source_statuses[name])
        for cell in cells:
            cell.value = status

    add_reviewed_name_parts(people, headers)
    if progress:
        progress(6)
    add_rare_name_links(people, headers)
    apply_rare_link_status(people, headers)
    pairs, compared = compare_name_parts(counts, parts, reviewed_names, roles, progress=progress)
    title = "Lettervergelijking"
    if title in workbook.sheetnames:
        workbook.remove(workbook[title])
    sheet = workbook.create_sheet(title)
    sheet.sheet_view.showGridLines = False
    sheet.freeze_panes = "C6"
    sheet["A1"] = "Lettervergelijking van canonieke namen uit ronde 2"
    sheet["A1"].font = Font(name="Arial", size=14, bold=True, color="20374F")
    sheet["A2"] = "Gewichten: achternaam 75, voornamen 25. Met tussenvoegsel: voornamen 20, tussenvoegsel 5."
    sheet["A3"] = f"{compared} namen met voornaam en achternaam · {len(counts) - compared} onvolledig · {len(pairs)} kandidaatparen"
    sheet["A4"] = "Punten per deel = maximum × (1 − letterafstand / lengte van de langste vorm). De rolbonus sorteert paren met een gelijke naamscore."
    fields = (
        ("Canonieke naam 1", 37), ("Canonieke naam 2", 37), ("Verschil voornamen", 22),
        ("Verschil achternaam", 23), ("Verschil totaal", 18), ("Tussenvoegsels", 20),
        ("Records naam 1", 19), ("Records naam 2", 19), ("Voornamen 1", 25),
        ("Voornamen 2", 25), ("Tussenvoegsel 1", 21), ("Tussenvoegsel 2", 21),
        ("Achternaam 1", 30), ("Achternaam 2", 30),
        ("Score / 100", 15), ("Punten voornamen", 22), ("Punten tussenvoegsel", 24),
        ("Punten achternaam", 22), ("Beoordeling", 19),
        ("Rolbonus", 15),
    )
    sheet.append(tuple(label for label, _ in fields))
    for col, (_, width) in enumerate(fields, start=1):
        cell = sheet.cell(row=5, column=col)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")
        sheet.column_dimensions[get_column_letter(col)].width = width
    for row_number, pair in enumerate(pairs, start=6):
        for col, value in enumerate(pair, start=1):
            cell = sheet.cell(row=row_number, column=col)
            set_value(cell, value)
            if 15 <= col <= 18:
                cell.number_format = "0.0"
    sheet.auto_filter.ref = f"A5:T{sheet.max_row}"
    return len(pairs), compared, len(counts)


def link_canonical_names(rows, first_round):
    canonical_rows = []
    keys = []
    for row, (canonical, _, _) in zip(rows, first_round):
        if not canonical:
            keys.append(None)
            continue
        initials, name = name_initials(canonical), text(canonical)
        keys.append(name)
        canonical_rows.append((*row[:2], name, initials, *row[4:]))

    labels, summary = make_labels(
        collect_groups(canonical_rows, across_initials=True), evidence_round_two,
        prefer_frequency=True, review_variants=True, prefer_complete_reference=True,
    )
    results = [
        (name_initials(name) or None, *labels[("", name)]) if name is not None else (None,) * 4
        for name in keys
    ]
    return results, summary


def add_frequency_sheet(workbook, names, counts):
    sheet = workbook.create_sheet("Frequentieverdeling", 0)
    workbook.active = sheet
    sheet.sheet_view.showGridLines = False
    sheet.freeze_panes = "A7"
    total_names = len(counts)
    total_observations = sum(counts.values())
    sheet["A2"] = "Frequentieverdeling historische namen"
    sheet["A2"].font = Font(name="Arial", size=14, bold=True, color="20374F")
    sheet["A4"] = "Tabblad Personen · hoofdletterongevoelige telling"
    sheet["A5"] = f"{len(names) - total_observations} lege naamwaarden buiten de telling."
    sheet.append(("Observaties per naamvorm", "Aantal naamvormen", "% van naamvormen",
                  "Aantal observaties", "% van observaties"))
    for cell in sheet[6]:
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")
    for frequency, number in sorted(Counter(counts.values()).items()):
        observations = frequency * number
        sheet.append((frequency, number, number / total_names,
                      observations, observations / total_observations))
    sheet.append(("Totaal", total_names, float(bool(total_names)),
                  total_observations, float(bool(total_observations))))
    for row in sheet.iter_rows(min_row=7):
        for index in (0, 1, 3):
            row[index].number_format = "#,##0"
        for index in (2, 4):
            row[index].number_format = "0.000%"
    for cell in sheet[sheet.max_row]:
        cell.fill = PatternFill("solid", fgColor="E3ECF4")
        cell.font = Font(name="Arial", bold=True)
    for column, width in zip("ABCDE", (29, 23, 23, 22, 23)):
        sheet.column_dimensions[column].width = width


def prepare_historical_names(workbook, sheet, headers):
    historical_column = headers["Historische_naam"]
    original_column = headers.get("Historische_naam_origineel", historical_column)
    originals = [value for (value,) in sheet.iter_rows(min_row=2, min_col=original_column,
                                                       max_col=original_column, values_only=True)]
    names_and_places = [split_place(value.lower() if value else None) for value in originals]
    names = [name or None for name, _ in names_and_places]
    counts = Counter(text(name) for name in names if name)
    columns = [historical_column, *add_columns(sheet, headers, (*PREPARATION_COLUMNS, ("Historische_naam_origineel", 35),
                                                              ("Plaats", 30)))]
    for row_number, (original, (name, place)) in enumerate(zip(originals, names_and_places), start=2):
        parts = name.rsplit(maxsplit=1)
        first = parts[0] if len(parts) == 2 else None
        last = parts[-1] if parts else None
        values = (name or None, name_initials(name) or None, counts.get(text(name)), first, last, original, place)
        for column, value in zip(columns, values):
            set_value(sheet.cell(row=row_number, column=column), value)
    if "Frequentieverdeling" in workbook.sheetnames:
        workbook.remove(workbook["Frequentieverdeling"])
    add_frequency_sheet(workbook, names, counts)


def apply_and_report_internal_groups(sheet, headers, internal_groups):
    changes = apply_internal_name_groups(sheet, headers, internal_groups)
    print("Interne naamgroepen:", dict(changes))
    column = headers["Naamkoppeling_na_beoordeling"]
    count = sum(value == LOOSE_CANDIDATES_STATUS for (value,) in
                sheet.iter_rows(min_row=2, min_col=column, max_col=column, values_only=True))
    print(f"{LOOSE_CANDIDATES_STATUS}: {count} rijen in Naamkoppeling_na_beoordeling")
    print(f"Wildcardkoppeling: {link_remaining_with_wildcards(sheet, headers)} vermeldingen")


def canonicalize_workbook(input_path, output_path, *, compare_only=False, internal_groups=None):
    workbook = load_workbook(input_path)
    try:
        if "Personen" not in workbook.sheetnames:
            raise ValueError("Het Excel-bestand heeft geen tabblad Personen.")
        sheet = workbook["Personen"]
        headings = next(sheet.iter_rows(max_row=1, values_only=True))
        headers = {name: index for index, name in enumerate(headings, start=1) if name}
        if internal_groups and not compare_only and {"Historische_naam_origineel", "Koppeling_zeldzame_naamvorm", "Plaats"} <= headers.keys():
            apply_and_report_internal_groups(sheet, headers, internal_groups)
            save_workbook(workbook, output_path)
            return (), None
        if compare_only:
            canonical_column = headers.get("Canonieke_naam_ronde_2")
            if not canonical_column:
                raise ValueError("De kolom Canonieke_naam_ronde_2 ontbreekt op Personen.")
            names = [
                split_place(name)[0] or None
                for (name,) in sheet.iter_rows(min_row=2, min_col=canonical_column,
                                                max_col=canonical_column, values_only=True)
            ]
            comparison = add_letter_comparison(workbook, sheet, headers, names)
            if "Historische_naam_origineel" in headers or internal_groups:
                apply_and_report_internal_groups(sheet, headers, internal_groups)
            save_workbook(workbook, output_path)
            return (), comparison
        summaries, comparison = process_people_sheet(workbook, sheet, headers, internal_groups)
        save_workbook(workbook, output_path)
    finally:
        workbook.close()
    return summaries, comparison


def process_people_sheet(workbook, sheet, headers, internal_groups=None, *, progress=None):
    derived = {name for name, _ in PREPARATION_COLUMNS}
    missing = [name for name in INPUT_COLUMNS if name not in derived and name not in headers]
    if missing:
        raise ValueError("Ontbrekende kolommen op Personen: " + ", ".join(missing))

    prepare_historical_names(workbook, sheet, headers)
    indices = [headers[name] - 1 for name in INPUT_COLUMNS]
    rows = [
        tuple(row[index] for index in indices)
        for row in sheet.iter_rows(min_row=2, values_only=True)
    ]
    if progress:
        progress(3)
    labels, first_summary = make_labels(collect_groups(rows))
    first_round = [
        labels[(row[3] or "", text(row[2]))] if (row[8] or 0) >= MIN_MAIN_OBSERVATIONS else (None,) * 3
        for row in rows
    ]
    if progress:
        progress(4)
    second_round, second_summary = link_canonical_names(rows, first_round)
    columns = add_columns(sheet, headers, (
        *zip(RESULT_COLUMNS, (30, 23, 92)), *SECOND_ROUND_COLUMNS,
    ))
    for row_number, (first, second) in enumerate(zip(first_round, second_round), start=2):
        results = (*first, *second)
        for column, value in zip(columns, results):
            set_value(sheet.cell(row=row_number, column=column), value)

    if progress:
        progress(5)
    comparison = add_letter_comparison(workbook, sheet, headers, [row[1] for row in second_round], progress=progress)
    if progress:
        progress(8)
    apply_and_report_internal_groups(sheet, headers, internal_groups)
    return (first_summary, second_summary), comparison


ROLE_REPORT_RULES = {
    "getuige": r"(?:staten)?getu(?:i|ij|y)g\w*|get\.|attestant\w*|deposant\w*",
    "notaris": r"notari(?:s|us)\w*|nots\.",
    "ondertekenaar": r"onderteken\w*|onderteek\w*|ondergetekend\w*|signatar\w*",
    "schipper": r"schipp?er\w*|kapitein\w*|kapitain\w*|scheepsmeester\w*|schipsmeester\w*",
    "stuurman": r"stuurm\w*|stuijrm\w*",
    "matroos": r"matroos\w*|matrozen|bootsgezel\w*|scheepsgezel\w*|scheepsvolk\b",
    "bootsman": r"(?:hoog)?bootsman\w*|bootslieden",
    "bevrachter": r"bevracht\w*|vervracht\w*",
    "verlader": r"verla(?:der|ders|ad)\w*|verscheper\w*|inlader\w*",
    "reder": r"re[ed]{1,2}er\w*|reed?ers|rederij\w*",
    "eigenaar": r"(?:scheeps)?eigenaar\w*|eigenares\w*|eigendomhouder\w*|bezitter\w*|deelnemer in scheepspart\b",
    "verzekeraar": r"verzekeraar\w*|assurad\w*|assurateur\w*",
    "verzekerde": r"verzekerde\w*|assurantiehouder\w*|geassureerd\w*",
    "koopman": r"ko+pm[ae]nn?\w*|coopm[ae]nn?\w*|kooplied\w*|kooplui\w*|cooplu[iy]\w*|handelaar\w*|merchant\w*|marchand\w*",
    "compagnon": r"compagnon\w*|vennoot\w*|zakenpartner\w*|geassocieerd\w*",
    "comparant": r"comparant\w*|verschijnende persoon|verschenen persoon",
    "verzoeker": r"verzoek(?:er|ster|end)\w*|requirant\w*|requestrant\w*|suppliant\w*",
    "opdrachtgever": r"opdrachtgever\w*|aanbesteder\w*",
    "insinuant": r"insinuant\w*|insinueerder\w*|aanzegger\w*",
    "geïnsinueerde": r"geinsinueer\w*|aangezegde\w*",
    "gemachtigde": r"(?:gevol|ge)?machtigd\w*|volmachthouder\w*|vertegenwoordiger\w*|lasthebber\w*|gesubstitueerde\w*|gecommitteerde\w*",
    "volmachtgever": r"volmachtgever\w*|lastgever\w*|principaal\w*|principalen",
    "procureur": r"procureur\w*|procurator\w*",
    "advocaat": r"advoc(?:aat|aet|aten)\w*|raadsman\w*",
    "arbiter": r"arbit(?:er|ers|rant|rator)\w*|scheidsrech\w*|scheidsm\w*|goede\s?man\w*",
    "schepen": r"schepen\w*",
    "schout": r"schout\w*|baljuw\w*|drossaard\w*",
    "commissaris": r"commissaris\w*|commissarissen",
    "griffier": r"griffier\w*|secretaris\w*",
    "klerk": r"klerk\w*|clercq\w*|schrijver\w*",
    "makelaar": r"makelaar\w*|makela(a|e)r\w*",
    "schuldenaar": r"schuldenaar\w*|debiteur\w*|geldnemer\w*",
    "schuldeiser": r"schuldeiser\w*|crediteur\w*|kredietgever\w*|geldschieter\w*",
    "borg": r"borg\w*|cautionaris\w*|cautio\w*steller\w*|garant\w*",
    "begunstigde": r"(?:wissel)?begunstigd\w*|beneficiaris\w*",
    "geadresseerde": r"geadresseerd\w*|getrokkene\w*",
    "wisselgever": r"wisselgever\w*|trekker\w*",
    "betaler": r"betaler\w*|betalende\w*",
    "ontvanger": r"ontvang(?:er|ster|end)\w*|ontfang(?:er|ster)\w*|ontvong\w*",
    "cedent": r"cedent\w*|cederende\w*|overdrager\w*|transportgever\w*",
    "cessionaris": r"cessionaris\w*|verkrijger\w*|overnemer\w*",
    "consignataris": r"consignataris\w*|geconsigneerd\w*",
    "koper": r"koper\w*|aankoper\w*",
    "verkoper": r"verkoper\w*|verkoopster\w*",
    "leverancier": r"leverancier\w*|leveraar\w*",
    "huurder": r"huurder\w*|huurster\w*|pachter\w*",
    "verhuurder": r"verhuurder\w*|verhuurster\w*|verpachter\w*",
    "erflater": r"erfla[at]\w*|testateur\w*|testatrice\w*",
    "erfgenaam": r"erfgen(?:aam|ame|amen)\w*",
    "legataris": r"legatar\w*",
    "executeur": r"executeur\w*|executeurs\w*|testamentuitvoerder\w*",
    "voogd": r"voogd\w*|momber\w*",
    "curator": r"curator\w*",
    "echtgenoot": r"echtgen(?:oot|ote)\w*|huisvrouw\w*|echtelieden|(?:eerste|tweede|derde) man\b",
    "weduwe": r"weduw\w*",
    "broer": r"broer\w*|broeder\w*",
    "zus": r"zuster\w*|zus\b",
    "kind": r"zoon\w*|dochter\w*|kind\w*",
    "ouder": r"vader\w*|moeder\w*|ouder\w*",
    "minderjarige": r"minderjarig\w*|onmondig\w*",
    "overledene": r"overledene\b",
    "tegenpartij": r"tegenpartij\w*|gedaagde\w*|verweerder\w*",
    "eiser": r"eiser\w*|aanklager\w*",
    "belanghebbende": r"belanghebbend\w*|geinteresseerd\w*|betrokkene\w*",
    "partij": r"partij\w*",
    "timmerman": r"(?:scheeps)?timmerm\w*",
    "steenhouwer": r"steenhouwer\w*",
    "korendrager": r"korendrager\w*",
    "soldaat": r"soldaat\w*|luitenant\w*|sergeant\w*|korporaal\w*",
    "predikant": r"predikant\w*|dominee\w*|pastoor\w*",
    "arts": r"arts\w*|chirurg\w*|geneesheer\w*",
    "supercargo": r"supercarg[oa]\w*",
    "cargadoor": r"cargadoor\w*",
    "commissionair": r"commissionair\w*|factoo?r\w*",
    "acceptant": r"acceptant\w*",
    "taxateur": r"taxateur\w*",
    "appellant": r"appellant\w*",
    "zeilmaker": r"zeilmaker\w*|zeijlma[ck]\w*",
    "gouverneur": r"gouverneur\w*",
    "bewindhebber": r"bewindhebber\w*",
    "boekhouder": r"boekhouder\w*",
    "constabel": r"consta[bp]el\w*",
    "aanwezige": r"aanwezig\w*|omstander\w*",
    "vermeld": r"genoemd\w*|vermeld\w*|vermelding\w*",
}
ROLE_REPORT_PATTERNS = [(label, re.compile(r"\b(?:mede[- ]*)?(?:" + pattern + r")(?:\b|(?<=\.))"))
                        for label, pattern in ROLE_REPORT_RULES.items()]
ROLE_SEGMENTS = re.compile(r"[,;()/&\[\]]+|\s+(?:en|als)\s+")
ROLE_DETAIL = re.compile(r"\b(?:van|voor|door|bij|met|te|tot|namens|betreffende|vertegenwoordigd|residerend|binnen|in de plaats)\b")


@lru_cache(maxsize=65536)
def normalize_role_labels(role):
    normalized = "".join(char for char in unicodedata.normalize("NFD", text(role)) if not unicodedata.combining(char))
    labels = set()
    for segment in ROLE_SEGMENTS.split(normalized):
        segment = ROLE_DETAIL.split(segment, maxsplit=1)[0]
        labels.update(label for label, pattern in ROLE_REPORT_PATTERNS if pattern.search(segment))
    if len(labels) > 1:
        labels.discard("vermeld")
    return tuple(sorted(labels, key=text))


def summarize_role_observations(observations):
    totals, unknown = Counter(), Counter()
    roles = defaultdict(Counter)
    for name, role, count in observations:
        if not name:
            continue
        totals[name] += count
        labels = normalize_role_labels(role)
        if not labels:
            unknown[name] += count
        for label in labels:
            roles[name][label] += count
    result = []
    for name in sorted(totals, key=lambda name: (-totals[name], text(name), name)):
        ranked = sorted(roles[name].items(), key=lambda item: (-item[1], text(item[0])))
        top_four = [value for pair in ranked[:4] for value in pair]
        result.append([name, totals[name], unknown[name], *top_four, *([None] * (8 - len(top_four)))])
    return result


ROLE_REPORT_COLUMNS = ("Canonieke naam", "Vermeldingen", "Rol onbekend",
                       *(heading for i in range(1, 5) for heading in (f"Label {i}", f"Aantal {i}")))


def add_role_report(workbook, people):
    headers = {name: i for i, name in enumerate(next(people.iter_rows(max_row=1, values_only=True))) if name}
    canonical = headers.get("Canonieke_naam_inclusief_zeldzame_naamvormen")
    modern_role = headers.get("Moderne_rol")
    historical_role = headers.get("Rol")
    if canonical is None or modern_role is None:
        return
    observations = ((row[canonical], row[modern_role] or (row[historical_role] if historical_role is not None else None), 1)
                    for row in people.iter_rows(min_row=2, values_only=True))
    if ROLE_REPORT_SHEET in workbook.sheetnames:
        workbook.remove(workbook[ROLE_REPORT_SHEET])
    sheet = workbook.create_sheet(ROLE_REPORT_SHEET)
    sheet.append(ROLE_REPORT_COLUMNS)
    for number, row in enumerate(summarize_role_observations(observations), 2):
        for column, value in enumerate(row, 1):
            set_value(sheet.cell(number, column), value)
    for cell in sheet[1]:
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
    for column, width in enumerate((45, 15, 15, 23, 11, 23, 11, 23, 11, 23, 11), 1):
        sheet.column_dimensions[get_column_letter(column)].width = width
    sheet.auto_filter.ref = sheet.dimensions
    sheet.freeze_panes = "B2"


def fill_unmatched_names(people):
    headers = {cell.value: cell.column for cell in people[1] if cell.value}
    fields = ("Historische_naam", "Naamkoppeling_na_beoordeling", "Canonieke_naam_na_beoordeling",
              "Canonieke_naam_inclusief_zeldzame_naamvormen")
    if not all(field in headers for field in fields):
        return
    historical, status, canonical, combined = (headers[field] for field in fields)
    changed = False
    for number, row in enumerate(people.iter_rows(min_row=2, values_only=True), 2):
        name = row[historical - 1]
        if row[status - 1] != "Geen kandidaat" or not name:
            continue
        final = row[canonical - 1] or row[combined - 1] or title(name)
        for column in (canonical, combined):
            if not row[column - 1]:
                set_value(people.cell(number, column), final)
                changed = True
    if changed:
        add_reviewed_name_parts(people, headers)


def merge_one_letter_end_names(people):
    """Koppel een kleinere eindnaamgroep aan één sterkere, directe buur."""
    headers = {cell.value: cell.column for cell in people[1] if cell.value}
    fields = ("Canonieke_naam_inclusief_zeldzame_naamvormen", "Canonieke_naam_na_beoordeling",
              "Naamkoppeling_na_beoordeling", "Koppeling_zeldzame_naamvorm",
              "Toelichting_zeldzame_naamvorm", "Toelichting_beoordeling")
    if not all(field in headers for field in fields):
        return 0
    final, reviewed, status, rare_status, rare_reason, review_reason = (headers[field] for field in fields)
    mentions = defaultdict(list)
    for i, (name,) in enumerate(people.iter_rows(min_row=2, min_col=final, max_col=final, values_only=True), 2):
        if name:
            mentions[name].append(i)

    # Index op volledige voornamen en tussenvoegsel, daarna op de achternaam
    # en varianten met één letter weggelaten.
    exact, deletions, substitutions = defaultdict(set), defaultdict(set), defaultdict(set)
    keys = {}
    for name in mentions:
        first, particle, last = split_canonical_name(name)
        if (not first or not last or given_abbreviation(first) or last.endswith((".", ":"))
                or any(abbreviation(word) or word.endswith((".", ":")) for word in first.split())):
            continue
        context = tokens(first), tokens(particle)
        surname = " ".join(tokens(last))
        if not context[0] or not surname:
            continue
        keys[name] = context, surname
        exact[context, surname].add(name)
        for pos, letter in enumerate(surname):
            if letter.isalpha():
                shortened = surname[:pos] + surname[pos + 1:]
                deletions[context, shortened].add(name)
                substitutions[context, pos, shortened].add(name)

    proposals = {}
    for name, (context, surname) in keys.items():
        neighbors = set(deletions.get((context, surname), ()))
        for pos, letter in enumerate(surname):
            if letter.isalpha():
                shortened = surname[:pos] + surname[pos + 1:]
                neighbors.update(exact.get((context, shortened), ()))
                neighbors.update(substitutions.get((context, pos, shortened), ()))
        candidates = [other for other in neighbors if keys[other][1] != surname and
                      len(mentions[other]) >= len(mentions[name])]
        if len(candidates) == 1 and len(mentions[candidates[0]]) > len(mentions[name]):
            proposals[name] = candidates[0]

    changes = 0
    for name, target in proposals.items():
        if target in proposals:
            continue
        explanation = (
            f"Canonieke eindnamen: één letter verschil in de achternaam, dezelfde voornamen en hetzelfde "
            f"tussenvoegsel. {name} ({len(mentions[name])}) gekoppeld aan {target} ({len(mentions[target])})."
        )
        for i in mentions[name]:
            for column, value in ((final, target), (reviewed, target), (status, "Gekoppeld"),
                                  (rare_status, "Gekoppeld")):
                set_value(people.cell(i, column), value)
            for column in (rare_reason, review_reason):
                cell = people.cell(i, column)
                set_value(cell, f"{cell.value} | {explanation}" if cell.value else explanation)
            changes += 1
    if changes:
        add_reviewed_name_parts(people, headers)
    return changes


def save_workbook(workbook, output_path):
    people = workbook["Personen"]
    fill_unmatched_names(people)
    merge_one_letter_end_names(people)
    if not people.tables:
        people.auto_filter.ref = people.dimensions
    add_role_report(workbook, people)
    output = output_path.open("xb")
    try:
        with output:
            workbook.save(output)
    except Exception:
        output_path.unlink()
        raise


def main():
    parser = argparse.ArgumentParser(description="Verwerk een personenrapport tot canonieke namen.")
    parser.add_argument("invoer", type=Path, help="Excel-bestand met het tabblad Personen")
    parser.add_argument("uitvoer", type=Path, nargs="?", help="Pad voor het nieuwe Excel-bestand")
    parser.add_argument("--alleen-lettervergelijking", action="store_true",
                        help="Gebruik de bestaande Canonieke_naam_ronde_2 zonder de koppelingen te herberekenen")
    parser.add_argument("--interne-naamgroepen", type=Path,
                        help="Optionele import. Standaard bepaalt het script de groepen en losse kandidaten zelf.")
    args = parser.parse_args()
    output = args.uitvoer or args.invoer.with_name(args.invoer.stem + "_lettervergelijking.xlsx")
    if output.suffix.casefold() != ".xlsx":
        parser.error("Geef een uitvoerbestand met de extensie .xlsx op.")
    if output.exists():
        parser.error(f"Het uitvoerbestand bestaat al: {output}")
    try:
        summaries, comparison = canonicalize_workbook(
            args.invoer, output, compare_only=args.alleen_lettervergelijking, internal_groups=args.interne_naamgroepen,
        )
    except (OSError, ValueError) as exc:
        parser.error(str(exc))

    for round_number, summary in enumerate(summaries, start=1):
        print(f"Ronde {round_number}")
        for status in ("Gegroepeerd", "Eigen naamvorm", "Te controleren"):
            print(f"{status}: {summary[(status, 'naamvormen')]} naamvormen, {summary[(status, 'records')]} records")
    if comparison is not None:
        pairs, compared, unique = comparison
        print(f"Lettervergelijking: {pairs} kandidaatparen uit {compared} volledige namen ({unique} unieke namen totaal)")
    print(f"Uitvoer: {output}")


if __name__ == "__main__":
    main()
