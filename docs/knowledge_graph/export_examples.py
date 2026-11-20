"""Export small, self-contained example subgraphs from the full knowledge graph.

Usage (from the repository root, after INSTALL.bat):
    .venv\\Scripts\\python.exe docs\\knowledge_graph\\export_examples.py

Writes docs/knowledge_graph/example_data/:
    nodes.csv, edges.csv   - one flat file each, all example sets, with a `set` column
    examples.json          - same data, grouped per set (used by the diagram page)
    kuzu/                  - per-table CSVs matching the full graph schema (load_examples.py)
"""
import csv
import json
import os

import kuzu

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
GRAPH = os.path.join(ROOT, "maritime_knowledge_graph.kuzu")
OUT = os.path.join(HERE, "example_data")

# Each set = a list of deeds. The subgraph is those deeds plus everything they link to.
SETS = {
    "wreck_juffrouw_dina": {
        "title": "Wreck dossier: Juffrouw Dina (1659)",
        "story": "One deed: skipper Pieter Pieters Boogaart and four crew members declare what happened to the ship Juffrouw Dina in the storm of 20 November 1659.",
        "deeds": ["AMS_5075_2714_358"],
    },
    "ship_pietas": {
        "title": "A ship's life: Pietas (1661-1663)",
        "story": "Eight deeds about the Pietas, a ship of the Duke of Courland. Two are flagged as wreck deeds. The captain appears as both 'Andries Crava' and 'Andries de Crava': the graph keeps them as two skippers.",
        "ship": "Pietas",
    },
    "skipper_rijckman": {
        "title": "A skipper's career: Hendrick Rijckman",
        "story": "Every deed that mentions skipper Hendrick Rijckman, and the ships he is linked to.",
        "skipper": "Hendrick Rijckman",
    },
}

REL_SPECS = [
    # (rel table, target label, target key, edge property or None)
    ("RECORDED_BY", "Notary", "number", None),
    ("MENTIONS_SHIP", "Ship", "name", "raw_name"),
    ("MENTIONS_SKIPPER", "Skipper", "name", "raw_name"),
    ("MENTIONS_PERSON", "Person", "name", "role"),
    ("INVOLVES_LOCATION", "Location", "name", None),
    ("CARRIED_CARGO", "Cargo", "name", None),
]


def rows(conn, query, params=None):
    res = conn.execute(query, params or {})
    out = []
    while res.has_next():
        out.append(res.get_next())
    return out


def deed_ids_for(conn, spec):
    if "deeds" in spec:
        return spec["deeds"]
    if "ship" in spec:
        q = "MATCH (d:Deed)-[:MENTIONS_SHIP]->(s:Ship {name:$n}) RETURN DISTINCT d.id ORDER BY d.id"
        return [r[0] for r in rows(conn, q, {"n": spec["ship"]})]
    q = "MATCH (d:Deed)-[:MENTIONS_SKIPPER]->(k:Skipper {name:$n}) RETURN DISTINCT d.id ORDER BY d.id"
    return [r[0] for r in rows(conn, q, {"n": spec["skipper"]})]


def export_set(conn, key, spec):
    nodes, edges = {}, []

    def add(label, node_id, **props):
        nodes.setdefault((label, node_id), {"label": label, "id": node_id, **props})

    for did in deed_ids_for(conn, spec):
        d = rows(conn, "MATCH (d:Deed {id:$i}) RETURN d.notary_no, d.inventory_id, d.deed_no, d.work_date, d.year, d.summary, d.is_wreck, d.first_text", {"i": did})[0]
        add("Deed", did, notary_no=d[0], inventory_id=d[1], deed_no=d[2], work_date=d[3],
            year=d[4], summary=d[5], is_wreck=d[6], first_text=d[7])
        for rel, label, keyprop, eprop in REL_SPECS:
            ret = f"t.{keyprop}" + (", t.name" if label == "Notary" else "") + (", t.role" if label == "Person" else "") + (f", r.{eprop}" if eprop else "")
            for r in rows(conn, f"MATCH (d:Deed {{id:$i}})-[r:{rel}]->(t:{label}) RETURN {ret}", {"i": did}):
                tid = r[0]
                if label == "Notary":
                    add(label, tid, name=r[1])
                elif label == "Person":
                    add(label, tid, role=r[1])
                else:
                    add(label, tid)
                e = {"from": did, "rel": rel, "to": tid, "to_label": label}
                if eprop:
                    e[eprop] = r[-1]
                edges.append(e)

    # COMMANDED edges between skippers and ships that are both in this set
    skippers = [i for (l, i) in nodes if l == "Skipper"]
    ships = {i for (l, i) in nodes if l == "Ship"}
    for sk in skippers:
        for (sh,) in rows(conn, "MATCH (k:Skipper {name:$n})-[:COMMANDED]->(s:Ship) RETURN s.name", {"n": sk}):
            if sh in ships:
                edges.append({"from": sk, "rel": "COMMANDED", "to": sh, "to_label": "Ship"})

    # Order: deeds first, then by type
    order = ["Deed", "Notary", "Ship", "Skipper", "Person", "Location", "Cargo"]
    node_list = sorted(nodes.values(), key=lambda n: (order.index(n["label"]), str(n.get("year", "")), n["id"]))
    return {"key": key, "title": spec["title"], "story": spec["story"], "nodes": node_list, "edges": edges}


def main():
    conn = kuzu.Connection(kuzu.Database(GRAPH, read_only=True))
    os.makedirs(os.path.join(OUT, "kuzu"), exist_ok=True)
    sets = [export_set(conn, k, s) for k, s in SETS.items()]

    with open(os.path.join(OUT, "examples.json"), "w", encoding="utf-8") as f:
        json.dump({"sets": sets}, f, ensure_ascii=False, indent=1)

    # Flat files: easy to open in Excel
    with open(os.path.join(OUT, "nodes.csv"), "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["set", "type", "id", "year", "is_wreck", "role", "summary"])
        for s in sets:
            for n in s["nodes"]:
                w.writerow([s["key"], n["label"], n["id"], n.get("year", ""), n.get("is_wreck", ""),
                            n.get("role", ""), n.get("summary", "") or n.get("name", "")])
    with open(os.path.join(OUT, "edges.csv"), "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(["set", "from", "relationship", "to", "to_type", "detail"])
        for s in sets:
            for e in s["edges"]:
                w.writerow([s["key"], e["from"], e["rel"], e["to"], e["to_label"], e.get("raw_name") or e.get("role") or ""])

    # Per-table CSVs in the exact column layout of ingest_kuzu_graph.py (all sets merged)
    tables = {k: {} for k in ["Notary", "Deed", "Ship", "Skipper", "Person", "Location", "Cargo"]}
    rels = {r: set() for r, *_ in REL_SPECS}
    rels["COMMANDED"] = set()
    for s in sets:
        for n in s["nodes"]:
            tables[n["label"]][n["id"]] = n
        for e in s["edges"]:
            rels[e["rel"]].add((e["from"], e["to"], e.get("raw_name") or e.get("role")))

    def wcsv(name, header, data):
        with open(os.path.join(OUT, "kuzu", name), "w", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            w.writerow(header)
            w.writerows(data)

    wcsv("notary.csv", ["number", "name"], [[n["id"], n["name"]] for n in tables["Notary"].values()])
    wcsv("deed.csv", ["id", "notary_no", "inventory_id", "deed_no", "work_date", "year", "summary", "is_wreck", "first_text"],
         [[n["id"], n["notary_no"], n["inventory_id"], n["deed_no"], n["work_date"], n["year"], n["summary"], n["is_wreck"], n["first_text"]] for n in tables["Deed"].values()])
    for lbl in ["Ship", "Skipper", "Location", "Cargo"]:
        wcsv(f"{lbl.lower()}.csv", ["name"], [[i] for i in tables[lbl]])
    wcsv("person.csv", ["name", "role"], [[n["id"], n["role"]] for n in tables["Person"].values()])
    for rel, *_ in REL_SPECS:
        has_prop = rel in ("MENTIONS_SHIP", "MENTIONS_SKIPPER", "MENTIONS_PERSON")
        hdr = ["from", "to"] + (["raw_name" if rel != "MENTIONS_PERSON" else "role"] if has_prop else [])
        wcsv(f"rel_{rel.lower()}.csv", hdr, [list(t if has_prop else t[:2]) for t in sorted(rels[rel], key=str)])
    wcsv("rel_commanded.csv", ["from", "to"], [list(t[:2]) for t in sorted(rels["COMMANDED"])])

    for s in sets:
        print(f"{s['key']}: {len(s['nodes'])} nodes, {len(s['edges'])} edges")


if __name__ == "__main__":
    main()
