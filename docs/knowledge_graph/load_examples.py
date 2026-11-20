"""Build a small Kuzu graph from the example CSVs and run a few demo queries.

Needs only:  pip install kuzu==0.11.3
Usage:       python load_examples.py
Creates:     example_graph.kuzu next to this script (safe to delete).
"""
import os

import kuzu

HERE = os.path.dirname(os.path.abspath(__file__))
CSV = os.path.join(HERE, "example_data", "kuzu").replace("\\", "/")
DB = os.path.join(HERE, "example_graph.kuzu")

SCHEMA = [
    "CREATE NODE TABLE Notary(number STRING, name STRING, PRIMARY KEY(number))",
    "CREATE NODE TABLE Deed(id STRING, notary_no STRING, inventory_id STRING, deed_no INT64, work_date STRING, year INT64, summary STRING, is_wreck BOOLEAN, first_text STRING, PRIMARY KEY(id))",
    "CREATE NODE TABLE Ship(name STRING, PRIMARY KEY(name))",
    "CREATE NODE TABLE Skipper(name STRING, PRIMARY KEY(name))",
    "CREATE NODE TABLE Person(name STRING, role STRING, PRIMARY KEY(name))",
    "CREATE NODE TABLE Location(name STRING, PRIMARY KEY(name))",
    "CREATE NODE TABLE Cargo(name STRING, PRIMARY KEY(name))",
    "CREATE REL TABLE RECORDED_BY(FROM Deed TO Notary)",
    "CREATE REL TABLE MENTIONS_SHIP(FROM Deed TO Ship, raw_name STRING)",
    "CREATE REL TABLE MENTIONS_SKIPPER(FROM Deed TO Skipper, raw_name STRING)",
    "CREATE REL TABLE COMMANDED(FROM Skipper TO Ship)",
    "CREATE REL TABLE MENTIONS_PERSON(FROM Deed TO Person, role STRING)",
    "CREATE REL TABLE INVOLVES_LOCATION(FROM Deed TO Location)",
    "CREATE REL TABLE CARRIED_CARGO(FROM Deed TO Cargo)",
]
LOAD = [
    ("Notary", "notary.csv"), ("Deed", "deed.csv"), ("Ship", "ship.csv"), ("Skipper", "skipper.csv"),
    ("Person", "person.csv"), ("Location", "location.csv"), ("Cargo", "cargo.csv"),
    ("RECORDED_BY", "rel_recorded_by.csv"), ("MENTIONS_SHIP", "rel_mentions_ship.csv"),
    ("MENTIONS_SKIPPER", "rel_mentions_skipper.csv"), ("COMMANDED", "rel_commanded.csv"),
    ("MENTIONS_PERSON", "rel_mentions_person.csv"), ("INVOLVES_LOCATION", "rel_involves_location.csv"),
    ("CARRIED_CARGO", "rel_carried_cargo.csv"),
]
DEMO = {
    "Everything the Juffrouw Dina wreck deed links to":
        "MATCH (d:Deed {id:'AMS_5075_2714_358'})-[r]->(x) RETURN label(r) AS rel, label(x) AS type, coalesce(x.name, x.number) AS value ORDER BY rel",
    "Pietas deeds by year, with skippers":
        "MATCH (d:Deed)-[:MENTIONS_SHIP]->(:Ship {name:'Pietas'}) OPTIONAL MATCH (d)-[:MENTIONS_SKIPPER]->(k:Skipper) RETURN d.year, d.id, d.is_wreck, collect(k.name) ORDER BY d.year",
    "Ships Hendrick Rijckman commanded":
        "MATCH (:Skipper {name:'Hendrick Rijckman'})-[:COMMANDED]->(s:Ship) RETURN s.name",
    "Cargo carried in wreck deeds":
        "MATCH (d:Deed {is_wreck:true})-[:CARRIED_CARGO]->(c:Cargo) RETURN c.name, count(d) AS deeds ORDER BY deeds DESC LIMIT 10",
}


def main():
    for ext in ("", ".wal", ".lock"):
        if os.path.exists(DB + ext):
            os.remove(DB + ext)
    conn = kuzu.Connection(kuzu.Database(DB))
    for stmt in SCHEMA:
        conn.execute(stmt)
    for table, fn in LOAD:
        conn.execute(f"COPY {table} FROM '{CSV}/{fn}' (HEADER=true)")
    print(f"Example graph built: {DB}\n")
    for title, q in DEMO.items():
        print(f"== {title}\n   {q}")
        res = conn.execute(q)
        while res.has_next():
            print("  ", res.get_next())
        print()


if __name__ == "__main__":
    main()
