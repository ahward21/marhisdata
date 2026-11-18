#!/usr/bin/env python3
"""
Maritime Knowledge Graph Query Utility
Allows fast querying of the Kùzu embedded graph database across Notaries 55, 59, 85, and 119.
"""

import os
import sys
import time
import json
import argparse
import kuzu

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
GRAPH_DB_FILE = os.path.join(BASE_DIR, "maritime_knowledge_graph.kuzu")

def get_connection(read_only=True):
    if not os.path.exists(GRAPH_DB_FILE):
        print(f"Error: Graph database not found at {GRAPH_DB_FILE}")
        print("Please run ingest_kuzu_graph.py first.")
        sys.exit(1)
    db = kuzu.Database(GRAPH_DB_FILE, read_only=read_only)
    return kuzu.Connection(db)

def print_table(headers, rows):
    if not rows:
        print("No results found.")
        return
    col_widths = [len(h) for h in headers]
    for row in rows:
        for i, val in enumerate(row):
            s = str(val) if val is not None else ""
            if len(s) > col_widths[i]:
                col_widths[i] = min(len(s), 60)
                
    header_line = " | ".join(h.ljust(col_widths[i]) for i, h in enumerate(headers))
    sep_line = "-+-".join("-" * col_widths[i] for i in range(len(headers)))
    print(header_line)
    print(sep_line)
    for row in rows:
        line_parts = []
        for i, val in enumerate(row):
            s = str(val) if val is not None else ""
            if len(s) > col_widths[i]:
                s = s[:col_widths[i]-3] + "..."
            line_parts.append(s.ljust(col_widths[i]))
        print(" | ".join(line_parts))
    print(f"\n({len(rows)} rows)")

def execute_cypher(query, output_json=False):
    conn = get_connection()
    t0 = time.time()
    try:
        res = conn.execute(query)
        elapsed_ms = (time.time() - t0) * 1000.0
        
        headers = res.get_column_names()
        rows = []
        while res.has_next():
            rows.append(res.get_next())
            
        if output_json:
            result_list = [dict(zip(headers, row)) for row in rows]
            print(json.dumps({"query": query, "elapsed_ms": round(elapsed_ms, 2), "count": len(rows), "results": result_list}, indent=2, ensure_ascii=False))
        else:
            print(f"Query executed in {elapsed_ms:.2f} ms:")
            print_table(headers, rows)
    except Exception as e:
        print(f"Cypher error: {e}")

def show_stats():
    conn = get_connection()
    print("=== Maritime Knowledge Graph Statistics ===")
    node_tables = ["Notary", "Deed", "Ship", "Skipper", "Person", "Location", "Cargo"]
    for tbl in node_tables:
        cnt = conn.execute(f"MATCH (n:{tbl}) RETURN count(n)").get_next()[0]
        print(f"  Nodes  ({tbl:10}): {cnt:,}")
        
    rel_tables = ["RECORDED_BY", "MENTIONS_SHIP", "MENTIONS_SKIPPER", "COMMANDED", "MENTIONS_PERSON", "INVOLVES_LOCATION", "CARRIED_CARGO"]
    for rel in rel_tables:
        cnt = conn.execute(f"MATCH ()-[r:{rel}]->() RETURN count(r)").get_next()[0]
        print(f"  Edges  ({rel:18}): {cnt:,}")

def search_ship(ship_name):
    print(f"=== Searching Graph for Ship: '{ship_name}' ===")
    cypher = f"""
    MATCH (s:Ship)<-[r:MENTIONS_SHIP]-(d:Deed)
    WHERE s.name =~ '(?i).*{ship_name}.*'
    OPTIONAL MATCH (d)-[:RECORDED_BY]->(ntr:Notary)
    RETURN s.name AS Ship, d.id AS Deed_ID, d.year AS Year, d.is_wreck AS Is_Wreck, ntr.name AS Notary, d.first_text AS Snippet
    ORDER BY d.year, d.id
    LIMIT 25
    """
    execute_cypher(cypher)

def search_skipper(skipper_name):
    print(f"=== Searching Graph for Skipper: '{skipper_name}' ===")
    cypher = f"""
    MATCH (sk:Skipper)
    WHERE sk.name =~ '(?i).*{skipper_name}.*'
    OPTIONAL MATCH (sk)-[:COMMANDED]->(s:Ship)
    OPTIONAL MATCH (d:Deed)-[:MENTIONS_SKIPPER]->(sk)
    RETURN sk.name AS Skipper, s.name AS Ship, d.id AS Deed_ID, d.year AS Year
    ORDER BY d.year
    LIMIT 25
    """
    execute_cypher(cypher)

def list_wrecks(limit=20):
    print(f"=== Shipwreck Dossiers (Wreck Deeds with Ships) ===")
    cypher = f"""
    MATCH (s:Ship)<-[:MENTIONS_SHIP]-(d:Deed {{is_wreck: true}})
    OPTIONAL MATCH (d)-[:RECORDED_BY]->(ntr:Notary)
    RETURN d.year AS Year, s.name AS Ship, d.id AS Deed_ID, ntr.name AS Notary, d.summary AS Summary
    ORDER BY d.year, s.name
    LIMIT {limit}
    """
    execute_cypher(cypher)

def main():
    parser = argparse.ArgumentParser(description="Maritime Knowledge Graph Query CLI (Kùzu)")
    parser.add_argument("--cypher", "-c", type=str, help="Execute raw Cypher query")
    parser.add_argument("--ship", "-s", type=str, help="Search for a ship and its deeds")
    parser.add_argument("--skipper", "-k", type=str, help="Search for a skipper and their ships")
    parser.add_argument("--wrecks", "-w", action="store_true", help="List shipwreck dossiers")
    parser.add_argument("--stats", action="store_true", help="Show knowledge graph summary statistics")
    parser.add_argument("--json", "-j", action="store_true", help="Output results in JSON format")
    parser.add_argument("--limit", type=int, default=25, help="Result limit")

    args = parser.parse_args()

    if args.stats:
        show_stats()
    elif args.cypher:
        execute_cypher(args.cypher, output_json=args.json)
    elif args.ship:
        search_ship(args.ship)
    elif args.skipper:
        search_skipper(args.skipper)
    elif args.wrecks:
        list_wrecks(limit=args.limit)
    else:
        parser.print_help()

if __name__ == "__main__":
    main()
