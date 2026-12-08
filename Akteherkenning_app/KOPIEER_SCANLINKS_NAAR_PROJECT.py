import sqlite3,time
from pathlib import Path
from tkinter import Tk,filedialog
def pick(title):
    r=Tk();r.withdraw();p=filedialog.askopenfilename(title=title,filetypes=[("SQLite database","*.sqlite *.db"),("Alle bestanden","*.*")]);r.destroy();return Path(p) if p else None
print("="*70, flush=True)
print("KOPIEER AMSTERDAM-SCANLINKS NAAR PROJECT", flush=True)
print("="*70, flush=True)
print("STAP 1: kies de PROJECTDATABASE die de links moet krijgen.", flush=True)
print("        Bijvoorbeeld: E:\\test akte herkenning\\projecten\\55_frans_bruijningh\\project.db", flush=True)
print("Er opent nu een bestandsvenster...", flush=True)
project=pick("STAP 1 - Kies PROJECTDATABASE (project.db)")
if not project: raise SystemExit("Afgebroken: geen project.db gekozen.")
print(f"GEKOZEN PROJECTDATABASE: {project}", flush=True)
print("", flush=True)
print("STAP 2: kies de CENTRALE SCANDATABASE met de Amsterdam-links.", flush=True)
print("        Kies: amsterdam_scans.sqlite", flush=True)
print("Er opent nu een tweede bestandsvenster...", flush=True)
central=pick("STAP 2 - Kies CENTRALE SCANDATABASE (amsterdam_scans.sqlite)")
if not central: raise SystemExit("Afgebroken: geen amsterdam_scans.sqlite gekozen.")
print(f"GEKOZEN CENTRALE DATABASE: {central}", flush=True)
print("", flush=True)
print("Databases openen en inventarissen bepalen...", flush=True)
p=sqlite3.connect(project);p.row_factory=sqlite3.Row
c=sqlite3.connect(f"file:{central.as_posix()}?mode=ro",uri=True);c.row_factory=sqlite3.Row
p.execute("""CREATE TABLE IF NOT EXISTS project_scan_links(
 toegang TEXT NOT NULL,inventaris TEXT NOT NULL,positie INTEGER NOT NULL,
 asset_id TEXT,bestandsnaam TEXT,iiif_info TEXT,bijgewerkt TEXT,
 PRIMARY KEY(toegang,inventaris,positie))""")
invs=set()
try:
    for r in p.execute("SELECT DISTINCT inventory_id FROM pages WHERE trim(coalesce(inventory_id,''))<>''"):
        invs.add(str(r[0]).strip())
except sqlite3.Error: pass
try:
    cols={r[1] for r in p.execute("PRAGMA table_info(inventory)")}
    if "identifier" in cols:
        for r in p.execute("SELECT DISTINCT identifier FROM inventory WHERE trim(coalesce(identifier,''))<>''"):
            invs.add(str(r[0]).strip())
except sqlite3.Error: pass
if not invs:
    p.close();c.close();raise SystemExit("GEEN inventarisnummers gevonden in deze project.db. Er is niets gewijzigd.")
print(f"Gevonden inventarissen in project: {len(invs)}", flush=True)
print("Start kopieren...", flush=True)
stamp=time.strftime("%Y-%m-%d %H:%M:%S");copied=0;empty=[]
for inv in sorted(invs):
    print(f"  Inventaris {inv}...", end="", flush=True)
    rows=c.execute("""SELECT toegang,inventaris,positie,asset_id,bestandsnaam,iiif_info FROM scans
                      WHERE toegang='5075' AND upper(trim(inventaris))=upper(trim(?)) ORDER BY positie""",(inv,)).fetchall()
    if not rows:
        empty.append(inv);print(" GEEN SCANS GEVONDEN", flush=True);continue
    print(f" {len(rows)} scans", flush=True)
    for r in rows:
        p.execute("""INSERT INTO project_scan_links(toegang,inventaris,positie,asset_id,bestandsnaam,iiif_info,bijgewerkt)
                     VALUES(?,?,?,?,?,?,?) ON CONFLICT(toegang,inventaris,positie) DO UPDATE SET
                     asset_id=excluded.asset_id,bestandsnaam=excluded.bestandsnaam,
                     iiif_info=excluded.iiif_info,bijgewerkt=excluded.bijgewerkt""",
                  (r["toegang"],r["inventaris"],r["positie"],r["asset_id"],r["bestandsnaam"],r["iiif_info"],stamp));copied+=1
p.commit();total=p.execute("SELECT COUNT(*) FROM project_scan_links WHERE toegang='5075'").fetchone()[0]
p.close();c.close()
print(f"KLAAR: {copied} scanlinks gekopieerd/bijgewerkt.")
print(f"Totaal in project.db: {total}")
print(f"Inventarissen in project: {len(invs)}")
if empty: print("Geen centrale scans gevonden voor:",", ".join(empty))
input("Enter om te sluiten...")
