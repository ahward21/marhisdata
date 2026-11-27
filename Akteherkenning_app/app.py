from pathlib import Path
import difflib
import unicodedata
from http.server import ThreadingHTTPServer,BaseHTTPRequestHandler
from urllib.parse import urlparse,parse_qs,unquote
import sqlite3,csv,json,mimetypes,webbrowser,threading,time,re,zipfile,shutil,io,os,random,hashlib,urllib.request,urllib.error,xml.etree.ElementTree as ET,queue,subprocess,socket
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
from PIL import Image
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import date,timedelta,datetime
from analysis import classify,classify_lines,detect_beginnings,detect_dates
# v29.345: bepaal de installatie-root dynamisch vanaf de map waarin app.py staat.
# Hierdoor blijft Akteherkenning werken wanneer Windows een externe schijf een andere
# stationsletter geeft (bijv. E: -> D:). Verwachte layout:
#   <ROOT>\Akteherkenning_app\app.py
#   <ROOT>\projecten
APP_DIR=Path(__file__).resolve().parent
ROOT=APP_DIR.parent
PROJECTS_DIR=ROOT/'projecten'; PROJECTS_DIR.mkdir(parents=True,exist_ok=True)
# v29.345: NOOIT meer een gedeeld active_project.json gebruiken om een nieuwe
# serverinstantie te initialiseren. Elke Python-processessie begint neutraal.
# De onderstaande 119-waarden zijn alleen een veilige bootstrap voor oude functies;
# SESSION_PROJECT_OPEN blijft False totdat deze server zelf expliciet Open uitvoert.
ACTIVE_FILE=PROJECTS_DIR/'active_project.json'  # alleen legacy-bestand; niet lezen/schrijven voor sessiestatus
DEFAULT_PROJECT={'notary_no':'119','notary_name':'Vincent Swanenburgh','folder':'119_vincent_swanenburgh','status':'niet geopend'}
ACTIVE=dict(DEFAULT_PROJECT)
NOTARY_NO='119'; NOTARY_DISPLAY='Vincent Swanenburgh'
NOTARY_NAME='119_vincent_swanenburgh'
PROJECT_DIR=PROJECTS_DIR/NOTARY_NAME; PROJECT_DIR.mkdir(parents=True,exist_ok=True)
DB=PROJECT_DIR/'project.db'; PROJECT_INFO=PROJECT_DIR/'project.json'
# Current source convention. Multiple inventory folders can live below the notary folder.
# Nieuwe bronopzet: één hoofdmap per notaris, bv. E:\\test akte herkenning\\119\\jpg en \\page.
# Oude structuur blijft als fallback leesbaar.
_source_candidates=[ROOT/NOTARY_NO, ROOT/f"{NOTARY_NO} {NOTARY_DISPLAY.lower()}"]
_saved_source=''
if PROJECT_INFO.exists():
 try:_saved_source=json.loads(PROJECT_INFO.read_text(encoding='utf-8')).get('source_root','')
 except:_saved_source=''
NOTARY_SOURCE=Path(_saved_source) if _saved_source and Path(_saved_source).exists() else next((x for x in _source_candidates if x.exists()),_source_candidates[0])
CASE=NOTARY_SOURCE
ANA=CASE/'pagina_analyse'; JPG=CASE/'jpg'; XML=CASE/'page'
LEGACY_DB=Path(__file__).with_name('project.db')

def _existing_project_db(project_dir, infofile, notary_no):
 """Vind de bestaande projectdatabase zonder ooit een lege DB te maken.
 Werkt zowel bij programma-start als bij een directe projectswitch."""
 candidates=[]
 try:
  if infofile.exists():
   z=json.loads(infofile.read_text(encoding='utf-8'))
   raw=str(z.get('database') or '').strip()
   if raw:
    q=Path(raw)
    if not q.is_absolute(): q=project_dir/q
    candidates.append(q)
 except Exception: pass
 candidates.append(project_dir/'project.db')
 for q in sorted(project_dir.glob('*.db')):
  if q not in candidates:candidates.append(q)
 # Project 119 bestond oorspronkelijk als project.db naast app.py.
 if str(notary_no)=='119' and LEGACY_DB.exists() and LEGACY_DB not in candidates:
  candidates.append(LEGACY_DB)
 existing=[q for q in candidates if q.exists()]
 if not existing:return None
 def pages(q):
  try:
   cc=sqlite3.connect(q);n=cc.execute('select count(*) from pages').fetchone()[0];cc.close();return int(n or 0)
  except Exception:return -1
 return max(existing,key=pages)

# BELANGRIJK: ook bij een verse programmastart dezelfde bestaande DB-resolver
# gebruiken als bij Projecten > Open. v29.285 deed dit alleen tijdens de switch,
# waardoor een herstart weer projecten/<folder>/project.db (soms leeg) kon openen.
_resolved_db=_existing_project_db(PROJECT_DIR,PROJECT_INFO,NOTARY_NO)
if _resolved_db is not None: DB=_resolved_db
elif LEGACY_DB.exists() and NOTARY_NO=='119':
 shutil.copy2(LEGACY_DB,PROJECT_DIR/'project.db');DB=PROJECT_DIR/'project.db'
PORT_START=9282

def other_running_projects():
 """Vraag andere lokale Akteherkenning-sessies welk project zij gebruiken."""
 found=[]
 for port in range(PORT_START,PORT_START+12):
  try:
   with urllib.request.urlopen(f'http://127.0.0.1:{port}/api/project',timeout=0.03) as r:
    z=json.loads(r.read().decode('utf-8','replace'))
   a=z.get('active') or {}
   folder=str(a.get('folder') or '').strip()
   if folder: found.append({'port':port,'folder':folder,'notary_no':str(a.get('notary_no') or ''),'notary_name':str(a.get('notary_name') or '')})
  except Exception:
   pass
 return found

def project_used_elsewhere(folder=None):
 folder=str(folder or NOTARY_NAME)
 return [x for x in other_running_projects() if x.get('folder')==folder]

class ExclusiveThreadingHTTPServer(ThreadingHTTPServer):
 # Windows: voorkom dat twee Akteherkenning-processen dezelfde luisterpoort
 # kunnen binden via SO_REUSEADDR. Iedere programmastart moet een eigen poort krijgen.
 allow_reuse_address = False
 def server_bind(self):
  if os.name == 'nt' and hasattr(socket, 'SO_EXCLUSIVEADDRUSE'):
   self.socket.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
  super().server_bind()

def make_server(handler, host='127.0.0.1', start_port=PORT_START, tries=100):
 # Bind direct en exclusief. Als 9282 bezet is, ga naar 9283 enzovoort.
 # We testen dus niet eerst met een losse socket: de server zelf reserveert de poort.
 last_error=None
 for port in range(start_port,start_port+tries):
  try:
   return ExclusiveThreadingHTTPServer((host,port),handler)
  except OSError as e:
   last_error=e
   continue
 # Laat het OS als laatste redmiddel zelf een vrije lokale poort kiezen,
 # nog steeds met exclusieve Windows-binding.
 try:
  return ExclusiveThreadingHTTPServer((host,0),handler)
 except OSError:
  if last_error: raise last_error
  raise

_SCHEMA_MIGRATION_LOCK=threading.RLock()

# v29.345: projectswitch-gate. Normale HTTP-requests mogen parallel lopen,
# maar een projectswitch wacht tot alle lopende requests klaar zijn en blokkeert
# nieuwe requests totdat alle globale projectpaden/DB-verwijzingen atomair zijn omgezet.
_PROJECT_GATE_COND=threading.Condition(threading.RLock())
_PROJECT_GATE_READERS=0
_PROJECT_GATE_SWITCHING=False
# v29.345: actief is uitsluitend sessiestatus. Bij programma-start is geen project geopend.
SESSION_PROJECT_OPEN=False
SESSION_PROJECT_PREPARED=False
SESSION_SELECTED_SOURCE_ROOT=''
SESSION_ID=f'{os.getpid()}-{int(time.time())}'
SESSION_PORT=None

def _project_request_enter(exclusive=False):
 global _PROJECT_GATE_READERS,_PROJECT_GATE_SWITCHING
 with _PROJECT_GATE_COND:
  if exclusive:
   while _PROJECT_GATE_SWITCHING:
    _PROJECT_GATE_COND.wait()
   _PROJECT_GATE_SWITCHING=True
   while _PROJECT_GATE_READERS:
    _PROJECT_GATE_COND.wait()
  else:
   while _PROJECT_GATE_SWITCHING:
    _PROJECT_GATE_COND.wait()
   _PROJECT_GATE_READERS+=1

def _project_request_exit(exclusive=False):
 global _PROJECT_GATE_READERS,_PROJECT_GATE_SWITCHING
 with _PROJECT_GATE_COND:
  if exclusive:
   _PROJECT_GATE_SWITCHING=False
  else:
   _PROJECT_GATE_READERS=max(0,_PROJECT_GATE_READERS-1)
  _PROJECT_GATE_COND.notify_all()
KNOWLEDGE_DB=ROOT/'datum_kennisbank.sqlite'

def knowledge_con():
 c=sqlite3.connect(KNOWLEDGE_DB);c.row_factory=sqlite3.Row
 c.execute("create table if not exists date_knowledge(id integer primary key autoincrement,component text not null,pattern text not null,value integer not null,pattern_type text not null default 'literal',scope text not null default 'global',notary_no text,note text,created_at text default current_timestamp,last_seen text,use_count integer not null default 0,unique(component,pattern,value,scope,notary_no))")
 # Remove accidental overly-generic rule created during testing.
 c.execute("delete from date_knowledge where component='month' and lower(trim(pattern))='mij' and value=5")
 c.commit();return c

def _knorm(x):
 x=unicodedata.normalize('NFKD',str(x or '').lower())
 return ''.join(ch for ch in x if not unicodedata.combining(ch)).strip()

def date_context_text(text):
 """Return only plausible deed-date context near the beginning, not arbitrary body text."""
 lines=[x.strip() for x in str(text or '').splitlines() if x.strip()]
 # Date normally sits in the opening; keep this deliberately narrow.
 return ' '.join(lines[:6])[:1800]

def pattern_in_date_context(component,pattern,text):
 ctx=date_context_text(text); nctx=_knorm(ctx); np=_knorm(pattern)
 if not np:return False
 # Romeinse dagpatronen uit de kennisbank moeten als volledig token matchen.
 # x=10 mag dus nooit xi/xii/xix/xx als 10 herkennen.
 roman_rx=_roman_day_pattern_regex(pattern) if component=='day' else None
 roman_day_pat=bool(roman_rx)
 starts=[]
 if roman_day_pat:
  # Gebruik de datumcontext met originele spaties: xiii, x iii en x i i i matchen flexibel.
  starts=[m.start() for m in re.finditer(roman_rx,ctx,re.I)]
 else:
  if np not in nctx:return False
  p=0
  while True:
   i=nctx.find(np,p)
   if i<0:break
   starts.append(i);p=i+max(1,len(np))
 if not starts:return False
 for i in starts:
  win=nctx[max(0,i-90):min(len(nctx),i+len(np)+90)]
  has_year=bool(re.search(r'\b(?:15|16|17|18|19|20)\d{2}\b',win)) or bool(re.search(r'\b(?:ao|anno)\b',win))
  has_day=bool(re.search(r'\b(?:[0-3]?\d|[ivxlcdm]{1,8}|eerste|tweede|derde|vierde|vijfde|sesde|zesde|sevende|achtste|negende|tiende|elfde|twaalfde|dertiende|veertiende|vijftiende|sestiende|zeventiende|achttiende|negentiende|twintigste)\b',win,re.I))
  # Month knowledge must sit near a year/Ao or plausible day marker.
  if component=='month' and (has_year or has_day):return True
  if component=='day' and has_year:return True
  if component=='year':return True
 return False

def knowledge_matches(component,text):
 c=knowledge_con(); rows=c.execute("select * from date_knowledge where component=? and (scope='global' or (scope='notary' and notary_no=?)) order by case when scope='notary' then 0 else 1 end,id",(component,NOTARY_NO)).fetchall()
 nt=_knorm(text)
 for r in rows:
  ok=False
  if r['pattern_type']=='regex':
   try:ok=bool(re.search(r['pattern'],text or '',re.I))
   except:ok=False
  else:ok=pattern_in_date_context(component,r['pattern'],text)
  if ok:
   c.execute("update date_knowledge set use_count=use_count+1,last_seen=current_timestamp where id=?",(r['id'],));c.commit()
   val=int(r['value']);pat=r['pattern'];c.close();return val,pat
 c.close();return None,None

def add_knowledge(component,pattern,value,scope='global',note=''):
 component=str(component).lower().strip()
 if component not in ('year','month','day'):raise ValueError('component moet year/month/day zijn')
 value=int(value)
 if component=='month' and not 1<=value<=12:raise ValueError('maand moet 1-12 zijn')
 if component=='day' and not 1<=value<=31:raise ValueError('dag moet 1-31 zijn')
 if component=='year' and not 1000<=value<=2500:raise ValueError('ongeldig jaar')
 pattern=str(pattern or '').strip()
 if not pattern:raise ValueError('lege tekstselectie')
 scope='notary' if scope=='notary' else 'global'
 c=knowledge_con()
 c.execute("insert or ignore into date_knowledge(component,pattern,value,pattern_type,scope,notary_no,note) values(?,?,?,'literal',?,?,?)",(component,pattern,value,scope,(NOTARY_NO if scope=='notary' else None),note))
 c.commit();c.close()

def ensure_text_read_columns(c):
 cols={x[1] for x in c.execute('pragma table_info(deeds)')}
 for col,typ in [('text_year','INTEGER'),('text_year_raw','TEXT'),('text_month','INTEGER'),('text_month_raw','TEXT'),('text_day','INTEGER'),('text_day_raw','TEXT')]:
  if col not in cols:c.execute(f'alter table deeds add column {col} {typ}')
 cols={x[1] for x in c.execute('pragma table_info(deeds)')}
 if 'source_month_raw' in cols:c.execute("update deeds set text_month=source_month,text_month_raw=source_month_raw where text_month is null and source_month_raw is not null and trim(source_month_raw)<>''")
 if 'source_year_raw' in cols:c.execute("update deeds set text_year=source_year,text_year_raw=source_year_raw where text_year is null and source_year_raw is not null and trim(source_year_raw)<>''")
 c.commit()

def _knowledge_rule_hits_deed(component,pattern,body):
 """Zelfde datumpositie gebruiken als de datumlezers; vooral Dag mag niet op willekeurige tekst matchen."""
 body=body or ''
 if component=='day':
  lines=[x.strip() for x in body.splitlines() if x.strip()]
  head=' '.join(lines[:18])[:4500]
  slot=_day_slot_before_month(head)
  if not slot:return False
  if _knorm(slot)==_knorm(pattern):return True
  rx=_roman_day_pattern_regex(pattern)
  return bool(rx and re.fullmatch(rx,slot,re.I))
 return pattern_in_date_context(component,pattern,body)

def reapply_knowledge_rule(component,pattern,value,scope='global'):
 c=con();ensure_text_read_columns(c)
 cols={x[1] for x in c.execute('pragma table_info(deeds)')}
 textcol={'year':'text_year','month':'text_month','day':'text_day'}[component]
 textraw={'year':'text_year_raw','month':'text_month_raw','day':'text_day_raw'}[component]
 sourcecol={'year':'source_year','month':'source_month','day':'source_day'}[component]
 sourceraw={'year':'source_year_raw','month':'source_month_raw','day':'source_day_raw'}[component]
 origin={'year':'source_year_origin','month':'source_month_origin','day':'source_day_origin'}[component]
 changed=0
 for r in c.execute("select inventory_id,deed_no,source_text from deeds order by inventory_id,deed_no").fetchall():
  body=_deed_body(r['source_text']) or ''
  if _knowledge_rule_hits_deed(component,pattern,body):
   sets=[f'{textcol}=?',f'{textraw}=?']; vals=[int(value),pattern]
   # Een geleerd patroon is een expliciete tekstlezing. Werk daarom ook de actuele datumcomponent bij,
   # zodat de akte direct uit de werklijst 'niet herkend' verdwijnt.
   if sourcecol in cols:sets.append(f'{sourcecol}=?');vals.append(int(value))
   if sourceraw in cols:sets.append(f'{sourceraw}=?');vals.append(pattern)
   if origin in cols:sets.append(f'{origin}=?');vals.append('kennisbank')
   vals.extend([r['inventory_id'],r['deed_no']])
   c.execute(f"update deeds set {','.join(sets)} where inventory_id=? and deed_no=?",vals);changed+=1
 # v29.345: text_* is de actuele uitkomst van de tekstherkenner.  Bij oudere
 # akten kan die waarde al correct zijn terwijl source_* nog leeg is.  Een nieuw
 # kennisbankrecord moet zulke herkende waarden ook werkelijk naar de actuele
 # datumcomponent terugschrijven; anders blijft 'Jaar/Maand/Dag niet herkend'
 # dezelfde akten tonen ondanks Tekst: J/M/D.  Vul uitsluitend lege source_*
 # waarden, zodat bestaande/gecorrigeerde datums nooit worden overschreven.
 sync_sets=[f'{sourcecol}={textcol}']
 if sourceraw in cols:sync_sets.append(f'{sourceraw}=coalesce({textraw},{sourceraw})')
 if origin in cols:sync_sets.append(f"{origin}='kennisbank'")
 cur=c.execute(f"update deeds set {','.join(sync_sets)} where {sourcecol} is null and {textcol} is not null")
 synced=int(cur.rowcount or 0)
 c.commit();c.close();return changed+synced

def xlsx_col(n):
 out=''
 while n:
  n,r=divmod(n-1,26);out=chr(65+r)+out
 return out

def simple_xlsx_bytes(sheets):
 import io
 from xml.sax.saxutils import escape as xe
 bio=io.BytesIO()
 with zipfile.ZipFile(bio,'w',zipfile.ZIP_DEFLATED) as z:
  z.writestr('[Content_Types].xml','<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'+''.join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for i in range(1,len(sheets)+1))+'</Types>')
  z.writestr('_rels/.rels','<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
  z.writestr('xl/workbook.xml','<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'+''.join(f'<sheet name="{xe(name[:31])}" sheetId="{i}" r:id="rId{i}"/>' for i,(name,_) in enumerate(sheets,1))+'</sheets></workbook>')
  z.writestr('xl/_rels/workbook.xml.rels','<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+''.join(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>' for i in range(1,len(sheets)+1))+'</Relationships>')
  for si,(name,rows) in enumerate(sheets,1):
   rr=[]
   for ri,row in enumerate(rows,1):
    cells=[]
    for ci,val in enumerate(row,1):
     ref=f'{xlsx_col(ci)}{ri}'
     if isinstance(val,(int,float)) and not isinstance(val,bool):cells.append(f'<c r="{ref}"><v>{val}</v></c>')
     else:cells.append(f'<c r="{ref}" t="inlineStr"><is><t>{xe(str(val if val is not None else ""))}</t></is></c>')
    rr.append(f'<row r="{ri}">{"".join(cells)}</row>')
   z.writestr(f'xl/worksheets/sheet{si}.xml','<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'+''.join(rr)+'</sheetData></worksheet>')
 return bio.getvalue()

JOBS={}; JOB_LOCK=threading.Lock(); DEED_SAVE_LOCK=threading.Lock(); EXECUTOR=ThreadPoolExecutor(max_workers=3); IMPORT_EXECUTOR=ThreadPoolExecutor(max_workers=1)
RESUME_AUDIT={'running':False,'started_at':'','updated_at':'','current':'','done':0,'total':0,'rows':[],'error':''}; RESUME_AUDIT_LOCK=threading.Lock()
# v29.345: de projectimport heeft een eigen executor. Anders kan de importtaak dezelfde
# drie workerplaatsen bezetten die daarna nodig zijn voor de inventarisopbouw.

INV_XLSX=(ROOT/'invnr-ams.xlsx') if (ROOT/'invnr-ams.xlsx').exists() else Path(__file__).with_name('invnr-ams.xlsx')

def _cell_text(c,shared,ns):
 t=c.get('t')
 v=c.find('m:v',ns)
 if t=='inlineStr':
  q=c.find('m:is/m:t',ns); return (q.text or '') if q is not None else ''
 if v is None:return ''
 val=v.text or ''
 if t=='s':
  try:return shared[int(val)]
  except:return val
 return val

def read_inventory_xlsx(path):
 """Lees tabblad invnr uit XLSX met alleen Python-standaardbibliotheek.
 Identifier blijft tekst: 1C, 2708 enz. worden dus niet numeriek gemaakt."""
 if not path.exists():return []
 with zipfile.ZipFile(path) as z:
  shared=[]
  if 'xl/sharedStrings.xml' in z.namelist():
   root=ET.fromstring(z.read('xl/sharedStrings.xml'))
   for si in root:
    shared.append(''.join((t.text or '') for t in si.iter() if t.tag.endswith('}t')))
  wb=ET.fromstring(z.read('xl/workbook.xml'))
  rel=ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
  relmap={x.get('Id'):x.get('Target') for x in rel}
  sheetfile=None
  for sh in wb.iter():
   if sh.tag.endswith('}sheet') and sh.get('name')=='invnr':
    rid=sh.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
    target=relmap.get(rid,'')
    sheetfile=('xl/'+target.lstrip('/')) if not target.startswith('xl/') else target
    break
  if not sheetfile:return []
  root=ET.fromstring(z.read(sheetfile)); ns={'m':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
  rows=[]
  for row in root.findall('.//m:sheetData/m:row',ns):
   vals={}
   for c in row.findall('m:c',ns):
    ref=c.get('r',''); col=re.match(r'[A-Z]+',ref)
    if col: vals[col.group(0)]=_cell_text(c,shared,ns)
   rows.append(vals)
  if not rows:return []
  cols=['A','B','C','D','E','F','G','H','I']
  headers=[rows[0].get(x,'').strip() for x in cols]
  out=[]
  for rr in rows[1:]:
   rec={headers[i]:(rr.get(cols[i],'') or '').strip() for i in range(len(cols)) if headers[i]}
   if rec.get('Identifier'):out.append(rec)
  return out

def normalize_inventory_identifier(v):
 """Maak inventarisnummers uit XLSX/DB vergelijkbaar zonder alfanumerieke nummers te beschadigen."""
 t=str(v if v is not None else '').strip()
 if re.fullmatch(r'[+-]?\d+\.0+',t): t=t.split('.',1)[0]
 return t

def inventory_register_files():
 """Vind alle invnr-*.xlsx registers naast de app en in de programmamap."""
 found={}
 for base in (Path(__file__).resolve().parent, ROOT):
  try:
   for q in base.glob('invnr-*.xlsx'):
    reg=q.stem.split('-',1)[1].strip().upper() if '-' in q.stem else q.stem.upper()
    found.setdefault(reg,q)
  except Exception: pass
 return found

def sync_inventory_registers(c):
 """Laad alle invnr-*.xlsx bestanden in een registertabel en koppel passende projectmetadata."""
 c.row_factory=sqlite3.Row
 c.execute("""CREATE TABLE IF NOT EXISTS inventory_register_rows(
  register_code TEXT NOT NULL,identifier TEXT NOT NULL,series_code TEXT,series_title TEXT,link TEXT,
  source_id TEXT,van TEXT,tot TEXT,rubriek TEXT,aktetype TEXT,source_file TEXT,
  PRIMARY KEY(register_code,identifier))""")
 icols={r[1] for r in c.execute('PRAGMA table_info(inventory)')}
 if icols and 'register_code' not in icols:
  c.execute('ALTER TABLE inventory ADD COLUMN register_code TEXT')
 files=inventory_register_files()
 for reg,path in files.items():
  try: rows=read_inventory_xlsx(path)
  except Exception as e:
   _ilog('REGISTER',f'{reg} overslaan: {e}'); continue
  for r in rows:
   ident=normalize_inventory_identifier(r.get('Identifier',''))
   if not ident: continue
   vals=(reg,ident,r.get('Series Code',''),r.get('Series Title',''),r.get('Link',''),r.get('ID',''),r.get('Van',''),r.get('Tot',''),r.get('rubriekomschrijving',''),r.get('aktetype',''),path.name)
   c.execute("""INSERT INTO inventory_register_rows(register_code,identifier,series_code,series_title,link,source_id,van,tot,rubriek,aktetype,source_file)
    VALUES(?,?,?,?,?,?,?,?,?,?,?) ON CONFLICT(register_code,identifier) DO UPDATE SET
    series_code=excluded.series_code,series_title=excluded.series_title,link=excluded.link,source_id=excluded.source_id,
    van=excluded.van,tot=excluded.tot,rubriek=excluded.rubriek,aktetype=excluded.aktetype,source_file=excluded.source_file""",vals)
 # Koppel de metadata die bij deze notaris hoort. Dit lost o.a. AMS 1566 / Pieter Capoen op.
 rows=c.execute('SELECT * FROM inventory_register_rows WHERE trim(series_code)=trim(?)',(str(NOTARY_NO),)).fetchall()
 for x in rows:
  c.execute("""INSERT INTO inventory(identifier,series_code,series_title,link,source_id,van,tot,rubriek,aktetype,register_code)
   VALUES(?,?,?,?,?,?,?,?,?,?) ON CONFLICT(identifier) DO UPDATE SET
   series_code=excluded.series_code,series_title=excluded.series_title,link=excluded.link,source_id=excluded.source_id,
   van=excluded.van,tot=excluded.tot,rubriek=excluded.rubriek,aktetype=excluded.aktetype,register_code=excluded.register_code""",
   (x['identifier'],x['series_code'],x['series_title'],x['link'],x['source_id'],x['van'],x['tot'],x['rubriek'],x['aktetype'],x['register_code']))
 # Bestaande inventory-rijen waar mogelijk van een uniek register voorzien.
 c.execute("""UPDATE inventory SET register_code=(SELECT min(r.register_code) FROM inventory_register_rows r
  WHERE upper(trim(r.identifier))=upper(trim(inventory.identifier))) WHERE coalesce(register_code,'')='' AND
  1=(SELECT count(*) FROM inventory_register_rows r WHERE upper(trim(r.identifier))=upper(trim(inventory.identifier)))""")
 c.commit()
 return {k:str(v) for k,v in files.items()}

def num(v,default=0):
 try:return float(v)
 except:return default

def sk(v):
 """Normaliseer scannummer zonder informatieverlies; 233 -> 0233."""
 t=Path(str(v or '')).stem
 m=re.search(r'(\d+)(?!.*\d)',t)
 if not m:return t
 n=m.group(1)
 return n.zfill(max(4,len(n)))

def readcsv(path):
 if not Path(path).exists():return []
 with open(path,'r',encoding='utf-8-sig',newline='') as f:return list(csv.DictReader(f))

def _find_subdir_ci(root, names):
 """Vind een submap hoofdletterongevoelig. names staat in voorkeursvolgorde."""
 root=Path(root)
 if not root.is_dir(): return None
 dirs={x.name.casefold():x for x in root.iterdir() if x.is_dir()}
 for name in names:
  hit=dirs.get(str(name).casefold())
  if hit is not None:return hit
 return None

def source_dirs(root):
 """Accepteer jpg/JPG/... en page/PAGE/... of xml/XML/... als bronmappen."""
 root=Path(root)
 jpgdir=_find_subdir_ci(root,('jpg',))
 xmldir=_find_subdir_ci(root,('page','xml'))
 return root,jpgdir,xmldir

def current_source_dirs():
 root=NOTARY_SOURCE; q={}
 try:
  if PROJECT_INFO.exists():
   q=json.loads(PROJECT_INFO.read_text(encoding='utf-8'))
   sr=q.get('source_root','')
   if sr and Path(sr).exists():root=Path(sr)
 except:q={}
 _,jpgdir,xmldir=source_dirs(root)
 jp=str(q.get('jpg_root') or '').strip();xp=str(q.get('xml_root') or '').strip()
 if jp:jpgdir=Path(jp)
 if xp:xmldir=Path(xp)
 return root,jpgdir or root/'jpg',xmldir or root/'page'

def inventory_from_filename(name):
 """Haal Identifier uit archiefbestandsnaam: derde underscore-deel.
 Bij lokale namen als 0001.jpg wordt bewust niets geretourneerd."""
 stem=Path(name or '').stem
 parts=stem.split('_')
 if len(parts)>=3:
  token=parts[2].strip()
  # Identifier zelf kan alfanumeriek zijn (bv. 1C); neem alleen het identifierdeel.
  m=re.match(r'^([0-9]+[A-Za-z]?)',token)
  return m.group(1) if m else token
 return ''

def page_inventory(jpg,xml):
 for name in (jpg,xml):
  inv=inventory_from_filename(name)
  if inv:return inv
 # Compatibiliteit met de huidige testset, waar CSV soms alleen 0001.jpg bevat.
 return CASE.name.strip()

# v29.345: achtergrondtaken krijgen een vaste database-snapshot per sessie/taak.
# Daardoor kan een andere Akteherkenning-sessie of een latere projectswitch nooit
# de database van een reeds lopende LM/AI-taak veranderen.
_TASK_CONTEXT=threading.local()

def _context_db():
 q=getattr(_TASK_CONTEXT,'db',None)
 return Path(q) if q else DB

def con(db_path=None):
 # WAL laat de viewer lezen terwijl een achtergrondtaak schrijft.
 # timeout/busy_timeout voorkomt directe 'database is locked'-fouten bij korte schrijfconflicten.
 target=Path(db_path) if db_path else _context_db()
 c=sqlite3.connect(target,timeout=30,check_same_thread=False)
 c.row_factory=sqlite3.Row
 c.execute('PRAGMA busy_timeout=30000')
 try:c.execute('PRAGMA journal_mode=WAL')
 except sqlite3.OperationalError:pass
 c.execute('PRAGMA synchronous=NORMAL')
 c.execute("CREATE TABLE IF NOT EXISTS page_tags(jpg TEXT PRIMARY KEY,repertoire INT DEFAULT 0,tabel INT DEFAULT 0,updated_at TEXT)")
 c.execute("CREATE TABLE IF NOT EXISTS jpg_tags(jpg TEXT NOT NULL,tag_type TEXT NOT NULL,tag_value TEXT NOT NULL DEFAULT '',updated_at TEXT,PRIMARY KEY(jpg,tag_type,tag_value))")
 # v29.166: taalschema per geopende projectdatabase, niet alleen bij programma-start.
 c.execute("""CREATE TABLE IF NOT EXISTS deed_language(
 inventory_id TEXT NOT NULL,deed_no INTEGER NOT NULL,main_language TEXT,main_score REAL,
 mixed INTEGER DEFAULT 0,needs_review INTEGER DEFAULT 0,method TEXT,model_version TEXT,
 analyzed_at TEXT,raw_json TEXT,PRIMARY KEY(inventory_id,deed_no))""")
 c.execute("""CREATE TABLE IF NOT EXISTS deed_language_segments(
 inventory_id TEXT NOT NULL,deed_no INTEGER NOT NULL,segment_no INTEGER NOT NULL,
 char_start INTEGER,char_end INTEGER,text TEXT,language TEXT,score REAL,top_json TEXT,
 PRIMARY KEY(inventory_id,deed_no,segment_no))""")
 c.execute("""CREATE TABLE IF NOT EXISTS deed_translations(
 inventory_id TEXT NOT NULL,deed_no INTEGER NOT NULL,segment_no INTEGER NOT NULL DEFAULT 0,
 source_language TEXT,source_text TEXT,translation_nl TEXT,provider TEXT,model TEXT,
 translated_at TEXT,status TEXT DEFAULT 'ok',PRIMARY KEY(inventory_id,deed_no,segment_no))""")
 c.execute("""CREATE TABLE IF NOT EXISTS deed_translation_versions(
 id INTEGER PRIMARY KEY AUTOINCREMENT,inventory_id TEXT NOT NULL,deed_no INTEGER NOT NULL,segment_no INTEGER NOT NULL DEFAULT 0,
 source_language TEXT,source_text TEXT,interpreted_source TEXT,translation_nl TEXT,provider TEXT,model TEXT,
 translated_at TEXT DEFAULT CURRENT_TIMESTAMP,prompt_version TEXT,status TEXT DEFAULT 'ok')""")
 # v29.196: schema-upgrades zijn thread-safe/idempotent. De ThreadingHTTPServer kan
 # bij het openen van de viewer meerdere requests tegelijk starten. Zonder lock konden
 # twee requests beide audit_json missen en tegelijk ALTER TABLE uitvoeren.
 with _SCHEMA_MIGRATION_LOCK:
  for table in ('deed_translations','deed_translation_versions'):
   cols={r[1] for r in c.execute('PRAGMA table_info('+table+')')}
   if 'audit_json' not in cols:
    try:
     c.execute('ALTER TABLE '+table+' ADD COLUMN audit_json TEXT')
    except sqlite3.OperationalError as e:
     # Ook veilig wanneer een ander proces (niet alleen een thread) de kolom net toevoegde.
     if 'duplicate column name' not in str(e).lower():
      raise
 # v29.196: projectoverstijgende steekwoordenanalyse. De patronen staan centraal in de appmap,
 # de resultaten per akte in de projectdatabase. Kolomnamen eindigen bewust op _analyse.
 c.execute('''CREATE TABLE IF NOT EXISTS deed_keyword_analysis(
 inventory_id TEXT NOT NULL,deed_no INTEGER NOT NULL,
 gevonden_wrakken_analyse TEXT,wrakken_tel_analyse INTEGER DEFAULT 0,found_wrakken_analyse TEXT DEFAULT 'N',
 gevonden_schip_analyse TEXT,schip_tel_analyse INTEGER DEFAULT 0,found_schip_analyse TEXT DEFAULT 'N',
 gevonden_plaats_analyse TEXT,plaats_tel_analyse INTEGER DEFAULT 0,found_plaats_analyse TEXT DEFAULT 'N',
 gevonden_maritiem_analyse TEXT,maritiem_tel_analyse INTEGER DEFAULT 0,found_maritiem_analyse TEXT DEFAULT 'N',
 gevonden_contract_analyse TEXT,contract_tel_analyse INTEGER DEFAULT 0,found_contract_analyse TEXT DEFAULT 'N',
 gevonden_afmetingen_analyse TEXT,afmetingen_tel_analyse INTEGER DEFAULT 0,found_afmetingen_analyse TEXT DEFAULT 'N',
 gevonden_goederen_analyse TEXT,goederen_tel_analyse INTEGER DEFAULT 0,found_goederen_analyse TEXT DEFAULT 'N',
 concat_analyse TEXT,maritiem_analyse TEXT,akte_soort_analyse TEXT,
 analyse_datum TEXT,analyse_versie TEXT,analyse_bron TEXT,
 PRIMARY KEY(inventory_id,deed_no))''')
 # v29.196: handmatige, analyse-onafhankelijke beoordeling of de akte een scheepswrak betreft.
 c.execute('''CREATE TABLE IF NOT EXISTS deed_manual_review(
 inventory_id TEXT NOT NULL,deed_no INTEGER NOT NULL,
 scheepswrak_beoordeling TEXT,scheepswrak_beoordeeld_at TEXT,
 PRIMARY KEY(inventory_id,deed_no))''')
 # v29.241: audit van wijzigingen in de steekwoordenclassificatie (met name N -> Y en Y -> N).
 c.execute('''CREATE TABLE IF NOT EXISTS deed_keyword_analysis_changes(
 id INTEGER PRIMARY KEY AUTOINCREMENT,inventory_id TEXT NOT NULL,deed_no INTEGER NOT NULL,
 changed_at TEXT DEFAULT CURRENT_TIMESTAMP,old_maritiem TEXT,new_maritiem TEXT,
 old_version TEXT,new_version TEXT,analyse_bron TEXT)''')
 # v29.240: snelle rapportkolomfilters met 1 seconde debounce; Enter past direct toe.
 # v29.235: rapport-sleuteldiagnose voor inventory_id + deed_no, inclusief subakten zoals 220.1.
 # v29.233: rapportkoppeling AI-velden robuust voor alle inventarisnummers.
 c.execute('''CREATE TABLE IF NOT EXISTS report_settings(
 report_id TEXT PRIMARY KEY,settings_json TEXT NOT NULL,updated_at TEXT DEFAULT CURRENT_TIMESTAMP)''')
 c.execute('''CREATE TABLE IF NOT EXISTS report_variants(
 variant_id TEXT PRIMARY KEY,title TEXT NOT NULL,base_report TEXT NOT NULL,settings_json TEXT NOT NULL,updated_at TEXT DEFAULT CURRENT_TIMESTAMP)''')
 # v29.232: inklapbare rapportpanelen; v29.228 opslag; v29.227 projectvelden + verstelbare kolommen.
 c.execute('''CREATE TABLE IF NOT EXISTS deed_ai_analysis(
 inventory_id TEXT NOT NULL,deed_no INTEGER NOT NULL,status TEXT,analyzed_at TEXT,provider TEXT,model TEXT,prompt_version TEXT,raw_json TEXT,
 modern_nederlands TEXT,samenvatting TEXT,datum TEXT,type_akte TEXT,goederen TEXT,locaties TEXT,scheepsnamen TEXT,schippers TEXT,reisroute TEXT,scheepsincident TEXT,type_schip TEXT,afmetingen TEXT,lasten TEXT,incident_locatie TEXT,scheepswerf_of_scheepsbouw TEXT,analyse_status TEXT,ai_wrak TEXT,ai_wrak_toelichting TEXT,
 PRIMARY KEY(inventory_id,deed_no))''')
 c.execute('''CREATE TABLE IF NOT EXISTS deed_ai_persons(
 inventory_id TEXT NOT NULL,deed_no INTEGER NOT NULL,person_no INTEGER NOT NULL,naam TEXT,initialen TEXT,rol TEXT,moderne_naam TEXT,moderne_initialen TEXT,moderne_rol TEXT,
 PRIMARY KEY(inventory_id,deed_no,person_no))''')
 c.execute('''CREATE TABLE IF NOT EXISTS deed_ai_ships(
 inventory_id TEXT NOT NULL,deed_no INTEGER NOT NULL,ship_no INTEGER NOT NULL,scheepsnaam TEXT,moderne_scheepsnaam TEXT,
 PRIMARY KEY(inventory_id,deed_no,ship_no))''')
 c.execute('''CREATE TABLE IF NOT EXISTS deed_ai_skippers(
 inventory_id TEXT NOT NULL,deed_no INTEGER NOT NULL,skipper_no INTEGER NOT NULL,naam TEXT,initialen TEXT,moderne_naam TEXT,moderne_initialen TEXT,ship_no INTEGER,scheepsnaam TEXT,
 PRIMARY KEY(inventory_id,deed_no,skipper_no))''')
 c.execute('''CREATE TABLE IF NOT EXISTS deed_ai_locations(
 inventory_id TEXT NOT NULL,deed_no INTEGER NOT NULL,location_no INTEGER NOT NULL,naam TEXT,moderne_naam TEXT,
 PRIMARY KEY(inventory_id,deed_no,location_no))''')
 c.execute('''CREATE TABLE IF NOT EXISTS deed_ai_goods(
 inventory_id TEXT NOT NULL,deed_no INTEGER NOT NULL,goods_no INTEGER NOT NULL,naam TEXT,moderne_naam TEXT,
 PRIMARY KEY(inventory_id,deed_no,goods_no))''')
 # v29.264: instelbare LM Studio chunkgrootte + adaptieve fallback: lokaal repareren en bij mislukking één volledige heranalyse.
 c.execute('''CREATE TABLE IF NOT EXISTS deed_ai_organizations(
 inventory_id TEXT NOT NULL,deed_no INTEGER NOT NULL,organization_no INTEGER NOT NULL,naam TEXT,moderne_naam TEXT,type TEXT,vestigingsplaats TEXT,betrokken_personen TEXT,bronvermelding TEXT,
 PRIMARY KEY(inventory_id,deed_no,organization_no))''')
 c.execute('''CREATE TABLE IF NOT EXISTS deed_ai_artworks(
 inventory_id TEXT NOT NULL,deed_no INTEGER NOT NULL,artwork_no INTEGER NOT NULL,historische_omschrijving TEXT,moderne_omschrijving TEXT,soort TEXT,maker TEXT,onderwerp TEXT,materiaal_drager TEXT,aantal TEXT,waarde TEXT,valuta TEXT,eigenaar TEXT,koper TEXT,verkoper TEXT,bronvermelding TEXT,
 PRIMARY KEY(inventory_id,deed_no,artwork_no))''')
 c.execute('''CREATE TABLE IF NOT EXISTS deed_ai_estate_items(
 inventory_id TEXT NOT NULL,deed_no INTEGER NOT NULL,item_no INTEGER NOT NULL,categorie TEXT,historische_omschrijving TEXT,moderne_omschrijving TEXT,aantal TEXT,waarde TEXT,valuta TEXT,toegewezen_aan TEXT,relatie TEXT,bronvermelding TEXT,
 PRIMARY KEY(inventory_id,deed_no,item_no))''')
 # v29.208: schema-uitbreidingen voor moderne hertaling en genormaliseerde entiteiten.
 with _SCHEMA_MIGRATION_LOCK:
  for table,column,definition in (('deed_ai_analysis','modern_nederlands','TEXT'),('deed_ai_ships','moderne_scheepsnaam','TEXT'),('deed_ai_analysis','ai_wrak','TEXT'),('deed_ai_analysis','ai_wrak_toelichting','TEXT'),('deed_ai_persons','beroep','TEXT'),('deed_ai_persons','moderne_beroep','TEXT'),('deed_ai_persons','plaats','TEXT'),('deed_ai_persons','bronvermelding','TEXT')):
   cols={r[1] for r in c.execute('PRAGMA table_info('+table+')')}
   if column not in cols:
    try:c.execute('ALTER TABLE '+table+' ADD COLUMN '+column+' '+definition)
    except sqlite3.OperationalError as e:
     if 'duplicate column name' not in str(e).lower():raise
 # v29.208: repertoire is een afgeleid aktelabel op basis van de JPG's van de akte.
 with _SCHEMA_MIGRATION_LOCK:
  deedcols={r[1] for r in c.execute('PRAGMA table_info(deeds)')}
  if deedcols:
   if 'repertoire' not in deedcols:
    try:c.execute('ALTER TABLE deeds ADD COLUMN repertoire INTEGER DEFAULT 0')
    except sqlite3.OperationalError as e:
     if 'duplicate column name' not in str(e).lower():raise
   deedcols={r[1] for r in c.execute('PRAGMA table_info(deeds)')}
   for column in ('institution','accession','global_akte_id'):
    if column not in deedcols:
     try:c.execute('ALTER TABLE deeds ADD COLUMN '+column+' TEXT')
     except sqlite3.OperationalError as e:
      if 'duplicate column name' not in str(e).lower():raise
   c.execute('CREATE UNIQUE INDEX IF NOT EXISTS idx_deeds_global_akte_id ON deeds(global_akte_id) WHERE global_akte_id IS NOT NULL AND global_akte_id<>""')
   refresh_global_deed_ids(c)
 c.commit()
 return c

def ensure_current_project_schema(c):
 """v29.345: breng een database die bewust wordt (her)ingeladen naar het actuele kernschema.
 Dit wordt NIET bij gewoon Open uitgevoerd: bestaande projecten blijven read/open snel.
 """
 with _SCHEMA_MIGRATION_LOCK:
  # Kernkolommen die de huidige akte-opbouw, rapporten en globale akte-id gebruiken.
  deed_defs={
   'repertoire':'INTEGER DEFAULT 0','institution':'TEXT','accession':'TEXT','global_akte_id':'TEXT',
   'source_text':'TEXT','search_text':'TEXT','source_files':'TEXT','source_year':'INTEGER',
   'source_month':'INTEGER','source_day':'INTEGER','source_day_raw':'TEXT','source_day_origin':'TEXT'
  }
  cols={r[1] for r in c.execute('PRAGMA table_info(deeds)')}
  for column,definition in deed_defs.items():
   if column not in cols:
    try:c.execute('ALTER TABLE deeds ADD COLUMN '+column+' '+definition)
    except sqlite3.OperationalError as e:
     if 'duplicate column name' not in str(e).lower(): raise
  pcols={r[1] for r in c.execute('PRAGMA table_info(pages)')}
  if pcols and 'inventory_id' not in pcols:
   try:c.execute('ALTER TABLE pages ADD COLUMN inventory_id TEXT')
   except sqlite3.OperationalError as e:
    if 'duplicate column name' not in str(e).lower(): raise
  c.execute('CREATE INDEX IF NOT EXISTS idx_deeds_inventory_no ON deeds(inventory_id,deed_no)')
  c.execute('CREATE UNIQUE INDEX IF NOT EXISTS idx_deeds_global_akte_id ON deeds(global_akte_id) WHERE global_akte_id IS NOT NULL AND global_akte_id<>""')
  sync_inventory_registers(c)
  c.commit()
  # Nu pas is de globale-id refresh geldig; vóór migratie mag con() hem veilig overslaan.
  refresh_global_deed_ids(c)
  c.commit()

def ensure_project_schema_before_con(db_path=None):
 """v29.345: minimale kernmigratie via een kale SQLite-verbinding.
 Dit draait VOOR con(), zodat con() nooit eerst refresh_global_deed_ids op een oud schema hoeft te proberen.
 """
 target=Path(db_path) if db_path else DB
 _ilog('SCHEMA',f'PRECHECK database={target}')
 c=sqlite3.connect(target,timeout=30,check_same_thread=False)
 try:
  c.execute('PRAGMA busy_timeout=30000')
  # v29.345: een ECHT nieuw project moet vóór de eerste con() het volledige
  # basisschema hebben. Eerdere versies maakten hier alleen pages/deeds aan,
  # waardoor o.a. /api/meta-options en de cleanup op inventory/deed_pages faalden.
  c.executescript('''
CREATE TABLE IF NOT EXISTS pages(id INTEGER PRIMARY KEY,scan TEXT,side TEXT,jpg TEXT,xml TEXT,textlines INT,inventory_id TEXT);
CREATE TABLE IF NOT EXISTS lines(id INTEGER PRIMARY KEY,page_id INT,seq INT,region_id TEXT,line_id TEXT,x1 REAL,y1 REAL,x2 REAL,y2 REAL,gap REAL,text TEXT);
CREATE TABLE IF NOT EXISTS corrections(page_id INT,region_id TEXT,kind TEXT,PRIMARY KEY(page_id,region_id));
CREATE TABLE IF NOT EXISTS inventory(identifier TEXT PRIMARY KEY,series_code TEXT,series_title TEXT,link TEXT,source_id TEXT,van TEXT,tot TEXT,rubriek TEXT,aktetype TEXT,register_code TEXT);
CREATE TABLE IF NOT EXISTS deeds(id INTEGER PRIMARY KEY AUTOINCREMENT,inventory_id TEXT,deed_no INT,start_page_id INT,end_page_id INT,start_scan TEXT,start_side TEXT,end_scan TEXT,end_side TEXT,start_file TEXT,work_date TEXT,date_status TEXT,date_basis TEXT,line_count INT,page_count INT,closing_lines INT,has_closing INT,first_text TEXT,UNIQUE(inventory_id,deed_no));
CREATE TABLE IF NOT EXISTS deed_pages(inventory_id TEXT,deed_no INT,page_id INT,seq INT,PRIMARY KEY(inventory_id,deed_no,page_id));
CREATE TABLE IF NOT EXISTS deed_cache(inventory_id TEXT PRIMARY KEY,built_at TEXT,dirty INT DEFAULT 1,deed_count INT DEFAULT 0);
CREATE TABLE IF NOT EXISTS project_meta(key TEXT PRIMARY KEY,value TEXT);
CREATE TABLE IF NOT EXISTS page_tags(jpg TEXT PRIMARY KEY,repertoire INT DEFAULT 0,tabel INT DEFAULT 0,updated_at TEXT);
CREATE TABLE IF NOT EXISTS jpg_tags(jpg TEXT NOT NULL,tag_type TEXT NOT NULL,tag_value TEXT NOT NULL DEFAULT '',updated_at TEXT,PRIMARY KEY(jpg,tag_type,tag_value));
CREATE TABLE IF NOT EXISTS page_analysis_cache(page_id INTEGER PRIMARY KEY,inventory_id TEXT,analysis_version TEXT,analyzed_at TEXT,result_json TEXT);
CREATE INDEX IF NOT EXISTS idx_page_analysis_inventory ON page_analysis_cache(inventory_id);
''')
  _ilog('SCHEMA','BASE TABLES READY')
  sync_inventory_registers(c)
  _ilog('REGISTER','REGISTER TABLES READY')
  deed_defs={
   'repertoire':'INTEGER DEFAULT 0','institution':'TEXT','accession':'TEXT','global_akte_id':'TEXT',
   'source_text':'TEXT','search_text':'TEXT','source_files':'TEXT','source_year':'INTEGER',
   'source_month':'INTEGER','source_day':'INTEGER','source_day_raw':'TEXT','source_day_origin':'TEXT'
  }
  cols={r[1] for r in c.execute('PRAGMA table_info(deeds)')}
  for column,definition in deed_defs.items():
   if column not in cols:
    _ilog('SCHEMA',f'ADD {column}')
    c.execute('ALTER TABLE deeds ADD COLUMN '+column+' '+definition)
  pcols={r[1] for r in c.execute('PRAGMA table_info(pages)')}
  if 'inventory_id' not in pcols:c.execute('ALTER TABLE pages ADD COLUMN inventory_id TEXT')
  c.execute('CREATE INDEX IF NOT EXISTS idx_deeds_inventory_no ON deeds(inventory_id,deed_no)')
  c.execute('CREATE UNIQUE INDEX IF NOT EXISTS idx_deeds_global_akte_id ON deeds(global_akte_id) WHERE global_akte_id IS NOT NULL AND global_akte_id<>""')
  c.commit()
 finally:
  c.close()
 _ilog('SCHEMA','READY')

def init():
 # Bestaand project: bij starten NIETS migreren, herberekenen of synchroniseren.
 # Dit voorkomt dat een grote/bestaande project.db het openen blokkeert.
 if DB.exists():
  return
 if not PROJECT_INFO.exists():
  PROJECT_INFO.write_text(json.dumps({'notary_no':NOTARY_NO,'notary_name':NOTARY_DISPLAY,'status':'actief','database':str(DB)},ensure_ascii=False,indent=2),encoding='utf-8')
 ov,li=ANA/'pagina_overzicht.csv',ANA/'regels.csv'
 c=con();c.executescript('CREATE TABLE IF NOT EXISTS pages(id INTEGER PRIMARY KEY,scan TEXT,side TEXT,jpg TEXT,xml TEXT,textlines INT,inventory_id TEXT);CREATE TABLE IF NOT EXISTS lines(id INTEGER PRIMARY KEY,page_id INT,seq INT,region_id TEXT,line_id TEXT,x1 REAL,y1 REAL,x2 REAL,y2 REAL,gap REAL,text TEXT);CREATE TABLE IF NOT EXISTS corrections(page_id INT,region_id TEXT,kind TEXT,PRIMARY KEY(page_id,region_id));CREATE TABLE IF NOT EXISTS inventory(identifier TEXT PRIMARY KEY,series_code TEXT,series_title TEXT,link TEXT,source_id TEXT,van TEXT,tot TEXT,rubriek TEXT,aktetype TEXT,register_code TEXT);CREATE TABLE IF NOT EXISTS deeds(id INTEGER PRIMARY KEY AUTOINCREMENT,inventory_id TEXT,deed_no INT,start_page_id INT,end_page_id INT,start_scan TEXT,start_side TEXT,end_scan TEXT,end_side TEXT,start_file TEXT,work_date TEXT,date_status TEXT,date_basis TEXT,line_count INT,page_count INT,closing_lines INT,has_closing INT,first_text TEXT,UNIQUE(inventory_id,deed_no));CREATE TABLE IF NOT EXISTS deed_pages(inventory_id TEXT,deed_no INT,page_id INT,seq INT,PRIMARY KEY(inventory_id,deed_no,page_id));CREATE TABLE IF NOT EXISTS deed_cache(inventory_id TEXT PRIMARY KEY,built_at TEXT,dirty INT DEFAULT 1,deed_count INT DEFAULT 0);CREATE TABLE IF NOT EXISTS project_meta(key TEXT PRIMARY KEY,value TEXT);CREATE TABLE IF NOT EXISTS page_tags(jpg TEXT PRIMARY KEY,repertoire INT DEFAULT 0,tabel INT DEFAULT 0,updated_at TEXT);CREATE TABLE IF NOT EXISTS jpg_tags(jpg TEXT NOT NULL,tag_type TEXT NOT NULL,tag_value TEXT NOT NULL DEFAULT \'\',updated_at TEXT,PRIMARY KEY(jpg,tag_type,tag_value));')
 c.executescript('CREATE TABLE IF NOT EXISTS page_analysis_cache(page_id INTEGER PRIMARY KEY,inventory_id TEXT,analysis_version TEXT,analyzed_at TEXT,result_json TEXT);CREATE INDEX IF NOT EXISTS idx_page_analysis_inventory ON page_analysis_cache(inventory_id);CREATE TABLE IF NOT EXISTS project_meta(key TEXT PRIMARY KEY,value TEXT);')
 cols=[x[1] for x in c.execute('pragma table_info(pages)')]
 if 'inventory_id' not in cols:c.execute('alter table pages add column inventory_id TEXT')
 deedcols=[x[1] for x in c.execute('pragma table_info(deeds)')]
 if 'institution' not in deedcols:c.execute('alter table deeds add column institution TEXT')
 if 'accession' not in deedcols:c.execute('alter table deeds add column accession TEXT')
 if 'global_akte_id' not in deedcols:c.execute('alter table deeds add column global_akte_id TEXT')
 if 'source_text' not in deedcols:c.execute('alter table deeds add column source_text TEXT')
 if 'search_text' not in deedcols:c.execute('alter table deeds add column search_text TEXT')
 if 'source_files' not in deedcols:c.execute('alter table deeds add column source_files TEXT')
 if 'source_year' not in deedcols:c.execute('alter table deeds add column source_year INTEGER')
 if 'source_month' not in deedcols:c.execute('alter table deeds add column source_month INTEGER')
 if 'source_day' not in deedcols:c.execute('alter table deeds add column source_day INTEGER')
 if 'source_day_raw' not in deedcols:c.execute('alter table deeds add column source_day_raw TEXT')
 if 'source_day_origin' not in deedcols:c.execute('alter table deeds add column source_day_origin TEXT')
 c.execute('CREATE INDEX IF NOT EXISTS idx_deeds_inventory_no ON deeds(inventory_id,deed_no)')
 c.execute('CREATE UNIQUE INDEX IF NOT EXISTS idx_deeds_global_akte_id ON deeds(global_akte_id) WHERE global_akte_id IS NOT NULL AND global_akte_id<>""')
 refresh_global_deed_ids(c)
 sync_inventory_registers(c)
 # Snel project laden: bestaande metadata NIET bij iedere start opnieuw uit de grote XLSX synchroniseren.
 # Alleen een lege inventory-tabel wordt eenmalig gevuld.
 if INV_XLSX.exists() and c.execute('select count(*) from inventory').fetchone()[0]==0:
  for r in read_inventory_xlsx(INV_XLSX):
   c.execute('insert or ignore into inventory(identifier,series_code,series_title,link,source_id,van,tot,rubriek,aktetype) values(?,?,?,?,?,?,?,?,?)',
    (r.get('Identifier',''),r.get('Series Code',''),r.get('Series Title',''),r.get('Link',''),r.get('ID',''),r.get('Van',''),r.get('Tot',''),r.get('rubriekomschrijving',''),r.get('aktetype','')))
 if c.execute('select count(*) from pages').fetchone()[0]==0 and ov.exists() and li.exists():
  # Alleen compatibiliteit met oude projecten; nieuwe projecten worden rechtstreeks uit PAGE XML geladen.
  lookup={}; rows=readcsv(ov);order={'links':0,'p1':0,'rechts':1};rows.sort(key=lambda r:(sk(r['scan']),order.get(r['fysieke_pagina'],2)))
  for r in rows:
   q=c.execute('insert into pages(scan,side,jpg,xml,textlines,inventory_id) values(?,?,?,?,?,?)',(sk(r['scan']),r['fysieke_pagina'],r.get('jpg',''),r.get('xml',''),int(num(r.get('textlines'))),page_inventory(r.get('jpg',''),r.get('xml',''))));lookup[(sk(r['scan']),r['fysieke_pagina'])]=q.lastrowid
  for r in readcsv(li):
   pid=lookup.get((sk(r['scan']),r['fysieke_pagina']))
   if pid:c.execute('insert into lines(page_id,seq,region_id,line_id,x1,y1,x2,y2,gap,text) values(?,?,?,?,?,?,?,?,?,?)',(pid,int(num(r.get('volgorde_pagina'))),r.get('region_id',''),r.get('line_id',''),num(r.get('x1')),num(r.get('y1')),num(r.get('x2')),num(r.get('y2')),num(r.get('gap_boven'),-1),r.get('tekst','')))
  c.commit()
 # Nieuwe herkenningsengine => bestaande aktentabellen automatisch als verouderd markeren.
 engine='v29.11'
 old=c.execute("select value from project_meta where key='analysis_engine_version'").fetchone()
 if not old or old['value']!=engine:
  c.execute("insert into project_meta(key,value) values('analysis_engine_version',?) on conflict(key) do update set value=excluded.value",(engine,))
  c.execute("update deed_cache set dirty=1")
  c.commit()

 # Geen volledige paginascan bij projectstart.
 # inventory_id wordt bij import/reload/relink gezet; een bestaand project moet direct kunnen openen.

 c.execute('''create table if not exists deed_language(
 inventory_id TEXT NOT NULL,deed_no INTEGER NOT NULL,main_language TEXT,main_score REAL,
 mixed INTEGER DEFAULT 0,needs_review INTEGER DEFAULT 0,method TEXT,model_version TEXT,
 analyzed_at TEXT,raw_json TEXT,PRIMARY KEY(inventory_id,deed_no))''')
 c.execute('''create table if not exists deed_language_segments(
 inventory_id TEXT NOT NULL,deed_no INTEGER NOT NULL,segment_no INTEGER NOT NULL,
 char_start INTEGER,char_end INTEGER,text TEXT,language TEXT,score REAL,top_json TEXT,
 PRIMARY KEY(inventory_id,deed_no,segment_no))''')
 c.commit()
 c.close()
def find(folder,name,scan,exts):
 p=folder/Path(name).name
 if p.exists():return p
 if not folder.is_dir():return None  # original scans/PAGE XML not present on this machine
 a=[x for x in folder.iterdir() if x.suffix.lower() in exts and sk(x.stem)==scan];return a[0] if len(a)==1 else None
def xmlinfo(p):
 """PAGE XML geometrie + fysieke leesvolgorde van TextRegions.
 De XML-volgorde/UUID is niet leidend: op één fysieke pagina worden regions
 primair van boven naar beneden gerangschikt. Dit voorkomt dat een lager
 hoofdtekstblok vóór het bovenste beginblok wordt verwerkt.
 """
 xp=find(XML,p['xml'],p['scan'],{'.xml'}); order={};polys=[]
 if not xp:return order,polys,0,0
 root=ET.parse(xp).getroot();uri=root.tag.split('}')[0].strip('{') if '}' in root.tag else '';ns={'p':uri};pg=root.find('.//p:Page',ns);iw=float(pg.get('imageWidth','0'));ih=float(pg.get('imageHeight','0'))
 raw=[]
 for xmlnr,r in enumerate(root.findall('.//p:TextRegion',ns),1):
  rid=r.get('id','');co=r.find('p:Coords',ns);pts=[]
  if co is not None:
   for t in co.get('points','').split():
    try:x,y=t.split(',');pts.append([float(x),float(y)])
    except:pass
  if p['side'] in ('links','rechts') and pts:
   cx=sum(x for x,y in pts)/len(pts)
   if (p['side']=='links' and cx>=iw/2) or (p['side']=='rechts' and cx<iw/2):continue
  if pts:
   xs=[q[0] for q in pts];ys=[q[1] for q in pts]
   raw.append({'region_id':rid,'xml_nr':xmlnr,'points':pts,'top':min(ys),'left':min(xs),'bottom':max(ys),'right':max(xs)})
 # Fysieke leesvolgorde: boven -> beneden; bij vrijwel gelijke top links -> rechts.
 # Kleine kantlijn/paginanummerregions mogen ertussen staan, maar bepalen niet
 # dat een lager hoofdtekstblok vóór een hoger hoofdtekstblok gelezen wordt.
 raw.sort(key=lambda q:(round(q['top']/25.0),q['left'],q['top']))
 for nr,q in enumerate(raw,1):
  order[q['region_id']]=nr
  polys.append({'region_id':q['region_id'],'nr':nr,'xml_nr':q['xml_nr'],'points':q['points']})
 return order,polys,iw,ih

def page_date_candidates(c,pid):
 """Lees dateringen uit de eerste regels van overtuigende beginregions op één fysieke pagina."""
 p=c.execute('select * from pages where id=?',(pid,)).fetchone()
 if not p:return []
 lines=[dict(x) for x in c.execute('select * from lines where page_id=? order by seq',(pid,))]
 order,_,_,_=xmlinfo(p); kinds,_=classify(lines,order)
 begins=detect_beginnings(lines,order,kinds,Path(__file__).parent / 'patronen' / 'beginpatronen.txt')
 out=[]
 by={}
 for x in lines:by.setdefault(x.get('region_id',''),[]).append(x)
 for rid,b in begins.items():
  if not b.get('candidate'):continue
  # Gebruik alleen dateringen die de begindetector zelf aan de kop van de region vond.
  for dt in b.get('dates',[]):
   z=dict(dt);z['page_id']=pid;z['scan']=p['scan'];z['side']=p['side'];z['region_id']=rid
   out.append(z)
 return out

def date_context(c,pid,current_dates,window=8):
 """Centrale datumengine voor Pagina's én Akten: tekst eerst, inventarisgrens hard, context laatst."""
 invrow=c.execute('select inventory_id from pages where id=?',(pid,)).fetchone()
 inv=invrow['inventory_id'] if invrow else ''
 ymin,ymax=inventory_year_range(c,inv)
 ids=[r['id'] for r in c.execute('select id from pages where inventory_id=? order by id',(inv,))]
 try:i=ids.index(pid)
 except ValueError:return {'previous':[],'next':[],'work_date':None,'work_status':'onbekend','warnings':[],'confidence':'onbekend'}
 def valid_full(page_id):
  out=[]
  for x in page_date_candidates(c,page_id):
   y=x.get('year')
   if x.get('level')=='volledig' and y and (not ymin or int(y)>=ymin) and (not ymax or int(y)<=ymax):out.append(x)
  return out
 prev=[];nxt=[]
 for j in range(i-1,-1,-1):
  full=valid_full(ids[j])
  if full:prev.append(full[0])
  if len(prev)>=window:break
 for j in range(i+1,len(ids)):
  full=valid_full(ids[j])
  if full:nxt.append(full[0])
  if len(nxt)>=window:break
 return date_context_fast(current_dates,prev,nxt,ymin,ymax)


def enrich_begin_matrix_context(c,pid,begins):
 """Vul de beginmatrix met pagina-overstijgend én lokaal structureel bewijs."""
 p=c.execute('select * from pages where id=?',(pid,)).fetchone()
 if not p:return begins
 inv=p['inventory_id'] or ''
 lines=[dict(x) for x in c.execute('select * from lines where page_id=? order by seq',(pid,))]
 order,_,_,ph=xmlinfo(p)
 lines.sort(key=lambda x:(order.get(x.get('region_id'),999999),x.get('y1',0),x.get('x1',0),x.get('seq',0)))
 kinds,_=classify(lines,order)
 lcls=classify_lines(lines,order,kinds)
 by={}
 for x in lines:by.setdefault(x.get('region_id',''),[]).append(x)
 ordered=sorted(by,key=lambda r:order.get(r,999999))

 # Eerste inhoudelijke region: paginanummer/kantlijn/korte ruis vooraan telt niet mee.
 first_content=None
 for rid in ordered:
  rs=by[rid]; txt=' '.join((x.get('text') or '') for x in rs).strip()
  k=kinds.get(rid,'other')
  if k in ('noise','margin','pagenumber') or (len(rs)<=2 and len(txt)<=30):continue
  first_content=rid;break

 # Vorige fysieke pagina.
 prev=c.execute('select id from pages where inventory_id=? and id<? order by id desc limit 1',(inv,pid)).fetchone()
 prev_closing=False;prev_white=False
 if prev:
  pp=c.execute('select * from pages where id=?',(prev['id'],)).fetchone()
  pl=[dict(x) for x in c.execute('select * from lines where page_id=? order by seq',(prev['id'],))]
  if pl:
   po,_,_,pph=xmlinfo(pp);pk,_=classify(pl,po);plc=classify_lines(pl,po,pk)
   prev_closing=any(x.get('kind')=='signature' for x in plc.values())
   ys=[float(x.get('y2',0) or 0) for x in pl if float(x.get('y2',0) or 0)>0]
   if ys and pph:prev_white=(float(pph)-max(ys))>=float(pph)*.18

 for rid,b in begins.items():
  # Structureel bewijs moet bij DEZE kandidaat horen, niet bij een willekeurige
  # eerdere region op dezelfde pagina. Alleen de direct voorafgaande inhoudelijke
  # region mag afsluit-/witruimtebewijs leveren.
  pos=ordered.index(rid) if rid in ordered else -1
  same_closing=False
  same_gap=False
  immediate_prev=None
  if pos>0:
   for er in reversed(ordered[:pos]):
    ers=by.get(er,[])
    etxt=' '.join((x.get('text') or '') for x in ers).strip()
    ek=kinds.get(er,'other')
    if ek in ('noise','margin','pagenumber') or (len(ers)<=2 and len(etxt)<=30):
     continue
    immediate_prev=er;break
  if immediate_prev is not None:
   prs=by.get(immediate_prev,[])
   same_closing=any(lcls.get(x.get('line_id',''),{}).get('kind')=='signature' for x in prs)
   curys=[float(x.get('y1',0) or 0) for x in by.get(rid,[]) if float(x.get('y1',0) or 0)>0]
   prevys=[float(x.get('y2',0) or 0) for x in prs if float(x.get('y2',0) or 0)>0]
   if curys and prevys and ph:
    same_gap=(min(curys)-max(prevys))>=float(ph)*.08

  mat=b.get('matrix') or []
  # Oude generieke page_start vervangen door inhoudelijk paginabegin.
  for m in mat:
   if m.get('key')=='page_start':
    m['label']='Eerste inhoudelijke tekstblok pagina'
    m['value']=bool(rid==first_content)
   elif m.get('key')=='previous_closing':m['value']=bool(prev_closing and rid==first_content)
   elif m.get('key')=='previous_white':m['value']=bool(prev_white and rid==first_content)
  mat.insert(4,{'key':'same_page_closing','label':'Afsluiter eerder op dezelfde pagina','value':bool(same_closing),'weight':3})
  mat.insert(5,{'key':'same_page_gap','label':'Witruimte na afsluiter op dezelfde pagina','value':bool(same_gap),'weight':1})

  total=0
  vals={}
  for m in mat:
   val=m.get('value');w=int(m.get('weight') or 0);vals[m.get('key')]=val
   if m.get('key') in ('day','month','year','pattern','pattern_words'):
    if val not in (None,'',False):total+=w
   elif val is True:total+=w
  b['matrix_score']=total
  b['matrix_level']='ZEER STERK' if total>=10 else ('STERK' if total>=7 else ('MIDDEL' if total>=4 else 'ZWAK'))

  has_date=bool(vals.get('day') or vals.get('month') or vals.get('year'))
  strongpat=vals.get('pattern') in ('sterk','zeer sterk')
  structural=bool(vals.get('previous_closing') or vals.get('same_page_closing'))
  freshpage=bool(vals.get('page_start'))
  white=bool(vals.get('previous_white') or vals.get('same_page_gap'))

  # v29.112: een hoge som van layout- en datumpunten mag NOOIT zelfstandig
  # een akte maken. Er moet onafhankelijk openingsbewijs in hetzelfde tekstblok
  # aanwezig zijn. Een los datumblok zoals 'September 1656' blijft dus datum-
  # informatie, maar is geen aktegrens.
  opening_evidence=bool(vals.get('pattern') or vals.get('pattern_words'))
  matrix_begin = bool(
    opening_evidence and has_date and not vals.get('continuation') and (
      total>=7 or
      (strongpat and structural) or
      (strongpat and freshpage and white)
    )
  )
  # Overschrijf ook een oude/grove beginindicatie wanneer dit blok alleen datum
  # en/of layoutbewijs heeft. Zo kan een eerder fout 'Begin'-label geen nieuwe
  # akte blijven afdwingen.
  b['candidate']=bool(matrix_begin)
  if matrix_begin:
   if 'bewijsmatrix: nieuwe akte' not in b.setdefault('reasons',[]):b['reasons'].append('bewijsmatrix: nieuwe akte')

  positives=[m['label'] for m in mat if (m.get('value') is True or (m.get('key') in ('day','month','year','pattern','pattern_words') and m.get('value') not in (None,'',False)))]
  negatives=[m['label'] for m in mat if m.get('key')=='continuation' and m.get('value') is True]
  if b.get('candidate'):
   b['matrix_conclusion']='NIEUWE AKTE'
   b['matrix_explanation']='Voldoende gecombineerd beginbewijs: '+(', '.join(positives) if positives else 'bestaande begindetectie')+'.'
  else:
   b['matrix_conclusion']='GEEN HARDE AKTEGRENS'
   if has_date and not opening_evidence:
    b['matrix_explanation']='Datum aanwezig, maar geen zelfstandig beginpatroon/-woordbewijs in dit tekstblok; daarom geen nieuwe akte.'
   else:
    b['matrix_explanation']='Nog onvoldoende gecombineerd beginbewijs.'+(' Tegenbewijs: '+', '.join(negatives)+'.' if negatives else '')
 return begins

ANALYSIS_CACHE_VERSION='v29.112-local-boundary-evidence'

def page_snapshot_readonly(c,pid):
 r=c.execute('select result_json,analysis_version from page_analysis_cache where page_id=?',(pid,)).fetchone()
 if not r or r['analysis_version']!=ANALYSIS_CACHE_VERSION:return []
 try:return json.loads(r['result_json'])
 except:return []

def page_snapshot_cache(c,pid,force=False):
 """Dure XML/layout-herkenning één keer; daarna alleen SQLite/JSON."""
 p=c.execute('select * from pages where id=?',(pid,)).fetchone()
 if not p:return []
 if not force:
  row=c.execute('select result_json from page_analysis_cache where page_id=? and analysis_version=?',(pid,ANALYSIS_CACHE_VERSION)).fetchone()
  if row:
   try:return json.loads(row['result_json'])
   except:pass
 lines=[dict(x) for x in c.execute('select * from lines where page_id=? order by seq',(pid,))]
 if not lines:return []
 order,polys,iw,ih=xmlinfo(p)
 lines.sort(key=lambda x:(order.get(x.get('region_id'),999999),x.get('y1',0),x.get('x1',0),x.get('seq',0)))
 kinds,stats=classify(lines,order)
 lineclasses=classify_lines(lines,order,kinds)
 begins=detect_beginnings(lines,order,kinds,Path(__file__).parent / 'patronen' / 'beginpatronen.txt');begins=enrich_begin_matrix_context(c,pid,begins)
 corr={x['region_id']:x['kind'] for x in c.execute('select * from corrections where page_id=?',(pid,))}
 kinds.update(corr)
 by={}
 for x in lines:by.setdefault(x['region_id'],[]).append(x)
 out=[]
 for rid in sorted(by,key=lambda r:order.get(r,999999)):
  rs=by[rid];bb=begins.get(rid,{})
  kind=kinds.get(rid,'other')
  if rid not in corr:
   # De grove region-classificatie kan op een los woord als 'compareerde' Begin
   # zeggen. Voor een echte automatische aktegrens is vanaf v29.77 de strengere
   # begindetector leidend: datum + patroon in de openingsregels.
   if bb.get('candidate'):kind='begin'
   elif kind=='begin':kind='text'
  out.append({'pid':pid,'page':dict(p),'rid':rid,
    'line_count':len(rs),'kind':kind,'begin':bb,
    'closing_lines':sum(1 for x in rs if lineclasses.get(x.get('line_id',''),{}).get('kind','text')=='signature'),
    'first_text':' '.join((x.get('text') or '') for x in rs)[:180]})
 c.execute("insert into page_analysis_cache(page_id,inventory_id,analysis_version,analyzed_at,result_json) values(?,?,?,datetime('now'),?) on conflict(page_id) do update set inventory_id=excluded.inventory_id,analysis_version=excluded.analysis_version,analyzed_at=excluded.analyzed_at,result_json=excluded.result_json",
   (pid,p['inventory_id'] or '',ANALYSIS_CACHE_VERSION,json.dumps(out,ensure_ascii=False)))
 c.commit()
 return out

def inventory_year_range(c,inventory_id):
 """Gebruik exact dezelfde inventory-resolutie als de header/payload."""
 key=str(inventory_id or '').strip()
 if not key:return None,None
 r=c.execute("select * from inventory where upper(trim(identifier))=upper(trim(?))",(key,)).fetchone()
 def yy(v):
  m=re.search(r'(1[0-9]{3}|20[0-9]{2})',str(v or ''))
  return int(m.group(1)) if m else None
 if not r:return None,None
 lo,hi=yy(r['van']),yy(r['tot'])
 return lo,hi

def date_context_fast(current_dates,prev,nxt,year_min=None,year_max=None):
 """Broncomponenten zijn leidend. Een expliciet gelezen maand mag nooit door context veranderen."""
 cur=current_dates[0] if current_dates else None
 def ok(y):
  return bool(y) and (not year_min or int(y)>=year_min) and (not year_max or int(y)<=year_max)
 def dtx(x):
  try:return date(int(x['year']),int(x['month']),int(x['day'])) if x and ok(x.get('year')) else None
  except:return None
 day=cur.get('day') if cur else None
 mon=cur.get('month') if cur else None
 yr=cur.get('year') if cur else None
 raw=cur.get('raw') if cur else None
 src=cur.get('day_source') if cur else None
 base={'raw_date':cur.get('iso') if cur else None,'raw_text':raw,'day_value':day,'day_source':src}

 # 1. Volledige bronlezing binnen inventarisgrenzen: absoluut leidend.
 if day and mon and ok(yr):
  try:
   x=date(int(yr),int(mon),int(day))
   return {**base,'work_date':x.isoformat(),'work_status':'gelezen',
    'work_basis':'expliciete dag, maand en jaar uit aktetekst; broncomponenten vergrendeld',
    'year_check':f'{yr} binnen {year_min}-{year_max}','confidence':'hoog'}
  except:pass

 # Geldige contextjaren, uitsluitend voor ontbrekend/fout jaar.
 years=[]
 for q in ((prev[0] if prev else None),(nxt[0] if nxt else None)):
  if q and ok(q.get('year')):years.append(int(q['year']))
 if not years and year_min:years.append(year_min)

 # 2. Dag + expliciete maand: beide vergrendelen; alleen jaar mag worden hersteld.
 if day and mon and years:
  try:
   x=date(years[0],int(mon),int(day))
   return {**base,'work_date':x.isoformat(),
    'work_status':'gecorrigeerde inschatting' if yr and int(yr)!=years[0] else 'afgeleid',
    'work_basis':('Romeinse' if src=='romeins' else 'gelezen')+' dag en expliciete maand behouden; alleen jaar uit geldige context/inventaris',
    'year_check':f'werkjaar {years[0]} binnen {year_min}-{year_max}',
    'confidence':'hoog' if src in ('romeins','uitgeschreven') else 'middel'}
  except:pass

 # 3. Expliciete maand maar dag ontbreekt: maand blijft VERGRENDELD.
 # Chronologische prioriteit: volgende geldige datum - 1 dag, daarna vorige + 1 dag.
 if mon and years:
  workyear=years[0]
  nd=dtx(nxt[0]) if nxt else None
  pd=dtx(prev[0]) if prev else None
  guess=None;basis=''
  if nd:
   cand=nd-timedelta(days=1)
   if cand.year==workyear and cand.month==int(mon):
    guess=cand;basis='expliciete maand vergrendeld; volgende betrouwbare datum - 1 dag'
  if guess is None and pd:
   cand=pd+timedelta(days=1)
   if cand.year==workyear and cand.month==int(mon):
    guess=cand;basis='expliciete maand vergrendeld; vorige betrouwbare datum + 1 dag'
  if guess is None:
   guess=date(workyear,int(mon),1)
   basis='expliciete maand vergrendeld; geen passende buurdatum, dag voorlopig 1'
  return {**base,'work_date':guess.isoformat(),'work_status':'inschatting',
   'work_basis':basis,'year_check':f'werkjaar {workyear} binnen {year_min}-{year_max}','confidence':'middel'}

 # 4. Geen expliciete maand: pas hier mag volledige contextfallback.
 ld=dtx(prev[0]) if prev else None
 rd=dtx(nxt[0]) if nxt else None
 if ld and rd:guess=ld if ld==rd else min(ld+timedelta(days=1),rd)
 elif ld:guess=ld+timedelta(days=1)
 elif rd:guess=rd-timedelta(days=1)
 else:return {**base,'work_date':None,'work_status':'onbekend','work_basis':'geen geldige datum/context','year_check':'onvoldoende informatie','confidence':'laag'}
 return {**base,'work_date':guess.isoformat(),'work_status':'inschatting',
  'work_basis':'contextfallback; bron bevat geen bruikbare maand',
  'year_check':'context binnen inventarisperiode','confidence':'middel'}


def deed_ranges(snapshots,page_order):
 """Centrale aktegrenzen v29.19.
 Harde lege-pagina-scheiding:
 - lege/marginale fysieke pagina hoort bij geen akte;
 - eerste volgende fysieke pagina met inhoud start automatisch een nieuwe akte,
   ook zonder expliciete Begin-akte-detectie.
 """
 pagepos={pid:i for i,pid in enumerate(page_order)}
 byp={pid:[] for pid in page_order}
 for i,r in enumerate(snapshots):
  byp.setdefault(r['pid'],[]).append((i,r))

 def marginal_page(pid):
  recs=[r for _,r in byp.get(pid,[])]
  if not recs:return True
  for rr in recs:
   txt=(rr.get('first_text') or '').strip(); lc=int(rr.get('line_count',0) or 0)
   if rr.get('kind') in ('noise','margin','pagenumber'):continue
   if rr.get('kind')!='begin' and int(rr.get('closing_lines',0) or 0)==0 and lc<=2 and len(txt)<=30:continue
   return False
  return True

 # Expliciete starts + synthetische starts na een inhoudelijk lege fysieke pagina.
 starts={i for i,r in enumerate(snapshots) if r.get('kind')=='begin' or (r.get('begin') or {}).get('candidate') or int((r.get('begin') or {}).get('matrix_score',0) or 0)>=10}
 for pp,pid in enumerate(page_order[:-1]):
  if not marginal_page(pid):continue
  # Zoek eerste volgende niet-lege fysieke pagina.
  qq=pp+1
  while qq<len(page_order) and marginal_page(page_order[qq]):qq+=1
  if qq>=len(page_order):continue
  entries=byp.get(page_order[qq],[])
  if entries:
   # eerste inhoudelijke region op die pagina (sla evt. paginanummer/kantlijn vooraan over)
   chosen=None
   for ii,rr in entries:
    txt=(rr.get('first_text') or '').strip();lc=int(rr.get('line_count',0) or 0)
    ismargin=rr.get('kind') in ('noise','margin','pagenumber') or (rr.get('kind')!='begin' and int(rr.get('closing_lines',0) or 0)==0 and lc<=2 and len(txt)<=30)
    if not ismargin:chosen=ii;break
   if chosen is not None:starts.add(chosen)

 starts=sorted(starts)
 if not starts:return []
 ranges=[]
 for n,st in enumerate(starts):
  raw_en=starts[n+1] if n+1<len(starts) else len(snapshots)
  en=raw_en
  curpid=snapshots[st]['pid']; pa=pagepos.get(curpid,-1)

  # Een lege/marginale pagina NA de start beëindigt deze akte vóór die pagina.
  if pa>=0:
   for pp in range(pa+1,len(page_order)):
    pid0=page_order[pp]
    # stop niet voorbij de pagina waarop de volgende start ligt
    if raw_en<len(snapshots) and pp>pagepos.get(snapshots[raw_en]['pid'],pp):break
    if marginal_page(pid0):
     en=next((i for i in range(st,raw_en) if pagepos.get(snapshots[i]['pid'],10**9)>=pp),raw_en)
     break

  # Afsluitingspagina mag niet doorlopen naar latere fysieke pagina's.
  chunk=snapshots[st:en]
  close_pids=[]
  for r in chunk:
   if int(r.get('closing_lines',0) or 0)>0 and r['pid'] not in close_pids:close_pids.append(r['pid'])
  if close_pids and raw_en<len(snapshots):
   cp=close_pids[-1]; cp_pos=pagepos.get(cp,-1)
   if pagepos.get(snapshots[raw_en]['pid'],-1)>cp_pos:
    en=min(en,next((i for i in range(st,raw_en) if pagepos.get(snapshots[i]['pid'],-1)>cp_pos),raw_en))

  # Marginale regions vóór een volgende start op diens pagina horen niet bij vorige akte.
  if raw_en<len(snapshots):
   npid=snapshots[raw_en]['pid']
   first_np=next((i for i in range(st,raw_en) if snapshots[i]['pid']==npid),raw_en)
   if first_np<raw_en:
    lead=snapshots[first_np:raw_en]
    ok=True
    for rr in lead:
     txt=(rr.get('first_text') or '').strip();lc=int(rr.get('line_count',0) or 0)
     if not (rr.get('kind') in ('noise','margin','pagenumber') or (lc<=2 and len(txt)<=30)):
      ok=False;break
    if ok:en=min(en,first_np)

  ranges.append((st,max(st+1,en),raw_en))
 return ranges

def normalize_search_text(text):
 text=unicodedata.normalize('NFKC',str(text or ''))
 text=text.replace('\u00ad','').replace('\u2010','-').replace('\u2011','-')
 text=re.sub(r'[\u200b\u200c\u200d\ufeff]','',text)
 return re.sub(r'\s+',' ',text).strip()

def join_deed_lines(rows):
 raw=[];joined=''
 for r in rows:
  t=unicodedata.normalize('NFKC',str(r.get('text') or '')).strip()
  if not t:continue
  raw.append(t)
  if not joined:joined=t;continue
  if re.search(r'[\wÀ-ÖØ-öø-ÿ]-$',joined) and re.match(r'^[A-Za-zÀ-ÖØ-öø-ÿ]',t):
   joined=joined[:-1]+t
  else:joined+=' '+t
 return '\n'.join(raw),normalize_search_text(joined)

def deed_text_for_snapshot_range(c,chunk,deed_no,work_date,start_file,page_jpg_cache=None,region_lines_cache=None,page_lines_cache=None,page_region_count_cache=None):
 """Bouw aktetekst exact uit de vastgestelde region-grens. v29.345 kan volledig uit RAM-caches lezen."""
 rows=[];files=[];seen=set()
 for snap in chunk:
  pid=snap['pid']; rid=snap.get('rid',snap.get('region_id'))
  if page_jpg_cache is not None:
   fn=Path(page_jpg_cache.get(pid) or '').name
  else:
   p=c.execute('select jpg from pages where id=?',(pid,)).fetchone(); fn=Path((p['jpg'] if p else '') or '').name
  if fn and fn not in files:files.append(fn)
  key=(pid,rid)
  if key in seen:continue
  seen.add(key)
  if region_lines_cache is not None:
   if rid is not None:
    rr=region_lines_cache.get((pid,rid),[])
   else:
    rr=page_lines_cache.get(pid,[]) if page_region_count_cache.get(pid,0)==1 else []
  elif rid is not None:
   rr=[dict(x) for x in c.execute('select * from lines where page_id=? and region_id=? order by seq',(pid,rid))]
  else:
   regs=c.execute('select distinct region_id from lines where page_id=?',(pid,)).fetchall()
   rr=[dict(x) for x in c.execute('select * from lines where page_id=? order by seq',(pid,))] if len(regs)==1 else []
  rows.extend(rr)
 raw,search=join_deed_lines(rows)
 header=f"Akte {deed_no}\nDatum: {work_date or 'onbekend'}\nBestand: {', '.join(files) or start_file or ''}"
 return header+'\n\n'+raw,normalize_search_text(header+' '+search),', '.join(files)

def deed_text_for_pages(c,page_ids,deed_no,work_date,start_file):
 rows=[];files=[]
 for pid in page_ids:
  p=c.execute('select jpg from pages where id=?',(pid,)).fetchone()
  if p:
   fn=Path(p['jpg'] or '').name
   if fn and fn not in files:files.append(fn)
  rows.extend(dict(x) for x in c.execute('select * from lines where page_id=? order by seq',(pid,)))
 raw,search=join_deed_lines(rows)
 header=f"Akte {deed_no}\nDatum: {work_date or 'onbekend'}\nBestand: {', '.join(files) or start_file or ''}"
 return header+'\n\n'+raw,normalize_search_text(header+' '+search),', '.join(files)

def build_deeds(c,inventory_id='',progress=None,force_analysis=False):
 """Aktenopbouw in lineaire tijd: pagina-analyse + één datumindex, geen herhaalde buur-scans."""
 sql="select id from pages";args=[]
 if inventory_id:sql+=" where inventory_id=?";args=[inventory_id]
 sql+=" order by id";pids=[r['id'] for r in c.execute(sql,args)]
 snapshots=[];starts=[];page_dates={}
 year_min,year_max=inventory_year_range(c,inventory_id)
 total=len(pids)
 for pi,pid in enumerate(pids,1):
  if progress:progress(pi,total,'pagina-analyse')
  recs=page_snapshot_cache(c,pid,force_analysis)
  # eerste volledige begindatum op deze pagina wordt de datum-ankerwaarde
  ds=[]
  for rr in recs:
   for x in (rr.get('begin') or {}).get('dates',[]):
    if x.get('level')=='volledig':ds.append(x)
  if ds:
   valid=[x for x in ds if x.get('year') and (not year_min or int(x['year'])>=year_min) and (not year_max or int(x['year'])<=year_max)]
   if valid:page_dates[pid]=valid[0]
  for rec in recs:
   snapshots.append(rec)
   if rec.get('kind')=='begin':starts.append(len(snapshots)-1)
 if not snapshots or not starts:
  _ilog('BUILD',f'inventaris={inventory_id} GEEN AKTEN: pages={len(pids)} snapshots={len(snapshots)} starts={len(starts)} · opslag wordt geblokkeerd')
  return []

 # Eén keer vorige/volgende volledige datum voor elke pagina bepalen.
 if progress:progress(0,max(total,1),'datumindex')
 prevmap={};last=None
 for pid in pids:
  prevmap[pid]=[last] if last else []
  if pid in page_dates:last=page_dates[pid]
 nextmap={};last=None
 for pid in reversed(pids):
  nextmap[pid]=[last] if last else []
  if pid in page_dates:last=page_dates[pid]
 if progress:progress(total,max(total,1),'datumindex')

 ranges=deed_ranges(snapshots,pids)
 deeds=[];nstarts=len(ranges)
 for n,(st,en,_raw_en) in enumerate(ranges):
  if progress:progress(n+1,max(nstarts,1),'akten')
  chunk=snapshots[st:en]

  pages=[]
  for x in chunk:
   if x['pid'] not in pages:pages.append(x['pid'])
  first,lastrec=chunk[0],chunk[-1]
  # Een akte is repertoire zodra minstens één JPG/pagina van die akte als repertoire is gelabeld.
  repertoire=0
  if pages:
   marks=','.join('?' for _ in pages)
   for pr in c.execute(f'select jpg from pages where id in ({marks})',pages):
    jname=Path(pr['jpg'] or '').name
    if not jname:continue
    pt=c.execute('select repertoire from page_tags where jpg=?',(jname,)).fetchone()
    jt=c.execute("select 1 from jpg_tags where jpg=? and tag_type='repertoire' limit 1",(jname,)).fetchone()
    if (pt and int(pt['repertoire'] or 0)) or jt:
     repertoire=1;break
  dates=(first.get('begin') or {}).get('dates',[])
  ctx=date_context_fast(dates,prevmap.get(first['pid'],[]),nextmap.get(first['pid'],[]),year_min,year_max)
  closing=sum(int(x.get('closing_lines',0)) for x in chunk)
  startpg,endpg=first['page'],lastrec['page']
  deeds.append({'deed_no':n+1,'inventory_id':startpg.get('inventory_id') or '',
   'start_page_id':first['pid'],'end_page_id':lastrec['pid'],
   'start_scan':startpg.get('scan'),'start_side':startpg.get('side'),
   'end_scan':endpg.get('scan'),'end_side':endpg.get('side'),
   'start_file':Path(startpg.get('jpg') or '').name or str(startpg.get('scan')),
   'work_date':ctx.get('work_date'),'date_status':ctx.get('work_status'),'date_basis':ctx.get('work_basis'),
   'line_count':sum(int(x.get('line_count',0)) for x in chunk),'page_count':len(pages),
   'closing_lines':closing,'has_closing':bool(closing),'repertoire':repertoire,'page_ids':pages,'first_text':first.get('first_text','')[:180], '_snapshot_chunk':chunk})
 # v29.345: de eerdere 100%-weergave bleek vóór deze kostbare tekst-opbouw te staan.
 # Maak deze verborgen fase zichtbaar zodat duidelijk is dat de worker nog werkt.
 text_total=len(deeds)
 if progress:progress(0,max(text_total,1),'tekst-opbouw')
 _ilog('BUILD',f'inventaris={inventory_id} AKTEN LOOP READY deeds={text_total}; TEXT BUILD START')
 text_started=time.monotonic()
 # v29.345: voorkom duizenden kleine SQLite-queries tijdens TEXT BUILD.
 # Lees JPG-namen en alle regels van dit inventaris één keer in RAM; daarna is de
 # tekst-opbouw puur Python. Dit verandert de aktegrenzen of tekstlogica niet.
 cache_started=time.monotonic()
 page_jpg_cache={r['id']:r['jpg'] for r in c.execute('select id,jpg from pages where inventory_id=?',(inventory_id,))}
 region_lines_cache={};page_lines_cache={};page_regions={}
 for r in c.execute('select l.* from lines l join pages p on p.id=l.page_id where p.inventory_id=? order by l.page_id,l.seq',(inventory_id,)):
  d=dict(r);pid=d['page_id'];rid=d.get('region_id')
  page_lines_cache.setdefault(pid,[]).append(d)
  region_lines_cache.setdefault((pid,rid),[]).append(d)
  page_regions.setdefault(pid,set()).add(rid)
 page_region_count_cache={pid:len(regs) for pid,regs in page_regions.items()}
 _ilog('BUILD',f'inventaris={inventory_id} TEXT CACHE READY pages={len(page_jpg_cache)} lines={sum(len(v) for v in page_lines_cache.values())} elapsed={time.monotonic()-cache_started:.1f}s')
 for ti,dd in enumerate(deeds,1):
  if progress:progress(ti,max(text_total,1),'tekst-opbouw')
  if ti==1 or ti==text_total or ti%25==0:
   _ilog('BUILD',f'inventaris={inventory_id} TEXT {ti}/{text_total} elapsed={time.monotonic()-text_started:.1f}s')
  src,sea,files=deed_text_for_snapshot_range(c,dd.get('_snapshot_chunk',[]),dd['deed_no'],dd.get('work_date'),dd.get('start_file'),page_jpg_cache,region_lines_cache,page_lines_cache,page_region_count_cache)
  dd['source_text']=src;dd['search_text']=sea;dd['source_files']=files
 _ilog('BUILD',f'inventaris={inventory_id} TEXT BUILD READY deeds={text_total} elapsed={time.monotonic()-text_started:.1f}s')
 return deeds


_GLOTLID_MODEL=None
LANG_NAMES={'nld':'Nederlands','lat':'Latijn','fra':'Frans','deu':'Duits','spa':'Spaans','por':'Portugees',
'eng':'Engels','ita':'Italiaans','dan':'Deens','swe':'Zweeds','nor':'Noors','und':'Onzeker','zxx':'Geen taal'}
def _lang_code(label):
 x=str(label or '').replace('__label__','').split('_')[0].lower()
 return x
def _glotlid_path():
 return Path(__file__).with_name('models')/'glotlid'/'model_v3.bin'
def glotlid_model():
 global _GLOTLID_MODEL
 if _GLOTLID_MODEL is not None:return _GLOTLID_MODEL
 p=_glotlid_path()
 if not p.exists():raise RuntimeError('GlotLID V3 model ontbreekt. Voer install_glotlid_v3.bat uit.')
 try:import fasttext
 except Exception:raise RuntimeError('Python-pakket fasttext ontbreekt. Voer install_glotlid_v3.bat uit.')
 _GLOTLID_MODEL=fasttext.load_model(str(p));return _GLOTLID_MODEL
def _predict_lang(text,k=3):
 t=re.sub(r'\s+',' ',str(text or '')).strip()
 if not t:return []
 # v29.166: omzeil fasttext.FastText.predict volledig. Die wrapper maakt onder
 # NumPy 2.x np.array(...,copy=False) en kan daardoor zelfs bij k=1 crashen.
 # De pybind-signatuur is predict(str, int, float, str) en
 # accepteert deze parameters positioneel. De binding retourneert Python-tuples.
 mdl=glotlid_model()
 preds=mdl.f.predict(t,max(1,int(k)),0.0,"")
 out=[]
 for prob,label in preds:
  out.append({'language':_lang_code(label),'score':float(prob)})
 return out
def _language_blocks(text,target=700,min_chars=180):
 # Laag 1: overlappende noch kunstmatig afgebroken blokken, liefst op regels/zinnen.
 txt=str(text or '');parts=[];start=0;buf=''
 for m in re.finditer(r'.+?(?:\n+|(?<=[.!?;])\s+|$)',txt,re.S):
  piece=m.group(0)
  if buf and len(buf)+len(piece)>target:
   if len(buf.strip())>=min_chars:parts.append((start,m.start(),buf.strip()))
   start=m.start();buf=piece
  else:
   if not buf:start=m.start()
   buf+=piece
 if buf.strip():parts.append((start,len(txt),buf.strip()))
 if not parts and txt.strip():parts=[(0,len(txt),txt.strip())]
 return parts

def language_settings(c=None):
 own=c is None;c=c or con()
 def val(k,d):
  r=c.execute('select value from project_meta where key=?',(k,)).fetchone()
  try:return int(r[0]) if r else d
  except:return d
 out={'min_words':val('language_min_words',8),'min_letters':val('language_min_letters',40),'min_confidence':val('language_min_confidence',90)}
 if own:c.close()
 return out

def analyze_deed_language(text):
 # v29.166: transparante beslislaag boven GlotLID voor historische Nederlandse akten.
 body=_deed_body(text or '')
 words=re.findall(r"(?u)\b[^\W\d_][^\W_]*\b",body);letters=sum(ch.isalpha() for ch in body);cfg=language_settings()
 if len(words)<cfg['min_words'] or letters<cfg['min_letters']:
  return {'main_language':'und','main_score':0.0,'whole':[],'mixed':False,'needs_review':True,'languages':{},'raw_languages':{},'segments':[],'method':'too-short-for-language-id','reason':f'te weinig tekst ({len(words)} woorden, {letters} letters)'}
 whole=_predict_lang(body,5)
 segs=[];weights={}
 for no,(aa,bb,t) in enumerate(_language_blocks(body),1):
  sw=re.findall(r"(?u)\b[^\W\d_][^\W_]*\b",t);sl=sum(ch.isalpha() for ch in t)
  eligible=(len(sw)>=cfg['min_words'] and sl>=cfg['min_letters'])
  top=_predict_lang(t,3);best=top[0] if top else {'language':'und','score':0.0}
  z={'segment_no':no,'char_start':aa,'char_end':bb,'text':t,'language':best['language'],
     'score':best['score'],'top':top,'eligible':eligible,'word_count':len(sw),'letter_count':sl}
  segs.append(z)
  if eligible:
   wt=max(1,len(t))*max(.05,best['score']);weights[best['language']]=weights.get(best['language'],0)+wt
 raw={k:v/sum(weights.values()) for k,v in weights.items()} if weights else {}
 # Nederlandse varianten die GlotLID bij 17e-eeuws Nederlands vaak als afzonderlijke taal ziet,
 # worden voor de AKTEBESLISSING samengenomen; ruwe modeluitkomsten blijven zichtbaar.
 dutch_family={'nld','zea','lim','vls','fry'}
 grouped={}
 for k,q in raw.items():
  g='nld' if k in dutch_family else k
  grouped[g]=grouped.get(g,0)+q
 if grouped:
  main=max(grouped,key=grouped.get);share=grouped[main]
 else:
  main=(whole[0]['language'] if whole else 'und');share=(whole[0]['score'] if whole else 0)
 # Gemengd alleen bij een inhoudelijk relevante tweede taalgroep van >=12%.
 secondary=[k for k,q in grouped.items() if k!=main and q>=.12]
 mixed=bool(secondary)
 plausible={'nld','fra','lat','deu','por','spa','eng','ita','dan','swe','nor'}
 unexpected=main not in plausible
 min_conf=max(0,min(100,cfg['min_confidence']))/100.0
 review=(unexpected or mixed or share<min_conf)
 return {'main_language':main,'main_score':float(share),'whole':whole,'mixed':mixed,
         'needs_review':review,'languages':grouped,'raw_languages':raw,'segments':segs,
         'method':'glotlid-v3-blocks+dutch-family','dutch_family':sorted(dutch_family)}
def store_deed_language(c,inv,no,result):
 c.execute("""insert into deed_language(inventory_id,deed_no,main_language,main_score,mixed,needs_review,method,model_version,analyzed_at,raw_json)
 values(?,?,?,?,?,?,?,?,CURRENT_TIMESTAMP,?) on conflict(inventory_id,deed_no) do update set
 main_language=excluded.main_language,main_score=excluded.main_score,mixed=excluded.mixed,needs_review=excluded.needs_review,
 method=excluded.method,model_version=excluded.model_version,analyzed_at=CURRENT_TIMESTAMP,raw_json=excluded.raw_json""",
 (inv,no,result['main_language'],result['main_score'],int(result['mixed']),int(result['needs_review']),result['method'],'GlotLID V3 / regels v29.166',
  json.dumps({k:v for k,v in result.items() if k!='segments'},ensure_ascii=False)))
 c.execute('delete from deed_language_segments where inventory_id=? and deed_no=?',(inv,no))
 for z in result['segments']:
  c.execute("""insert into deed_language_segments(inventory_id,deed_no,segment_no,char_start,char_end,text,language,score,top_json)
  values(?,?,?,?,?,?,?,?,?)""",(inv,no,z['segment_no'],z['char_start'],z['char_end'],z['text'],z['language'],z['score'],json.dumps({'top':z['top'],'eligible':z.get('eligible',True),'word_count':z.get('word_count'),'letter_count':z.get('letter_count')},ensure_ascii=False)))
def analyze_language_inventory(inv,only_no=None,skip_existing=True):
 c=con();sql='select d.deed_no,d.source_text from deeds d';args=[];where=['d.inventory_id=?'];args.append(inv)
 if only_no is not None:where.append('d.deed_no=?');args.append(only_no)
 if skip_existing and only_no is None:
  sql+=' left join deed_language l on l.inventory_id=d.inventory_id and l.deed_no=d.deed_no';where.append('l.deed_no is null')
 rows=c.execute(sql+' where '+' and '.join(where)+' order by d.deed_no',tuple(args)).fetchall();done=0
 for r in rows:
  if not _deed_body(r['source_text'] or '').strip():continue
  res=analyze_deed_language(r['source_text']);store_deed_language(c,inv,r['deed_no'],res);done+=1
 c.commit();c.close();return done

def analyze_language_all(skip_existing=True):
 c=con();invs=[r[0] for r in c.execute("select distinct inventory_id from deeds where coalesce(inventory_id,'')<>'' order by inventory_id")];c.close()
 total=0
 for inv in invs:total+=analyze_language_inventory(inv,None,skip_existing)
 return total,len(invs)

LANG_JOB_KEY='__language_all__'
def language_all_job(force=False):
 key=LANG_JOB_KEY
 try:
  c=con()
  invs=[r[0] for r in c.execute("select distinct inventory_id from deeds where coalesce(inventory_id,'')<>'' order by inventory_id")]
  if force:
   total=c.execute("select count(*) from deeds where length(trim(coalesce(source_text,'')))>0").fetchone()[0]
   # v29.196: een volledige heranalyse is een frisse afgeleide dataset.
   # Bronakten blijven onaangetast; taalresultaten en alle DeepSeek-vertalingen/audits
   # worden vooraf verwijderd zodat de nieuwe analyse de enige basis is.
   c.execute('delete from deed_translation_versions')
   c.execute('delete from deed_translations')
   c.execute('delete from deed_language_segments')
   c.execute('delete from deed_language')
   c.commit()
  else:
   total=c.execute("""select count(*) from deeds d left join deed_language l
    on l.inventory_id=d.inventory_id and l.deed_no=d.deed_no
    where l.deed_no is null and length(trim(coalesce(d.source_text,'')))>0""").fetchone()[0]
  already=c.execute("select count(*) from deed_language").fetchone()[0]
  c.close();done=0;inv_done=0;counts={}
  job_update(key,status='bezig',phase='taalanalyse',current=0,total=total,percent=0,
             message=(f'Start heranalyse · {total} akten' if force else f'Start · {total} nog te analyseren · {already} al opgeslagen'))
  for inv in invs:
   c=con()
   if force:
    rows=c.execute("select deed_no,source_text from deeds where inventory_id=? order by deed_no",(inv,)).fetchall()
   else:
    rows=c.execute("""select d.deed_no,d.source_text from deeds d left join deed_language l
     on l.inventory_id=d.inventory_id and l.deed_no=d.deed_no
     where d.inventory_id=? and l.deed_no is null order by d.deed_no""",(inv,)).fetchall()
   inv_total=len(rows);inv_cur=0
   for r in rows:
    body=_deed_body(r['source_text'] or '')
    if not body.strip():continue
    res=analyze_deed_language(r['source_text']);store_deed_language(c,inv,r['deed_no'],res);c.commit()
    done+=1;inv_cur+=1;lang=res.get('main_language') or 'und';counts[lang]=counts.get(lang,0)+1
    if res.get('mixed'):counts['__mixed']=counts.get('__mixed',0)+1
    if res.get('needs_review'):counts['__review']=counts.get('__review',0)+1
    with JOB_LOCK:
     JOBS[key].update({'status':'bezig','phase':'taalanalyse','current':done,'total':total,
      'percent':round(100*done/max(total,1),1),'inventory':inv,'inventory_current':inv_cur,
      'inventory_total':inv_total,'inventory_done':inv_done,'inventory_count':len(invs),
      'counts':counts.copy(),'message':f'Inventaris {inv} · akte {inv_cur}/{inv_total} · totaal {done}/{total}'})
   c.close();inv_done+=1
  with JOB_LOCK:
   JOBS[key].update({'status':'gereed','phase':'gereed','current':done,'total':total,'percent':100,
    'inventory_done':inv_done,'inventory_count':len(invs),'counts':counts.copy(),
    'message':(f'Gereed · {done} akten opnieuw geanalyseerd' if force else f'Gereed · {done} nieuwe akten geanalyseerd')})
 except Exception as e:
  job_update(key,status='fout',phase='fout',message=str(e))

# ================== v29.196 STEEKWOORDENANALYSE ==================
PATTERN_DIR=Path(__file__).parent/'patronen'
KEYWORD_PATTERN_FILES={
 'wrakken':'wrakarchieven.txt','schip':'schiparchieven.txt','plaats':'plaatsarchieven.txt',
 'maritiem':'maritiemarchieven.txt','contract':'contractarchieven.txt',
 'afmetingen':'afmetingenarchieven.txt','goederen':'goederenarchieven.txt'}
SELECT_PATTERN_FILE='selectarchieven.txt'
# v29.241: niet alleen patroonbestanden maar ook wijzigingen in de analysecode maken resultaten verouderd.
KEYWORD_ENGINE_VERSION='v29.245'
KEYWORD_ENGINE_MODIFIED_AT='2026-10-03 17:15:00'

# v29.196: aparte voortgang voor de steekwoordenanalyse. Maximaal drie
# inventarisnummers worden tegelijk verwerkt; iedere worker gebruikt een eigen DB-verbinding.
KEYWORD_JOB_LOCK=threading.RLock()
KEYWORD_JOB={'running':False,'status':'niet gestart','total':0,'done':0,'inventories_total':0,'inventories_done':0,'workers':3,'active':{},'errors':[],'n_to_y':0,'y_to_n':0,'ai_candidates':0}

def _keyword_job_snapshot():
 with KEYWORD_JOB_LOCK:
  z=dict(KEYWORD_JOB);z['active']=[dict(x) for x in KEYWORD_JOB.get('active',{}).values()];z['errors']=list(KEYWORD_JOB.get('errors',[]))
  return z

def _keyword_inventory_worker(inv, deed_nos, version):
 c=con();total=len(deed_nos);done=0
 try:
  with KEYWORD_JOB_LOCK:KEYWORD_JOB['active'][inv]={'inventory_id':inv,'current':0,'total':total,'percent':0,'message':f'0/{total} akten'}
  for no in deed_nos:
   analyze_keywords_deed(c,inv,no,version);done+=1
   if done%25==0:c.commit()
   with KEYWORD_JOB_LOCK:
    KEYWORD_JOB['done']+=1;KEYWORD_JOB['active'][inv].update(current=done,percent=round(100*done/max(total,1),1),message=f'{done}/{total} akten')
  c.commit();return inv,total,None
 except Exception as e:
  c.rollback();return inv,done,str(e)
 finally:c.close()

def keyword_analysis_job(scope='stale',inv=''):
 try:
  c=con();v=keyword_pattern_version()
  if not v['files']:raise RuntimeError('Geen *archieven.txt patroonbestanden gevonden in de map patronen.')
  if scope=='stale':
   rows=c.execute("select d.inventory_id,d.deed_no from deeds d left join deed_keyword_analysis a on lower(trim(a.inventory_id))=lower(trim(d.inventory_id)) and a.deed_no=d.deed_no where a.deed_no is null or coalesce(a.analyse_versie,'')<>? order by d.inventory_id,d.deed_no",(v['hash'],)).fetchall()
  elif scope=='inventory':rows=c.execute('select inventory_id,deed_no from deeds where inventory_id=? order by deed_no',(inv,)).fetchall()
  else:rows=c.execute('select inventory_id,deed_no from deeds order by inventory_id,deed_no').fetchall()
  c.close();groups={}
  for r in rows:groups.setdefault(str(r['inventory_id']),[]).append(deed_no_value(r['deed_no']))
  with KEYWORD_JOB_LOCK:KEYWORD_JOB.update(running=True,status='bezig',total=len(rows),done=0,inventories_total=len(groups),inventories_done=0,workers=min(3,max(1,len(groups))),active={},errors=[],n_to_y=0,y_to_n=0,ai_candidates=0)
  if not groups:
   with KEYWORD_JOB_LOCK:KEYWORD_JOB.update(running=False,status='gereed')
   return
  with ThreadPoolExecutor(max_workers=3) as ex:
   futs={ex.submit(_keyword_inventory_worker,k,nos,v):k for k,nos in groups.items()}
   for f in as_completed(futs):
    key=futs[f]
    try:iv,n,err=f.result()
    except Exception as e:iv,n,err=key,0,str(e)
    with KEYWORD_JOB_LOCK:
     KEYWORD_JOB['active'].pop(key,None);KEYWORD_JOB['inventories_done']+=1
     if err:KEYWORD_JOB['errors'].append(f'Inventaris {iv}: {err}')
  # Alleen Maritiem=Y zonder succesvolle AI-hoofdanalyse zijn nieuwe AI-kandidaten.
  cc=con()
  ai_candidates=cc.execute("""select count(*) from deeds d join deed_keyword_analysis k on lower(trim(k.inventory_id))=lower(trim(d.inventory_id)) and k.deed_no=d.deed_no left join deed_ai_analysis ai on lower(trim(ai.inventory_id))=lower(trim(d.inventory_id)) and ai.deed_no=d.deed_no where upper(trim(coalesce(k.maritiem_analyse,'')))='Y' and lower(trim(coalesce(ai.status,''))) not in ('ok','success','succes','successful','done','gereed')""").fetchone()[0]
  cc.close()
  with KEYWORD_JOB_LOCK:KEYWORD_JOB.update(running=False,status=('gereed met fouten' if KEYWORD_JOB['errors'] else 'gereed'),ai_candidates=int(ai_candidates or 0))
 except Exception as e:
  with KEYWORD_JOB_LOCK:KEYWORD_JOB.update(running=False,status='fout',errors=[str(e)])

def _keyword_pattern_files():
 return [PATTERN_DIR/x for x in KEYWORD_PATTERN_FILES.values()]+[PATTERN_DIR/SELECT_PATTERN_FILE]

def keyword_pattern_version():
 """Versie van patronen + analyse-engine; beide kunnen bestaande analyses verouderd maken."""
 h=hashlib.sha256();h.update(KEYWORD_ENGINE_VERSION.encode('utf-8'));latest=0.0;present=[]
 for fp in _keyword_pattern_files():
  if fp.exists():
   b=fp.read_bytes();h.update(fp.name.encode());h.update(b);latest=max(latest,fp.stat().st_mtime);present.append(fp.name)
 pattern_modified=time.strftime('%Y-%m-%d %H:%M:%S',time.localtime(latest)) if latest else ''
 modified=max([x for x in (pattern_modified,KEYWORD_ENGINE_MODIFIED_AT) if x],default='')
 return {'hash':h.hexdigest()[:20], 'modified_at':modified, 'pattern_modified_at':pattern_modified, 'engine_version':KEYWORD_ENGINE_VERSION, 'engine_modified_at':KEYWORD_ENGINE_MODIFIED_AT, 'files':present}

def load_keyword_file(fp):
 out=[]
 if not fp.exists():return out
 for raw in fp.read_text(encoding='utf-8-sig').splitlines():
  ln=raw.strip()
  if not ln or ln.startswith('#'):continue
  parts=ln.split('#');kw=parts[0].strip()
  if not kw:continue
  whole=(len(parts)>1 and 'H' in parts[1].upper())
  nots=[x.strip() for x in parts[2].split(',') if x.strip()] if len(parts)>2 else []
  out.append((kw,whole,nots))
 return out

def load_select_patterns():
 out={};fp=PATTERN_DIR/SELECT_PATTERN_FILE
 if not fp.exists():return out
 for raw in fp.read_text(encoding='utf-8-sig').splitlines():
  ln=raw.strip()
  if not ln or ln.startswith('#'):continue
  parts=ln.split('#');key=parts[0].strip()
  if key:out[key]=((parts[1].strip() if len(parts)>1 else ''),(parts[2].strip() if len(parts)>2 else ''))
 return out

def _find_keyword_hits(text,items):
 found={}
 for kw,whole,nots in items:
  if any(n and re.search(re.escape(n),text,re.I) for n in nots):continue
  pat=re.compile((r'(?<!\w)'+re.escape(kw)+r'(?!\w)') if whole else re.escape(kw),re.I)
  n=sum(1 for _ in pat.finditer(text))
  if n:found[kw]=n
 return found

def keyword_deed_texts(c,inv,no):
 """Tekstbronnen voor cumulatieve steekwoordenanalyse (v29.245).
 Zoekvolgorde: oorspronkelijke tekst -> Nederlandse vertaling -> moderne Nederlandse hertaling.
 Elke bron wordt apart doorzocht; reeds gevonden patronen worden in latere bronnen niet opnieuw geteld.
 """
 sources=[]
 r=c.execute('select source_text from deeds where inventory_id=? and deed_no=?',(inv,no)).fetchone()
 body=_deed_body(r['source_text'] or '') if r else ''
 if body.strip():sources.append(('origineel',body.strip()))

 # Nederlandse vertaling: geef een volledige vertaling (segment 0) voorrang. Als die er niet is,
 # bouw een aanvullende Nederlandse tekst uit de beschikbare vertaalde fragmenten.
 whole=c.execute("""select translation_nl from deed_translations
  where inventory_id=? and deed_no=? and segment_no=0 and length(trim(coalesce(translation_nl,'')))>0
  order by translated_at desc limit 1""",(inv,no)).fetchone()
 if whole and str(whole['translation_nl'] or '').strip():
  sources.append(('vertaling',str(whole['translation_nl']).strip()))
 else:
  trs=[dict(x) for x in c.execute("""select segment_no,translation_nl from deed_translations
   where inventory_id=? and deed_no=? and length(trim(coalesce(translation_nl,'')))>0
   order by segment_no""",(inv,no))]
  translated='\n'.join(str(x.get('translation_nl') or '').strip() for x in trs if str(x.get('translation_nl') or '').strip())
  if translated.strip():sources.append(('vertaling',translated.strip()))

 ai=c.execute("""select modern_nederlands,status from deed_ai_analysis
  where inventory_id=? and deed_no=? and length(trim(coalesce(modern_nederlands,'')))>0
  order by analyzed_at desc limit 1""",(inv,no)).fetchone()
 if ai and str(ai['status'] or '').strip().lower() in ('ok','success','succes','successful','done','gereed'):
  modern=str(ai['modern_nederlands'] or '').strip()
  if modern:sources.append(('hertaling',modern))
 return sources

def dutch_deed_text(c,inv,no):
 """Compatibiliteitsfunctie: geef de laatst beschikbare Nederlandse tekst, anders origineel."""
 sources=keyword_deed_texts(c,inv,no)
 for name,text in reversed(sources):
  if name in ('hertaling','vertaling'):return text,name
 return (sources[0][1],sources[0][0]) if sources else ('','geen tekst')

def analyze_keywords_deed(c,inv,no,version=None):
 version=version or keyword_pattern_version();sources=keyword_deed_texts(c,inv,no)
 oldrow=c.execute('select maritiem_analyse,analyse_versie from deed_keyword_analysis where inventory_id=? and deed_no=?',(inv,no)).fetchone()
 cats={};vals={};source_hits={}
 for cat,fn in KEYWORD_PATTERN_FILES.items():
  items=load_keyword_file(PATTERN_DIR/fn);hits={};hit_sources={}
  # Cumulatief: origineel eerst. In vertaling/hertaling zoeken we alleen patronen
  # die voor deze categorie nog geen hit hadden.
  for source_name,text in sources:
   remaining=[item for item in items if item[0] not in hits]
   if not remaining:break
   newhits=_find_keyword_hits(text,remaining)
   for kw,n in newhits.items():
    hits[kw]=n;hit_sources[kw]=source_name
  cats[cat]=hits;source_hits[cat]=hit_sources
  vals['gevonden_'+cat+'_analyse']=', '.join(hits.keys());vals[cat+'_tel_analyse']=len(hits);vals['found_'+cat+'_analyse']='Y' if hits else 'N'
 concat=' '.join(vals['found_'+x+'_analyse'] for x in ('wrakken','schip','maritiem','contract','afmetingen'))
 mar,soort=load_select_patterns().get(concat,('',''))
 used=[]
 for source_name,_ in sources:
  count=sum(1 for m in source_hits.values() for src in m.values() if src==source_name)
  if count:used.append(f'{source_name}:{count}')
 bron='cumulatief origineel -> vertaling -> hertaling' + ((' ('+', '.join(used)+')') if used else '')
 vals.update(concat_analyse=concat,maritiem_analyse=mar,akte_soort_analyse=soort,analyse_versie=version['hash'],analyse_bron=bron)
 cols=list(vals);sql='insert into deed_keyword_analysis(inventory_id,deed_no,'+','.join(cols)+',analyse_datum) values(?,?,'+','.join('?' for _ in cols)+',CURRENT_TIMESTAMP) on conflict(inventory_id,deed_no) do update set '+','.join(f'{x}=excluded.{x}' for x in cols)+',analyse_datum=CURRENT_TIMESTAMP'
 c.execute(sql,(inv,no,*[vals[x] for x in cols]))
 if oldrow:
  oldmar=str(oldrow['maritiem_analyse'] or '').strip().upper();newmar=str(vals.get('maritiem_analyse') or '').strip().upper()
  if oldmar in ('Y','N') and newmar in ('Y','N') and oldmar!=newmar:
   c.execute('insert into deed_keyword_analysis_changes(inventory_id,deed_no,old_maritiem,new_maritiem,old_version,new_version,analyse_bron) values(?,?,?,?,?,?,?)',(inv,no,oldmar,newmar,oldrow['analyse_versie'] or '',version['hash'],bron))
   with KEYWORD_JOB_LOCK:
    if oldmar=='N' and newmar=='Y':KEYWORD_JOB['n_to_y']=int(KEYWORD_JOB.get('n_to_y') or 0)+1
    elif oldmar=='Y' and newmar=='N':KEYWORD_JOB['y_to_n']=int(KEYWORD_JOB.get('y_to_n') or 0)+1
 return vals

def analyze_keywords(scope='all',inv=''):
 c=con();v=keyword_pattern_version()
 try:
  if not v['files']:raise RuntimeError('Geen *archieven.txt patroonbestanden gevonden in de map patronen.')
  if scope=='stale':
   rows=c.execute("select d.inventory_id,d.deed_no from deeds d left join deed_keyword_analysis a on lower(trim(a.inventory_id))=lower(trim(d.inventory_id)) and a.deed_no=d.deed_no where a.deed_no is null or coalesce(a.analyse_versie,'')<>? order by d.inventory_id,d.deed_no",(v['hash'],)).fetchall()
  elif scope=='inventory':rows=c.execute('select inventory_id,deed_no from deeds where inventory_id=? order by deed_no',(inv,)).fetchall()
  else:rows=c.execute('select inventory_id,deed_no from deeds order by inventory_id,deed_no').fetchall()
  for r in rows:analyze_keywords_deed(c,r['inventory_id'],r['deed_no'],v)
  c.commit();return {'count':len(rows),'version':v}
 finally:c.close()

def _archive_identity(source_files='', start_file=''):
 """Derive archive institution/accession from source filename, e.g. AMSSAA_5075_2709 - 0013.jpg."""
 src=str(source_files or start_file or '')
 # First filename is sufficient; tolerate paths, commas and hyphens after inventory number.
 first=src.split(',')[0].strip().replace('\\','/')
 name=first.rsplit('/',1)[-1]
 m=re.search(r'(?i)\b([A-Z][A-Z0-9]{2,15})[_ -]+([0-9]{2,12})[_ -]+([A-Za-z0-9.-]+)',name)
 if not m:return ('','')
 return (m.group(1).upper(),m.group(2))

def _global_deed_id(institution,accession,inventory_id,deed_no):
 parts=[str(institution or '').strip().upper(),str(accession or '').strip(),str(inventory_id or '').strip(),deed_no_label(deed_no)]
 if not all(parts):return ''
 # Keep a stable, readable Elasticsearch-safe identifier; deed number may include a sub-number such as 220.1.
 clean=[re.sub(r'[^A-Za-z0-9.-]+','_',x).strip('_') for x in parts]
 return '_'.join(clean)

def refresh_global_deed_ids(c,inventory_id=None):
 """Populate stable deed ids only when this exact project DB has the required deed schema.
 v29.345: never assume source_files exists merely because deeds exists. Older/not-yet-imported
 project DBs are left untouched; this avoids cross-project/schema failures during normal HTTP reads.
 """
 required={'id','inventory_id','deed_no','source_files','start_file','institution','accession','global_akte_id'}
 try:
  cols={r[1] for r in c.execute('PRAGMA table_info(deeds)')}
 except sqlite3.Error:
  return 0
 missing=sorted(required-cols)
 if missing:
  # Deliberately no ALTER TABLE here: opening/reading a project must not silently change its schema.
  try:
   dbrow=c.execute('PRAGMA database_list').fetchone()
   dbname=dbrow[2] if dbrow and len(dbrow)>2 else '<onbekend>'
  except Exception:
   dbname='<onbekend>'
  print('[v29.345] global deed-id refresh overgeslagen; database='+str(dbname)+'; ontbrekende kolommen='+','.join(missing))
  return 0
 q='select id,inventory_id,deed_no,source_files,start_file,institution,accession,global_akte_id from deeds'
 args=()
 if inventory_id is not None:q+=' where inventory_id=?';args=(inventory_id,)
 rows=c.execute(q,args).fetchall()
 changed=0
 for r in rows:
  inst,acc=_archive_identity(r['source_files'],r['start_file'])
  inst=inst or (r['institution'] or '')
  acc=acc or (r['accession'] or '')
  gid=_global_deed_id(inst,acc,r['inventory_id'],r['deed_no'])
  if inst!= (r['institution'] or '') or acc!=(r['accession'] or '') or gid!=(r['global_akte_id'] or ''):
   c.execute('update deeds set institution=?,accession=?,global_akte_id=? where id=?',(inst,acc,gid,r['id']))
   changed+=1
 return changed

def cached_deeds(c,inventory_id):
 rows=c.execute('select * from deeds where inventory_id=? order by deed_no',(inventory_id,)).fetchall()
 out=[]
 for r in rows:
  d=dict(r);d['has_closing']=bool(d.get('has_closing'))
  _body=_deed_body(d.get('source_text') or '');d['text_chars']=len(_body);d['text_words']=len(re.findall(r"(?u)\b[^\W\d_][^\W_]*\b",_body))
  try:
   lr=c.execute('select main_language,main_score,mixed,needs_review,method,analyzed_at from deed_language where inventory_id=? and deed_no=?',(inventory_id,d['deed_no'])).fetchone()
   if lr:d.update({'language_'+k:lr[k] for k in lr.keys()})
   ar=c.execute('select * from deed_keyword_analysis where inventory_id=? and deed_no=?',(inventory_id,d['deed_no'])).fetchone()
   if ar:
    for k in ar.keys():
     if k not in ('inventory_id','deed_no'): d[k]=ar[k]
    try:d['analyse_status']='actueel' if (ar['analyse_versie'] or '')==keyword_pattern_version()['hash'] else 'verouderd'
    except:d['analyse_status']='verouderd'
   else:d['analyse_status']='niet_geanalyseerd'
  except sqlite3.Error:
   # Taalanalyse is optioneel: een migratieprobleem mag de aktenlijst nooit blokkeren.
   pass
  d['page_ids']=[x['page_id'] for x in c.execute('select page_id from deed_pages where inventory_id=? and deed_no=? order by seq',(inventory_id,d['deed_no']))]
  out.append(d)
 return out

def save_deeds(c,inventory_id,deeds,stage=None):
 def _stage(name,msg=''):
  if stage: stage(name,msg)
 # v29.345 veiligheidsstop: een inventaris met bronpagina's mag nooit zijn bestaande
 # akten verliezen doordat een mislukte herkenningsrun nul akten retourneert.
 if not deeds:
  page_count=c.execute('select count(*) from pages where inventory_id=?',(inventory_id,)).fetchone()[0]
  old_count=c.execute('select count(*) from deeds where inventory_id=?',(inventory_id,)).fetchone()[0]
  if page_count:
   msg=f'VEILIGHEIDSSTOP: inventaris {inventory_id} heeft {page_count} pagina(s), maar berekening leverde 0 akten op; {old_count} bestaande akten blijven ongewijzigd'
   _stage('veiligheidsstop',msg)
   raise RuntimeError(msg)
 _stage('opslaan-start',f'{len(deeds)} akten')
 c.execute('delete from deed_pages where inventory_id=?',(inventory_id,))
 c.execute('delete from deeds where inventory_id=?',(inventory_id,))
 _stage('oude-akten-verwijderd')
 sql='insert into deeds(inventory_id,deed_no,start_page_id,end_page_id,start_scan,start_side,end_scan,end_side,start_file,work_date,date_status,date_basis,line_count,page_count,closing_lines,has_closing,repertoire,first_text,source_text,search_text,source_files) values(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)'
 for d in deeds:
  c.execute(sql,(inventory_id,d['deed_no'],d['start_page_id'],d['end_page_id'],d['start_scan'],d['start_side'],d['end_scan'],d['end_side'],d['start_file'],d.get('work_date'),d.get('date_status'),d.get('date_basis'),d['line_count'],d['page_count'],d['closing_lines'],1 if d['has_closing'] else 0,1 if d.get('repertoire') else 0,d.get('first_text',''),d.get('source_text',''),d.get('search_text',''),d.get('source_files','')))
  for seq,pid in enumerate(d.get('page_ids',[]),1):
   c.execute('insert into deed_pages(inventory_id,deed_no,page_id,seq) values(?,?,?,?)',(inventory_id,d['deed_no'],pid,seq))
 _stage('akten-ingevoegd',f'{len(deeds)} akten')
 c.execute("insert into deed_cache(inventory_id,built_at,dirty,deed_count) values(?,datetime('now'),0,?) on conflict(inventory_id) do update set built_at=datetime('now'),dirty=0,deed_count=excluded.deed_count",(inventory_id,len(deeds)))
 c.execute("insert into project_meta(key,value) values(?,?) on conflict(key) do update set value=excluded.value",('deed_engine:'+str(inventory_id),DEED_ENGINE_VERSION))
 _stage('global-id-start')
 refresh_global_deed_ids(c,inventory_id)
 _stage('global-id-gereed')
 _stage('commit-start')
 c.commit()
 _stage('commit-gereed')

DEED_ENGINE_VERSION='v29.240-report-column-filters'

def deed_cache_status(c,inventory_id):
 r=c.execute('select * from deed_cache where inventory_id=?',(inventory_id,)).fetchone()
 out=dict(r) if r else {'inventory_id':inventory_id,'dirty':1,'deed_count':0,'built_at':None}
 key='deed_engine:'+str(inventory_id)
 vr=c.execute('select value from project_meta where key=?',(key,)).fetchone()
 if not vr or vr['value']!=DEED_ENGINE_VERSION: out['dirty']=1
 return out

def _pts_box(points):
 xs=[];ys=[]
 for t in (points or '').split():
  try:x,y=t.split(',');xs.append(float(x));ys.append(float(y))
  except:pass
 return (min(xs),min(ys),max(xs),max(ys)) if xs else (0,0,0,0)

def _xml_text(el,ns):
 # PAGE commonly stores Unicode under TextEquiv. Prefer the first non-empty value.
 for q in el.findall('p:TextEquiv',ns):
  u=q.find('p:Unicode',ns)
  if u is not None and (u.text or '').strip():return (u.text or '').strip()
 return ''

def _clock():
 return datetime.now().strftime('%H:%M:%S')

def _ilog(section,message):
 print(f'[{_clock()}][v29.345][{section}] {message}', flush=True)

def _pmsg(progress,cur,total,phase,message):
 if progress: progress(cur,total,phase,f'[{_clock()}] {message}')

def import_notary_source(progress=None, source_root=None):
 """Wis alle afgeleide projectdata en laad de volledige notaris rechtstreeks uit jpg/page.
 PNG-bestanden in page worden bewust genegeerd. Inventarisnummer komt uit de bestandsnaam.
 """
 source_root=Path(source_root) if source_root else NOTARY_SOURCE
 _,jpgdir,xmldir=source_dirs(source_root)
 if jpgdir is None or xmldir is None:
  raise RuntimeError(f'Verwacht bronmappen: {jpgdir} en {xmldir}')
 # v29.345: de directoryscan kan bij grote notarissen minuten duren. Maak die fase zichtbaar.
 xmls=[]
 for _n,x in enumerate(xmldir.iterdir(),1):
  if x.is_file() and x.suffix.lower()=='.xml': xmls.append(x)
  if progress and _n%250==0: _pmsg(progress,_n,0,'bronmap scannen',f'{_n} bestanden bekeken · {len(xmls)} XML gevonden')
 xmls.sort(key=lambda x:x.name.lower())
 if not xmls:raise RuntimeError(f'Geen PAGE XML gevonden in {xmldir}')
 _pmsg(progress,0,len(xmls),'JPG-index maken',f'{len(xmls)} XML gevonden · JPG-bestanden indexeren')
 jpgs={}
 for _n,x in enumerate(jpgdir.iterdir(),1):
  if x.is_file() and x.suffix.lower() in ('.jpg','.jpeg'): jpgs[x.stem.lower()]=x
  if progress and _n%500==0: _pmsg(progress,0,len(xmls),'JPG-index maken',f'{len(xmls)} XML · {_n} JPG-bestanden bekeken')
 _pmsg(progress,0,len(xmls),'inventarisnummers bepalen',f'{len(xmls)} XML gevonden · inventarisnummers bepalen')
 # v29.345: maak vóór de import al echte voortgang per inventaris zichtbaar.
 # De eerste 10% van ieder inventaris staat voor het inlezen van de bronbestanden;
 # daarna neemt rebuild_job het over van 10% t/m 100%.
 inv_xml_totals={}
 for _xp in xmls:
  _inv=inventory_from_filename(_xp.name)
  if _inv: inv_xml_totals[_inv]=inv_xml_totals.get(_inv,0)+1
 inv_xml_done={k:0 for k in inv_xml_totals}
 for _inv,_n in inv_xml_totals.items():
  job_update(_inv,status='wachten',phase='bronbestanden',current=0,total=_n,percent=0,message=f'0/{_n} XML ingelezen')
 # v29.345: maak ook de stille fase tussen schema-check en de inventarisqueue zichtbaar.
 # Vooral con()/schema-initialisatie en het leegmaken van een eerder half ingeladen project
 # kunnen bij grote databases tijd kosten. Iedere stap rapporteert nu naar UI én console.
 _pmsg(progress,0,len(xmls),'database openen','Projectdatabase openen')
 _ilog('IMPORT',f'DB OPEN START database={DB}')
 c=con()
 _ilog('IMPORT',f'DB OPEN READY database={DB}')
 _pmsg(progress,0,len(xmls),'schema afronden','Actueel projectschema controleren')
 _ilog('IMPORT','SCHEMA FINALIZE START')
 ensure_current_project_schema(c)
 _ilog('IMPORT','SCHEMA FINALIZE READY')
 # Volledig schoon project: correcties, analyse-cache, akten en oude pagina/regeldata verdwijnen.
 cleanup_tables=('deed_pages','deeds','deed_cache','page_analysis_cache','corrections','lines','pages','project_meta')
 for ci,table in enumerate(cleanup_tables,1):
  t0=time.monotonic()
  try: nrows=c.execute(f'select count(*) from {table}').fetchone()[0]
  except Exception: nrows=-1
  nlabel=f'{nrows:,}'.replace(',', '.') if nrows>=0 else '?'
  _pmsg(progress,0,len(xmls),'oude projectdata opruimen',f'{ci}/{len(cleanup_tables)} · {table} · {nlabel} records · START')
  _ilog('CLEANUP',f'{ci}/{len(cleanup_tables)} START table={table} records={nrows}')
  if table=='page_analysis_cache':
   # Volledig afgeleide cache: DROP+CREATE is veel sneller dan een enorme DELETE.
   c.execute('drop table if exists page_analysis_cache')
   c.execute('CREATE TABLE page_analysis_cache(page_id INTEGER PRIMARY KEY,inventory_id TEXT,analysis_version TEXT,analyzed_at TEXT,result_json TEXT)')
   c.execute('CREATE INDEX IF NOT EXISTS idx_page_analysis_inventory ON page_analysis_cache(inventory_id)')
  else:
   # v29.345: defensief voor half aangemaakte databases uit oudere tests.
   # Een ontbrekende afgeleide tabel is bij een volledige first-load leeg per definitie.
   exists=c.execute("select 1 from sqlite_master where type='table' and name=?",(table,)).fetchone()
   if exists:
    c.execute(f'delete from {table}')
   else:
    _ilog('CLEANUP',f'{ci}/{len(cleanup_tables)} SKIP table={table} reason=missing')
  c.commit()
  elapsed=time.monotonic()-t0
  _pmsg(progress,0,len(xmls),'oude projectdata opruimen',f'{ci}/{len(cleanup_tables)} · {table} · READY · {elapsed:.1f} sec')
  _ilog('CLEANUP',f'{ci}/{len(cleanup_tables)} READY table={table} elapsed={elapsed:.1f}s')
 _pmsg(progress,0,len(xmls),'bronbestanden inlezen',f'Opruimen gereed · {len(xmls)} XML-bestanden starten')
 _ilog('IMPORT',f'XML LOAD START total={len(xmls)} mode=sequential (parallel workers start after source import)')
 total=len(xmls); page_count=line_count=0; invs=set(); missing=[]
 for ix,xp in enumerate(xmls,1):
  try:
   root=ET.parse(xp).getroot();uri=root.tag.split('}')[0].strip('{') if '}' in root.tag else '';ns={'p':uri}
   pg=root.find('.//p:Page',ns)
   if pg is None:continue
   iw=float(pg.get('imageWidth','0') or 0);ih=float(pg.get('imageHeight','0') or 0)
   image_name=pg.get('imageFilename','') or ''
   jp=jpgs.get(xp.stem.lower()) or jpgs.get(Path(image_name).stem.lower())
   if jp is None:
    # tolerate common PAGE suffixes
    stem=re.sub(r'(?i)([_-](page|xml))$','',xp.stem)
    jp=jpgs.get(stem.lower())
   if jp is None: missing.append(xp.name)
   jpgval=str(jp) if jp else str(jpgdir/(Path(image_name).name or (xp.stem+'.jpg')))
   inv=inventory_from_filename((jp.name if jp else xp.name)) or inventory_from_filename(xp.name)
   if not inv:continue
   invs.add(inv)
   if inv in inv_xml_totals:
    inv_xml_done[inv]=inv_xml_done.get(inv,0)+1
    _d=inv_xml_done[inv];_t=inv_xml_totals[inv]
    job_update(inv,status='bronimport',phase='bronbestanden',current=_d,total=_t,percent=round(10*_d/max(_t,1),1),message=f'{_d}/{_t} XML ingelezen · bronimport is sequentieel')
   scanm=re.search(r'(\d+)(?!.*\d)',Path(jpgval).stem);scan=scanm.group(1) if scanm else str(ix)
   spread=bool(iw and ih and iw>ih*1.12)
   sides=['links','rechts'] if spread else ['p1']
   # Parse lines once, assign by TextRegion centre to a physical side.
   per={side:[] for side in sides}; seq={side:0 for side in sides}
   for reg in root.findall('.//p:TextRegion',ns):
    rid=reg.get('id','');co=reg.find('p:Coords',ns);rb=_pts_box(co.get('points','') if co is not None else '')
    rcx=(rb[0]+rb[2])/2 if rb[2] else 0
    side=('links' if rcx<iw/2 else 'rechts') if spread else 'p1'
    for ln in reg.findall('p:TextLine',ns):
     lc=ln.find('p:Coords',ns);box=_pts_box(lc.get('points','') if lc is not None else '')
     # baseline if available gives better y/order; bbox remains enough for highlighting.
     seq[side]+=1; txt=_xml_text(ln,ns)
     per[side].append((seq[side],rid,ln.get('id',''),box[0],box[1],box[2],box[3],-1,txt))
   for side in sides:
    rows=per[side]
    q=c.execute('insert into pages(scan,side,jpg,xml,textlines,inventory_id) values(?,?,?,?,?,?)',
      (sk(scan),side,jpgval,str(xp),len(rows),inv));pid=q.lastrowid;page_count+=1
    for row in rows:
     c.execute('insert into lines(page_id,seq,region_id,line_id,x1,y1,x2,y2,gap,text) values(?,?,?,?,?,?,?,?,?,?)',(pid,*row));line_count+=1
   if ix%25==0:c.commit()
   if progress:progress(ix,total,'bronbestanden inlezen',f'XML {ix}/{total} · inventaris {inv}')
  except Exception as e:
   c.rollback();c.close()
   raise RuntimeError(f'Import gestopt bij {xp.name}: {e}') from e
 c.commit()
 # Broninlezing gereed: ieder inventaris wacht nu zichtbaar op de akte-opbouw.
 for inv in sorted(invs):
  _t=inv_xml_totals.get(inv,0)
  job_update(inv,status='wachten',phase='akte-opbouw',current=_t,total=_t,percent=10,message=f'{_t}/{_t} XML ingelezen · wacht op akte-opbouw')
 # Alle inventarisnummers zijn nieuw en moeten opnieuw worden opgebouwd.
 for inv in sorted(invs):c.execute('insert into deed_cache(inventory_id,dirty,deed_count) values(?,1,0) on conflict(inventory_id) do update set dirty=1,deed_count=0',(inv,))
 c.execute("insert into project_meta(key,value) values('source_root',?)",(str(source_root),))
 c.commit();c.close()
 info=write_project_status('actief');info.update({'source_root':str(source_root),'inventories':len(invs),'inventory_ids':sorted(invs),'xml_files':total,'physical_pages':page_count,'lines':line_count,'missing_jpg':len(missing),'missing_jpg_examples':missing[:10]})
 PROJECT_INFO.write_text(json.dumps(info,ensure_ascii=False,indent=2),encoding='utf-8')
 return info



def _inv_sort(z):
 m=re.match(r'\d+',str(z));return (int(m.group()) if m else 10**12,str(z))

def _resume_audit_snapshot():
 with RESUME_AUDIT_LOCK:return json.loads(json.dumps(RESUME_AUDIT,ensure_ascii=False))

def _resume_audit_worker(source_root):
 """v29.345 live audit: DB inventory list appears immediately; source counts grow visibly."""
 global RESUME_AUDIT
 try:
  root=Path(source_root);_,jpgdir,xmldir=source_dirs(root)
  if jpgdir is None or xmldir is None:raise RuntimeError('Bronmap moet een map jpg en een map page of xml bevatten')
  c=con()
  dbcounts={str(r['inventory_id']):int(r['n'] or 0) for r in c.execute("select inventory_id,count(distinct lower(jpg)) n from pages where coalesce(inventory_id,'')<>'' and coalesce(jpg,'')<>'' group by inventory_id")}
  dbtext={str(r['inventory_id']):{'pages_text':int(r['with_text'] or 0),'pages_no_text':int(r['without_text'] or 0)} for r in c.execute("select inventory_id,sum(case when coalesce(textlines,0)>0 then 1 else 0 end) with_text,sum(case when coalesce(textlines,0)=0 then 1 else 0 end) without_text from pages where coalesce(inventory_id,'')<>'' group by inventory_id")}
  invs=sorted(dbcounts,key=_inv_sort)
  with RESUME_AUDIT_LOCK:
   RESUME_AUDIT.update({'running':True,'started_at':_clock(),'updated_at':_clock(),'current':'JPG-bron tellen','done':0,'total':len(invs),'error':'','source_root':str(root),'rows':[{'inventory_id':i,'jpg_source':0,'xml_source':0,'jpg_db':dbcounts[i],'pages_text':dbtext.get(i,{}).get('pages_text',0),'pages_no_text':dbtext.get(i,{}).get('pages_no_text',0),'status':'tellen','build_ok':False,'deeds':0} for i in invs]})
  idx={i:n for n,i in enumerate(invs)}
  # Scan source once; new source-only inventories are added live.
  files=[x for x in jpgdir.iterdir() if x.is_file() and x.suffix.lower() in ('.jpg','.jpeg')]
  for n,x in enumerate(files,1):
   inv=inventory_from_filename(x.name)
   if inv:
    with RESUME_AUDIT_LOCK:
     if inv not in idx:
      idx[inv]=len(RESUME_AUDIT['rows']);RESUME_AUDIT['rows'].append({'inventory_id':inv,'jpg_source':0,'xml_source':0,'jpg_db':0,'pages_text':0,'pages_no_text':0,'status':'tellen','build_ok':False,'deeds':0});RESUME_AUDIT['total']=len(RESUME_AUDIT['rows'])
     RESUME_AUDIT['rows'][idx[inv]]['jpg_source']+=1
     if n%100==0:RESUME_AUDIT['updated_at']=_clock();RESUME_AUDIT['current']=f'JPG {n}/{len(files)}'
  xfiles=[x for x in xmldir.iterdir() if x.is_file() and x.suffix.lower()=='.xml']
  for n,x in enumerate(xfiles,1):
   inv=inventory_from_filename(x.name)
   if inv:
    with RESUME_AUDIT_LOCK:
     if inv not in idx:
      idx[inv]=len(RESUME_AUDIT['rows']);RESUME_AUDIT['rows'].append({'inventory_id':inv,'jpg_source':0,'xml_source':0,'jpg_db':0,'pages_text':0,'pages_no_text':0,'status':'tellen','build_ok':False,'deeds':0});RESUME_AUDIT['total']=len(RESUME_AUDIT['rows'])
     RESUME_AUDIT['rows'][idx[inv]]['xml_source']+=1
     if n%100==0:RESUME_AUDIT['updated_at']=_clock();RESUME_AUDIT['current']=f'XML {n}/{len(xfiles)}'
  # Final classification one inventory at a time, visible in the popup.
  rows=RESUME_AUDIT['rows']
  rows.sort(key=lambda r:_inv_sort(r['inventory_id']));idx={r['inventory_id']:n for n,r in enumerate(rows)}
  for n,r in enumerate(rows,1):
   inv=r['inventory_id'];st=deed_cache_status(c,inv);source_ok=(r['jpg_source']>0 and r['jpg_db']==r['jpg_source']);build_ok=source_ok and not bool(st.get('dirty'))
   
   text_pages=int(r.get('pages_text') or 0); no_text_pages=int(r.get('pages_no_text') or 0)
   if r['jpg_db']>0 and text_pages==0: status='geen_transcriptietekst'
   elif build_ok and no_text_pages>0: status='gereed_met_lege_paginas'
   else: status='gereed' if build_ok else ('bron_onvolledig' if not source_ok else 'akte_opbouw_onvolledig')
   with RESUME_AUDIT_LOCK:
    rr=RESUME_AUDIT['rows'][idx[inv]];rr.update({'source_ok':source_ok,'build_ok':build_ok,'status':status,'deeds':int(st.get('deed_count') or 0),'built_at':st.get('built_at')});RESUME_AUDIT['done']=n;RESUME_AUDIT['current']=inv;RESUME_AUDIT['updated_at']=_clock()
  c.close()
  with RESUME_AUDIT_LOCK:RESUME_AUDIT['running']=False;RESUME_AUDIT['updated_at']=_clock();RESUME_AUDIT['current']='gereed'
 except Exception as e:
  with RESUME_AUDIT_LOCK:RESUME_AUDIT['running']=False;RESUME_AUDIT['error']=str(e);RESUME_AUDIT['updated_at']=_clock()

def start_resume_audit(source_root=None):
 root=str(Path(source_root) if source_root else NOTARY_SOURCE)
 with RESUME_AUDIT_LOCK:
  if RESUME_AUDIT.get('running'):return _resume_audit_snapshot()
  RESUME_AUDIT.clear();RESUME_AUDIT.update({'running':True,'started_at':_clock(),'updated_at':_clock(),'current':'database inventarisnummers laden','done':0,'total':0,'rows':[],'error':'','source_root':root})
 threading.Thread(target=_resume_audit_worker,args=(root,),name='resume-audit',daemon=True).start()
 return _resume_audit_snapshot()

def audit_inventory_resume(source_root=None):
 """Synchronous final audit, used by resume after the live audit."""
 snap=_resume_audit_snapshot()
 if snap.get('rows') and not snap.get('running') and not snap.get('error'):
  rows=snap['rows'];return {'source_root':snap.get('source_root') or str(source_root or NOTARY_SOURCE),'rows':rows,'total':len(rows),'ready':sum(r['status']=='gereed' for r in rows),'source_incomplete':sum(r['status']=='bron_onvolledig' for r in rows),'build_incomplete':sum(r['status']=='akte_opbouw_onvolledig' for r in rows)}
 raise RuntimeError('Voer eerst de JPG bron ↔ database controle volledig uit.')

def resume_inventory_job(inv,source_root,needs_source_reload=False):
 """Hervat één inventaris. Alleen bij JPG-mismatch wordt de bron voor dit inventaris opnieuw geladen."""
 try:
  if needs_source_reload:
   job_update(inv,status='bezig',phase='bron herstellen',current=0,total=0,percent=0,message='JPG-aantal wijkt af · inventarisbron opnieuw inlezen')
   def iprog(cur,total,phase='importeren'):
    # Bronherstel is de eerste 10%; daarna neemt rebuild_job het over.
    job_update(inv,status='bezig',phase='bron herstellen',current=cur,total=total,percent=round(10*cur/max(total,1),1),message=f'XML {cur}/{total} opnieuw ingelezen')
   import_inventory_source(inv,source_root,iprog)
  rebuild_job(inv)
 except Exception as e:
  _ilog('RESUME',f'ERROR inventaris={inv} error={e}')
  job_update(inv,status='fout',phase='hervatten',message=str(e))

def resume_incomplete_project(source_root=None):
 audit=audit_inventory_resume(source_root)
 root=audit['source_root']
 with JOB_LOCK:
  # Nieuwe voortgangsset: complete inventarissen tellen direct als gereed mee.
  JOBS.clear()
  for r in audit['rows']:
   inv=r['inventory_id']
   if r['status']=='gereed':
    JOBS[inv]={'inventory_id':inv,'status':'gereed','phase':'gereed','current':1,'total':1,'percent':100,'message':f"[{_clock()}] reeds compleet · {r['jpg_db']}/{r['jpg_source']} JPG · {r['deeds']} akten",'updated_at':_clock()}
   else:
    JOBS[inv]={'inventory_id':inv,'status':'wachten','phase':'hervatten','current':0,'total':0,'percent':0,'message':f"[{_clock()}] {r['jpg_db']}/{r['jpg_source']} JPG in DB · wacht op worker",'updated_at':_clock()}
 todo=[r for r in audit['rows'] if r['status']!='gereed']
 _ilog('RESUME',f"AUDIT total={audit['total']} ready={audit['ready']} source_incomplete={audit['source_incomplete']} build_incomplete={audit['build_incomplete']}")
 for r in todo:
  _ilog('RESUME',f"SUBMIT inventaris={r['inventory_id']} status={r['status']} jpg={r['jpg_db']}/{r['jpg_source']}")
  EXECUTOR.submit(resume_inventory_job,r['inventory_id'],root,r['status']=='bron_onvolledig')
 return audit

def set_project_source_root(source_root):
 """Koppel hetzelfde project aan een andere bronmap; wijzig alleen paden, niet analyses/correcties."""
 global NOTARY_SOURCE,CASE,ANA,JPG,XML
 info=preview_source_folder(source_root); root=Path(info['source_root'])
 c=con()
 # Match op bestandsnaam: projectidentiteit blijft gelijk, alleen absolute bronpaden veranderen.
 _,jpgdir,xmldir=source_dirs(root)
 jpgmap={x.name.lower():x for x in jpgdir.iterdir() if x.suffix.lower() in ('.jpg','.jpeg')}
 xmlmap={x.name.lower():x for x in xmldir.iterdir() if x.suffix.lower()=='.xml'}
 rows=c.execute('select id,jpg,xml from pages').fetchall();missing_jpg=[];missing_xml=[]
 for r in rows:
  jn=Path(r['jpg'] or '').name.lower(); xn=Path(r['xml'] or '').name.lower()
  jp=jpgmap.get(jn); xp=xmlmap.get(xn)
  if not jp and jn: missing_jpg.append(Path(r['jpg']).name)
  if not xp and xn: missing_xml.append(Path(r['xml']).name)
  c.execute('update pages set jpg=?,xml=? where id=?',
    (str(jp) if jp else str(jpgdir/Path(r['jpg'] or '').name),
     str(xp) if xp else str(xmldir/Path(r['xml'] or '').name),r['id']))
 c.execute("insert into project_meta(key,value) values('source_root',?) on conflict(key) do update set value=excluded.value",(str(root),))
 c.commit();c.close()
 NOTARY_SOURCE=CASE=root;ANA=root/'pagina_analyse';_,JPG,XML=source_dirs(root);JPG=JPG or root/'jpg';XML=XML or root/'page'
 data=write_project_status('actief');data['source_root']=str(root)
 PROJECT_INFO.write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding='utf-8')
 return {**info,'relinked_pages':len(rows),'missing_existing_jpg':len(missing_jpg),'missing_existing_xml':len(missing_xml),
         'missing_jpg_examples':missing_jpg[:10],'missing_xml_examples':missing_xml[:10]}

def import_inventory_source(inv,source_root=None,progress=None):
 """Verwijder uitsluitend één inventarisnummer uit het project en laad het opnieuw uit de bron."""
 inv=str(inv).strip()
 if not inv: raise RuntimeError('Inventarisnummer ontbreekt')
 root=Path(source_root) if source_root else NOTARY_SOURCE
 _,jpgdir,xmldir=source_dirs(root)
 if jpgdir is None or xmldir is None: raise RuntimeError('Bronmap moet een map jpg en een map page of xml bevatten (hoofdletters maken niet uit)')
 xmls=sorted([x for x in xmldir.iterdir() if x.is_file() and x.suffix.lower()=='.xml' and (inventory_from_filename(x.name) or '')==inv],key=lambda x:x.name.lower())
 if not xmls: raise RuntimeError(f'Geen PAGE XML gevonden voor inventaris {inv}')
 jpgs={x.stem.lower():x for x in jpgdir.iterdir() if x.suffix.lower() in ('.jpg','.jpeg')}
 c=con()
 pids=[r['id'] for r in c.execute('select id from pages where inventory_id=?',(inv,))]
 if pids:
  marks=','.join('?'*len(pids))
  c.execute(f'delete from corrections where page_id in ({marks})',pids)
  c.execute(f'delete from page_analysis_cache where page_id in ({marks})',pids)
  c.execute(f'delete from lines where page_id in ({marks})',pids)
 c.execute('delete from deed_pages where inventory_id=?',(inv,));c.execute('delete from deeds where inventory_id=?',(inv,))
 c.execute('delete from deed_cache where inventory_id=?',(inv,));c.execute('delete from pages where inventory_id=?',(inv,));c.commit()
 page_count=line_count=0;missing=[]
 for ix,xp in enumerate(xmls,1):
  rootxml=ET.parse(xp).getroot();uri=rootxml.tag.split('}')[0].strip('{') if '}' in rootxml.tag else '';ns={'p':uri}
  pg=rootxml.find('.//p:Page',ns)
  if pg is None: continue
  iw=float(pg.get('imageWidth','0') or 0);ih=float(pg.get('imageHeight','0') or 0);image_name=pg.get('imageFilename','') or ''
  jp=jpgs.get(xp.stem.lower()) or jpgs.get(Path(image_name).stem.lower())
  if jp is None:
   stem=re.sub(r'(?i)([_-](page|xml))$','',xp.stem);jp=jpgs.get(stem.lower())
  if jp is None: missing.append(xp.name)
  jpgval=str(jp) if jp else str(jpgdir/(Path(image_name).name or (xp.stem+'.jpg')))
  scanm=re.search(r'(\d+)(?!.*\d)',Path(jpgval).stem);scan=scanm.group(1) if scanm else str(ix)
  spread=bool(iw and ih and iw>ih*1.12);sides=['links','rechts'] if spread else ['p1']
  per={side:[] for side in sides};seq={side:0 for side in sides}
  for reg in rootxml.findall('.//p:TextRegion',ns):
   rid=reg.get('id','');co=reg.find('p:Coords',ns);rb=_pts_box(co.get('points','') if co is not None else '')
   rcx=(rb[0]+rb[2])/2 if rb[2] else 0;side=('links' if rcx<iw/2 else 'rechts') if spread else 'p1'
   for ln in reg.findall('p:TextLine',ns):
    lc=ln.find('p:Coords',ns);box=_pts_box(lc.get('points','') if lc is not None else '')
    seq[side]+=1;per[side].append((seq[side],rid,ln.get('id',''),box[0],box[1],box[2],box[3],-1,_xml_text(ln,ns)))
  for side in sides:
   rows=per[side];q=c.execute('insert into pages(scan,side,jpg,xml,textlines,inventory_id) values(?,?,?,?,?,?)',(sk(scan),side,jpgval,str(xp),len(rows),inv))
   pid=q.lastrowid;page_count+=1
   for row in rows:c.execute('insert into lines(page_id,seq,region_id,line_id,x1,y1,x2,y2,gap,text) values(?,?,?,?,?,?,?,?,?,?)',(pid,*row));line_count+=1
  if ix%25==0:c.commit()
  if progress:progress(ix,len(xmls),'importeren')
 c.execute('insert into deed_cache(inventory_id,dirty,deed_count) values(?,1,0) on conflict(inventory_id) do update set dirty=1,deed_count=0',(inv,))
 c.commit();c.close()
 return {'inventory_id':inv,'xml_files':len(xmls),'physical_pages':page_count,'lines':line_count,'missing_jpg':len(missing),'missing_jpg_examples':missing[:10]}

def reload_inventory_job(inv,source_root=None):
 key='__inv__'+str(inv);job_update(key,status='bezig',phase='importeren',current=0,total=0,percent=0,message=f'Inventaris {inv} opnieuw laden')
 try:
  def prog(cur,total,phase='importeren'):
   with JOB_LOCK:JOBS[key].update({'status':'bezig','phase':phase,'current':cur,'total':total,'percent':round(70*cur/max(total,1),1),'message':f'XML {cur}/{total}'})
  info=import_inventory_source(inv,source_root,prog)
  # Meteen opnieuw analyseren en akten bouwen.
  c=con()
  def bprog(cur,total,phase='pagina-analyse'):
   base={'pagina-analyse':70,'datumindex':92}.get(phase,96);span={'pagina-analyse':22,'datumindex':4}.get(phase,3)
   with JOB_LOCK:JOBS[key].update({'status':'bezig','phase':phase,'current':cur,'total':total,'percent':round(base+span*cur/max(total,1),1),'message':f'{phase} {cur}/{total}'})
  deeds=build_deeds(c,inv,bprog,force_analysis=True);save_deeds(c,inv,deeds);c.close()
  with JOB_LOCK:JOBS[key].update({'status':'gereed','phase':'gereed','current':1,'total':1,'percent':100,'message':f"Inventaris {inv}: {info['xml_files']} XML · {len(deeds)} akten opnieuw opgebouwd",'result':info})
 except Exception as e: job_update(key,status='fout',phase='fout',message=str(e))

def project_background_busy():
 """Voorkom projectswitch terwijl deze sessie zelf nog achtergrondwerk uitvoert."""
 try:
  if LM_ANALYSIS_JOB.get('running') or AI_ANALYSIS_JOB.get('running') or KEYWORD_JOB.get('running'):
   return True
 except Exception: pass
 with JOB_LOCK:
  if any(str(j.get('status','')).lower() in ('bezig','wachten') for j in JOBS.values()): return True
 return False

def activate_project(folder):
 """Schakel deze sessie direct naar een andere projectdatabase; geen applicatieherstart nodig."""
 global ACTIVE,NOTARY_NO,NOTARY_DISPLAY,NOTARY_NAME,PROJECT_DIR,DB,PROJECT_INFO,NOTARY_SOURCE,CASE,ANA,JPG,XML,SESSION_PROJECT_OPEN,SESSION_PROJECT_PREPARED
 folder=str(folder or '').strip()
 if SESSION_PROJECT_OPEN and folder!=NOTARY_NAME:
  raise RuntimeError(f'Deze Akteherkenning-sessie is vast gekoppeld aan project {NOTARY_NO} ({NOTARY_DISPLAY}). Start voor project {folder} een tweede Akteherkenning-sessie.')
 if project_background_busy():
  raise RuntimeError('Deze sessie voert nog een achtergrondtaak uit. Wacht tot die klaar is voordat je van project wisselt.')
 pd=PROJECTS_DIR/folder; infofile=pd/'project.json'
 if not infofile.exists(): raise RuntimeError('Project niet gevonden')
 elsewhere=project_used_elsewhere(folder)
 if elsewhere:
  ports=', '.join(str(x.get('port')) for x in elsewhere)
  raise RuntimeError(f'Project is al geopend in een andere Akteherkenning-sessie (poort {ports}).')
 data=json.loads(infofile.read_text(encoding='utf-8')); data['folder']=folder
 ACTIVE=data;NOTARY_NO=str(data.get('notary_no',''));NOTARY_DISPLAY=data.get('notary_name','')
 NOTARY_NAME=folder;PROJECT_DIR=pd;PROJECT_INFO=infofile
 # v29.345: een project heeft precies één expliciet opgeslagen databasepad.
 # Niet meer gokken op 'de database met de meeste pagina's'.
 st=_project_db_info(folder,data)
 if not st.get('loaded'):
  raise RuntimeError(f'Project {NOTARY_NO} is nog niet ingeladen. Gebruik Voor eerste keer inladen.')
 DB=Path(st['database'])
 data['database']=str(DB)
 # Sla het eenduidige pad meteen terug op voor oudere project.json-bestanden.
 PROJECT_INFO.write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding='utf-8')
 candidates=[ROOT/NOTARY_NO,ROOT/f"{NOTARY_NO} {NOTARY_DISPLAY.lower()}"]
 saved=str(data.get('source_root') or '')
 # Oudere project.json kan source_root missen. Haal hem dan uit de eigen projectdatabase.
 if not saved and DB.exists():
  try:
   cc=sqlite3.connect(DB);rr=cc.execute("select value from project_meta where key='source_root'").fetchone();cc.close()
   if rr and rr[0]:saved=str(rr[0])
  except Exception:pass
 NOTARY_SOURCE=Path(saved) if saved and Path(saved).exists() else next((x for x in candidates if x.exists()),candidates[0])
 CASE=NOTARY_SOURCE;ANA=CASE/'pagina_analyse';_,_aj,_ax=source_dirs(CASE);JPG=Path(data.get('jpg_root') or (_aj or CASE/'jpg'));XML=Path(data.get('xml_root') or (_ax or CASE/'page'))
 if saved and Path(saved).exists() and data.get('source_root')!=saved:
  data['source_root']=saved;PROJECT_INFO.write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding='utf-8')
 # v29.345: Openen doet uitsluitend de bestaande SQLite-database activeren.
 # Geen import, herberekening, broncontrole of register-sync in het kritieke open-pad.
 SESSION_PROJECT_OPEN=True;SESSION_PROJECT_PREPARED=False
 return data

def _project_db_info(folder, data):
 """Snelle status voor de projectenlijst; verandert niets aan het project."""
 pd=PROJECTS_DIR/folder
 raw=str(data.get('database') or '').strip()
 q=Path(raw) if raw else pd/'project.db'
 if raw and not q.is_absolute(): q=pd/q
 candidates=[q]
 # Oud absoluut databasepad kan na stationsletterwissel onbereikbaar zijn.
 local_db=pd/'project.db'
 if local_db not in candidates:candidates.append(local_db)
 for extra in sorted(pd.glob('*.db')):
  if extra not in candidates:candidates.append(extra)
 # Compatibiliteit: project 119 stond in oudere versies als project.db naast app.py.
 if str(data.get('notary_no') or '')=='119' and LEGACY_DB.exists() and LEGACY_DB not in candidates:candidates.append(LEGACY_DB)
 best={'loaded':False,'pages':0,'database':str(q)}
 for cand in candidates:
  if not cand.exists():continue
  try:
   cc=sqlite3.connect(f'file:{cand.as_posix()}?mode=ro',uri=True,timeout=.2)
   has=cc.execute("select 1 from sqlite_master where type='table' and name='pages'").fetchone()
   n=int(cc.execute('select count(*) from pages').fetchone()[0] or 0) if has else 0;cc.close()
   if n>best['pages']:best={'loaded':n>0,'pages':n,'database':str(cand)}
  except Exception:pass
 return best

def prepare_project(folder):
 """Selecteer een nog leeg project voor een expliciete eerste import, zonder het actief te maken."""
 global ACTIVE,NOTARY_NO,NOTARY_DISPLAY,NOTARY_NAME,PROJECT_DIR,DB,PROJECT_INFO,NOTARY_SOURCE,CASE,ANA,JPG,XML,SESSION_PROJECT_OPEN,SESSION_PROJECT_PREPARED
 folder=str(folder or '').strip()
 if SESSION_PROJECT_OPEN:
  raise RuntimeError(f'Deze sessie is al vast gekoppeld aan project {NOTARY_NO} ({NOTARY_DISPLAY}). Open project {folder} in een tweede Akteherkenning-sessie.')
 if SESSION_PROJECT_PREPARED and folder!=NOTARY_NAME:
  raise RuntimeError(f'Deze sessie bereidt al project {NOTARY_NO} ({NOTARY_DISPLAY}) voor. Sluit die voorbereiding eerst voordat je een ander project kiest.')
 pd=PROJECTS_DIR/folder;infofile=pd/'project.json'
 if not infofile.exists(): raise RuntimeError('Project niet gevonden')
 data=json.loads(infofile.read_text(encoding='utf-8'));data['folder']=folder
 st=_project_db_info(folder,data)
 if st['loaded']: raise RuntimeError('Dit project is al ingeladen. Gebruik Open.')
 ACTIVE=data;NOTARY_NO=str(data.get('notary_no',''));NOTARY_DISPLAY=data.get('notary_name','');NOTARY_NAME=folder;PROJECT_DIR=pd;PROJECT_INFO=infofile
 raw=str(data.get('database') or '').strip();DB=(Path(raw) if raw else pd/'project.db')
 if raw and not DB.is_absolute():DB=pd/DB
 candidates=[ROOT/NOTARY_NO,ROOT/f"{NOTARY_NO} {NOTARY_DISPLAY.lower()}"];saved=str(data.get('source_root') or '')
 NOTARY_SOURCE=Path(saved) if saved and Path(saved).exists() else next((x for x in candidates if x.exists()),candidates[0])
 CASE=NOTARY_SOURCE;ANA=CASE/'pagina_analyse';_,_aj,_ax=source_dirs(CASE);JPG=Path(data.get('jpg_root') or (_aj or CASE/'jpg'));XML=Path(data.get('xml_root') or (_ax or CASE/'page'))
 SESSION_PROJECT_OPEN=False;SESSION_PROJECT_PREPARED=True;globals()['SESSION_SELECTED_SOURCE_ROOT']=saved if saved and Path(saved).exists() else ''
 return {**data,'loaded':False,'pages':0,'source_root':saved}

def project_catalog():
 out=[]
 for folder in PROJECTS_DIR.iterdir():
  if not folder.is_dir():continue
  info=folder/'project.json'
  if info.exists():
   try:
    x=json.loads(info.read_text(encoding='utf-8'));x['folder']=folder.name;st=_project_db_info(folder.name,x);x.update(st);x['status']=('reeds ingeladen' if st['loaded'] else 'nog niet ingeladen')
    # Projectenlijst moet direct openen: hier nooit de grote bronboom recursief tellen.
    # Alleen opgeslagen paden tonen; broncontrole gebeurt uitsluitend op expliciet verzoek.
    base=Path(str(x.get('source_root') or ROOT));_,aj,ax=source_dirs(base)
    x['jpg_root']=str(x.get('jpg_root') or (aj or base/'jpg'));x['xml_root']=str(x.get('xml_root') or (ax or base/'page'))
    x['source_jpg_count']=None;x['source_xml_count']=None
    out.append(x)
   except:pass
 # Projecten op echt notarisnummer sorteren: 2, 9, 10, 85, 119 i.p.v. tekstvolgorde 10, 119, 2, ...
 def project_sort_key(x):
  no=str(x.get('notary_no') or '').strip()
  m=re.match(r'^\d+',no)
  if m:
   return (0,int(m.group()),no.casefold(),str(x.get('notary_name') or '').casefold())
  return (1,0,no.casefold(),str(x.get('notary_name') or '').casefold())
 out.sort(key=project_sort_key)
 return out

def write_project_status(status):
 data={'notary_no':NOTARY_NO,'notary_name':NOTARY_DISPLAY,'status':status,'database':str(DB)}
 if PROJECT_INFO.exists():
  try:data.update(json.loads(PROJECT_INFO.read_text(encoding='utf-8')))
  except:pass
 data['status']=status;data['updated_at']=time.strftime('%Y-%m-%d %H:%M:%S')
 PROJECT_INFO.write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding='utf-8')
 return data

def job_update(inv,**kw):
 # v29.345: elke zichtbare jobstatus krijgt een kloktijd, zodat ook bij lange stappen
 # direct duidelijk is wanneer de laatste voortgang werkelijk plaatsvond.
 now=time.strftime('%H:%M:%S')
 if 'message' in kw and kw.get('message') and not str(kw['message']).startswith('['):
  kw['message']=f'[{now}] {kw["message"]}'
 kw['updated_at']=now
 with JOB_LOCK:
  j=JOBS.setdefault(inv,{'inventory_id':inv,'status':'wachten','current':0,'total':0,'percent':0,'message':'','updated_at':now})
  j.update(kw)
  if j.get('total'):j['percent']=round(100*j.get('current',0)/j['total'],1)

def choose_source_folder():
    """Native Windows mapkiezer v29.345 via Python/Tk.

    Geen PowerShell, stdout, tempfile of polling: askdirectory() retourneert
    het gekozen pad rechtstreeks aan deze serverrequest/sessie.
    """
    initial=str(NOTARY_SOURCE if NOTARY_SOURCE.exists() else ROOT)
    try:
        import tkinter as tk
        from tkinter import filedialog
        root=tk.Tk()
        root.withdraw()
        try:
            root.attributes('-topmost', True)
        except Exception:
            pass
        root.update_idletasks()
        try:
            print(f'[v29.345][picker] OPEN session={SESSION_ID} port={SESSION_PORT} initial={initial!r}', flush=True)
            chosen=filedialog.askdirectory(
                parent=root,
                title='Kies hoofdmap van de notaris (met jpg + page of xml)',
                initialdir=initial,
                mustexist=True,
            )
            print(f'[v29.345][picker] RETURN session={SESSION_ID} port={SESSION_PORT} chosen={chosen!r}', flush=True)
        finally:
            try: root.destroy()
            except Exception: pass
        return str(chosen or '').strip()
    except Exception as e:
        raise RuntimeError('Native Windows-mapkiezer kon niet worden geopend: '+str(e))

def choose_any_folder(title='Kies map', initial=None):
    """Kleine native mapkiezer voor project/JPG/XML paden."""
    initial=str(initial or (NOTARY_SOURCE if NOTARY_SOURCE.exists() else ROOT))
    import tkinter as tk
    from tkinter import filedialog
    r=tk.Tk();r.withdraw()
    try:
        try:r.attributes('-topmost',True)
        except Exception:pass
        r.update_idletasks()
        return str(filedialog.askdirectory(parent=r,title=title,initialdir=initial,mustexist=True) or '').strip()
    finally:
        try:r.destroy()
        except Exception:pass

def update_project_paths(folder, source_root='', jpg_root='', xml_root=''):
    """Wijzig alleen bronpaden van een project; importeer/herbereken niets."""
    folder=str(folder or '').strip(); pd=PROJECTS_DIR/folder; infofile=pd/'project.json'
    if not infofile.exists():raise RuntimeError('Project niet gevonden')
    data=json.loads(infofile.read_text(encoding='utf-8'))
    if source_root:data['source_root']=str(Path(source_root))
    if jpg_root:data['jpg_root']=str(Path(jpg_root))
    if xml_root:data['xml_root']=str(Path(xml_root))
    base=Path(data.get('source_root') or ROOT)
    _,aj,ax=source_dirs(base)
    jp=Path(data.get('jpg_root') or (aj or base/'jpg'))
    xp=Path(data.get('xml_root') or (ax or base/'page'))
    data['jpg_root']=str(jp);data['xml_root']=str(xp);data['updated_at']=time.strftime('%Y-%m-%d %H:%M:%S')
    infofile.write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding='utf-8')
    # Als dit het actieve project is, koppel bestaande page-paden veilig opnieuw op bestandsnaam.
    relinked=0;missing_jpg=missing_xml=0
    if SESSION_PROJECT_OPEN and folder==NOTARY_NAME and DB.exists():
        global NOTARY_SOURCE,CASE,ANA,JPG,XML
        NOTARY_SOURCE=CASE=base;ANA=base/'pagina_analyse';JPG=jp;XML=xp
        c=con(); rows=c.execute('select id,jpg,xml from pages').fetchall()
        jm={x.name.lower():x for x in jp.iterdir() if x.is_file() and x.suffix.lower() in ('.jpg','.jpeg')} if jp.is_dir() else {}
        xm={x.name.lower():x for x in xp.iterdir() if x.is_file() and x.suffix.lower()=='.xml'} if xp.is_dir() else {}
        for r in rows:
            jn=Path(r['jpg'] or '').name;xn=Path(r['xml'] or '').name;jhit=jm.get(jn.lower());xhit=xm.get(xn.lower())
            if jn and not jhit:missing_jpg+=1
            if xn and not xhit:missing_xml+=1
            c.execute('update pages set jpg=?,xml=? where id=?',(str(jhit or jp/jn),str(xhit or xp/xn),r['id']))
        c.commit();c.close();relinked=len(rows)
    return {'folder':folder,'source_root':str(base),'jpg_root':str(jp),'xml_root':str(xp),'source_exists':base.is_dir(),'jpg_exists':jp.is_dir(),'xml_exists':xp.is_dir(),'relinked_pages':relinked,'missing_existing_jpg':missing_jpg,'missing_existing_xml':missing_xml}

def preview_source_folder(source_root):
 root=Path(source_root)
 _,jpgdir,pagedir=source_dirs(root)
 if jpgdir is None or pagedir is None:
  raise RuntimeError(f'De gekozen map moet een submap jpg en een submap page of xml bevatten; hoofdletters maken niet uit: {root}')
 xmls=[x for x in pagedir.iterdir() if x.is_file() and x.suffix.lower()=='.xml']
 jpgs=[x for x in jpgdir.iterdir() if x.is_file() and x.suffix.lower() in ('.jpg','.jpeg')]
 invs=sorted({inventory_from_filename(x.name) for x in xmls if inventory_from_filename(x.name)})
 return {'source_root':str(root),'xml_files':len(xmls),'jpg_files':len(jpgs),'inventories':len(invs),'inventory_ids':invs}

def reimport_project_job(source_root=None):
 key='__import__';job_update(key,status='bezig',phase='importeren',current=0,total=0,percent=0,message='Bronbestanden inladen; daarna maximaal 3 inventarisnummers parallel analyseren')
 try:
  job_update(key,status='bezig',phase='schema voorbereiden',current=0,total=0,percent=0,message='Projectdatabase controleren vóór bronimport')
  ensure_project_schema_before_con(DB)
  _ilog('IMPORT',f'SCHEMA READY project={NOTARY_NO} db={DB}')
  def prog(cur,total,phase='importeren',msg=''):
   pct=round(100*cur/max(total,1),1) if total else 0
   with JOB_LOCK:JOBS[key].update({'status':'bezig','phase':phase,'current':cur,'total':total,'percent':pct,'message':msg or (f'XML {cur}/{total}' if total else f'{cur} bestanden bekeken')})
  info=import_notary_source(prog,source_root)
  with JOB_LOCK:JOBS[key].update({'status':'gereed','phase':'bronimport gereed','current':1,'total':1,'percent':100,'message':f"{info['xml_files']} XML · {info['physical_pages']} fysieke pagina’s · nu {info['inventories']} inventarisnummers parallel opbouwen (max. 3)",'result':info})
  # v29.345: de import draait in IMPORT_EXECUTOR; de drie EXECUTOR-workers zijn
  # daardoor gegarandeerd vrij voor de inventarisopbouw. Zet de eerste drie
  # expliciet op 'starten', zodat de UI nooit stil op 68 wachtend blijft staan.
  inv_ids=list(info.get('inventory_ids',[]))
  _ilog('QUEUE',f"{len(inv_ids)} inventarisnummers: "+', '.join(map(str,inv_ids[:10]))+(' ...' if len(inv_ids)>10 else ''))
  for pos,inv in enumerate(inv_ids):
   with JOB_LOCK:
    j=JOBS.setdefault(inv,{'inventory_id':inv})
    j.update(status=('starten' if pos<3 else 'wachten'),phase='akte-opbouw',
             current=0,total=0,percent=0,
             message=('worker wordt gestart' if pos<3 else 'bronbestanden gereed · wacht op vrije worker'))
  for inv in inv_ids:
   try:
    _ilog('SUBMIT',f'inventaris={inv}')
    EXECUTOR.submit(rebuild_job,inv)
   except Exception as ex:
    job_update(inv,status='fout',phase='worker-start',message='Worker kon niet starten: '+str(ex))
 except Exception as e:job_update(key,status='fout',phase='fout',message=str(e))


def _deed_body(src):
 if not src:return ''
 return src.split('\n\n',1)[1] if '\n\n' in src else src

def deed_no_value(v):
 """Behoud handmatige subakten zoals 220.1 zonder gewone akten 220.0 te maken."""
 try:
  f=float(str(v).strip().replace(',','.'))
  return int(f) if f.is_integer() else f
 except Exception:return 0

def deed_no_label(v):
 try:
  f=float(v);return str(int(f)) if f.is_integer() else (('%0.6f'%f).rstrip('0').rstrip('.'))
 except:return str(v)

def _valid_dm(y,m,d):
 try: date(int(y),int(m),int(d));return True
 except:return False


def fuzzy_month_from_text(text):
    """Herken volledige, afgebroken en historische maandvormen uit HTR/OCR."""
    t=unicodedata.normalize("NFKD",(text or "").lower())
    t="".join(ch for ch in t if not unicodedata.combining(ch))
    pats=[
        (1,r"\bjan\w*"), (2,r"\bfeb\w*"),
        (3,r"\b(?:maert|maart|mrt)\w*"), (4,r"\bapr\w*"),
        (5,r"\b(?:mei|mey|maij|may)\w*"), (6,r"\bjun\w*"),
        (7,r"\bjul\w*"), (8,r"\baug\w*"),
        (9,r"(?:\bsept\w*|\b7\s*ber\b)"),
        (10,r"(?:\boct\w*|\bokt\w*|\b8\s*ber\b)"),
        (11,r"(?:\bnov\w*|\b9\s*ber\b)"),
        (12,r"(?:\bdec\w*|\b10\s*ber\b|\bxber\b)")
    ]
    hits=[]
    for m,p in pats:
        for z in re.finditer(p,t,re.I):
            hits.append((z.start(),m,z.group(0)))
    return min(hits,key=lambda x:x[0]) if hits else None

def month_votes_from_text(text):
    """Geef unieke maandstemmen uit de originele aanhef voor lokale blokanalyse."""
    t=unicodedata.normalize("NFKD",(text or "").lower())
    t="".join(ch for ch in t if not unicodedata.combining(ch))
    pats=[
        (1,r"\bjan\w*"), (2,r"\bfeb\w*"),
        (3,r"\b(?:maert|maart|mrt)\w*"), (4,r"\bapr\w*"),
        (5,r"\b(?:mei|mey|maij|may)\w*"), (6,r"\bjun\w*"),
        (7,r"\bjul\w*"), (8,r"\baug\w*"),
        (9,r"(?:\bsept\w*|\b7\s*ber\b)"),
        (10,r"(?:\boct\w*|\bokt\w*|\b8\s*ber\b)"),
        (11,r"(?:\bnov\w*|\b9\s*ber\b)"),
        (12,r"(?:\bdec\w*|\b10\s*ber\b|\bxber\b)")
    ]
    out=[]
    for m,p in pats:
        if re.search(p,t,re.I):
            out.append(m)
    return out

def recalculate_all_deed_dates():
 """PATCH JAAR LEZEN: uitsluitend geldige jaartallen letterlijk uit de eigen aktetekst; geen berekening."""
 c=con()
 deedcols=[x[1] for x in c.execute('pragma table_info(deeds)')]
 for col,typ in [('source_year','INTEGER'),('source_month','INTEGER'),('source_day','INTEGER'),
                 ('source_year_raw','INTEGER'),('source_year_origin','TEXT')]:
  if col not in deedcols:c.execute(f'alter table deeds add column {col} {typ}')
 c.commit()

 def years_from_text(txt,ymin,ymax):
  lines=[x.strip() for x in (_deed_body(txt) or '').splitlines() if x.strip()]
  head=' '.join(lines[:18])[:4500]
  found=[]
  kv,kp=knowledge_matches('year',head)
  if kv is not None:found=[kv]
  # Eerst kennisbank; daarna ingebouwde patronen.
  patterns=[
   r'(?i)(?:\banno\b|\bao\b|@o\b|a[o0]\.?)\s*[:.,;]?\s*(1[5-9]\d{2})\b',
   r'(?i)\b(1[5-9]\d{2})\b'
  ]
  for pat in ([] if found else patterns):
   vals=[]
   for m in re.finditer(pat,head):
    try:y=int(m.group(1))
    except:continue
    vals.append(y)
   if vals:
    found=vals
    break
  raw=found[0] if found else None
  # Bereikcontrole is verplicht: zonder complete Van/Tot geen groen jaar.
  if ymin is None or ymax is None:return raw,None
  valid=[y for y in found if ymin<=y<=ymax]
  return raw,(valid[0] if valid else None)

 invs=[r['inventory_id'] for r in c.execute("select distinct inventory_id from deeds where trim(coalesce(inventory_id,''))<>'' order by inventory_id")]
 read_count=blank_count=invalid_count=0
 for inv in invs:
  ymin,ymax=inventory_year_range(c,inv)
  ymin=int(ymin) if ymin else None;ymax=int(ymax) if ymax else None
  rows=[dict(r) for r in c.execute("select inventory_id,deed_no,source_text from deeds where inventory_id=? order by deed_no",(inv,))]
  for r in rows:
   raw,valid=years_from_text(r.get('source_text'),ymin,ymax)
   if raw is not None and valid is None:invalid_count+=1
   if valid is not None:
    read_count+=1; origin='gelezen'
   else:
    blank_count+=1; origin=None
   # Cruciaal: oude berekende jaren worden gewist. Alleen werkelijk gelezen geldige jaren blijven staan.
   c.execute("update deeds set source_year=?,source_year_raw=?,source_year_origin=? where inventory_id=? and deed_no=?",
             (valid,raw,origin,inv,r['deed_no']))
 c.commit();c.close()
 return {'total':read_count+blank_count,'year_read':read_count,'year_blank':blank_count,
         'invalid_years_ignored':invalid_count,'mode':'PATCH - jaar uitsluitend uit tekst'}

def patch_months_from_text():
 """PATCH MAAND LEZEN: uitsluitend maand uit de eigen aktetekst; geen chronologische berekening."""
 c=con()
 deedcols=[x[1] for x in c.execute('pragma table_info(deeds)')]
 for col,typ in [('source_month_raw','TEXT'),('source_month_origin','TEXT'),('text_month','INTEGER'),('text_month_raw','TEXT')]:
  if col not in deedcols:c.execute(f'alter table deeds add column {col} {typ}')
 c.commit()
 month_patterns=[
  (1,r'(?i)\b(?:jan(?:u|v)?a?r(?:i|ij|y)?|januar(?:i|ij|y)?)\w*\b'),
  (2,r'(?i)\b(?:febr(?:u|v)?a?r(?:i|ij|y)?|februar(?:i|ij|y)?)\w*\b'),
  (3,r'(?i)\b(?:mae?r(?:t|ch)?|maart|mart)\w*\b'),
  (4,r'(?i)\b(?:apr(?:il|ill|el)?|april)\w*\b'),
  (5,r'(?i)\b(?:me[iy]j?|ma[iy]j?|mey|may)\b'),
  (6,r'(?i)\b(?:jun(?:i|ij|y)?|juny|junij)\w*\b'),
  (7,r'(?i)\b(?:jul(?:i|ij|y)?|july|julij)\w*\b'),
  (8,r'(?i)\b(?:aug(?:ust|usti|ustus)?|august(?:i|us)?)\w*\b'),
  (9,r'(?i)\b(?:sept(?:emb(?:er|ris?)?)?|7ber)\w*\b'),
  (10,r'(?i)\b(?:oct(?:ob(?:er|ris?)?)?|okt(?:ob(?:er)?)?|8ber)\w*\b'),
  (11,r'(?i)\b(?:nov(?:emb(?:er|ris?)?)?|9ber)\w*\b'),
  (12,r'(?i)\b(?:dec(?:emb(?:er|ris?)?)?|10ber|xber)\w*\b')
 ]
 read_count=blank_count=0
 invs=[r['inventory_id'] for r in c.execute("select distinct inventory_id from deeds where trim(coalesce(inventory_id,''))<>'' order by inventory_id")]
 for inv in invs:
  for r in c.execute("select inventory_id,deed_no,source_text from deeds where inventory_id=? order by deed_no",(inv,)).fetchall():
   lines=[x.strip() for x in (_deed_body(r['source_text']) or '').splitlines() if x.strip()]
   head=' '.join(lines[:18])[:4500]
   hits=[]
   kv,kp=knowledge_matches('month',head)
   if kv is not None:hits.append((-1,int(kv),kp))
   for num,pat in ([] if hits else month_patterns):
    m=re.search(pat,head)
    if m:hits.append((m.start(),num,m.group(0)))
   hits.sort(key=lambda x:x[0])
   if hits:
    _,month,raw=hits[0]; origin='gelezen'; read_count+=1
   else:
    month=None;raw=None;origin=None;blank_count+=1
   c.execute("update deeds set text_month=?,text_month_raw=?,source_month=?,source_month_raw=?,source_month_origin=? where inventory_id=? and deed_no=?",
             (month,raw,month,raw,origin,inv,r['deed_no']))
 c.commit();c.close()
 return {'total':read_count+blank_count,'month_read':read_count,'month_blank':blank_count}


def _roman_day_value_full_token(token):
 """Volledige Romeinse dag 1-31; gewone woorden zoals vijfden zijn nooit Romeins."""
 if not token:return None
 t=' '.join(str(token).lower().strip().split())
 t=re.sub(r'\s*(?:sten|den|ten|en|ste|de|te|e)$','',t)
 if not re.fullmatch(r'[ivxlj]+(?:\s*[ivxlj]+)*',t,re.I):return None
 t=re.sub(r'\s+','',t)
 if t.endswith('j'):t=t[:-1]+'i'
 if not re.fullmatch(r'[ivxl]+',t):return None
 vals={'i':1,'v':5,'x':10,'l':50};total=0;prev=0
 for ch in reversed(t):
  val=vals[ch]
  if val<prev:total-=val
  else:total+=val;prev=val
 return total if 1<=total<=31 else None

def _day_slot_before_month(text):
 """Isoleer het volledige dagfragment direct vóór een maand in de openingscontext."""
 ctx=date_context_text(text)
 months=r'(?:janu\w*|feb\w*|maart\w*|mart\w*|mert\w*|april\w*|apr\w*|may\w*|maij\w*|mei\w*|juni\w*|jun\w*|juli\w*|jul\w*|augusti\w*|aug\w*|sept\w*|7ber\w*|oct\w*|okt\w*|8ber\w*|nov\w*|9ber\w*|dec\w*|10ber\w*)'
 for pat in (r'\b(?:huijden|huyden|heden)\s*(?:den\s+)?(.{1,45}?)\s*('+months+r')\b',
             r'\bop\s+den\s*(.{1,45}?)\s*('+months+r')\b'):
  z=re.search(pat,ctx,re.I)
  if z:
   x=' '.join(z.group(1).strip(' ,.;:()[]').split())
   if x and len(x)<=40 and len(x.split())<=5:return x
 # Algemene vroege datum: bv. Minuten 21 April 1655.
 early=ctx[:700]
 z=re.search(r'(?<!\w)((?:[0-3]?\d(?:e|de|ste|sten)?|[ivxlj](?:\s*[ivxlj]){0,9}|[A-Za-z]+(?:\s+en\s+[A-Za-z]+)?))\s*('+months+r')\b',early,re.I)
 if z:return ' '.join(z.group(1).strip().split())
 return None

def _knowledge_day_for_slot(slot):
 """Kennisbank uitsluitend tegen het volledige geïsoleerde dagfragment."""
 if not slot:return None,None
 c=con()
 try:rows=c.execute("select pattern,value from date_knowledge where component='day' order by length(pattern) desc").fetchall()
 except Exception:c.close();return None,None
 c.close()
 raw=' '.join(str(slot).strip().split());norm=_knorm(raw)
 for r in rows:
  try:ival=int(r['value'])
  except:continue
  if not 1<=ival<=31:continue
  pat=r['pattern'];rx=_roman_day_pattern_regex(pat)
  if rx and re.fullmatch(rx,raw,re.I):return ival,raw
  if _knorm(pat)==norm:return ival,raw
 return None,None

def _explicit_written_day_from_opening(text):
 """Lees uitgeschreven dag direct na huijden/huyden/heden den; geeft ook exact bronfragment terug."""
 ctx=date_context_text(text)
 units={'eerste':1,'eersten':1,'eerst':1,'tweede':2,'tweeden':2,'derde':3,'derden':3,
 'vierde':4,'vierden':4,'vijfde':5,'vijfden':5,'vyfde':5,'vyfden':5,'zesde':6,'zesden':6,
 'zevende':7,'zevenden':7,'achtste':8,'achtsten':8,'negende':9,'negenden':9,'tiende':10,'tienden':10,
 'elfde':11,'elfden':11,'twaalfde':12,'twaalfden':12,'twaelfde':12,'twaelfden':12}
 # Eerst directe historische/gewone ordinale vormen na 'den'.
 m=re.search(r'\b(?:huijden|huyden|heden)\s+(?:den\s+)?([a-z]+(?:\s+en\s+[a-z]+)?)\b',ctx,re.I)
 if not m:return None,None
 raw=m.group(1); w=' '.join(raw.lower().split())
 if w in units:return units[w],raw
 # 13-19 en tientallen, plus combinaties als een en twintigste.
 stems={'dertien':13,'veertien':14,'vijftien':15,'vyftien':15,'zestien':16,'zeventien':17,'achttien':18,'negentien':19,
 'twintig':20,'dertig':30}
 clean=re.sub(r'(sten|ste|den|de|ten|te|en|e)$','',w)
 for stem,val in stems.items():
  if clean==stem:return val,raw
 # een/twee/... en twintig(ste)
 m2=re.match(r'^(een|twee|drie|vier|vijf|vyf|zes|zeven|acht|negen)\s+en\s+twintig(?:ste|sten|e|en)?$',w)
 if m2:
  uv={'een':1,'twee':2,'drie':3,'vier':4,'vijf':5,'vyf':5,'zes':6,'zeven':7,'acht':8,'negen':9}[m2.group(1)]
  return 20+uv,raw
 return None,None

def _explicit_roman_day_from_opening(text):
 """Volledige Romeinse dag in datumcontext, ook x i i i / xx v i / xx v j."""
 ctx=date_context_text(text)
 atom=r'[ivxlj]'
 # één Romeins token mag uit meerdere door spaties gescheiden Romeinse tekens bestaan
 roman=r'('+atom+r'(?:\s*'+atom+r'){0,9}(?:\s*(?:sten|den|ten|en|ste|de|te|e))?)'
 for pat in (
  r'\bden\s+'+roman+r'(?=\s|[.,;:)]|$)',
  r'\b(?:huijden|huyden|heden)\s+(?:den\s+)?'+roman+r'(?=\s|[.,;:)]|$)'
 ):
  m=re.search(pat,ctx,re.I)
  if m:
   val=_roman_day_value_full_token(m.group(1))
   if val is not None:return val,m.group(1)
 return None,None

def _roman_day_pattern_regex(pattern):
 """Maak van kennisbankvormen xiii / x iii / x i i i één volledige flexibele tokenmatch."""
 raw=str(pattern or '').strip().lower()
 core=re.sub(r'\s+','',raw)
 suffix=''
 m=re.match(r'^([ivxlj]+)(sten|den|ten|en|ste|de|te|e)?$',core,re.I)
 if not m:return None
 chars=list(m.group(1))
 suffix=m.group(2) or ''
 body=r'\s*'.join(re.escape(ch) for ch in chars)
 if suffix:body+=r'\s*'+re.escape(suffix)
 # niet midden in een langer Romeins/alfa-numeriek token
 return r'(?<![a-z0-9])'+body+r'(?!\s*[ivxlj])(?![a-z0-9])'


def patch_days_from_text():
 """PATCH DAG LEZEN v1: alleen expliciet gelezen dag uit het begin van de eigen akte.
 Ondersteunt Arabisch, uitgeschreven en Romeins (1-31). Geen chronologische afleiding."""
 c=con()
 cols=[x[1] for x in c.execute('pragma table_info(deeds)')]
 for col,typ in [('source_day','INTEGER'),('source_day_raw','TEXT'),('source_day_origin','TEXT')]:
  if col not in cols:c.execute(f'alter table deeds add column {col} {typ}')
 c.commit()
 read_count=blank_count=roman_count=written_count=arabic_count=0
 invs=[r['inventory_id'] for r in c.execute("select distinct inventory_id from deeds where trim(coalesce(inventory_id,''))<>'' order by inventory_id")]
 for inv in invs:
  rows=c.execute("select inventory_id,deed_no,source_text from deeds where inventory_id=? order by deed_no",(inv,)).fetchall()
  for r in rows:
   lines=[x.strip() for x in (_deed_body(r['source_text']) or '').splitlines() if x.strip()]
   # Streng datumcontext: alleen de opening van de akte, niet willekeurig in de body.
   head=' '.join(lines[:18])[:4500]
   day=None;raw=None;origin=None;source=None
   # Eerst de dagpositie isoleren; daarna pas interpreteren.
   slot=_day_slot_before_month(head)
   if slot:
    sm=re.fullmatch(r'0?([1-9]|[12][0-9]|3[01])(?:e|de|ste|sten)?',slot,re.I)
    if sm:
     day=int(sm.group(1));raw=slot;source='arabisch'
    else:
     wv,wtok=_explicit_written_day_from_opening('Huijden den '+slot+' Januari')
     if wv is not None:
      day=wv;raw=slot;source='uitgeschreven'
     else:
      rv=_roman_day_value_full_token(slot)
      if rv is not None:
       day=rv;raw=slot;source='romeins'
      else:
       kv,kp=_knowledge_day_for_slot(slot)
       if kv is not None:
        day=kv;raw=slot;source='kennisbank'
   # Geen geldige dag op de dagpositie = leeg; nooit een los cijfer elders gebruiken.
   if day is not None:
    origin=source or 'gelezen';read_count+=1
    if source=='romeins':roman_count+=1
    elif source=='uitgeschreven':written_count+=1
    elif source=='arabisch':arabic_count+=1
   else:
    blank_count+=1
   c.execute("update deeds set source_day=?,source_day_raw=?,source_day_origin=? where inventory_id=? and deed_no=?",
             (day,raw,origin,inv,r['deed_no']))
 c.commit();c.close()
 return {'total':read_count+blank_count,'day_read':read_count,'day_blank':blank_count,
         'roman':roman_count,'written':written_count,'arabic':arabic_count,
         'mode':'dag uitsluitend uit datumcontext in eigen aktetekst'}

def _explicit_alpha_month_from_opening(text):
 """Directe maandnaam wint altijd van kennisbank. KB mag alleen het geïsoleerde maandtoken interpreteren."""
 ctx=date_context_text(text)
 early=ctx[:900]
 direct=[
  (1,r'janu(?:ari|arij|ary|ar|a)?'),(2,r'febr(?:uari|uarij|uary|uar|u)?'),
  (3,r'maart|mart|mert|mar(?:t|ch)?'),(4,r'april|aprill?|aprilis|apr'),
  (5,r'maij|may|mei|mey'),(6,r'juni|junij|juny|jun'),(7,r'juli|julij|july|jul'),
  (8,r'augusti|augustus|augustij|augusty|aug'),(9,r'september|septemb(?:er)?|sept'),
  (10,r'october|oktober|octob(?:er)?|okt'),(11,r'november|novemb(?:er)?|nov'),
  (12,r'december|decemb(?:er)?|dec')
 ]
 # 1. Zoek eerst ALLE expliciete maandnamen in het vroege begin en neem de vroegste.
 hits=[]
 for num,pat in direct:
  mm=re.search(r'('+pat+r')(?![A-Za-z])',early,re.I)
  if mm:hits.append((mm.start(),num,mm.group(1)))
 if hits:
  _,num,raw=min(hits,key=lambda x:x[0])
  return num,raw,'gelezen'

 # 2. Alleen als geen bekende maandnaam bestaat: isoleer token direct na een dag en raadpleeg KB op exact token.
 day=r'(?:[0-3]?\d(?:e|de|ste|sten)?|[ivxlj](?:\s*[ivxlj]){0,9}(?:e|de|ste|sten)?|[A-Za-z]+(?:\s+en\s+[A-Za-z]+)?)'
 slots=[]
 for mm in re.finditer(r'(?<!\w)('+day+r')\s*([A-Za-z]{3,18})(?![A-Za-z])',early,re.I):
  slots.append((mm.start(),mm.group(2)))
 if not slots:return None,None,None
 tok=min(slots,key=lambda x:x[0])[1]
 c=con()
 try:rows=c.execute("select pattern,value from date_knowledge where component='month' order by length(pattern) desc").fetchall()
 except Exception:rows=[]
 c.close()
 nt=_knorm(tok)
 for r in rows:
  try:iv=int(r['value'])
  except:continue
  if 1<=iv<=12 and _knorm(r['pattern'])==nt:
   return iv,tok,'kennisbank'
 return None,None,None


def patch_months_from_text_protected():
 """Vul maand opnieuw uit alfabetische tekst/kennisbank. Chronologische maandlogica blijft onaangeroerd."""
 c=con();read=kb=blank=0
 cols=[x[1] for x in c.execute('pragma table_info(deeds)')]
 for col,typ in [('source_month_raw','TEXT'),('source_month_origin','TEXT')]:
  if col not in cols:c.execute(f'alter table deeds add column {col} {typ}')
 rows=c.execute("select inventory_id,deed_no,source_text,source_month,source_month_origin from deeds").fetchall()
 for r in rows:
  lines=[x.strip() for x in (_deed_body(r['source_text']) or '').splitlines() if x.strip()]
  head=' '.join(lines[:18])[:4500]
  mv,mraw,morigin=_explicit_alpha_month_from_opening(head)
  if mv is not None:
   c.execute("update deeds set source_month=?,source_month_raw=?,source_month_origin=? where inventory_id=? and deed_no=?",
             (mv,mraw,morigin,r['inventory_id'],r['deed_no']))
   if morigin=='kennisbank':kb+=1
   else:read+=1
  else:
   # Geen alfabetische maand gevonden: NIET aan chronologische waarde komen.
   blank+=1
 c.commit();c.close()
 return {'total':len(rows),'text_read':read,'knowledge':kb,'unchanged':blank,
         'mode':'maandpositie eerst; alfabetisch token; bestaande chronologie niet gewijzigd'}

def patch_months_chronological():
    """Vul niet-gelezen maanden via trend van meerdere betrouwbare maandankers."""
    c=con()
    protected={'gelezen','kennisbank','alfabetisch','text','tekst'}
    invs=[r[0] for r in c.execute("select distinct inventory_id from deeds order by inventory_id").fetchall()]
    changed=0
    unchanged=0
    for inv in invs:
        rows=c.execute("select id,deed_no,source_month,source_month_origin from deeds where inventory_id=? order by deed_no",(inv,)).fetchall()
        anchors=[i for i,r in enumerate(rows) if r['source_month'] is not None and (r['source_month_origin'] or '') in protected]
        if not anchors:
            unchanged+=len(rows)
            continue
        updates=[]
        for i,r in enumerate(rows):
            if (r['source_month_origin'] or '') in protected:
                continue
            left=[j for j in anchors if j<i][-4:]
            right=[j for j in anchors if j>i][:4]
            near=left+right
            if not near:
                unchanged+=1
                continue
            scores={}
            counts={}
            for j in near:
                mo=int(rows[j]['source_month'])
                dist=abs(j-i)
                scores[mo]=scores.get(mo,0.0)+(1.0/(1.0+dist))
                counts[mo]=counts.get(mo,0)+1
            best=max(scores,key=scores.get)
            both=(any(int(rows[j]['source_month'])==best for j in left) and any(int(rows[j]['source_month'])==best for j in right))
            if counts.get(best,0)<2 and not both:
                unchanged+=1
                continue
            updates.append((best,'afgeleid',r['id']))
        if updates:
            c.executemany("update deeds set source_month=?,source_month_origin=? where id=?",updates)
            changed+=len(updates)
    c.commit()
    c.close()
    return {'changed':changed,'unchanged':unchanged,'mode':'trend meerdere gelezen maandankers; geen fallback maand'}

def patch_years_chronological():
 """PATCH JAAR CHRONOLOGIE: bepaal definitief reeksjaar; alleen december->januari verhoogt het jaar."""
 c=con()
 deedcols=[x[1] for x in c.execute('pragma table_info(deeds)')]
 for col,typ in [('source_year','INTEGER'),('source_month','INTEGER'),('source_day','INTEGER'),
                 ('source_year_raw','INTEGER'),('source_year_origin','TEXT')]:
  if col not in deedcols:c.execute(f'alter table deeds add column {col} {typ}')
 c.commit()
 read_kept=calculated=corrected=blank=0
 invs=[r['inventory_id'] for r in c.execute("select distinct inventory_id from deeds where trim(coalesce(inventory_id,''))<>'' order by inventory_id")]
 for inv in invs:
  ymin,ymax=inventory_year_range(c,inv)
  if ymin is None or ymax is None:continue
  rows=[dict(r) for r in c.execute("select inventory_id,deed_no,source_year,source_year_raw,source_year_origin,source_month from deeds where inventory_id=? order by deed_no",(inv,))]
  if not rows:continue
  current=ymin
  prev_month=None
  for r in rows:
   try:month=int(r['source_month']) if r['source_month'] is not None else None
   except:month=None
   # De enige automatische jaargrens: december -> januari.
   if prev_month==12 and month==1 and current<ymax:
    current+=1
   current=max(ymin,min(ymax,current))
   read_year=r['source_year'] if r['source_year_origin']=='gelezen' else None
   try:read_year=int(read_year) if read_year is not None else None
   except:read_year=None
   if read_year==current:
    origin='gelezen';read_kept+=1
   else:
    origin='berekend'
    if read_year is not None:corrected+=1
    else:calculated+=1
   c.execute("update deeds set source_year=?,source_year_origin=? where inventory_id=? and deed_no=?",
             (current,origin,inv,r['deed_no']))
   if month is not None:prev_month=month
 c.commit();c.close()
 return {'read_kept':read_kept,'calculated':calculated,'corrected':corrected,'blank':blank,
         'total':read_kept+calculated+corrected,'mode':'jaar chronologisch'}

def submit_rebuild_batch(invs, workers=3):
 # v29.345: batchgewijze akteherberekening met instelbaar aantal parallelle inventarisnummers.
 # Een eigen executor per batch voorkomt dat de vaste import/losse-workerpool deze limiet verandert.
 workers=max(1,min(12,int(workers or 3)))
 invs=list(invs or [])
 if not invs:return workers
 ex=ThreadPoolExecutor(max_workers=workers,thread_name_prefix=f"Rebuild{workers}")
 for inv in invs:ex.submit(rebuild_job,inv)
 ex.shutdown(wait=False)
 _ilog('QUEUE',f'REBUILD BATCH inventories={len(invs)} parallel={workers}')
 return workers

def rebuild_job(inv):
 worker_name=threading.current_thread().name
 worker_slot=(worker_name.rsplit('_',1)[-1] if '_' in worker_name else worker_name)
 started_clock=_clock(); started_mono=time.monotonic()
 _ilog('WORKER',f'START slot={worker_slot} inventaris={inv} thread={worker_name}')
 job_update(inv,status='bezig',phase='pagina-analyse',current=0,total=0,percent=10,message=f'Worker {worker_slot} gestart · actief sinds {started_clock}',worker=worker_slot,worker_thread=worker_name,started_at=started_clock)
 try:
  c=con()
  # v29.345: transcriptietekstcontrole op fysiek JPG/paginaniveau. Lege XML kan per scan voorkomen.
  _tc=c.execute("select count(*) total,sum(case when coalesce(textlines,0)>0 then 1 else 0 end) with_text,sum(case when coalesce(textlines,0)=0 then 1 else 0 end) without_text from pages where inventory_id=?",(inv,)).fetchone()
  _pt=int(_tc['total'] or 0); _ptext=int(_tc['with_text'] or 0); _pempty=int(_tc['without_text'] or 0)
  _ilog('TEXTCHECK',f'inventaris={inv} paginas={_pt} met_tekst={_ptext} zonder_tekst={_pempty}')
  if _pt>0 and _ptext==0:
   c.close(); raise RuntimeError(f'GEEN TRANSCRIPTETEKST: inventaris {inv} heeft {_pt} pagina(s), maar 0 pagina’s met tekst; akteberekening overgeslagen')
  if _pempty>0:
   job_update(inv,status='bezig',phase='tekstcontrole',percent=5,message=f'Worker {worker_slot} · {_ptext}/{_pt} pagina’s met tekst · {_pempty} zonder tekst; berekening gaat door',worker=worker_slot,worker_thread=worker_name,started_at=started_clock)
  def prog(cur,total,phase='pagina-analyse'):
   if phase=='pagina-analyse':pct=10+70*cur/max(total,1)
   elif phase=='datumindex':pct=80+5*cur/max(total,1)
   elif phase=='akten':pct=85+10*cur/max(total,1)
   elif phase=='tekst-opbouw':pct=95+3*cur/max(total,1)
   else:pct=95
   elapsed=int(time.monotonic()-started_mono)
   msg=(f'pagina {cur}/{total}' if phase=='pagina-analyse' else (f'datumindex {cur}/{total}' if phase=='datumindex' else (f'akte {cur}/{total}' if phase=='akten' else (f'aktetekst {cur}/{total}' if phase=='tekst-opbouw' else f'{phase} {cur}/{total}'))))
   job_update(inv,status='bezig',phase=phase,current=cur,total=total,percent=round(pct,1),message=f'Worker {worker_slot} · {msg} · {elapsed}s actief',worker=worker_slot,worker_thread=worker_name,started_at=started_clock,elapsed_sec=elapsed)
  deeds=build_deeds(c,inv,prog,force_analysis=True)
  elapsed=int(time.monotonic()-started_mono)
  job_update(inv,status='bezig',phase='opslaan',percent=98,message=f'Worker {worker_slot} · {len(deeds)} akten opslaan · {elapsed}s actief',worker=worker_slot,worker_thread=worker_name,started_at=started_clock,elapsed_sec=elapsed)
  def final_stage(phase,msg=''):
   elapsed=int(time.monotonic()-started_mono)
   labels={'opslaan-start':'akten opslaan','oude-akten-verwijderd':'oude akten verwijderd','akten-ingevoegd':'akten ingevoegd','global-id-start':'globale akte-ID’s bijwerken','global-id-gereed':'globale akte-ID’s gereed','commit-start':'database commit','commit-gereed':'database commit gereed','save-lock-wachten':'wacht op database-eindopslag','save-lock-verkregen':'database-eindopslag gestart','veiligheidsstop':'veiligheidsstop – bestaande akten niet gewijzigd'}
   label=labels.get(phase,phase)
   _ilog('FINALISE',f'slot={worker_slot} inventaris={inv} phase={phase} elapsed={elapsed}s'+((' · '+msg) if msg else ''))
   job_update(inv,status='bezig',phase='finaliseren',percent=98,message=f'Worker {worker_slot} · {label}'+(f' · {msg}' if msg else '')+f' · {elapsed}s actief',worker=worker_slot,worker_thread=worker_name,started_at=started_clock,elapsed_sec=elapsed)
  # v29.345: gebruik exact dezelfde bewezen rebuild/save-route als het menu, maar
  # serialiseer alleen de korte SQLite-eindopslag. De drie zware build_deeds-workers
  # blijven parallel; zo kunnen ze elkaar niet bij de laatste akte op een write-lock vasthouden.
  wait0=time.monotonic()
  final_stage('save-lock-wachten','wachten op exclusieve database-eindopslag')
  with DEED_SAVE_LOCK:
   waited=time.monotonic()-wait0
   final_stage('save-lock-verkregen',f'na {waited:.1f}s')
   save_deeds(c,inv,deeds,stage=final_stage)
  c.close()
  elapsed=time.monotonic()-started_mono
  job_update(inv,status='gereed',phase='gereed',current=1,total=1,percent=100,message=f'Worker {worker_slot} gereed · {len(deeds)} akten opgeslagen · {elapsed:.1f}s',deed_count=len(deeds),worker=worker_slot,worker_thread=worker_name,started_at=started_clock,elapsed_sec=round(elapsed,1))
  _ilog('WORKER',f'DONE slot={worker_slot} inventaris={inv} elapsed={elapsed:.1f}s')
 except Exception as e:
  elapsed=time.monotonic()-started_mono
  _ilog('WORKER',f'ERROR slot={worker_slot} inventaris={inv} elapsed={elapsed:.1f}s error={e}')
  job_update(inv,status='fout',phase='fout',message=f'Worker {worker_slot} · {e}',worker=worker_slot,worker_thread=worker_name,started_at=started_clock,elapsed_sec=round(elapsed,1))

def inventory_ids_in_project(c):
 return [r[0] for r in c.execute("select distinct inventory_id from pages where coalesce(inventory_id,'')<>'' order by inventory_id")]

def payload(pid):
 c=con();p=c.execute('select * from pages where id=?',(pid,)).fetchone(); inv=(p['inventory_id'] or page_inventory(p['jpg'],p['xml']) or CASE.name).strip(); mr=c.execute("select * from inventory where upper(trim(identifier))=upper(trim(?))",(normalize_inventory_identifier(inv),)).fetchone(); meta=dict(mr or {});
 if not mr:
  # v29.345: inventory_register_rows is aanvullende metadata en ontbreekt
  # in sommige oudere projectdatabases, zoals project 85.
  has_regrows=c.execute("select 1 from sqlite_master where type='table' and name='inventory_register_rows'").fetchone()
  if has_regrows:
   rr=c.execute("select * from inventory_register_rows where upper(trim(identifier))=upper(trim(?)) order by case when trim(series_code)=trim(?) then 0 else 1 end,register_code limit 1",(normalize_inventory_identifier(inv),str(NOTARY_NO))).fetchone()
   meta=dict(rr or {})
  else:
   _ilog('PAGE',f'inventory_register_rows ontbreekt; registermetadata overgeslagen inventaris={inv}')
 meta['_requested_identifier']=inv; lines=[dict(x) for x in c.execute('select * from lines where page_id=? order by seq',(pid,))];order,polys,iw,ih=xmlinfo(p)
 # Geometrische leesvolgorde binnen de fysieke pagina.
 # Bewaar seq als bronregelnummer, voeg read_seq toe voor scherm/aktevolgorde.
 lines.sort(key=lambda x:(order.get(x.get('region_id'),999999),x.get('y1',0),x.get('x1',0),x.get('seq',0)))
 for _n,_x in enumerate(lines,1):_x['read_seq']=_n
 kinds,stats=classify(lines,order);lineclasses=classify_lines(lines,order,kinds)
 # v29.86: gebruik de reeds tijdens akteberekening opgeslagen pagina-analyse.
 # Dit voorkomt bij ieder openen opnieuw de dure begin-, datum- en buurpagina-analyse.
 cached=page_snapshot_readonly(c,pid)
 if cached:
  begins={r.get('rid'):r.get('begin',{}) for r in cached if r.get('rid')}
  for r in cached:
   if r.get('rid') and r.get('kind'): kinds[r['rid']]=r['kind']
 else:
  begins=detect_beginnings(lines,order,kinds,Path(__file__).parent / 'patronen' / 'beginpatronen.txt');begins=enrich_begin_matrix_context(c,pid,begins)
  for _rid,_b in begins.items():
   if _b.get('candidate'):
    _b['date_context']=date_context(c,pid,_b.get('dates',[]))

 for x in lines:
  lc=lineclasses.get(x.get('line_id',''),{'kind':'text','reason':[]});x['line_kind']=lc['kind'];x['line_reason']=lc['reason']
 # Laat het TextRegion-overzicht de definitieve regelclassificatie volgen.
 # Een region die grof 'signature' was maar waarvan de regels als ruis/marge
 # zijn uitgesloten, mag rechts niet meer als afsluiting blijven staan.
 for rid in list(kinds):
  rr=[x for x in lines if x.get('region_id')==rid]
  if not rr: continue
  lk=[x.get('line_kind','text') for x in rr]
  if all(k=='margin' for k in lk):
   kinds[rid]='margin'
  elif kinds.get(rid)=='signature':
   # Houd TextRegion en TextLine bewust gescheiden.
   # Alleen als de overgrote meerderheid van de regels afsluiting is,
   # blijft de hele TextRegion een afsluitingsregion.
   ns=sum(1 for k in lk if k=='signature')
   if ns < max(2, int(len(lk)*0.70)):
    # Herstel de hoofdclassificatie van een gemengde region.
    st=stats.get(rid,{})
    if st.get('begin'):
     kinds[rid]='begin'
    elif st.get('long_ratio',0) >= .50:
     kinds[rid]='text'
    else:
     kinds[rid]='other'
 corr={x['region_id']:x['kind'] for x in c.execute('select * from corrections where page_id=?',(pid,))};kinds.update(corr);by={}
 for x in lines:by.setdefault(x['region_id'],[]).append(x)
 regs=[]
 for rid in sorted(by,key=lambda r:order.get(r,999999)):
  rs=by[rid];s=stats.get(rid,{});b=begins.get(rid,{})
  kind=kinds.get(rid,'other')
  # v16: een overtuigende gecombineerde begindetectie promoveert de region naar Begin akte.
  # Correcties van de gebruiker blijven leidend.
  if rid not in corr and b.get('candidate'): kind='begin'
  regs.append({'region_id':rid,'nr':order.get(rid,0),'kind':kind,'corrected':rid in corr,'count':len(rs),'long_pct':round(100*s.get('long',0)),'patterns':s.get('begin',[])+s.get('end',[]),'sample':' '.join(x['text'] for x in rs)[:240],'begin_evidence':b})
 j=find(JPG,p['jpg'],p['scan'],{'.jpg','.jpeg'});d=dict(p);d.update(lines=lines,regions_data=regs,polygons=polys,inventory=meta,image_w=iw,image_h=ih,image_url='/image?name='+(j.name if j else ''));c.close();return d
HTML=Path(__file__).with_name('viewer.html').read_text(encoding='utf-8')
THUMB_DIR=Path(__file__).resolve().parent/'thumb_cache'
THUMB_DIR.mkdir(exist_ok=True)
_thumb_locks={}
_thumb_locks_guard=threading.Lock()

def thumb_bytes(name,maxw=1400):
 p=JPG/Path(unquote(name)).name
 if not p.exists(): return None
 maxw=max(400,min(2200,int(maxw or 1400)))
 # Include source mtime+size in cache key so stale thumbs are not reused.
 st=p.stat()
 key=re.sub(r'[^A-Za-z0-9_.-]+','_',p.stem)+f'_{st.st_size}_{int(st.st_mtime)}_{maxw}.jpg'
 tp=THUMB_DIR/key
 if tp.exists(): return tp.read_bytes()
 with _thumb_locks_guard:
  lock=_thumb_locks.setdefault(str(tp),threading.Lock())
 with lock:
  if tp.exists(): return tp.read_bytes()
  with Image.open(p) as im:
   im=im.convert('RGB')
   if im.width>maxw:
    nh=max(1,round(im.height*maxw/im.width))
    im.thumbnail((maxw,nh),Image.Resampling.LANCZOS)
   buf=io.BytesIO()
   im.save(buf,'JPEG',quality=78,optimize=True)
   data=buf.getvalue()
   tmp=tp.with_suffix('.tmp')
   tmp.write_bytes(data);tmp.replace(tp)
   return data


CURRENT_LANGUAGE_RULES='regels v29.166'
AI_ANALYSIS_LOCK=threading.RLock()
AI_ANALYSIS_JOB={'running':False,'stop_requested':False,'done':0,'total':0,'errors':0,'current':'','message':'','workers':6,'last_errors':[],'scope':'all','maritime_only':True,'active':[],'timeout_seconds':180}

def _ai_initials(name):
 parts=[x for x in re.findall(r"[A-Za-zÀ-ÿ]+",str(name or '')) if x.lower() not in {'de','den','der','van','von','du','des','la','le','ten','ter'}]
 return '.'.join(x[0].upper() for x in parts if x)+('.' if parts else '')

def _ai_json_content(raw):
 t=str(raw or '').strip()
 t=re.sub(r'^```(?:json)?\s*','',t,flags=re.I);t=re.sub(r'```\s*$','',t)
 candidates=[t]
 m=re.search(r'\{.*\}',t,re.S)
 if m and m.group(0)!=t:candidates.append(m.group(0))
 for candidate in candidates:
  candidate=candidate.strip()
  if not candidate:continue
  repairs=[candidate,re.sub(r',\s*([}\]])',r'\1',candidate)]
  for x in repairs:
   try:
    z=json.loads(x)
    if isinstance(z,dict):return z
   except Exception:pass
 return {}

def _ai_repair_json(raw,key,model,deadline=None):
 repair_prompt=('Zet onderstaande AI-uitvoer om naar syntactisch geldige JSON.\n'
                'Verander geen inhoud, namen, waarden of betekenis. Voeg niets toe en verwijder niets behalve opmaakfouten.\n'
                'Geef uitsluitend het herstelde JSON-object terug.\n\nAI-UITVOER:\n'+str(raw or '')[:30000])
 payload={'model':model,'messages':[{'role':'system','content':'Je bent een JSON-reparateur. Antwoord uitsluitend met één geldig JSON-object.'},{'role':'user','content':repair_prompt}],'temperature':0.0,'max_tokens':1600,'stream':False,'thinking':{'type':'disabled'},'response_format':{'type':'json_object'}}
 req=urllib.request.Request('https://api.deepseek.com/chat/completions',data=json.dumps(payload,ensure_ascii=False).encode(),headers={'Content-Type':'application/json','Accept':'application/json','Authorization':'Bearer '+key},method='POST')
 timeout=max(5,min(60,(deadline-time.monotonic()) if deadline else 60))
 with urllib.request.urlopen(req,timeout=timeout) as r:data=json.loads(r.read().decode())
 out=_ai_json_content(_deepseek_content(data))
 if not out:raise RuntimeError('AI JSON-herstel gaf opnieuw geen geldige JSON terug.')
 return out,data

def deepseek_connection_test(mode='basic',model=None):
 key=deepseek_key()
 if not key: raise RuntimeError('Geen AI API-sleutel beschikbaar.')
 model=model or deepseek_selected_model()
 mode='json' if mode=='json' else 'basic'
 if mode=='json':
  payload={'model':model,'messages':[{'role':'user','content':'Antwoord uitsluitend met dit JSON-object: {"ok":true}'}],'max_tokens':32,'stream':False,'thinking':{'type':'disabled'},'response_format':{'type':'json_object'}}
 else:
  payload={'model':model,'messages':[{'role':'user','content':'Antwoord uitsluitend met: OK'}],'max_tokens':16,'stream':False}
 req=urllib.request.Request('https://api.deepseek.com/chat/completions',data=json.dumps(payload,ensure_ascii=False).encode('utf-8'),headers={'Content-Type':'application/json','Accept':'application/json','Authorization':'Bearer '+key},method='POST')
 started=time.monotonic()
 try:
  with urllib.request.urlopen(req,timeout=30) as r:
   status=getattr(r,'status',None);raw=r.read(256*1024)
  data=json.loads(raw.decode('utf-8'))
  return {'ok':True,'mode':mode,'model_requested':model,'model_received':data.get('model'),'http_status':status,'elapsed_sec':round(time.monotonic()-started,2),'bytes':len(raw)}
 except Exception as e:
  return {'ok':False,'mode':mode,'model_requested':model,'elapsed_sec':round(time.monotonic()-started,2),'error':type(e).__name__+': '+str(e)}

def deepseek_analyze_deed(text,timeout_seconds=180):
 deadline=time.monotonic()+max(30,int(timeout_seconds or 180))
 key=deepseek_key()
 if not key:raise RuntimeError('Geen AI API-sleutel beschikbaar.')
 legal='bevrachting, assurantie, bodemerij, verklaring, procuratie, koop/verkoop, testament, inventaris, wissel, protest, overeenkomst, anders'
 prompt=f'''Analyseer deze historische akte nauwkeurig. Gebruik uitsluitend informatie die door de tekst wordt ondersteund.
Geef UITSLUITEND één geldig JSON-object. Gebruik dubbele aanhalingstekens voor JSON-sleutels en tekstwaarden. Geen markdown en geen toelichting buiten JSON.
Voor Personen moet ieder persoon een apart object zijn met: naam, initialen, rol, moderne_naam, moderne_initialen, moderne_rol.
- naam: letterlijke historische schrijfwijze uit de transcriptie.
- initialen: initialen passend bij die historische naam.
- rol: rol/functie in deze akte.
- moderne_naam: moderne/leesbare naamvorm; verander identiteit niet en verzin niets.
- moderne_initialen: bepaal expliciet initialen uit moderne_naam.
- moderne_rol: moderne formulering van de rol.
Als een moderne naam niet verantwoord kan worden bepaald, neem de oorspronkelijke naam over.
Voor Locaties moet iedere genoemde locatie een apart object zijn met: {{"naam":"letterlijke historische schrijfwijze uit de transcriptie","moderne_naam":"moderne/genormaliseerde plaatsnaam"}}.
- naam moet LETTERLIJK de vorm uit de transcriptie volgen, inclusief historische spelling; normaliseer deze niet in naam.
- moderne_naam bevat alleen een verantwoorde moderne spelling/naam van dezelfde locatie. Als dat niet verantwoord is, neem naam over.
Voor Goederen moet ieder genoemd goed of goederenbegrip een apart object zijn met: {{"naam":"letterlijke historische omschrijving uit de transcriptie","moderne_naam":"moderne/genormaliseerde omschrijving"}}.
- naam blijft zo letterlijk mogelijk de historische tekstvorm; moderne_naam mag diezelfde betekenis leesbaar moderniseren zonder nieuwe feiten toe te voegen.
Voor Schepen moet ieder genoemd schip een apart object zijn: {{"scheepsnaam":"letterlijke naam uit de transcriptie","moderne_scheepsnaam":"moderne/genormaliseerde schrijfwijze"}}.
- scheepsnaam blijft exact de historische naamvorm uit de transcriptie.
- moderne_scheepsnaam is alleen een verantwoorde modernisering/normalisering van diezelfde scheepsnaam; verander de identiteit niet en verzin niets. Als modernisering niet verantwoord is, neem scheepsnaam over.
Voor Schippers moet iedere schipper een apart object zijn met: naam, initialen, moderne_naam, moderne_initialen, scheepsnaam.
- naam is de letterlijke historische schrijfwijze; initialen horen bij die naam.
- moderne_naam is alleen een verantwoorde leesbare naamvorm; moderne_initialen worden daar expliciet uit bepaald.
- scheepsnaam bevat alleen het schip waaraan deze schipper volgens de akte gekoppeld kan worden; anders leeg.
Maak daarnaast in het veld Moderne Nederlandse hertaling een volledige, goed leesbare moderne Nederlandse hertaling van de hele akte. Behoud alle feiten, namen, bedragen, data en onzekerheden uit de bron; voeg geen externe informatie toe.
Velden: Moderne Nederlandse hertaling, Samenvatting, Datum, Type Akte, Personen, Goederen, Locaties, Schepen, Schippers, Reisroute, Scheepsincident, Type Schip, Afmetingen, Lasten, Incident Locatie, Scheepswerf of Scheepsbouw, Analyse Status.
Mogelijke aktetypen: {legal}.

AKTE:
{text[:12000]}'''
 requested_model=deepseek_selected_model()
 model=requested_model
 payload={'model':model,'messages':[{'role':'system','content':'Je bent een nauwkeurige archivaris voor vroegmoderne Nederlandse notariële bronnen. Antwoord uitsluitend in geldige JSON.'},{'role':'user','content':prompt}],'temperature':0.0,'max_tokens':5000,'stream':False,'thinking':{'type':'disabled'},'response_format':{'type':'json_object'}}
 last=None
 for attempt in range(3):
  try:
   req=urllib.request.Request('https://api.deepseek.com/chat/completions',data=json.dumps(payload,ensure_ascii=False).encode(),headers={'Content-Type':'application/json','Accept':'application/json','Authorization':'Bearer '+key},method='POST')
   remaining=deadline-time.monotonic()
   if remaining<=0:raise TimeoutError('AI-analyse timeout')
   with urllib.request.urlopen(req,timeout=max(5,min(60,remaining))) as r:data=json.loads(r.read().decode())
   raw=_deepseek_content(data)
   out=_ai_json_content(raw)
   if out:return out,('gevraagd '+requested_model+' → gebruikt '+model+' → ontvangen '+str(data.get('model','?')))
   try:
    if deadline-time.monotonic()<8:raise TimeoutError('onvoldoende tijd voor JSON-herstel')
    out,repaired_data=_ai_repair_json(raw,key,model,deadline)
    return out,('gevraagd '+requested_model+' → gebruikt '+model+' → ontvangen '+str(data.get('model','?'))+' · JSON automatisch hersteld')
   except Exception as repair_error:
    last=RuntimeError('AI gaf geen geldige JSON terug; automatische JSON-reparatie mislukte: '+str(repair_error))
  except Exception as e:
   last=e
   # Flash kan incidenteel HTTP 200 geven maar geen body leveren. Val dan één keer automatisch terug op Pro.
   if model=='deepseek-flash' and isinstance(e,(TimeoutError,OSError)):
    model='deepseek-v4-pro';payload['model']=model
  if time.monotonic()>=deadline:raise TimeoutError('AI-analyse timeout')
  if attempt<2:time.sleep(min(2**(attempt+1)+random.random(),max(0,deadline-time.monotonic())))
 raise RuntimeError(str(last))

LM_ANALYSIS_LOCK=threading.RLock()
LM_ANALYSIS_JOB={'running':False,'stop_requested':False,'done':0,'total':0,'errors':0,'lm_errors':0,'db_errors':0,'db_retries':0,'saved':0,'repaired':0,'retried':0,'current':'','message':'','workers':1,'last_errors':[],'scope':'all','active':[],'timeout_seconds':300,'chunk_size':1500,'started_monotonic':0.0,'completion_times':[],'timing_count':0,'timing_prepare_sec':0.0,'timing_lm_sec':0.0,'timing_db_queue_sec':0.0,'timing_db_write_sec':0.0,'lm_requests':0,'lm_request_sec':0.0,'lm_full_deeds':0,'lm_fallback_deeds':0,'lm_fallback_requests':0,'lm_main_requests':0,'lm_json_repair_requests':0,'lm_extra_requests':0}

def lmstudio_base_url():
 c=con();r=c.execute("select value from project_meta where key='lmstudio_base_url'").fetchone();c.close();return (r[0] if r and r[0] else 'http://127.0.0.1:1234/v1').rstrip('/')
def lmstudio_model():
 c=con();r=c.execute("select value from project_meta where key='lmstudio_model'").fetchone();c.close();return (r[0] if r else '') or ''
def lmstudio_chunk_size():
 c=con();r=c.execute("select value from project_meta where key='lmstudio_chunk_size'").fetchone();c.close()
 try:return max(250,min(12000,int((r[0] if r else '') or 1500)))
 except Exception:return 1500
def lmstudio_models():
 req=urllib.request.Request(lmstudio_base_url()+'/models',headers={'Accept':'application/json'})
 with urllib.request.urlopen(req,timeout=10) as r:data=json.loads(r.read().decode())
 return [str(x.get('id') or '') for x in data.get('data',[]) if x.get('id')]
def lmstudio_connection_test():
 started=time.monotonic()
 try:
  models=lmstudio_models(); model=lmstudio_model() or (models[0] if models else '')
  if not model:raise RuntimeError('Geen model gevonden in LM Studio.')
  payload={'model':model,'messages':[{'role':'user','content':'Antwoord uitsluitend met: OK'}],'temperature':0.0,'max_tokens':8,'stream':False}
  req=urllib.request.Request(lmstudio_base_url()+'/chat/completions',data=json.dumps(payload).encode(),headers={'Content-Type':'application/json','Accept':'application/json'},method='POST')
  with urllib.request.urlopen(req,timeout=60) as r:data=json.loads(r.read().decode())
  answer=((data.get('choices') or [{}])[0].get('message') or {}).get('content','').strip()
  return {'ok':True,'base_url':lmstudio_base_url(),'models':models,'model_tested':str(data.get('model') or model),'answer':answer,'elapsed_sec':round(time.monotonic()-started,2)}
 except Exception as e:return {'ok':False,'base_url':lmstudio_base_url(),'error':type(e).__name__+': '+str(e),'elapsed_sec':round(time.monotonic()-started,2)}


def _lm_context_overflow(exc):
 # Herken context-overflow ongeacht HTTP-status of geneste/ge-escapete LM Studio-response.
 parts=[str(exc)]
 for attr in ('detail','body','response','reason','message','args'):
  try:
   v=getattr(exc,attr,None)
   if v is not None: parts.append(str(v))
  except Exception: pass
 msg=' '.join(parts).lower().replace('\\"','"').replace('\\n',' ')
 markers=('context size','context length','context window','context limit','maximum context','max context','too many tokens')
 return (any(m in msg for m in markers) and any(x in msg for x in ('exceed','too long','maximum','limit','tokens'))) or 'context size has been exceeded' in msg

def _lm_log_bad_json(raw,context='chunk'):
 # v29.264: bewaar ruwe modeluitvoer van mislukte JSON lokaal voor diagnose.
 try:
  logdir=ROOT/'logs';logdir.mkdir(exist_ok=True)
  with (logdir/'lmstudio_json_errors.log').open('a',encoding='utf-8') as f:
   f.write('\n--- '+datetime.datetime.now().isoformat(timespec='seconds')+' '+str(context)+' ---\n')
   f.write(str(raw or '')[:20000]+'\n')
 except Exception:pass

def _lm_repair_json_chunk(raw,model,post,max_tokens=900):
 """Repareer een chunk-response; retourneert (object, repaired, retried)."""
 if not str(raw or '').strip():return None,False,False
 rp=('Zet onderstaande modeluitvoer om naar precies één syntactisch geldig JSON-object. '
     'Behoud uitsluitend de aanwezige feiten en waarden; voeg niets toe. Verwijder markdown/codeblokken en tekst buiten JSON. '
     'Sluit ontbrekende quotes, arrays en objecten. Antwoord ALLEEN met JSON.\nUITVOER:\n'+str(raw)[:12000])
 body={'model':model,'messages':[{'role':'system','content':'JSON-reparateur. Alleen geldig JSON.'},{'role':'user','content':rp}],
       'temperature':0.0,'max_tokens':max_tokens,'stream':False}
 try:
  rd=post(body)
 except RuntimeError:
  raise
 rr=((rd.get('choices') or [{}])[0].get('message') or {}).get('content','')
 obj=_ai_json_content(rr)
 if obj:return obj,True,False
 return None,False,False

def _lm_chunked_analyze(text,model,timeout_seconds=300,chunk_size=None):
 # v29.270: fallback is exact ingestelde tekengrootte; geen volledige akte/eerdere chunks meesturen.
 chunk_size=max(500,min(12000,int(chunk_size or lmstudio_chunk_size())))
 initial=[str(text or '')[i:i+chunk_size] for i in range(0,len(str(text or '')),chunk_size)] or ['']
 stats={'repaired':0,'retried':0,'requests':0,'request_sec':0.0,'main_requests':0,'json_repair_requests':0,'extra_requests':0}
 def post(body,kind='main'):
  _t=time.monotonic();stats['requests']+=1
  if kind=='repair':stats['json_repair_requests']+=1
  elif kind=='extra':stats['extra_requests']+=1
  else:stats['main_requests']+=1
  req=urllib.request.Request(lmstudio_base_url()+'/chat/completions',data=json.dumps(body,ensure_ascii=False).encode(),headers={'Content-Type':'application/json','Accept':'application/json'},method='POST')
  try:
   with urllib.request.urlopen(req,timeout=max(30,int(timeout_seconds or 300))) as r:
    data=json.loads(r.read().decode());stats['request_sec']+=time.monotonic()-_t;return data
  except urllib.error.HTTPError as e:
   stats['request_sec']+=time.monotonic()-_t
   try:detail=e.read().decode('utf-8','replace').strip()
   except Exception:detail=''
   err=RuntimeError(f'LM Studio HTTP {e.code}: {detail or e.reason}');err.http_code=e.code;err.detail=detail;raise err
 instruction=('Analyseer ALLEEN dit tekstdeel. Compact JSON: '
  '{"Samenvatting":"1 korte zin","Datum":"indien duidelijk","Type Akte":"indien duidelijk",'
  '"Personen":[{"naam":"","rol":"","beroep":""}],"Locaties":[{"naam":"","moderne_naam":""}]}. '
  'Verzin niets. Geen markdown. TEKSTDEEL:\n')
 def piece(ch):
  # Belangrijk: de request bevat uitsluitend compacte instructie + deze ene chunk.
  body={'model':model,'messages':[{'role':'user','content':instruction+ch}], 'temperature':0.0,'max_tokens':300,'stream':False}
  try:
   try:data=post(body)
   except RuntimeError as e:
    if _lm_context_overflow(e):
     raise RuntimeError(f'Fallback-request met exact {len(ch)} tekens aktetekst past niet in de beschikbare LM Studio-context. Verhoog Context Length of verlaag Max Concurrent in LM Studio; de software verkleint de ingestelde chunk niet verder.')
    raise
   raw=((data.get('choices') or [{}])[0].get('message') or {}).get('content','');obj=_ai_json_content(raw)
   if not obj:
    txt=str(raw or '').strip().replace('```json','').replace('```','').strip();aa=txt.find('{');bb=txt.rfind('}')
    if aa>=0 and bb>=aa:
     for cand in (txt[aa:bb+1],re.sub(r',\s*([}\]])',r'\1',txt[aa:bb+1])):
      try:
       v=json.loads(cand)
       if isinstance(v,dict):obj=v;stats['repaired']+=1;break
      except Exception:pass
   if not obj:
    obj,rep,_=_lm_repair_json_chunk(raw,model,lambda b:post(b,'repair'),350)
    if obj and rep:stats['repaired']+=1
   if not obj:
    _lm_log_bad_json(raw,f'v29.272-fallback chars={len(ch)}')
    raise RuntimeError('LM Studio gaf voor een tekstdeel geen geldige JSON terug.')
   return obj
  except RuntimeError as e:
   if _lm_context_overflow(e):
    raise RuntimeError(f'Fallback-request met exact {len(ch)} tekens aktetekst past niet in de beschikbare LM Studio-context. Verhoog Context Length of verlaag Max Concurrent in LM Studio; de software verkleint de ingestelde chunk niet verder.')
   raise
 results=[piece(ch) for ch in initial]
 def arr(o,k):return o.get(k,[]) if isinstance(o.get(k,[]),list) else []
 def dedup(items):
  out=[];seen=set()
  for x in items:
   if isinstance(x,dict):key=str(x.get('naam') or x.get('moderne_naam') or '').strip().casefold() or json.dumps(x,ensure_ascii=False,sort_keys=True).casefold()
   else:key=str(x).casefold()
   if key not in seen:seen.add(key);out.append(x)
  return out
 people=dedup([x for o in results for x in arr(o,'Personen')]);locs=dedup([x for o in results for x in arr(o,'Locaties')])
 summaries=[]
 for o in results:
  v=str(o.get('Samenvatting') or '').strip()
  if v and v.casefold() not in [x.casefold() for x in summaries]:summaries.append(v)
 types=[str(o.get('Type Akte') or '').strip() for o in results if str(o.get('Type Akte') or '').strip()]
 dates=[str(o.get('Datum') or '').strip() for o in results if str(o.get('Datum') or '').strip()]
 merged={'Samenvatting':' '.join(summaries[:3]),'Datum':dates[0] if dates else '','Type Akte':types[0] if types else 'anders','Personen':people,'Locaties':locs,
  'Bedrijven en Organisaties':[],'Kunstvoorwerpen':[],'Boedel en Testament':[],'Goederen':[],'Schepen':[],'Schippers':[],'Reisroute':[],'Scheepsincident':[],'Type Schip':[],'Afmetingen':[],'Lasten':[],'Incident Locatie':[],'Scheepswerf of Scheepsbouw':[],
  'Analyse Status':f'LM Studio snelle basisanalyse zonder hertaling; fallback in {len(results)} tekstdelen van maximaal {chunk_size} tekens.','_lm_chunked':True,'_lm_chunks':len(results)}
 return merged,model,bool(stats['repaired']),bool(stats['retried']),{'fallback':True,'requests':stats['requests'],'request_sec':stats['request_sec'],'chunks':len(results),'main_requests':stats['main_requests'],'json_repair_requests':stats['json_repair_requests'],'extra_requests':stats['extra_requests']}

def lmstudio_analyze_deed(text,timeout_seconds=300):
 callstats={'requests':0,'request_sec':0.0,'main_requests':0,'json_repair_requests':0,'extra_requests':0}
 model=lmstudio_model()
 if not model:
  models=lmstudio_models()
  if not models:raise RuntimeError('LM Studio is bereikbaar, maar er is geen geladen model gevonden.')
  model=models[0]
 # v29.264: minimale bulkprompt. Hertaling is bewust verwijderd voor veel hogere snelheid.
 prompt=('Analyseer deze vroegmoderne notariële akte. Geef uitsluitend compact geldig JSON met: '
  '"Samenvatting", "Datum", "Type Akte", "Personen", "Locaties". '
  'Samenvatting maximaal 3 korte zinnen. Type Akte zo specifiek mogelijk. '
  'Personen=[{"naam":"historische naam","rol":"rol in akte","beroep":"alleen indien expliciet"}]. '
  'Locaties=[{"naam":"historische naam","moderne_naam":"voorzichtige normalisering"}]. '
  'Geen hertaling, geen uitleg, verzin niets.\nAKTE:\n'+str(text or ''))
 payload={'model':model,'messages':[{'role':'system','content':'Alleen compact geldig JSON.'},{'role':'user','content':prompt}], 'temperature':0.0,'max_tokens':600,'stream':False}
 def post(body,kind='main'):
  _t=time.monotonic();callstats['requests']+=1
  if kind=='repair':callstats['json_repair_requests']+=1
  elif kind=='extra':callstats['extra_requests']+=1
  else:callstats['main_requests']+=1
  req=urllib.request.Request(lmstudio_base_url()+'/chat/completions',data=json.dumps(body,ensure_ascii=False).encode(),headers={'Content-Type':'application/json','Accept':'application/json'},method='POST')
  try:
   with urllib.request.urlopen(req,timeout=max(30,int(timeout_seconds or 300))) as r:
    data=json.loads(r.read().decode());callstats['request_sec']+=time.monotonic()-_t;return data
  except urllib.error.HTTPError as e:
   callstats['request_sec']+=time.monotonic()-_t
   try:detail=e.read().decode('utf-8','replace').strip()
   except Exception:detail=''
   err=RuntimeError(f'LM Studio HTTP {e.code}: {detail or e.reason}');err.http_code=e.code;err.detail=detail;raise err
 try:
  try:data=post(payload)
  except RuntimeError as e:
   if _lm_context_overflow(e):
    rr=list(_lm_chunked_analyze(text,model,timeout_seconds,lmstudio_chunk_size()));rr[4]['requests']+=callstats['requests'];rr[4]['request_sec']+=callstats['request_sec'];rr[4]['main_requests']+=callstats['main_requests'];rr[4]['json_repair_requests']+=callstats['json_repair_requests'];rr[4]['extra_requests']+=callstats['extra_requests'];return tuple(rr)
   raise
  raw=((data.get('choices') or [{}])[0].get('message') or {}).get('content','');out=_ai_json_content(raw)
  if not out:
   txt=str(raw or '').strip().replace('```json','').replace('```','').strip();a=txt.find('{');b=txt.rfind('}')
   if a>=0 and b>=a:
    try:out=json.loads(re.sub(r',\s*([}\]])',r'\1',txt[a:b+1]))
    except Exception:out=None
  if not out:
   out,rep,_=_lm_repair_json_chunk(raw,model,lambda b:post(b,'repair'),700)
   if not out:raise RuntimeError('LM Studio gaf geen geldige JSON terug.')
   repaired=True
  else:repaired=False
  for k in ['Bedrijven en Organisaties','Kunstvoorwerpen','Boedel en Testament','Goederen','Schepen','Schippers','Reisroute','Scheepsincident','Type Schip','Afmetingen','Lasten','Incident Locatie','Scheepswerf of Scheepsbouw']:out.setdefault(k,[])
  out['Analyse Status']='LM Studio snelle basisanalyse zonder hertaling.'
  return out,str(data.get('model') or model),repaired,False,{'fallback':False,'requests':callstats['requests'],'request_sec':callstats['request_sec'],'chunks':0,'main_requests':callstats['main_requests'],'json_repair_requests':callstats['json_repair_requests'],'extra_requests':callstats['extra_requests']}
 except RuntimeError as e:
  if _lm_context_overflow(e):
   rr=list(_lm_chunked_analyze(text,model,timeout_seconds,lmstudio_chunk_size()));rr[4]['requests']+=callstats['requests'];rr[4]['request_sec']+=callstats['request_sec'];rr[4]['main_requests']+=callstats['main_requests'];rr[4]['json_repair_requests']+=callstats['json_repair_requests'];rr[4]['extra_requests']+=callstats['extra_requests'];return tuple(rr)
  raise

def lm_analysis_candidates(scope='all',inventory_id='',selected_items=None,skip_existing=True):
 c=con();where=["upper(trim(coalesce(k.maritiem_analyse,'')))='N'"];args=[]
 if scope=='inventory':where.append('d.inventory_id=?');args.append(str(inventory_id))
 elif scope=='selected':
  pairs=[]
  for x in (selected_items or []):
   try:pairs.append((str(x.get('inventory_id') or ''),deed_no_value(x.get('deed_no'))))
   except Exception:pass
  pairs=[x for x in pairs if x[0]]
  if not pairs:c.close();return []
  where.append('('+' or '.join('(d.inventory_id=? and d.deed_no=?)' for _ in pairs)+')')
  for inv,no in pairs:args.extend([inv,no])
  # expliciete selectie mag ook Y bevatten
  where=[w for w in where if 'maritiem_analyse' not in w]
 if skip_existing:where.append("lower(trim(coalesce(ai.status,''))) not in ('ok','success','succes','successful','done','gereed')")
 ws=' where '+' and '.join(where)
 rows=c.execute('select d.inventory_id,d.deed_no,d.source_text from deeds d left join deed_keyword_analysis k on k.inventory_id=d.inventory_id and k.deed_no=d.deed_no left join deed_ai_analysis ai on ai.inventory_id=d.inventory_id and ai.deed_no=d.deed_no'+ws+' order by d.inventory_id,d.deed_no',args).fetchall();c.close()
 return [(r['inventory_id'],deed_no_value(r['deed_no']),_deed_body(r['source_text'] or '')) for r in rows if str(r['source_text'] or '').strip()]

def _successful_ai_analysis_exists(inv,no):
 c=con()
 try:
  r=c.execute("select status,provider,model from deed_ai_analysis where inventory_id=? and deed_no=?",(inv,no)).fetchone()
  return bool(r and str(r['status'] or '').strip().lower() in ('ok','success','succes','successful','done','gereed'))
 finally:c.close()

def _lm_db_retryable(exc):
 msg=str(exc or '').lower()
 return isinstance(exc,sqlite3.OperationalError) and ('locked' in msg or 'busy' in msg or 'disk i/o' in msg or 'disk io' in msg)

def _lm_save_with_retry(inv,no,result,model,max_attempts=8):
 """Alle LM Studio databasewrites lopen uitsluitend via de writer-thread."""
 last=None
 for attempt in range(max_attempts):
  try:
   save_ai_analysis(inv,no,result,model,'LM Studio')
   return attempt
  except Exception as e:
   last=e
   if not _lm_db_retryable(e) or attempt>=max_attempts-1:raise
   # Korte exponentiele backoff, begrensd zodat de writer blijft doorstromen.
   time.sleep(min(8.0,0.25*(2**attempt))+random.random()*0.15)
 raise last

def _lm_spool_result(inv,no,result,model,error):
 """Laat een geslaagde LM-uitvoer nooit verdwijnen als SQLite langdurig onbeschikbaar blijft."""
 try:
  logdir=ROOT/'logs';logdir.mkdir(exist_ok=True)
  rec={'inventory_id':inv,'deed_no':no,'model':model,'provider':'LM Studio','result':result,
       'database_error':type(error).__name__+': '+str(error),'saved_at':datetime.datetime.now().isoformat(timespec='seconds')}
  with (logdir/'lmstudio_pending_db_writes.jsonl').open('a',encoding='utf-8') as f:
   f.write(json.dumps(rec,ensure_ascii=False)+'\n')
  return True
 except Exception:return False

def lm_analysis_job_run(jobs,workers,protect_existing=True,job_db=None):
 active={};writeq=queue.Queue();producer_done=threading.Event()
 def active_snapshot():
  return [{'inventory_id':a,'deed_no':b,'started_at':t} for (a,b),t in active.items()]
 def mark_complete():
  with LM_ANALYSIS_LOCK:
   LM_ANALYSIS_JOB['done']+=1
   LM_ANALYSIS_JOB['completion_times']=(LM_ANALYSIS_JOB.get('completion_times',[])+[time.monotonic()])[-21:]
 def writer():
  _TASK_CONTEXT.db=str(job_db or DB)
  while not producer_done.is_set() or not writeq.empty():
   try:item=writeq.get(timeout=.25)
   except queue.Empty:continue
   inv,no,result,model,repaired,retried,queued_at=item
   try:
    dbq=max(0.0,time.monotonic()-queued_at);_dbt=time.monotonic()
    retries=_lm_save_with_retry(inv,no,result,model);dbw=time.monotonic()-_dbt
    with LM_ANALYSIS_LOCK:
     LM_ANALYSIS_JOB['saved']+=1;LM_ANALYSIS_JOB['db_retries']+=retries;LM_ANALYSIS_JOB['timing_db_queue_sec']+=dbq;LM_ANALYSIS_JOB['timing_db_write_sec']+=dbw
     if repaired:LM_ANALYSIS_JOB['repaired']+=1
     if retried:LM_ANALYSIS_JOB['retried']+=1
   except Exception as e:
    spooled=_lm_spool_result(inv,no,result,model,e)
    with LM_ANALYSIS_LOCK:
     LM_ANALYSIS_JOB['db_errors']+=1;LM_ANALYSIS_JOB['errors']+=1
     suffix='; LM-resultaat bewaard in logs/lmstudio_pending_db_writes.jsonl' if spooled else '; bewaren van LM-resultaat is ook mislukt'
     LM_ANALYSIS_JOB['last_errors']=(LM_ANALYSIS_JOB['last_errors']+[f'{inv} akte {no}: databasefout: {type(e).__name__}: {e}{suffix}'])[-8:]
   finally:
    writeq.task_done();mark_complete()
 wt=threading.Thread(target=writer,name='LMStudioDBWriter',daemon=True);wt.start()
 def one(job):
  _TASK_CONTEXT.db=str(job_db or DB)
  inv,no,text=job;_prep=time.monotonic()
  # Tweede veiligheidscontrole vlak voor de LM Studio-aanroep.
  if protect_existing and _successful_ai_analysis_exists(inv,no):
   with LM_ANALYSIS_LOCK:
    LM_ANALYSIS_JOB['message']=f'{inv} · akte {no} overgeslagen: succesvolle AI-analyse is beschermd.'
   mark_complete();return
  with LM_ANALYSIS_LOCK:
   if LM_ANALYSIS_JOB['stop_requested']:return
   active[(inv,no)]=time.monotonic();LM_ANALYSIS_JOB['active']=active_snapshot();LM_ANALYSIS_JOB['current']=f'{inv} akte {no}';LM_ANALYSIS_JOB['message']=f'Bezig met {inv} · akte {no} — LM Studio (hele akte; fallback {lmstudio_chunk_size()} tekens; databasewrites via 1 writer)'
  try:
   # Workers doen uitsluitend LM Studio-werk; nooit een databasewrite.
   prep_sec=time.monotonic()-_prep;_lmt=time.monotonic()
   result,model,repaired,retried,lmstats=lmstudio_analyze_deed(text,300);lm_sec=time.monotonic()-_lmt
   with LM_ANALYSIS_LOCK:
    LM_ANALYSIS_JOB['timing_count']+=1;LM_ANALYSIS_JOB['timing_prepare_sec']+=prep_sec;LM_ANALYSIS_JOB['timing_lm_sec']+=lm_sec;LM_ANALYSIS_JOB['lm_requests']+=int(lmstats.get('requests',0));LM_ANALYSIS_JOB['lm_request_sec']+=float(lmstats.get('request_sec',0));LM_ANALYSIS_JOB['lm_fallback_deeds']+=1 if lmstats.get('fallback') else 0;LM_ANALYSIS_JOB['lm_full_deeds']+=0 if lmstats.get('fallback') else 1;LM_ANALYSIS_JOB['lm_fallback_requests']+=int(lmstats.get('requests',0))-1 if lmstats.get('fallback') else 0;LM_ANALYSIS_JOB['lm_main_requests']+=int(lmstats.get('main_requests',0));LM_ANALYSIS_JOB['lm_json_repair_requests']+=int(lmstats.get('json_repair_requests',0));LM_ANALYSIS_JOB['lm_extra_requests']+=int(lmstats.get('extra_requests',0))
   writeq.put((inv,no,result,model,repaired,retried,time.monotonic()))
  except Exception as e:
   with LM_ANALYSIS_LOCK:
    LM_ANALYSIS_JOB['lm_errors']+=1;LM_ANALYSIS_JOB['errors']+=1;LM_ANALYSIS_JOB['last_errors']=(LM_ANALYSIS_JOB['last_errors']+[f'{inv} akte {no}: LM Studio-fout: {type(e).__name__}: {e}'])[-8:]
   mark_complete()
  finally:
   with LM_ANALYSIS_LOCK:
    active.pop((inv,no),None);LM_ANALYSIS_JOB['active']=active_snapshot()
 try:
  if workers == 1:
   for j in jobs:
    with LM_ANALYSIS_LOCK:
     if LM_ANALYSIS_JOB['stop_requested']:break
    one(j)
  else:
   with ThreadPoolExecutor(max_workers=workers) as ex:
    futures=[ex.submit(one,j) for j in jobs]
    for f in as_completed(futures):
     try:f.result()
     except Exception as e:
      with LM_ANALYSIS_LOCK:
       LM_ANALYSIS_JOB['lm_errors']+=1;LM_ANALYSIS_JOB['errors']+=1;LM_ANALYSIS_JOB['last_errors']=(LM_ANALYSIS_JOB['last_errors']+[f'Workerfout: {type(e).__name__}: {e}'])[-8:]
     with LM_ANALYSIS_LOCK:
      if LM_ANALYSIS_JOB['stop_requested']:
       for x in futures:x.cancel()
       break
 except Exception as e:
  with LM_ANALYSIS_LOCK:
   LM_ANALYSIS_JOB['lm_errors']+=1;LM_ANALYSIS_JOB['errors']+=1;LM_ANALYSIS_JOB['last_errors']=(LM_ANALYSIS_JOB['last_errors']+[f'Analyseproces: {type(e).__name__}: {e}'])[-8:]
 finally:
  producer_done.set();writeq.join();wt.join(timeout=2)
  with LM_ANALYSIS_LOCK:
   LM_ANALYSIS_JOB['running']=False;LM_ANALYSIS_JOB['active']=[]
   LM_ANALYSIS_JOB['message']=('Lokale analyse voltooid · '+str(LM_ANALYSIS_JOB.get('saved',0))+' opgeslagen · '+str(LM_ANALYSIS_JOB.get('lm_errors',0))+' LM Studio-fouten · '+str(LM_ANALYSIS_JOB.get('db_errors',0))+' databasefouten') if not LM_ANALYSIS_JOB['stop_requested'] else 'Lokale analyse gestopt'

def deepseek_assess_wrak(text,timeout_seconds=45):
 key=deepseek_key()
 if not key:raise RuntimeError('Geen AI API-sleutel beschikbaar.')
 model=deepseek_selected_model()
 prompt='''Beoordeel uitsluitend of deze historische akte over een DAADWERKELIJK GEBEURD scheepsongeval gaat.
Geef uitsluitend JSON met precies deze twee velden: {"ai_wrak":"Y|N|?","ai_wrak_toelichting":"korte feitelijke reden"}.
Y = uit de akte blijkt dat een concreet schip werkelijk is vergaan, gezonken, gestrand, schipbreuk heeft geleden, vermist/verloren is of daadwerkelijk averij door een ongeval heeft opgelopen.
N = geen daadwerkelijk gebeurd scheepsongeval wordt gemeld.
? = de tekst is onvoldoende duidelijk.
ZEER BELANGRIJK: bevrachtingscontracten, assurantiepolissen, bodemerijakten en andere overeenkomsten noemen vergaan, stranden, averij, verlies en zeegevaren vaak alleen als contractuele clausule, risico of hypothetische mogelijkheid. Dat is ALTIJD N, tenzij dezelfde akte ondubbelzinnig zegt dat het ongeval werkelijk heeft plaatsgevonden.
Gebruik uitsluitend de akte; voeg geen externe kennis toe.

AKTE:
'''+text[:12000]
 payload={'model':model,'messages':[{'role':'system','content':'Je beoordeelt één vraag over een historische akte en antwoordt uitsluitend met geldig JSON.'},{'role':'user','content':prompt}],'temperature':0.0,'max_tokens':350,'stream':False,'thinking':{'type':'disabled'},'response_format':{'type':'json_object'}}
 req=urllib.request.Request('https://api.deepseek.com/chat/completions',data=json.dumps(payload,ensure_ascii=False).encode(),headers={'Content-Type':'application/json','Accept':'application/json','Authorization':'Bearer '+key},method='POST')
 try:
  with urllib.request.urlopen(req,timeout=max(10,int(timeout_seconds or 45))) as r:data=json.loads(r.read().decode())
 except (TimeoutError,OSError):
  if model!='deepseek-flash':raise
  model='deepseek-v4-pro';payload['model']=model
  req=urllib.request.Request('https://api.deepseek.com/chat/completions',data=json.dumps(payload,ensure_ascii=False).encode(),headers={'Content-Type':'application/json','Accept':'application/json','Authorization':'Bearer '+key},method='POST')
  with urllib.request.urlopen(req,timeout=max(10,int(timeout_seconds or 45))) as r:data=json.loads(r.read().decode())
 out=_ai_json_content(_deepseek_content(data))
 if not out:raise RuntimeError('AI-wrakbeoordeling gaf geen geldige JSON terug.')
 raw=str(out.get('ai_wrak') or out.get('AI Wrak') or '').strip().casefold()
 if raw in ('y','ja','yes','true','1'): verdict='Y'
 elif raw in ('n','nee','no','false','0'): verdict='N'
 else: verdict='?'
 reason=str(out.get('ai_wrak_toelichting') or out.get('AI Wrak Toelichting') or '').strip()
 return verdict,reason

def save_ai_wrak(inv,no,verdict,reason):
 c=con()
 c.execute('update deed_ai_analysis set ai_wrak=?,ai_wrak_toelichting=? where inventory_id=? and deed_no=?',(verdict,reason,inv,no))
 c.commit();c.close()

def ai_analysis_candidates(scope='all',inventory_id='',deed_no=None,maritime_only=True,selected_items=None,skip_existing=False):
 c=con();where=[];args=[]
 if scope=='inventory':where.append('d.inventory_id=?');args.append(str(inventory_id))
 elif scope=='selected':
  pairs=[]
  for x in (selected_items or []):
   try:pairs.append((str(x.get('inventory_id') or ''),deed_no_value(x.get('deed_no'))))
   except Exception:continue
  pairs=[x for x in pairs if x[0]]
  if not pairs:c.close();return []
  where.append('('+' or '.join('(d.inventory_id=? and d.deed_no=?)' for _ in pairs)+')')
  for inv,no in pairs:args.extend([inv,no])
  maritime_only=False  # een expliciete handmatige selectie is altijd leidend
 elif scope=='deed':where.extend(['d.inventory_id=?','d.deed_no=?']);args.extend([str(inventory_id),deed_no_value(deed_no)])
 if maritime_only:where.append("upper(trim(coalesce(k.maritiem_analyse,'')))='Y'")
 if skip_existing:where.append("lower(trim(coalesce(ai.status,''))) not in ('ok','success','succes','successful','done','gereed')")
 ws=(' where '+' and '.join(where)) if where else ''
 rows=c.execute('select d.inventory_id,d.deed_no,d.source_text from deeds d left join deed_keyword_analysis k on k.inventory_id=d.inventory_id and k.deed_no=d.deed_no left join deed_ai_analysis ai on ai.inventory_id=d.inventory_id and ai.deed_no=d.deed_no'+ws+' order by d.inventory_id,d.deed_no',args).fetchall();c.close()
 return [(r['inventory_id'],deed_no_value(r['deed_no']),_deed_body(r['source_text'] or '')) for r in rows if str(r['source_text'] or '').strip()]

def save_ai_analysis(inv,no,result,model,provider='DeepSeek'):
 def val(*keys):
  for k in keys:
   if k in result and result[k] not in (None,''):return result[k]
  return ''
 def txt(v):return json.dumps(v,ensure_ascii=False) if isinstance(v,(list,dict)) else str(v or '')
 c=con();fields={'modern_nederlands':val('Moderne Nederlandse hertaling','Modern Nederlands','modern_nederlands'),'samenvatting':val('Samenvatting'),'datum':val('Datum'),'type_akte':val('Type Akte'),'goederen':val('Goederen'),'locaties':val('Locaties'),'scheepsnamen':val('Schepen','Scheepsnamen'),'schippers':val('Schippers'),'reisroute':val('Reisroute'),'scheepsincident':val('Scheepsincident'),'type_schip':val('Type Schip'),'afmetingen':val('Afmetingen'),'lasten':val('Lasten'),'incident_locatie':val('Incident Locatie'),'scheepswerf_of_scheepsbouw':val('Scheepswerf of Scheepsbouw'),'analyse_status':val('Analyse Status'),'ai_wrak':val('AI Wrak','ai_wrak'),'ai_wrak_toelichting':val('AI Wrak Toelichting','ai_wrak_toelichting')}
 # Normaliseer het AI-wrakoordeel zodat filters altijd Y/N/? kunnen gebruiken.
 raw_wrak=str(fields.get('ai_wrak') or '').strip().casefold()
 if raw_wrak in ('y','ja','yes','true','1'):fields['ai_wrak']='Y'
 elif raw_wrak in ('n','nee','no','false','0'):fields['ai_wrak']='N'
 elif raw_wrak in ('?','onzeker','unknown','twijfel','uncertain'):fields['ai_wrak']='?'
 else:fields['ai_wrak']='?' if raw_wrak else ''
 cols=','.join(fields);qs=','.join('?' for _ in fields)
 update=','.join(x+'=excluded.'+x for x in fields)
 sql=f"insert into deed_ai_analysis(inventory_id,deed_no,status,analyzed_at,provider,model,prompt_version,raw_json,{cols}) values(?,?,'ok',CURRENT_TIMESTAMP,?,?,'akten-ai-v5-wrakbeoordeling',?,{qs}) on conflict(inventory_id,deed_no) do update set status='ok',analyzed_at=CURRENT_TIMESTAMP,provider=excluded.provider,model=excluded.model,prompt_version=excluded.prompt_version,raw_json=excluded.raw_json,{update}"
 c.execute(sql,[inv,no,provider,model,json.dumps(result,ensure_ascii=False)]+[txt(v) for v in fields.values()]);c.execute('delete from deed_ai_persons where inventory_id=? and deed_no=?',(inv,no))
 persons=val('Personen') or []
 if isinstance(persons,dict):persons=[persons]
 if isinstance(persons,str):persons=[]
 for i,pp in enumerate(persons,1):
  if not isinstance(pp,dict):continue
  naam=str(pp.get('naam') or pp.get('name') or '').strip();ini=str(pp.get('initialen') or pp.get('initials') or '').strip() or _ai_initials(naam);rol=str(pp.get('rol') or pp.get('role') or '').strip();beroep=str(pp.get('beroep') or pp.get('occupation') or '').strip();modern=str(pp.get('moderne_naam') or pp.get('modern_name') or naam).strip();mini=str(pp.get('moderne_initialen') or pp.get('modern_initials') or '').strip() or _ai_initials(modern);mrol=str(pp.get('moderne_rol') or pp.get('modern_role') or rol).strip();mberoep=str(pp.get('moderne_beroep') or pp.get('modern_occupation') or beroep).strip();plaats=str(pp.get('plaats') or pp.get('place') or '').strip();bron=str(pp.get('bronvermelding') or pp.get('source_quote') or '').strip()
  c.execute('insert into deed_ai_persons(inventory_id,deed_no,person_no,naam,initialen,rol,moderne_naam,moderne_initialen,moderne_rol,beroep,moderne_beroep,plaats,bronvermelding) values(?,?,?,?,?,?,?,?,?,?,?,?,?)',(inv,no,i,naam,ini,rol,modern,mini,mrol,beroep,mberoep,plaats,bron))
 c.execute('delete from deed_ai_ships where inventory_id=? and deed_no=?',(inv,no))
 ships=val('Schepen','Scheepsnamen') or []
 if isinstance(ships,dict):ships=[ships]
 if isinstance(ships,str):ships=[{'scheepsnaam':x.strip()} for x in re.split(r'[,;\n]+',ships) if x.strip()]
 ship_index={}
 for i,ss in enumerate(ships,1):
  if isinstance(ss,dict):
   naam=str(ss.get('scheepsnaam') or ss.get('naam') or ss.get('name') or '').strip();modern=str(ss.get('moderne_scheepsnaam') or ss.get('modern_ship_name') or naam).strip()
  else:
   naam=str(ss or '').strip();modern=naam
  if not naam:continue
  c.execute('insert into deed_ai_ships(inventory_id,deed_no,ship_no,scheepsnaam,moderne_scheepsnaam) values(?,?,?,?,?)',(inv,no,i,naam,modern));ship_index[naam.casefold()]=i
 c.execute('delete from deed_ai_skippers where inventory_id=? and deed_no=?',(inv,no))
 skippers=val('Schippers') or []
 if isinstance(skippers,dict):skippers=[skippers]
 if isinstance(skippers,str):skippers=[{'naam':x.strip()} for x in re.split(r'[,;\n]+',skippers) if x.strip()]
 for i,pp in enumerate(skippers,1):
  if not isinstance(pp,dict):continue
  naam=str(pp.get('naam') or pp.get('name') or '').strip();ini=str(pp.get('initialen') or pp.get('initials') or '').strip() or _ai_initials(naam);modern=str(pp.get('moderne_naam') or pp.get('modern_name') or naam).strip();mini=str(pp.get('moderne_initialen') or pp.get('modern_initials') or '').strip() or _ai_initials(modern);ship=str(pp.get('scheepsnaam') or pp.get('ship_name') or '').strip();ship_no=ship_index.get(ship.casefold()) if ship else None
  c.execute('insert into deed_ai_skippers(inventory_id,deed_no,skipper_no,naam,initialen,moderne_naam,moderne_initialen,ship_no,scheepsnaam) values(?,?,?,?,?,?,?,?,?)',(inv,no,i,naam,ini,modern,mini,ship_no,ship))
 c.execute('delete from deed_ai_locations where inventory_id=? and deed_no=?',(inv,no))
 locations=val('Locaties') or []
 if isinstance(locations,dict):locations=[locations]
 if isinstance(locations,str):locations=[{'naam':x.strip()} for x in re.split(r'[,;\n]+',locations) if x.strip()]
 for i,ll in enumerate(locations,1):
  if isinstance(ll,dict):naam=str(ll.get('naam') or ll.get('locatie') or ll.get('name') or '').strip();modern=str(ll.get('moderne_naam') or ll.get('modern_name') or ll.get('moderne_locatie') or naam).strip()
  else:naam=str(ll or '').strip();modern=naam
  if naam:c.execute('insert into deed_ai_locations(inventory_id,deed_no,location_no,naam,moderne_naam) values(?,?,?,?,?)',(inv,no,i,naam,modern or naam))
 c.execute('delete from deed_ai_goods where inventory_id=? and deed_no=?',(inv,no))
 goods=val('Goederen') or []
 if isinstance(goods,dict):goods=[goods]
 if isinstance(goods,str):goods=[{'naam':x.strip()} for x in re.split(r'[,;\n]+',goods) if x.strip()]
 for i,gg in enumerate(goods,1):
  if isinstance(gg,dict):naam=str(gg.get('naam') or gg.get('goed') or gg.get('omschrijving') or gg.get('name') or '').strip();modern=str(gg.get('moderne_naam') or gg.get('modern_name') or gg.get('moderne_omschrijving') or naam).strip()
  else:naam=str(gg or '').strip();modern=naam
  if naam:c.execute('insert into deed_ai_goods(inventory_id,deed_no,goods_no,naam,moderne_naam) values(?,?,?,?,?)',(inv,no,i,naam,modern or naam))
 c.execute('delete from deed_ai_organizations where inventory_id=? and deed_no=?',(inv,no))
 orgs=val('Bedrijven en Organisaties','Bedrijven','Organisaties') or []
 if isinstance(orgs,dict):orgs=[orgs]
 if not isinstance(orgs,list):orgs=[]
 for i,oo in enumerate(orgs,1):
  if not isinstance(oo,dict):continue
  c.execute('insert into deed_ai_organizations(inventory_id,deed_no,organization_no,naam,moderne_naam,type,vestigingsplaats,betrokken_personen,bronvermelding) values(?,?,?,?,?,?,?,?,?)',(inv,no,i,str(oo.get('naam') or '').strip(),str(oo.get('moderne_naam') or oo.get('naam') or '').strip(),str(oo.get('type') or '').strip(),str(oo.get('vestigingsplaats') or '').strip(),txt(oo.get('betrokken_personen') or []),str(oo.get('bronvermelding') or '').strip()))
 c.execute('delete from deed_ai_artworks where inventory_id=? and deed_no=?',(inv,no))
 arts=val('Kunstvoorwerpen') or []
 if isinstance(arts,dict):arts=[arts]
 if not isinstance(arts,list):arts=[]
 for i,aa in enumerate(arts,1):
  if not isinstance(aa,dict):continue
  c.execute('insert into deed_ai_artworks(inventory_id,deed_no,artwork_no,historische_omschrijving,moderne_omschrijving,soort,maker,onderwerp,materiaal_drager,aantal,waarde,valuta,eigenaar,koper,verkoper,bronvermelding) values(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)',(inv,no,i,str(aa.get('historische_omschrijving') or aa.get('omschrijving') or '').strip(),str(aa.get('moderne_omschrijving') or '').strip(),str(aa.get('soort') or '').strip(),str(aa.get('maker') or '').strip(),str(aa.get('onderwerp') or '').strip(),str(aa.get('materiaal_drager') or '').strip(),str(aa.get('aantal') or '').strip(),str(aa.get('waarde') or '').strip(),str(aa.get('valuta') or '').strip(),str(aa.get('eigenaar') or '').strip(),str(aa.get('koper') or '').strip(),str(aa.get('verkoper') or '').strip(),str(aa.get('bronvermelding') or '').strip()))
 c.execute('delete from deed_ai_estate_items where inventory_id=? and deed_no=?',(inv,no))
 items=val('Boedel en Testament','Boedelitems','Testament en Boedel') or []
 if isinstance(items,dict):items=[items]
 if not isinstance(items,list):items=[]
 for i,bb in enumerate(items,1):
  if not isinstance(bb,dict):continue
  c.execute('insert into deed_ai_estate_items(inventory_id,deed_no,item_no,categorie,historische_omschrijving,moderne_omschrijving,aantal,waarde,valuta,toegewezen_aan,relatie,bronvermelding) values(?,?,?,?,?,?,?,?,?,?,?,?)',(inv,no,i,str(bb.get('categorie') or '').strip(),str(bb.get('historische_omschrijving') or bb.get('omschrijving') or '').strip(),str(bb.get('moderne_omschrijving') or '').strip(),str(bb.get('aantal') or '').strip(),str(bb.get('waarde') or '').strip(),str(bb.get('valuta') or '').strip(),str(bb.get('toegewezen_aan') or '').strip(),str(bb.get('relatie') or '').strip(),str(bb.get('bronvermelding') or '').strip()))
 c.commit();c.close()

def ai_analysis_job_run(jobs,workers):
 active={}
 def sync_active():
  now=time.monotonic()
  AI_ANALYSIS_JOB['active']=[{'inventory_id':inv,'deed_no':no,'seconds':int(max(0,now-started))} for (inv,no),started in active.items()]
  AI_ANALYSIS_JOB['current']='; '.join(f'{x[0]} · akte {x[1]}' for x in list(active)[:workers])
 def one(job):
  inv,no,text=job
  with AI_ANALYSIS_LOCK:
   if AI_ANALYSIS_JOB['stop_requested']:return False
   active[(inv,no)]=time.monotonic();sync_active()
  try:
   result,model=deepseek_analyze_deed(text,180);save_ai_analysis(inv,no,result,model)
   try:
    verdict,reason=deepseek_assess_wrak(text,45);save_ai_wrak(inv,no,verdict,reason)
   except Exception:
    pass  # wrakbeoordeling mag de reeds geslaagde hoofdanalyse nooit blokkeren
   return True
  finally:
   with AI_ANALYSIS_LOCK:
    active.pop((inv,no),None);sync_active()
 with ThreadPoolExecutor(max_workers=workers) as ex:
  futures={ex.submit(one,j):j for j in jobs}
  for f in as_completed(futures):
   inv,no,_=futures[f]
   try:f.result()
   except Exception as e:
    msg=f'{inv} · akte {no}: {e}'
    with AI_ANALYSIS_LOCK:AI_ANALYSIS_JOB['errors']+=1;AI_ANALYSIS_JOB['last_errors']=(AI_ANALYSIS_JOB['last_errors']+[msg])[-8:]
   finally:
    with AI_ANALYSIS_LOCK:AI_ANALYSIS_JOB['done']+=1;sync_active()
   with AI_ANALYSIS_LOCK:
    if AI_ANALYSIS_JOB['stop_requested']:
     for pending in futures: pending.cancel()
     break
 with AI_ANALYSIS_LOCK:
  AI_ANALYSIS_JOB['running']=False;AI_ANALYSIS_JOB['current']='';AI_ANALYSIS_JOB['active']=[];AI_ANALYSIS_JOB['message']='AI-analyse voltooid' if not AI_ANALYSIS_JOB['stop_requested'] else 'AI-analyse gestopt'

DEEPSEEK_DEFAULT_MODEL='deepseek-chat'
def build_three_layers(source_text, result):
    original = source_text or ''
    interpreted = str((result or {}).get('interpreted_source') or '').strip()
    translation = str((result or {}).get('translation_nl') or '').strip()
    return {
        'original_htr': original,
        'reconstructed_source': interpreted,
        'translation_nl': translation
    }

def deepseek_content_from_response(data):
    try:
        choices = data.get('choices') or []
        if not choices:
            return ''
        msg = choices[0].get('message') or {}
        content = msg.get('content')
        if isinstance(content, str):
            return content.strip()
        if isinstance(content, list):
            parts=[]
            for item in content:
                if isinstance(item, dict):
                    txt=item.get('text')
                    if txt:
                        parts.append(str(txt))
                elif isinstance(item, str):
                    parts.append(item)
            return ''.join(parts).strip()
        return str(content or '').strip()
    except Exception:
        return ''

def deepseek_selected_model():
 try:
  c=con(); r=c.execute("select value from project_meta where key='deepseek_model'").fetchone(); c.close()
  val=(r[0] if r else '').strip()
 except Exception: val=''
 return val if val in ('deepseek-flash','deepseek-v4-pro') else 'deepseek-v4-pro'

def deepseek_key():
 env=(os.environ.get('DEEPSEEK_API_KEY') or '').strip()
 if env:return env
 try:
  c=con();r=c.execute("select value from project_meta where key='deepseek_key_file'").fetchone();c.close()
  p=(r[0] if r else '').strip()
  if p and Path(p).is_file():
   txt=Path(p).read_text(encoding='utf-8-sig').strip()
   # Accepteer kale sleutel of DEEPSEEK_API_KEY=...
   if '=' in txt and txt.split('=',1)[0].strip().upper()=='DEEPSEEK_API_KEY':txt=txt.split('=',1)[1].strip().strip('"').strip("'")
   return txt.splitlines()[0].strip() if txt else ''
 except:return ''
 return ''
def deepseek_key_file():
 try:
  c=con();r=c.execute("select value from project_meta where key='deepseek_key_file'").fetchone();c.close();return (r[0] if r else '')
 except:return ''

def _deepseek_content(data):
 raw=data.get('choices',[{}])[0].get('message',{}) if isinstance(data,dict) else {}
 content=raw.get('content','') if isinstance(raw,dict) else ''
 if isinstance(content,list):
  parts=[]
  for part in content:
   if isinstance(part,dict) and part.get('type') in ('text','output_text'): parts.append(str(part.get('text') or part.get('content') or ''))
   elif isinstance(part,str): parts.append(part)
  content=''.join(parts)
 return str(content or '').strip()

def deepseek_translate(text,source_language):
 key=deepseek_key()
 if not key:raise RuntimeError('Geen DeepSeek API-sleutel beschikbaar.')
 prompt=('Vertaal de onderstaande historische brontekst naar begrijpelijk modern Nederlands. Behoud persoonsnamen, plaatsnamen, scheepsnamen, data, bedragen en juridische betekenis. Corrigeer geen inhoud die niet door de context wordt ondersteund. Geef uitsluitend de Nederlandse vertaling, zonder inleiding of toelichting.\n\n'+(text[:12000] if isinstance(text,str) else ''))
 messages=[{'role':'system','content':'Je bent een nauwkeurige vertaler van 17e-eeuwse historische documenten naar modern Nederlands.'},{'role':'user','content':prompt}]
 model=deepseek_selected_model();url='https://api.deepseek.com/chat/completions';last=None
 for variant in ({'thinking':{'type':'disabled'}},{'reasoning_effort':'none'}):
  payload={'model':model,'messages':messages,'max_tokens':16384,'stream':False};payload.update(variant)
  req=urllib.request.Request(url,data=json.dumps(payload,ensure_ascii=False).encode(),headers={'Content-Type':'application/json','Accept':'application/json','Authorization':'Bearer '+key},method='POST')
  for attempt in range(1,4):
   try:
    with urllib.request.urlopen(req,timeout=180) as r:data=json.loads(r.read().decode())
    tr=_deepseek_content(data)
    if tr:return tr,('gevraagd '+model+' → ontvangen '+str(data.get('model','?')))
    finish=data.get('choices',[{}])[0].get('finish_reason','?') if isinstance(data,dict) else '?'
    last=RuntimeError('DeepSeek gaf geen zichtbare vertaling terug (finish_reason='+str(finish)+').')
   except Exception as e:last=e
   if attempt<3:time.sleep(min(2**attempt+random.random(),10))
 raise RuntimeError(str(last) if last else 'DeepSeek gaf geen vertaling terug.')

def _fact_norm(s):
 return re.sub(r'[^a-z0-9]+','',str(s or '').lower())

def _fact_similarity(source_form, proposed_form):
 a=_fact_norm(source_form); b=_fact_norm(proposed_form)
 if not a or not b:return 0.0
 return difflib.SequenceMatcher(None,a,b).ratio()

def _audit_category_kind(category):
 c=str(category or '').strip().lower().replace('_',' ').replace('-',' ')
 # v29.196: categorie op woorden beoordelen, niet op substrings.
 # Anders bevat "relationship" per ongeluk "ship" en werd verwantschap als scheepsnaam behandeld.
 words=set(re.findall(r"[a-z]+",c))
 if words & {'person','persoon','place','plaats','territory','territorium','ship','schip','institution','instelling','proper','eigennaam'}:
  return 'identity'
 if words & {'date','datum','year','jaar','amount','bedrag','number','getal','currency','munt','measure','maat'}:
  return 'structured'
 return 'semantic'

def _audit_fact_reconstructions(translation, facts):
 """v29.196: category-aware first-pass audit; do not punish normal translation for low spelling similarity."""
 out=translation or ''; audit=[]
 if not isinstance(facts,list):facts=[]
 for item in facts:
  if not isinstance(item,dict):continue
  src=str(item.get('source_form') or '').strip(); proposed=str(item.get('proposed_form') or '').strip()
  category=str(item.get('category') or 'fact').strip()
  if not src or not proposed or src==proposed:continue
  score=_fact_similarity(src,proposed); kind=_audit_category_kind(category)
  if kind=='identity':
   n=min(len(_fact_norm(src)),len(_fact_norm(proposed)))
   threshold=0.80 if n<8 else 0.74
   a=_fact_norm(src); b=_fact_norm(proposed)
   same_initial=bool(a and b and a[0]==b[0])
   accepted=score>=threshold and same_initial
  else:
   # Datums, bedragen, titels, ambten en gewone betekenisvertalingen worden in de
   # onafhankelijke eindcontrole inhoudelijk getoetst; spellingsovereenkomst is hier geen maatstaf.
   accepted=True
  # v29.196: translator-report registreert verdachte reconstructies, maar
  # vervangt geen brede Nederlandse frase. De atomaire eindcontrole hieronder
  # vervangt uitsluitend het onbewezen feit en bewaart de Nederlandse grammatica.
  replacement=proposed
  audit.append({'category':category,'source_form':src,'proposed_form':proposed,'similarity':round(score,3),'accepted':accepted,'source':'translator-report','reason':('Identiteitslezing: letterkundige broncontrole.' if kind=='identity' else 'Betekenis/gestructureerd gegeven: inhoudelijke eindcontrole; letterpercentage is niet beslissend.'),'result':replacement})
 return out,audit

def deepseek_translate_review(text,source_language):
 key=deepseek_key()
 if not key:raise RuntimeError('Geen DeepSeek API-sleutel beschikbaar.')
 prompt=("Dit is de VOLLEDIGE tekst van een historische akte, doorgaans uit de 17e eeuw, automatisch getranscribeerd met HTR. Werk intern in twee stappen: reconstrueer eerst de historische taal zo volledig mogelijk en vertaal daarna naar vloeiend modern Nederlands. Gewone woorden, grammatica, woordgrenzen en vaste juridische/Latijnse formules mag je actief herstellen. Gebruik geen ellipsen om moeilijke tekst over te slaan. "
 "Voor HISTORISCHE FEITEN (persoonsnamen, plaatsnamen, scheepsnamen, titels, ambten, verwantschappen, data, jaartallen, bedragen, aantallen, munteenheden en maten) geldt broncontrole. Gebruik geen externe kennis om een feit aan te vullen. Een genormaliseerde lezing mag alleen wanneer zij overtuigend uit de zichtbare HTR-letters voortvloeit. Anders behoud je exact de relevante HTR-vorm tussen ⟦ en ⟧. "
 "BELANGRIJK VOOR DE SOFTWARECONTROLE: rapporteer ELKE feitelijke reconstructie waarbij je een HTR-vorm verandert in een genormaliseerde vorm in fact_reconstructions, ook wanneer jij die wijziging zeer zeker vindt. Laat geen wijziging weg. Elk item heeft exact: category, source_form, proposed_form. source_form is letterlijk gekopieerd uit BRONTEKST; proposed_form is exact de vorm die jij in translation_nl gebruikt. Voorbeeld: als je 'Arend Lun' als 'Arnhem' zou lezen, moet je dat als item rapporteren; de software beslist vervolgens of dit wordt toegestaan. Ook Nicchsburg→Niclasburg, Treppare→Troppau en Eichtenstein→Liechtenstein moeten dus worden gerapporteerd als je ze toepast. "
 "translation_nl moet maximaal volledig en leesbaar zijn. Neem ⟦...⟧-markeringen over waar feiten onzeker blijven. Voeg geen analyse of toelichting toe. interpreted_source bevat de gereconstrueerde historische brontekst. "
 "Geef uitsluitend geldig JSON met exact deze velden: source_language, interpreted_source, translation_nl, fact_reconstructions. fact_reconstructions is een JSON-array van objecten met category, source_form en proposed_form.\n\n"
 f"Taalhint: {source_language}\n\nBRONTEKST:\n{text}")
 payload=json.dumps({'model':deepseek_selected_model(),'messages':[{'role':'system','content':'Je bent specialist in vroegmoderne archiefteksten en HTR-correctie. Je rapporteert elke feitelijke normalisering volledig en exact zodat software die kan controleren. Je gebruikt geen externe historische kennis om ontbrekende feiten aan te vullen.'},{'role':'user','content':prompt}],'temperature':0.0,'stream':False,'thinking':{'type':'disabled'},'response_format':{'type':'json_object'}},ensure_ascii=False).encode()
 req=urllib.request.Request('https://api.deepseek.com/chat/completions',data=payload,headers={'Content-Type':'application/json','Authorization':'Bearer '+key},method='POST')
 with urllib.request.urlopen(req,timeout=180) as r:data=json.loads(r.read().decode())
 raw=data['choices'][0]['message']['content'].strip()
 try:z=json.loads(raw)
 except:
  m=re.search(r'\{.*\}',raw,re.S);z=json.loads(m.group(0)) if m else {'source_language':source_language,'interpreted_source':text,'translation_nl':raw,'fact_reconstructions':[]}
 return z,('gevraagd '+deepseek_selected_model()+' → ontvangen '+str(data.get('model','?')))

def _deepseek_independent_fact_audit(source_text, draft_translation):
 """v29.196: audit the FINAL Dutch text itself; every factual candidate needs explicit HTR evidence."""
 key=deepseek_key()
 if not key:return []
 prompt=("Controleer de VOLLEDIGE Nederlandse conceptvertaling tegen de VOLLEDIGE HTR-bron. Begin bij de VERTALING, niet bij een eerdere auditlijst. "
 "Inventariseer ELKE concrete feitelijke lezing in de vertaling: persoonsnamen, plaatsnamen, territoria, scheepsnamen, instellingen, adellijke titels/ambten, verwantschappen, exacte data/jaartallen, bedragen, aantallen, munten en maten. "
 "Voor IEDERE kandidaat moet je in de HTR-bron letterlijk bewijs aanwijzen. Gebruik geen historische kennis. Een bekende of historisch plausibele identificatie telt NIET als bewijs. "
 "Voorbeelden die dus expliciet gecontroleerd moeten worden wanneer ze in de vertaling voorkomen: 'Karel Eusebius', 'Liechtenstein', 'Jägerndorf', 'Arnhem', 'Christoffel Bernhard'. Eichtenstein→Liechtenstein en Ercstenstein→Liechtenstein zijn GEEN veilige letterkundige normaliseringen en moeten als identiteit worden afgekeurd; een betekenisvertaling van Vetters/verwantschap blijft relationship en wordt inhoudelijk beoordeeld. "
 "candidate_text moet EXACT de tekst uit VERTALING zijn. source_form moet een EXACT aaneengesloten fragment uit BRON zijn dat volgens jou de kandidaat draagt; als zo'n fragment niet bestaat, gebruik een lege string. Maak ELKE check ATOMAIR: candidate_text bevat uitsluitend het kleinste concrete feit, nooit een hele zin of samengestelde frase. Bij een functie plus onzekere namen maak je afzonderlijke checks voor functie en voor iedere naam/plaats. Een afgekeurde naam mag nooit correcte Nederlandse grammatica, functiewoorden of verwantschapswoorden mee terugzetten naar HTR. Classificeer verwantschappen (zoals oom/voogd), titels en ambten als relationship/title/office en NIET als person/place/territory. "
 "Beoordeel PER SOORT FEIT. Voor person/place/territory/ship/institution is supported alleen true als de identiteit rechtstreeks uit de HTR-letters volgt; historische bekendheid telt niet. Voor date/amount/number/currency/measure controleer je of datum, numerieke waarde, eenheid en betekenis behouden zijn; een Nederlandse woordvertaling hoeft NIET lettergelijk te zijn. Voor title/office/relationship/abbreviation/other controleer je of het een normale betekenisvertaling of ondubbelzinnige standaardafkorting is die door het aangewezen bronfragment wordt gedragen. 'amst.'→'Amsterdam', 'Nots. publ:'→'openbaar notaris' en 'Munisster'→'Münster' mogen dus worden ondersteund wanneer de bron dit draagt. "
 "Bij twijfel over IDENTITEIT: supported=false. Voor title/office/relationship is supported een inhoudelijke bronbevestiging: zet supported alleen true wanneer het EXACT aangewezen bronfragment de Nederlandse betekenis daadwerkelijk draagt. Voor identiteit en gestructureerde waarden beslist Python met vaste regels; voor titel/ambt/verwantschap vereist Python daarnaast jouw positieve bronbevestiging. Geef uitsluitend JSON met exact: {\"checks\":[{\"category\":\"place|person|territory|ship|institution|title|office|relationship|abbreviation|date|amount|number|currency|measure|other\",\"candidate_text\":\"...\",\"source_form\":\"...\",\"supported\":false,\"reason\":\"...\"}]}. "
 "Sla geen feitelijke kandidaat over.\n\nBRON:\n"+source_text+"\n\nVERTALING:\n"+draft_translation)
 payload=json.dumps({'model':deepseek_selected_model(),'messages':[{'role':'system','content':'Je bent een forensische broncontroleur. Je controleert ieder feit in de eindvertaling uitsluitend tegen de zichtbare HTR-bron. Externe historische kennis is verboden. Bij twijfel keur je af.'},{'role':'user','content':prompt}],'temperature':0.0,'stream':False,'thinking':{'type':'disabled'},'response_format':{'type':'json_object'}},ensure_ascii=False).encode()
 req=urllib.request.Request('https://api.deepseek.com/chat/completions',data=payload,headers={'Content-Type':'application/json','Authorization':'Bearer '+key},method='POST')
 with urllib.request.urlopen(req,timeout=180) as r:data=json.loads(r.read().decode())
 raw=_deepseek_content(data) or '{}'
 try:z=json.loads(raw)
 except:
  m=re.search(r'\{.*\}',raw,re.S);z=json.loads(m.group(0)) if m else {}
 return z.get('checks') or [] if isinstance(z,dict) else []

def _deterministic_audit_decision(category, src, cand, model_supported):
 """v29.196: Python beslist; de tweede AI-call levert categorie/bronfragment, niet het eindoordeel."""
 kind=_audit_category_kind(category)
 score=_fact_similarity(src,cand) if src else 0.0
 if not src:
  return False,score,'Geen exact bronfragment aangewezen.'
 a=_fact_norm(src); b=_fact_norm(cand)
 if kind=='identity':
  # Historische spellingvarianten mogen wanneer de letters zeer dicht bij elkaar liggen.
  # Dezelfde beginletter is verplicht: zo blijft Eichtenstein/Ercstenstein -> Liechtenstein geblokkeerd.
  n=min(len(a),len(b)); threshold=0.80 if n<8 else 0.78
  same_initial=bool(a and b and a[0]==b[0])
  accepted=same_initial and score>=threshold
  return accepted,score,('Python: veilige letterkundige naam-/plaatsvariant.' if accepted else 'Python: identiteit onvoldoende letterkundig herleidbaar.')
 if kind=='structured':
  # Exacte cijfers mogen nooit veranderen. Bij volledig uitgeschreven historische getallen
  # is een betekenisvertaling toegestaan wanneer een exact bronfragment is aangewezen.
  ds=re.findall(r'\d+',src); dc=re.findall(r'\d+',cand)
  accepted=(ds==dc) if (ds or dc) else True
  return accepted,score,('Python: gestructureerde waarde behouden.' if accepted else 'Python: cijfers/datumwaarde gewijzigd.')
 # v29.196 hybride semantische controle. Voor titel, ambt en verwantschap is
 # lettergelijkheid geen criterium, maar een exact bronfragment alleen is niet genoeg:
 # de onafhankelijke broncontrole moet bevestigen dat juist DIE betekenis wordt gedragen.
 cat_words=set(re.findall(r"[a-z]+",str(category or '').lower().replace('_',' ').replace('-',' ')))
 if cat_words & {'title','titel','office','ambt','relationship','verwantschap'}:
  accepted=bool(model_supported)
  return accepted,score,('Python + AI: betekenis door bronfragment bevestigd.' if accepted else 'Python + AI: titel/ambt/verwantschap niet inhoudelijk door bronfragment bevestigd.')
 # Afkortingen en overige gewone betekenisvertalingen blijven semantisch toegestaan
 # wanneer een exact bronfragment is aangewezen.
 accepted=True
 return accepted,score,'Python: betekenisvertaling; letterpercentage is niet beslissend.'

def _apply_final_fact_audit(translation, checks):
 """v29.196: hybrid category audit; AI-supported is verplicht voor title/office/relationship."""
 out=translation or ''; audit=[]
 if not isinstance(checks,list): checks=[]
 clean=[]
 for x in checks:
  if not isinstance(x,dict): continue
  cand=str(x.get('candidate_text') or '').strip()
  if cand and cand.lower() in out.lower(): clean.append(x)
 clean.sort(key=lambda x:len(str(x.get('candidate_text') or '')),reverse=True)
 for x in clean:
  cand=str(x.get('candidate_text') or '').strip(); src=str(x.get('source_form') or '').strip()
  category=str(x.get('category') or 'fact').strip(); ai_reason=str(x.get('reason') or '').strip()
  accepted,score,py_reason=_deterministic_audit_decision(category,src,cand,bool(x.get('supported')))
  if not accepted:
   replacement='⟦'+(src if src else cand)+'⟧';out=re.sub(re.escape(cand),replacement,out,flags=re.I)
  else: replacement=cand
  reason=py_reason + ((' AI-opmerking: '+ai_reason) if ai_reason else '')
  audit.append({'category':category,'source_form':src or '— geen bronbewijs —','proposed_form':cand,'similarity':round(score,3),'accepted':accepted,'source':'final-text-audit','reason':reason,'result':replacement})
 return out,audit

def _merge_fact_audits(*groups):
 out=[];seen=set()
 for group in groups:
  if not isinstance(group,list):continue
  for x in group:
   if not isinstance(x,dict):continue
   src=str(x.get('source_form') or '').strip(); prop=str(x.get('proposed_form') or '').strip()
   if not src or not prop:continue
   k=(src.lower(),prop.lower())
   if k in seen:continue
   seen.add(k);out.append(x)
 return out

def translate_selected_deed(inv,no):
 c=con()
 try:
  r=c.execute('select source_text from deeds where inventory_id=? and deed_no=?',(inv,no)).fetchone()
  if not r:return []
  body=_deed_body(r['source_text'] or '')
  if not body.strip():return []
  lr=c.execute('select main_language from deed_language where inventory_id=? and deed_no=?',(inv,no)).fetchone();lg=(lr['main_language'] if lr else 'und')
  old=c.execute("select segment_no,source_language,source_text,translation_nl,provider,model,translated_at from deed_translations where inventory_id=? and deed_no=? order by segment_no",(inv,no)).fetchall()
  for x in old:c.execute("insert into deed_translation_versions(inventory_id,deed_no,segment_no,source_language,source_text,interpreted_source,translation_nl,provider,model,translated_at,prompt_version,status) values(?,?,?,?,?,?,?,?,?,?,?,'ok')",(inv,no,x['segment_no'],x['source_language'],x['source_text'],None,x['translation_nl'],x['provider'],x['model'],x['translated_at'],'pre-simple-whole-deed'))
  z,model=deepseek_translate_review(body,lg)
  detected=(z.get('source_language') or lg).strip() if isinstance(z,dict) else lg
  interpreted=(z.get('interpreted_source') or '').strip() if isinstance(z,dict) else ''
  tr=(z.get('translation_nl') or '').strip() if isinstance(z,dict) else ''
  reported=(z.get('fact_reconstructions') or []) if isinstance(z,dict) else []
  # v29.196: first apply reported source->reading checks, then independently audit the FINAL Dutch text.
  tr,reported_audit=_audit_fact_reconstructions(tr,reported)
  for a in reported_audit:
   a['source']='translator-report';a['reason']='Door vertaalcall gerapporteerde feitelijke reconstructie.'
   a['result']=a['proposed_form'] if a['accepted'] else '⟦'+a['source_form']+'⟧'
  final_checks=_deepseek_independent_fact_audit(body,tr)
  tr,final_audit=_apply_final_fact_audit(tr,final_checks)
  audit=reported_audit+final_audit
  audit_json=json.dumps(audit,ensure_ascii=False)
  if not tr: raise RuntimeError('DeepSeek gaf geen Nederlandse vertaling terug.')
  c.execute("insert into deed_translation_versions(inventory_id,deed_no,segment_no,source_language,source_text,interpreted_source,translation_nl,provider,model,prompt_version,status,audit_json) values(?,?,?,?,?,?,?,?,?,'whole-deed-reconstruct-translate-v13-hybrid-semantic-audit','ok',?)",(inv,no,0,detected,body,interpreted,tr,'DeepSeek',model,audit_json))
  c.execute('delete from deed_translations where inventory_id=? and deed_no=?',(inv,no))
  c.execute("insert into deed_translations(inventory_id,deed_no,segment_no,source_language,source_text,translation_nl,provider,model,translated_at,status,audit_json) values(?,?,?,?,?,?,?, ?,CURRENT_TIMESTAMP,'ok',?)",(inv,no,0,detected,body,tr,'DeepSeek',model,audit_json));c.commit()
  return [{'segment_no':0,'language':detected,'translation_nl':tr}]
 finally:c.close()

def _translation_lang_code(value):
 # v29.196: accepteer zowel ISO-codes als labels uit oudere taalanalyses.
 x=str(value or '').strip().lower().replace('__label__','')
 aliases={'nederlands':'nld','dutch':'nld','duits':'deu','german':'deu','frans':'fra','french':'fra',
          'engels':'eng','english':'eng','spaans':'spa','spanish':'spa','portugees':'por','portuguese':'por',
          'latijn':'lat','latin':'lat','italiaans':'ita','italian':'ita','deens':'dan','danish':'dan',
          'zweeds':'swe','swedish':'swe','noors':'nor','norwegian':'nor','onzeker':'und','unknown':'und'}
 return aliases.get(x,x.split('_')[0])

def translation_targets(c,inv,no):
 lang=c.execute('select * from deed_language where inventory_id=? and deed_no=?',(inv,no)).fetchone()
 if not lang:raise RuntimeError('Voer eerst de taalanalyse uit.')
 main=_translation_lang_code(lang['main_language'] or 'und')
 segrows=list(c.execute('select * from deed_language_segments where inventory_id=? and deed_no=? order by segment_no',(inv,no)))
 foreign=[]
 for r in segrows:
  lg=_translation_lang_code(r['language'] or 'und')
  try:
   meta=json.loads(r['top_json'] or '{}');eligible=meta.get('eligible',True) if isinstance(meta,dict) else True
  except:eligible=True
  if eligible and lg not in ('nld','zea','lim','vls','fry','und','zxx'):
   foreign.append((int(r['segment_no']),lg,r['text'] or ''))
 if not lang['mixed'] and main not in ('nld','zea','lim','vls','fry','und','zxx'):
  d=c.execute('select source_text from deeds where inventory_id=? and deed_no=?',(inv,no)).fetchone()
  return [(0,main,_deed_body(d['source_text'] if d else ''))]
 return foreign


def _whole_deed_for_translation(inv,no):
 c=con()
 try:
  r=c.execute('select source_text from deeds where inventory_id=? and deed_no=?',(inv,no)).fetchone();lr=c.execute('select main_language from deed_language where inventory_id=? and deed_no=?',(inv,no)).fetchone()
  return (_deed_body(r['source_text'] or '') if r else ''),(lr['main_language'] if lr else 'und')
 finally:c.close()

def _save_bulk_whole_translation(inv,no,lg,txt,tr,model):
 c=con()
 try:
  c.execute("insert into deed_translations(inventory_id,deed_no,segment_no,source_language,source_text,translation_nl,provider,model,translated_at,status) values(?,?,?,?,?,?,?, ?,CURRENT_TIMESTAMP,'ok') on conflict(inventory_id,deed_no,segment_no) do update set source_language=excluded.source_language,source_text=excluded.source_text,translation_nl=excluded.translation_nl,provider=excluded.provider,model=excluded.model,translated_at=CURRENT_TIMESTAMP,status='ok'",(inv,no,0,lg,txt,tr,'DeepSeek',model));c.commit()
 finally:c.close()

TRANSLATE_JOB={'running':False,'stop_requested':False,'done':0,'total':0,'errors':0,'current':'','message':'','workers':3,'last_errors':[]}
TRANSLATE_LOCK=threading.Lock()
def translate_one_deed(inv,no):
 c=con()
 try:
  targets=translation_targets(c,inv,no)
  count=0
  for seg,lg,txt in targets:
   if not txt.strip():continue
   exists=c.execute('select 1 from deed_translations where inventory_id=? and deed_no=? and segment_no=? and status=?',(inv,no,seg,'ok')).fetchone()
   if exists:continue
   tr,model=deepseek_translate(txt,lg)
   c.execute("""insert into deed_translations(inventory_id,deed_no,segment_no,source_language,source_text,translation_nl,provider,model,translated_at,status)
    values(?,?,?,?,?,?,?, ?,CURRENT_TIMESTAMP,'ok') on conflict(inventory_id,deed_no,segment_no) do update set source_language=excluded.source_language,
    source_text=excluded.source_text,translation_nl=excluded.translation_nl,provider=excluded.provider,model=excluded.model,translated_at=CURRENT_TIMESTAMP,status='ok'""",
    (inv,no,seg,lg,txt,tr,'DeepSeek',model));c.commit();count+=1
  return count,None
 except Exception as e:return 0,str(e)
 finally:c.close()
def translation_candidates():
 c=con()
 try:
  rows=c.execute("""select inventory_id,deed_no,main_language,mixed,model_version from deed_language
                    order by inventory_id,deed_no""").fetchall()
  jobs=[];full=0;mixedn=0;already=0
  for r in rows:
   inv,no=r['inventory_id'],deed_no_value(r['deed_no'])
   try:targets=translation_targets(c,inv,no)
   except:continue
   pending=False
   for seg,lg,txt in targets:
    if not txt.strip():continue
    done=c.execute("""select 1 from deed_translations
      where inventory_id=? and deed_no=? and segment_no=? and status='ok'""",(inv,no,seg)).fetchone()
    if done:already+=1
    else:pending=True
   if pending:
    jobs.append((inv,no))
    main=_translation_lang_code(r['main_language'] or 'und')
    whole=any(int(seg)==0 for seg,lg,txt in targets) and main not in ('nld','zea','lim','vls','fry','und','zxx')
    if whole:full+=1
    else:mixedn+=1
  return jobs,{'full_foreign':full,'mixed_foreign':mixedn,'already_translated':already,'language_rows':len(rows),'legacy_language_used':0,'stale_language':0}
 finally:c.close()

def translation_all_job(jobs,workers=6,stats=None):
 """v29.196: stabiele parallelle bulkvertaling via dezelfde urllib-route als losse vertalingen.
 Geen afhankelijkheid van asyncio/httpx; gemengde akten vertalen uitsluitend translation_targets()."""
 global TRANSLATE_JOB
 stats=stats or {};workers=max(1,min(12,int(workers or 6)))
 with TRANSLATE_LOCK:
  TRANSLATE_JOB.update(running=True,stop_requested=False,done=0,total=len(jobs),errors=0,current='',message=f"{len(jobs)} te vertalen akten gevonden",workers=workers,full_foreign=stats.get('full_foreign',0),mixed_foreign=stats.get('mixed_foreign',0),already_translated=stats.get('already_translated',0),legacy_language_used=0,stale_language=0,last_errors=[])
 if not jobs:
  with TRANSLATE_LOCK:TRANSLATE_JOB['running']=False;TRANSLATE_JOB['message']='Geen te vertalen teksten gevonden'
  return
 try:
  with ThreadPoolExecutor(max_workers=workers) as pool:
   future_map={pool.submit(translate_one_deed,inv,no):(inv,no) for inv,no in jobs}
   # as_completed lokaal importeren houdt de bestaande imports minimaal.
   from concurrent.futures import as_completed
   for fut in as_completed(future_map):
    inv,no=future_map[fut]
    with TRANSLATE_LOCK:
     if TRANSLATE_JOB.get('stop_requested'):
      for f in future_map:
       if not f.done(): f.cancel()
      break
     TRANSLATE_JOB['current']=f'{inv} · akte {no}'
    try:
     count,err=fut.result()
    except Exception as e:
     count,err=0,str(e)
    with TRANSLATE_LOCK:
     TRANSLATE_JOB['done']+=1
     if err:
      TRANSLATE_JOB['errors']+=1
      msg=f'{inv} · akte {no}: {err}'
      TRANSLATE_JOB['last_errors']=(TRANSLATE_JOB.get('last_errors',[])+[msg])[-8:]
      TRANSLATE_JOB['message']=f"{TRANSLATE_JOB['done']} / {TRANSLATE_JOB['total']} · fout: {err}"
     else:
      TRANSLATE_JOB['message']=f"{TRANSLATE_JOB['done']} / {TRANSLATE_JOB['total']} akten verwerkt"
 except Exception as e:
  with TRANSLATE_LOCK:
   TRANSLATE_JOB['errors']+=1
   TRANSLATE_JOB['last_errors']=(TRANSLATE_JOB.get('last_errors',[])+['Batch: '+str(e)])[-8:]
   TRANSLATE_JOB['message']='Fout: '+str(e)
 with TRANSLATE_LOCK:
  stopped=TRANSLATE_JOB.get('stop_requested',False);TRANSLATE_JOB['running']=False;TRANSLATE_JOB['current']=''
  if stopped: TRANSLATE_JOB['message']=f"Gestopt · {TRANSLATE_JOB['done']} verwerkt · {TRANSLATE_JOB['errors']} fouten"
  elif TRANSLATE_JOB['errors']:
   TRANSLATE_JOB['message']=f"Gereed · {TRANSLATE_JOB['done']} verwerkt · {TRANSLATE_JOB['errors']} fouten"
  else: TRANSLATE_JOB['message']=f"Gereed · {TRANSLATE_JOB['done']} verwerkt"

REPORT_DEFS={
 'akten':('Aktenoverzicht',"select d.inventory_id as Inventarisnummer,d.deed_no as Aktenummer,d.work_date as Datum,d.date_status as Datumstatus,d.start_file as Beginbestand,d.page_count as Paginas,d.line_count as Regels,d.first_text as Tekst_begin,d.repertoire as Repertoire from deeds d"),
 'ai':('AI-analyse',"select d.inventory_id as Inventarisnummer,d.deed_no as Aktenummer,a.status as Status,a.analyzed_at as Analyse_datum,a.model as Model,a.samenvatting as Samenvatting,a.datum as Datum,a.type_akte as Type_akte,a.scheepsnamen as Scheepsnamen,a.schippers as Schippers,a.locaties as Locaties,a.goederen as Goederen,a.reisroute as Reisroute,a.scheepsincident as Scheepsincident,a.ai_wrak as AI_wrak,a.ai_wrak_toelichting as AI_wrak_toelichting from deeds d left join deed_ai_analysis a on lower(trim(a.inventory_id))=lower(trim(d.inventory_id)) and a.deed_no=d.deed_no"),
 'personen':('Personen',"select p.inventory_id as Inventarisnummer,p.deed_no as Aktenummer,p.naam as Historische_naam,p.initialen as Initialen,p.rol as Rol,p.moderne_naam as Moderne_naam,p.moderne_initialen as Moderne_initialen,p.moderne_rol as Moderne_rol from deed_ai_persons p"),
 'schepen':('Schepen en schippers',"select s.inventory_id as Inventarisnummer,s.deed_no as Aktenummer,s.scheepsnaam as Historische_scheepsnaam,s.moderne_scheepsnaam as Moderne_scheepsnaam,k.naam as Schipper,k.initialen as Schipper_initialen,k.moderne_naam as Moderne_schipper,k.moderne_initialen as Moderne_initialen from deed_ai_ships s left join deed_ai_skippers k on k.inventory_id=s.inventory_id and k.deed_no=s.deed_no and k.ship_no=s.ship_no"),
 'locaties':('Locaties',"select inventory_id as Inventarisnummer,deed_no as Aktenummer,naam as Historische_naam,moderne_naam as Moderne_naam from deed_ai_locations"),
 'goederen':('Goederen',"select inventory_id as Inventarisnummer,deed_no as Aktenummer,naam as Historische_naam,moderne_naam as Moderne_naam from deed_ai_goods"),
 'steekwoorden':('Steekwoordenanalyse',"select inventory_id as Inventarisnummer,deed_no as Aktenummer,maritiem_analyse as Maritiem,akte_soort_analyse as Akte_soort,gevonden_wrakken_analyse as Wrakken,gevonden_schip_analyse as Schip,gevonden_plaats_analyse as Plaats,gevonden_maritiem_analyse as Maritiem_woorden,gevonden_contract_analyse as Contract,gevonden_afmetingen_analyse as Afmetingen,gevonden_goederen_analyse as Goederen,analyse_datum as Analyse_datum from deed_keyword_analysis"),
 'wrakken':('Wrakbeoordelingen',"select d.inventory_id as Inventarisnummer,d.deed_no as Aktenummer,r.scheepswrak_beoordeling as Handmatige_beoordeling,r.scheepswrak_beoordeeld_at as Handmatig_beoordeeld_op,a.ai_wrak as AI_beoordeling,a.ai_wrak_toelichting as AI_toelichting from deeds d left join deed_manual_review r on lower(trim(r.inventory_id))=lower(trim(d.inventory_id)) and r.deed_no=d.deed_no left join deed_ai_analysis a on lower(trim(a.inventory_id))=lower(trim(d.inventory_id)) and a.deed_no=d.deed_no")}
# Bestaande projectvelden die aan ieder rapport met Inventarisnummer + Aktenummer kunnen worden toegevoegd.
# De veldnamen zijn stabiele rapportnamen; de waarden komen rechtstreeks uit bestaande projecttabellen.
REPORT_PROJECT_FIELDS={
 'Datum':"d.work_date",'Datumstatus':"d.date_status",'Datumbasis':"d.date_basis",'Beginbestand':"d.start_file",'Beginscan':"d.start_scan",'Eindscan':"d.end_scan",'Paginas':"d.page_count",'Regels':"d.line_count",'Tekst_begin':"d.first_text",'Repertoire':"d.repertoire",
 'AI_status':"a.status",'AI_analyse_datum':"a.analyzed_at",'AI_provider':"a.provider",'AI_model':"a.model",'AI_promptversie':"a.prompt_version",'Moderne_Nederlandse_tekst':"a.modern_nederlands",'Samenvatting':"a.samenvatting",'AI_datum':"a.datum",'Type_akte':"a.type_akte",'AI_goederen':"a.goederen",'AI_locaties':"a.locaties",'AI_scheepsnamen':"a.scheepsnamen",'AI_schippers':"a.schippers",'Reisroute':"a.reisroute",'Scheepsincident':"a.scheepsincident",'Type_schip':"a.type_schip",'Afmetingen':"a.afmetingen",'Lasten':"a.lasten",'Incident_locatie':"a.incident_locatie",'Scheepswerf_of_scheepsbouw':"a.scheepswerf_of_scheepsbouw",'AI_analyse_status':"a.analyse_status",'AI_wrak':"a.ai_wrak",'AI_wrak_toelichting':"a.ai_wrak_toelichting",
 'Maritiem_analyse':"k.maritiem_analyse",'Akte_soort_analyse':"k.akte_soort_analyse",'Wrakken_woorden':"k.gevonden_wrakken_analyse",'Schip_woorden':"k.gevonden_schip_analyse",'Plaats_woorden':"k.gevonden_plaats_analyse",'Maritiem_woorden':"k.gevonden_maritiem_analyse",'Contract_woorden':"k.gevonden_contract_analyse",'Afmetingen_woorden':"k.gevonden_afmetingen_analyse",'Goederen_woorden':"k.gevonden_goederen_analyse",'Steekwoorden_analyse_datum':"k.analyse_datum",'Steekwoorden_analyse_versie':"k.analyse_versie",
 'Handmatige_wrakbeoordeling':"r.scheepswrak_beoordeling",'Handmatig_beoordeeld_op':"r.scheepswrak_beoordeeld_at"
}
def _ai_json_value(raw,*names):
 try:z=json.loads(raw or '{}') if not isinstance(raw,dict) else raw
 except:return ''
 if not isinstance(z,dict):return ''
 norm=lambda x:re.sub(r'[^a-z0-9]','',str(x).casefold())
 m={norm(k):v for k,v in z.items()}
 for n in names:
  v=m.get(norm(n))
  if v not in (None,''):return json.dumps(v,ensure_ascii=False) if isinstance(v,(list,dict)) else str(v)
 return ''
def _report_kind(kind):
 if kind in REPORT_DEFS:return kind
 c=con();r=c.execute('select base_report from report_variants where variant_id=?',(kind,)).fetchone();c.close()
 return str(r[0]) if r and str(r[0]) in REPORT_DEFS else kind
def report_available_fields(): return list(REPORT_PROJECT_FIELDS.keys())
def _report_key(inv,no):
 # Rapportkoppeling mag niet afhangen van SQLite type (INTEGER/TEXT) of omringende spaties.
 inv=str(inv if inv is not None else '').strip().casefold()
 no=str(no if no is not None else '').strip()
 try:
  f=float(no)
  no=str(int(f)) if f.is_integer() else (('%f'%f).rstrip('0').rstrip('.'))
 except: pass
 return inv,no

def _report_extra_map(extra_fields,inventory=''):
 fields=[x for x in (extra_fields or []) if x in REPORT_PROJECT_FIELDS]
 if not fields:return {}
 # v29.233: bouw eerst de aktebasis op en koppel analyse-tabellen daarna expliciet
 # op genormaliseerd (inventory_id,deed_no). Dit voorkomt dat rapportvelden alleen
 # voor het eerste inventarisnummer gevuld raken door type-/joinverschillen.
 c=con();out={}
 sql='select inventory_id,deed_no,work_date,date_status,date_basis,start_file,start_scan,end_scan,page_count,line_count,first_text,repertoire from deeds'
 args=[]
 if inventory:sql+=' where lower(trim(inventory_id))=lower(trim(?))';args=[inventory]
 for r in c.execute(sql,args).fetchall():
  key=_report_key(r[0],r[1]);out[key]={
   'Datum':r[2],'Datumstatus':r[3],'Datumbasis':r[4],'Beginbestand':r[5],'Beginscan':r[6],'Eindscan':r[7],
   'Paginas':r[8],'Regels':r[9],'Tekst_begin':r[10],'Repertoire':r[11]}
 # AI-velden rechtstreeks uit deed_ai_analysis, inclusief raw_json fallback.
 asql='select inventory_id,deed_no,status,analyzed_at,provider,model,prompt_version,modern_nederlands,samenvatting,datum,type_akte,goederen,locaties,scheepsnamen,schippers,reisroute,scheepsincident,type_schip,afmetingen,lasten,incident_locatie,scheepswerf_of_scheepsbouw,analyse_status,ai_wrak,ai_wrak_toelichting,raw_json from deed_ai_analysis'
 aargs=[]
 if inventory:asql+=' where lower(trim(inventory_id))=lower(trim(?))';aargs=[inventory]
 anames=['AI_status','AI_analyse_datum','AI_provider','AI_model','AI_promptversie','Moderne_Nederlandse_tekst','Samenvatting','AI_datum','Type_akte','AI_goederen','AI_locaties','AI_scheepsnamen','AI_schippers','Reisroute','Scheepsincident','Type_schip','Afmetingen','Lasten','Incident_locatie','Scheepswerf_of_scheepsbouw','AI_analyse_status','AI_wrak','AI_wrak_toelichting']
 for r in c.execute(asql,aargs).fetchall():
  key=_report_key(r[0],r[1]);vals=out.setdefault(key,{})
  for i,n in enumerate(anames,2):vals[n]=r[i]
  raw=r[25]
  if not vals.get('Samenvatting'):vals['Samenvatting']=_ai_json_value(raw,'Samenvatting','samenvatting')
  if not vals.get('Type_akte'):vals['Type_akte']=_ai_json_value(raw,'Type Akte','type_akte','type akte')
  if not vals.get('Moderne_Nederlandse_tekst'):vals['Moderne_Nederlandse_tekst']=_ai_json_value(raw,'Moderne Nederlandse hertaling','Modern Nederlands','modern_nederlands')
 # Steekwoorden en handmatige beoordeling blijven eveneens projectvelden.
 ksql='select inventory_id,deed_no,maritiem_analyse,akte_soort_analyse,gevonden_wrakken_analyse,gevonden_schip_analyse,gevonden_plaats_analyse,gevonden_maritiem_analyse,gevonden_contract_analyse,gevonden_afmetingen_analyse,gevonden_goederen_analyse,analyse_datum,analyse_versie from deed_keyword_analysis'
 kargs=[]
 if inventory:ksql+=' where lower(trim(inventory_id))=lower(trim(?))';kargs=[inventory]
 knames=['Maritiem_analyse','Akte_soort_analyse','Wrakken_woorden','Schip_woorden','Plaats_woorden','Maritiem_woorden','Contract_woorden','Afmetingen_woorden','Goederen_woorden','Steekwoorden_analyse_datum','Steekwoorden_analyse_versie']
 for r in c.execute(ksql,kargs).fetchall():
  vals=out.setdefault(_report_key(r[0],r[1]),{})
  for i,n in enumerate(knames,2):vals[n]=r[i]
 rsql='select inventory_id,deed_no,scheepswrak_beoordeling,scheepswrak_beoordeeld_at from deed_manual_review';rargs=[]
 if inventory:rsql+=' where lower(trim(inventory_id))=lower(trim(?))';rargs=[inventory]
 for r in c.execute(rsql,rargs).fetchall():
  vals=out.setdefault(_report_key(r[0],r[1]),{});vals['Handmatige_wrakbeoordeling']=r[2];vals['Handmatig_beoordeeld_op']=r[3]
 c.close()
 return {k:{f:v.get(f,'') for f in fields} for k,v in out.items()}

def report_rows(kind,inventory='',opts=None):
 kind=_report_kind(kind)
 if kind not in REPORT_DEFS: raise ValueError('onbekend rapport')
 title,sql=REPORT_DEFS[kind]; args=[]
 if inventory:
  sql += (' where ' if ' where ' not in sql.lower() else ' and ') + (('d.inventory_id=?') if ' from deeds d' in sql else ('p.inventory_id=?' if ' deed_ai_persons p' in sql else ('s.inventory_id=?' if ' deed_ai_ships s' in sql else 'inventory_id=?')));args.append(inventory)
 sql+=' order by 1,2'
 c=con();cur=c.execute(sql,args);rows=cur.fetchall();cols=[x[0] for x in cur.description];c.close();data=[list(r) for r in rows]
 extras=[x for x in ((opts or {}).get('extra_fields') or []) if x in REPORT_PROJECT_FIELDS and x not in cols]
 if extras and 'Inventarisnummer' in cols and 'Aktenummer' in cols:
  em=_report_extra_map(extras,inventory);ii=cols.index('Inventarisnummer');di=cols.index('Aktenummer')
  # v29.237: verrijk elke uiteindelijke rapportregel op zijn eigen bewezen sleutel.
  # Dit gebeurt NA het opbouwen van de basisregels, zodat geen eerste-inventaris/cache/join
  # de AI-velden van volgende inventarissen kan wegdrukken.
  ai_fields=set(['AI_status','AI_analyse_datum','AI_provider','AI_model','AI_promptversie','Moderne_Nederlandse_tekst','Samenvatting','AI_datum','Type_akte','AI_goederen','AI_locaties','AI_scheepsnamen','AI_schippers','Reisroute','Scheepsincident','Type_schip','Afmetingen','Lasten','Incident_locatie','Scheepswerf_of_scheepsbouw','AI_analyse_status','AI_wrak','AI_wrak_toelichting'])
  wanted_ai=[x for x in extras if x in ai_fields]
  direct_ai={}
  if wanted_ai:
   cc=con(); aq='select inventory_id,deed_no,status,analyzed_at,provider,model,prompt_version,modern_nederlands,samenvatting,datum,type_akte,goederen,locaties,scheepsnamen,schippers,reisroute,scheepsincident,type_schip,afmetingen,lasten,incident_locatie,scheepswerf_of_scheepsbouw,analyse_status,ai_wrak,ai_wrak_toelichting,raw_json from deed_ai_analysis'; aa=[]
   if inventory: aq+=' where lower(trim(inventory_id))=lower(trim(?))';aa=[inventory]
   names=['AI_status','AI_analyse_datum','AI_provider','AI_model','AI_promptversie','Moderne_Nederlandse_tekst','Samenvatting','AI_datum','Type_akte','AI_goederen','AI_locaties','AI_scheepsnamen','AI_schippers','Reisroute','Scheepsincident','Type_schip','Afmetingen','Lasten','Incident_locatie','Scheepswerf_of_scheepsbouw','AI_analyse_status','AI_wrak','AI_wrak_toelichting']
   for ar in cc.execute(aq,aa).fetchall():
    av={n:ar[i] for i,n in enumerate(names,2)};raw=ar[25]
    if not av.get('Samenvatting'):av['Samenvatting']=_ai_json_value(raw,'Samenvatting','samenvatting')
    if not av.get('Type_akte'):av['Type_akte']=_ai_json_value(raw,'Type Akte','type_akte','type akte')
    if not av.get('Moderne_Nederlandse_tekst'):av['Moderne_Nederlandse_tekst']=_ai_json_value(raw,'Moderne Nederlandse hertaling','Modern Nederlands','modern_nederlands')
    direct_ai[_report_key(ar[0],ar[1])]=av
   cc.close()
  for row in data:
   key=_report_key(row[ii],row[di]);vals=em.get(key,{})
   if key in direct_ai: vals={**vals,**{k:v for k,v in direct_ai[key].items() if k in wanted_ai}}
   row.extend(vals.get(x,'') for x in extras)
  cols=cols+extras
 return title,cols,data
def _report_options(cols,rows,opts=None):
 opts=opts or {}; data=[dict(zip(cols,r)) for r in rows]
 filters=opts.get('filters') or {}
 # v29.240: snelle kolomfilters uit de tabel; bewust niet opgeslagen in rapportinstellingen.
 quick_filters=opts.get('quick_filters') or {}
 filters={**filters,**{k:v for k,v in quick_filters.items() if str(v or '').strip()}}
 for col,val in filters.items():
  val=str(val or '').strip()
  if not val or col not in cols: continue
  low=val.casefold();data=[r for r in data if low in str(r.get(col,'') or '').casefold()]
 group=[c for c in (opts.get('group') or []) if c in cols]
 if group:
  buckets={}
  for r in data:
   key=tuple(str(r.get(c,'') or '') for c in group);b=buckets.setdefault(key,{'Aantal':0,'Inventarisnummers':set(),'Aktenummers':set()});b['Aantal']+=1
   if 'Inventarisnummer' in r and r.get('Inventarisnummer') not in (None,''):b['Inventarisnummers'].add(str(r['Inventarisnummer']))
   if 'Aktenummer' in r and r.get('Aktenummer') not in (None,''):b['Aktenummers'].add(str(r['Aktenummer']))
  n=[]
  for key,b in buckets.items():
   x={c:v for c,v in zip(group,key)};x['Aantal']=b['Aantal'];x['Inventarisnummers']=', '.join(sorted(b['Inventarisnummers']));x['Aktenummers']=', '.join(sorted(b['Aktenummers'],key=lambda z:[int(q) if q.isdigit() else q for q in re.split(r'(\d+)',z)]));n.append(x)
  data=n;cols2=group+['Aantal','Inventarisnummers','Aktenummers']
 else: cols2=list(cols)
 selected=[c for c in (opts.get('columns') or []) if c in cols2]
 if selected: cols2=selected
 sorts=opts.get('sort') or []
 def sval(v):
  if v is None:return (2,'')
  try:return (0,float(v))
  except:return (1,str(v).casefold())
 for spec in reversed(sorts):
  c=spec.get('column');desc=bool(spec.get('desc'))
  if c in cols2:data.sort(key=lambda r:sval(r.get(c)),reverse=desc)
 return cols2,[[r.get(c,'') for c in cols2] for r in data]
def _report_opts_from_query(q):
 try:return json.loads(q.get('opts',['{}'])[0] or '{}')
 except:return {}
def report_xlsx(kind,inventory='',opts=None):
 title,cols,rows=report_rows(kind,inventory,opts);cols,rows=_report_options(cols,rows,opts);wb=Workbook();ws=wb.active;ws.title=title[:31];ws.append(cols)
 for cell in ws[1]: cell.font=Font(bold=True);cell.alignment=Alignment(vertical='top')
 for row in rows: ws.append(row)
 ws.freeze_panes='A2';ws.auto_filter.ref=ws.dimensions
 for col in ws.columns:
  letter=col[0].column_letter;mx=max([len(str(x.value or '')) for x in col[:200]] or [10]);ws.column_dimensions[letter].width=min(max(mx+2,10),55)
 bio=io.BytesIO();wb.save(bio);return title,bio.getvalue()

# ==============================================================================
# MARITIME KNOWLEDGE GRAPH (KÙZU) BACKEND SERVICE (Task T2.2)
# Overkoepelende graaf-API over alle notarissen (55, 59, 85, 119) heen.
# Werkt volledig read-only naast SQLite zonder actieve projectsessie te vereisen.
# ==============================================================================
KUZU_GRAPH_FILE=ROOT/'maritime_knowledge_graph.kuzu'
_KUZU_LOCK=threading.RLock()
_KG_STATS_CACHE={'mtime':None,'data':None}

def _rebase_drive_path(raw_path):
 """Herstel opgeslagen paden wanneer Windows de externe schijf een andere letter geeft (bijv. D:/F: -> E:)."""
 s=str(raw_path or '').strip()
 if not s:return None
 p=Path(s)
 if p.exists():return p
 if len(s)>=3 and s[1]==':' and s[2] in ('\\','/'):
  rebased=Path(ROOT.anchor)/s[3:].lstrip('\\/')
  if rebased.exists():return rebased
 return p

def _resolve_notary_resources(notary_no):
 """Zoek database- en JPG-pad van een willekeurige notaris voor cross-notaris akte-inzage."""
 target_no=str(notary_no or '').strip()
 best_folder=None;meta={}
 if PROJECTS_DIR.is_dir():
  for d in sorted(PROJECTS_DIR.iterdir()):
   if not d.is_dir():continue
   jf=d/'project.json'
   if jf.exists():
    try:
     m=json.loads(jf.read_text(encoding='utf-8'))
     if str(m.get('notary_no') or '').strip()==target_no:
      best_folder=d;meta=m;break
    except Exception:pass
   if d.name.startswith(target_no+'_') and best_folder is None:
    best_folder=d
 if best_folder is None:
  return None
 db_cand=best_folder/'project.db'
 if not db_cand.exists() and meta.get('database'):
  rb=_rebase_drive_path(meta.get('database'))
  if rb and rb.exists():db_cand=rb
 jpg_dir=None
 for key in ('jpg_root','source_root'):
  rp=_rebase_drive_path(meta.get(key))
  if rp and rp.is_dir():
   if key=='jpg_root':jpg_dir=rp;break
   _,aj,_=source_dirs(rp)
   if aj and aj.is_dir():jpg_dir=aj;break
 if jpg_dir is None:
  for cand in (ROOT/target_no, ROOT/'Stadsarchief Amsterdam'/'5075 Notarissen'/'Notarissen gedaan'):
   if cand.is_dir():
    if cand.name==target_no:
     _,aj,_=source_dirs(cand)
     if aj and aj.is_dir():jpg_dir=aj;break
    else:
     for sub in cand.iterdir():
      if sub.is_dir() and sub.name.startswith(target_no+' '):
       _,aj,_=source_dirs(sub)
       if aj and aj.is_dir():jpg_dir=aj;break
 return {
  'notary_no':target_no,
  'notary_name':str(meta.get('notary_name') or best_folder.name),
  'folder':best_folder.name,
  'db_path':db_cand if db_cand.exists() else None,
  'jpg_dir':jpg_dir
 }

def _kuzu_exec(cypher, params=None):
 """Voer een read-only Cypher-query uit op maritime_knowledge_graph.kuzu en geef bestandsgrepen direct vrij."""
 try:
  import kuzu
 except ImportError:
  raise RuntimeError('Python-pakket kuzu is niet geïnstalleerd in deze omgeving.')
 if not KUZU_GRAPH_FILE.exists():
  raise RuntimeError(f'Kennisgraaf niet gevonden op {KUZU_GRAPH_FILE}. Draai eerst ingest_kuzu_graph.py.')
 with _KUZU_LOCK:
  db=None;conn=None;res=None
  try:
   db=kuzu.Database(str(KUZU_GRAPH_FILE),read_only=True)
   conn=kuzu.Connection(db)
   res=conn.execute(cypher,params) if params else conn.execute(cypher)
   rows=[]
   while res.has_next():
    rows.append(res.get_next())
   return rows
  finally:
   try:
    if conn is not None and hasattr(conn,'close'):conn.close()
   except Exception:pass
   try:
    if db is not None and hasattr(db,'close'):db.close()
   except Exception:pass
   del res,conn,db

def _cypher_lit(val):
 return "'" + str(val or '').replace('\\','\\\\').replace("'","\\'") + "'"

def _cypher_in_list(values):
 return '[' + ','.join(_cypher_lit(v) for v in values) + ']'

class _GraphBuilder:
 def __init__(self):
  self.nodes={}
  self.edges={}
 def add_notary(self,number,name=''):
  num=str(number or '').strip()
  if not num:return None
  nid=f'Notary:{num}'
  if nid not in self.nodes:
   lbl=f'Notaris {num}' + (f' · {name}' if name else '')
   self.nodes[nid]={'id':nid,'type':'Notary','key':num,'label':lbl,'props':{'number':num,'name':str(name or '')}}
  elif name and not self.nodes[nid]['props'].get('name'):
   self.nodes[nid]['props']['name']=str(name)
   self.nodes[nid]['label']=f'Notaris {num} · {name}'
  return nid
 def add_deed(self,d_id,notary_no='',inv_id='',deed_no=0,work_date='',year=0,summary='',is_wreck=False,first_text=''):
  did=str(d_id or '').strip()
  if not did:return None
  nid=f'Deed:{did}'
  yr=int(year or 0)
  dno_lbl=str(deed_no)
  if did.startswith('AMS_5075_'):
   parts=did.split('_',3)
   if len(parts)==4:dno_lbl=parts[3]
  lbl=f'{inv_id} #{dno_lbl}' + (f' ({yr})' if yr>0 else '')
  self.nodes[nid]={
   'id':nid,'type':'Deed','key':did,'label':lbl,'is_wreck':bool(is_wreck),
   'props':{
    'deed_id':did,'notary_no':str(notary_no or ''),'inventory_id':str(inv_id or ''),
    'deed_no':dno_lbl,'work_date':str(work_date or ''),'year':yr,
    'summary':str(summary or ''),'is_wreck':bool(is_wreck),'first_text':str(first_text or '')
   }
  }
  return nid
 def add_ship(self,name):
  nm=str(name or '').strip()
  if not nm:return None
  nid=f'Ship:{nm}'
  if nid not in self.nodes:
   self.nodes[nid]={'id':nid,'type':'Ship','key':nm,'label':nm,'props':{'name':nm}}
  return nid
 def add_skipper(self,name):
  nm=str(name or '').strip()
  if not nm:return None
  nid=f'Skipper:{nm}'
  if nid not in self.nodes:
   self.nodes[nid]={'id':nid,'type':'Skipper','key':nm,'label':nm,'props':{'name':nm}}
  return nid
 def add_person(self,name,role=''):
  nm=str(name or '').strip()
  if not nm:return None
  nid=f'Person:{nm}'
  if nid not in self.nodes:
   self.nodes[nid]={'id':nid,'type':'Person','key':nm,'label':nm,'props':{'name':nm,'role':str(role or '')}}
  elif role and not self.nodes[nid]['props'].get('role'):
   self.nodes[nid]['props']['role']=str(role)
  return nid
 def add_location(self,name):
  nm=str(name or '').strip()
  if not nm:return None
  nid=f'Location:{nm}'
  if nid not in self.nodes:
   self.nodes[nid]={'id':nid,'type':'Location','key':nm,'label':nm,'props':{'name':nm}}
  return nid
 def add_cargo(self,name):
  nm=str(name or '').strip()
  if not nm:return None
  nid=f'Cargo:{nm}'
  if nid not in self.nodes:
   self.nodes[nid]={'id':nid,'type':'Cargo','key':nm,'label':nm,'props':{'name':nm}}
  return nid
 def add_edge(self,src,rel,dst,detail=''):
  if not src or not dst:return
  eid=f'{src}->{rel}->{dst}'
  if eid not in self.edges:
   self.edges[eid]={'id':eid,'source':src,'target':dst,'rel':rel,'detail':str(detail or '')}
 def payload(self,meta=None):
  return {'nodes':list(self.nodes.values()),'edges':list(self.edges.values()),'meta':meta or {}}

def _enrich_deeds_subgraph(gb, deed_ids, include_persons=False, edge_cap=75):
 """Verrijk een lijst akte-IDs met hun gekoppelde schepen, schippers, notarissen, havens en lading."""
 dids=[str(x) for x in deed_ids if x][:65]
 if not dids:return
 in_expr=_cypher_in_list(dids)
 for did,nno,nname in _kuzu_exec(f"MATCH (d:Deed)-[:RECORDED_BY]->(ntr:Notary) WHERE d.id IN {in_expr} RETURN d.id, ntr.number, ntr.name"):
  gb.add_edge(f'Deed:{did}','RECORDED_BY',gb.add_notary(nno,nname))
 ships_seen=set();skippers_seen=set()
 for did,sname,raw in _kuzu_exec(f"MATCH (d:Deed)-[r:MENTIONS_SHIP]->(s:Ship) WHERE d.id IN {in_expr} RETURN d.id, s.name, r.raw_name LIMIT {int(edge_cap)*2}"):
  ships_seen.add(sname)
  gb.add_edge(f'Deed:{did}','MENTIONS_SHIP',gb.add_ship(sname),raw or '')
 for did,skname,raw in _kuzu_exec(f"MATCH (d:Deed)-[r:MENTIONS_SKIPPER]->(sk:Skipper) WHERE d.id IN {in_expr} RETURN d.id, sk.name, r.raw_name LIMIT {int(edge_cap)*2}"):
  skippers_seen.add(skname)
  gb.add_edge(f'Deed:{did}','MENTIONS_SKIPPER',gb.add_skipper(skname),raw or '')
 if ships_seen:
  sh_in=_cypher_in_list(list(ships_seen)[:80])
  for skname,sname in _kuzu_exec(f"MATCH (sk:Skipper)-[:COMMANDED]->(s:Ship) WHERE s.name IN {sh_in} RETURN sk.name, s.name LIMIT 80"):
   gb.add_edge(gb.add_skipper(skname),'COMMANDED',gb.add_ship(sname))
 if skippers_seen:
  sk_in=_cypher_in_list(list(skippers_seen)[:80])
  for skname,sname in _kuzu_exec(f"MATCH (sk:Skipper)-[:COMMANDED]->(s:Ship) WHERE sk.name IN {sk_in} RETURN sk.name, s.name LIMIT 80"):
   gb.add_edge(gb.add_skipper(skname),'COMMANDED',gb.add_ship(sname))
 for did,loc in _kuzu_exec(f"MATCH (d:Deed)-[:INVOLVES_LOCATION]->(l:Location) WHERE d.id IN {in_expr} RETURN d.id, l.name LIMIT {int(edge_cap)}"):
  gb.add_edge(f'Deed:{did}','INVOLVES_LOCATION',gb.add_location(loc))
 for did,cg in _kuzu_exec(f"MATCH (d:Deed)-[:CARRIED_CARGO]->(c:Cargo) WHERE d.id IN {in_expr} RETURN d.id, c.name LIMIT {int(edge_cap)}"):
  gb.add_edge(f'Deed:{did}','CARRIED_CARGO',gb.add_cargo(cg))
 if include_persons:
  for did,pname,prole in _kuzu_exec(f"MATCH (d:Deed)-[r:MENTIONS_PERSON]->(p:Person) WHERE d.id IN {in_expr} RETURN d.id, p.name, r.role LIMIT {int(edge_cap)}"):
   gb.add_edge(f'Deed:{did}','MENTIONS_PERSON',gb.add_person(pname,prole),prole or '')

def kg_api_stats():
 if not KUZU_GRAPH_FILE.exists():
  return {'available':False,'error':f'maritime_knowledge_graph.kuzu niet gevonden in {ROOT}'}
 mtime=KUZU_GRAPH_FILE.stat().st_mtime
 if _KG_STATS_CACHE['mtime']==mtime and _KG_STATS_CACHE['data']:
  return _KG_STATS_CACHE['data']
 counts={
  'notaries':int(_kuzu_exec("MATCH (n:Notary) RETURN count(n)")[0][0]),
  'deeds':int(_kuzu_exec("MATCH (d:Deed) RETURN count(d)")[0][0]),
  'wreck_deeds':int(_kuzu_exec("MATCH (d:Deed {is_wreck: true}) RETURN count(d)")[0][0]),
  'ships':int(_kuzu_exec("MATCH (s:Ship) RETURN count(s)")[0][0]),
  'skippers':int(_kuzu_exec("MATCH (sk:Skipper) RETURN count(sk)")[0][0]),
  'persons':int(_kuzu_exec("MATCH (p:Person) RETURN count(p)")[0][0]),
  'locations':int(_kuzu_exec("MATCH (l:Location) RETURN count(l)")[0][0]),
  'cargos':int(_kuzu_exec("MATCH (c:Cargo) RETURN count(c)")[0][0]),
 }
 rel_counts=0
 for rtbl in ('RECORDED_BY','MENTIONS_SHIP','MENTIONS_SKIPPER','COMMANDED','MENTIONS_PERSON','INVOLVES_LOCATION','CARRIED_CARGO'):
  rel_counts+=int(_kuzu_exec(f"MATCH ()-[r:{rtbl}]->() RETURN count(r)")[0][0])
 counts['edges_total']=rel_counts
 top_ships=[{'name':r[0],'mentions':int(r[1])} for r in _kuzu_exec("MATCH (d:Deed)-[:MENTIONS_SHIP]->(s:Ship) RETURN s.name, count(d) AS m ORDER BY m DESC LIMIT 12")]
 top_skippers=[{'name':r[0],'mentions':int(r[1])} for r in _kuzu_exec("MATCH (d:Deed)-[:MENTIONS_SKIPPER]->(sk:Skipper) RETURN sk.name, count(d) AS m ORDER BY m DESC LIMIT 12")]
 top_locations=[{'name':r[0],'mentions':int(r[1])} for r in _kuzu_exec("MATCH (d:Deed)-[:INVOLVES_LOCATION]->(l:Location) RETURN l.name, count(d) AS m ORDER BY m DESC LIMIT 12")]
 top_cargos=[{'name':r[0],'mentions':int(r[1])} for r in _kuzu_exec("MATCH (d:Deed)-[:CARRIED_CARGO]->(c:Cargo) RETURN c.name, count(d) AS m ORDER BY m DESC LIMIT 12")]
 notaries=[]
 for nno,nname,cnt in _kuzu_exec("MATCH (d:Deed)-[:RECORDED_BY]->(ntr:Notary) RETURN ntr.number, ntr.name, count(d) AS c ORDER BY ntr.number"):
  wcnt=_kuzu_exec("MATCH (d:Deed {is_wreck: true})-[:RECORDED_BY]->(ntr:Notary {number: $n}) RETURN count(d)",{'n':str(nno)})[0][0]
  notaries.append({'number':str(nno),'name':str(nname),'deeds':int(cnt),'wrecks':int(wcnt)})
 data={'available':True,'counts':counts,'top_ships':top_ships,'top_skippers':top_skippers,'top_locations':top_locations,'top_cargos':top_cargos,'notaries':notaries}
 _KG_STATS_CACHE['mtime']=mtime;_KG_STATS_CACHE['data']=data
 return data

def _deed_filter_clauses(alias, notary_filter, wrecks_only, year_from, year_to):
 conds=[]
 if notary_filter and notary_filter!='all':
  conds.append(f"{alias}.notary_no = {_cypher_lit(notary_filter)}")
 if wrecks_only:
  conds.append(f"{alias}.is_wreck = true")
 if year_from:
  conds.append(f"{alias}.year >= {int(year_from)}")
 if year_to:
  conds.append(f"{alias}.year <= {int(year_to)}")
 return (' AND '.join(conds)) if conds else ''

def kg_api_preset(kind='wrecks', notary_filter='all', limit=36):
 limit=max(8,min(80,int(limit or 36)))
 gb=_GraphBuilder()
 deed_ids=[]
 ncond=_deed_filter_clauses('d',notary_filter,False,0,0)
 w_extra=(' AND '+ncond) if ncond else ''
 if kind=='wrecks':
  # Geef voorrang aan scheepswrak-akten met rijke schip/schipper-koppelingen, aangevuld met overige wrakdossiers.
  rows=_kuzu_exec(f"MATCH (d:Deed {{is_wreck: true}})-[:MENTIONS_SHIP]->(s:Ship) WHERE true{w_extra} RETURN DISTINCT d.id, d.notary_no, d.inventory_id, d.deed_no, d.work_date, d.year, d.summary, d.is_wreck, d.first_text LIMIT {limit}")
  if len(rows)<limit:
   seen={r[0] for r in rows}
   more=_kuzu_exec(f"MATCH (d:Deed {{is_wreck: true}}) WHERE true{w_extra} RETURN d.id, d.notary_no, d.inventory_id, d.deed_no, d.work_date, d.year, d.summary, d.is_wreck, d.first_text LIMIT {limit*2}")
   for r in more:
    if r[0] not in seen:
     rows.append(r);seen.add(r[0])
     if len(rows)>=limit:break
  for r in rows:
   gb.add_deed(*r);deed_ids.append(r[0])
  _enrich_deeds_subgraph(gb,deed_ids,include_persons=False,edge_cap=70)
 elif kind=='top_ships':
  top=_kuzu_exec(f"MATCH (d:Deed)-[:MENTIONS_SHIP]->(s:Ship) WHERE s.name <> 'Onbekend'{w_extra} RETURN s.name, count(d) AS c ORDER BY c DESC LIMIT 12")
  snames=[r[0] for r in top]
  for sn in snames:gb.add_ship(sn)
  if snames:
   sin=_cypher_in_list(snames)
   rows=_kuzu_exec(f"MATCH (d:Deed)-[r:MENTIONS_SHIP]->(s:Ship) WHERE s.name IN {sin}{w_extra} RETURN d.id, d.notary_no, d.inventory_id, d.deed_no, d.work_date, d.year, d.summary, d.is_wreck, d.first_text, s.name, r.raw_name LIMIT {limit*2}")
   for r in rows:
    gb.add_deed(*r[:9]);gb.add_edge(f'Deed:{r[0]}','MENTIONS_SHIP',gb.add_ship(r[9]),r[10] or '')
    deed_ids.append(r[0])
   _enrich_deeds_subgraph(gb,list(dict.fromkeys(deed_ids))[:limit],include_persons=False,edge_cap=55)
 elif kind=='command_network':
  top_sk=_kuzu_exec("MATCH (sk:Skipper)-[:COMMANDED]->(s:Ship) RETURN sk.name, count(s) AS c ORDER BY c DESC LIMIT 18")
  sknames=[r[0] for r in top_sk]
  if sknames:
   skin=_cypher_in_list(sknames)
   for skn,sn in _kuzu_exec(f"MATCH (sk:Skipper)-[:COMMANDED]->(s:Ship) WHERE sk.name IN {skin} RETURN sk.name, s.name LIMIT 70"):
    gb.add_edge(gb.add_skipper(skn),'COMMANDED',gb.add_ship(sn))
   rows=_kuzu_exec(f"MATCH (d:Deed)-[r:MENTIONS_SKIPPER]->(sk:Skipper) WHERE sk.name IN {skin}{w_extra} RETURN d.id, d.notary_no, d.inventory_id, d.deed_no, d.work_date, d.year, d.summary, d.is_wreck, d.first_text, sk.name, r.raw_name LIMIT {limit}")
   for r in rows:
    gb.add_deed(*r[:9]);gb.add_edge(f'Deed:{r[0]}','MENTIONS_SKIPPER',gb.add_skipper(r[9]),r[10] or '')
    deed_ids.append(r[0])
   _enrich_deeds_subgraph(gb,deed_ids,include_persons=False,edge_cap=45)
 elif kind=='cargo_routes':
  top_cg=_kuzu_exec(f"MATCH (d:Deed)-[:CARRIED_CARGO]->(c:Cargo) WHERE true{w_extra} RETURN c.name, count(d) AS m ORDER BY m DESC LIMIT 10")
  cnames=[r[0] for r in top_cg]
  if cnames:
   cin=_cypher_in_list(cnames)
   rows=_kuzu_exec(f"MATCH (d:Deed)-[:CARRIED_CARGO]->(c:Cargo) WHERE c.name IN {cin}{w_extra} RETURN d.id, d.notary_no, d.inventory_id, d.deed_no, d.work_date, d.year, d.summary, d.is_wreck, d.first_text, c.name LIMIT {limit}")
   for r in rows:
    gb.add_deed(*r[:9]);gb.add_edge(f'Deed:{r[0]}','CARRIED_CARGO',gb.add_cargo(r[9]))
    deed_ids.append(r[0])
   _enrich_deeds_subgraph(gb,deed_ids,include_persons=False,edge_cap=55)
 return gb.payload({'preset':kind,'notary':notary_filter})

def kg_api_search(q_str='', entity_type='all', notary_filter='all', wrecks_only=False, year_from=0, year_to=0, limit=45):
 q_clean=str(q_str or '').strip()
 q_low=q_clean.lower()
 limit=max(10,min(100,int(limit or 45)))
 et=str(entity_type or 'all').strip()
 if not q_low:
  if wrecks_only:
   return kg_api_preset('wrecks',notary_filter,limit)
  if et=='Ship':return kg_api_preset('top_ships',notary_filter,limit)
  if et=='Skipper':return kg_api_preset('command_network',notary_filter,limit)
  if et in ('Cargo','Location'):return kg_api_preset('cargo_routes',notary_filter,limit)
  return kg_api_preset('wrecks',notary_filter,limit)

 gb=_GraphBuilder()
 d_where=_deed_filter_clauses('d',notary_filter,wrecks_only,year_from,year_to)
 d_and=(' AND '+d_where) if d_where else ''
 deed_ids=[]
 params={'q':q_low}

 if et in ('all','Ship'):
  for (sname,) in _kuzu_exec("MATCH (s:Ship) WHERE lower(s.name) CONTAINS $q RETURN s.name LIMIT 25",params):
   gb.add_ship(sname)
  for r in _kuzu_exec(f"MATCH (d:Deed)-[rel:MENTIONS_SHIP]->(s:Ship) WHERE (lower(s.name) CONTAINS $q OR lower(rel.raw_name) CONTAINS $q){d_and} RETURN d.id, d.notary_no, d.inventory_id, d.deed_no, d.work_date, d.year, d.summary, d.is_wreck, d.first_text, s.name, rel.raw_name LIMIT {limit}",params):
   gb.add_deed(*r[:9]);gb.add_edge(f'Deed:{r[0]}','MENTIONS_SHIP',gb.add_ship(r[9]),r[10] or '');deed_ids.append(r[0])

 if et in ('all','Skipper'):
  for (skname,) in _kuzu_exec("MATCH (sk:Skipper) WHERE lower(sk.name) CONTAINS $q RETURN sk.name LIMIT 25",params):
   gb.add_skipper(skname)
  for r in _kuzu_exec(f"MATCH (d:Deed)-[rel:MENTIONS_SKIPPER]->(sk:Skipper) WHERE (lower(sk.name) CONTAINS $q OR lower(rel.raw_name) CONTAINS $q){d_and} RETURN d.id, d.notary_no, d.inventory_id, d.deed_no, d.work_date, d.year, d.summary, d.is_wreck, d.first_text, sk.name, rel.raw_name LIMIT {limit}",params):
   gb.add_deed(*r[:9]);gb.add_edge(f'Deed:{r[0]}','MENTIONS_SKIPPER',gb.add_skipper(r[9]),r[10] or '');deed_ids.append(r[0])
  for skn,sn in _kuzu_exec("MATCH (sk:Skipper)-[:COMMANDED]->(s:Ship) WHERE lower(sk.name) CONTAINS $q OR lower(s.name) CONTAINS $q RETURN sk.name, s.name LIMIT 40",params):
   gb.add_edge(gb.add_skipper(skn),'COMMANDED',gb.add_ship(sn))

 if et in ('all','Person'):
  for r in _kuzu_exec(f"MATCH (d:Deed)-[rel:MENTIONS_PERSON]->(p:Person) WHERE lower(p.name) CONTAINS $q{d_and} RETURN d.id, d.notary_no, d.inventory_id, d.deed_no, d.work_date, d.year, d.summary, d.is_wreck, d.first_text, p.name, rel.role LIMIT {limit}",params):
   gb.add_deed(*r[:9]);gb.add_edge(f'Deed:{r[0]}','MENTIONS_PERSON',gb.add_person(r[9],r[10]),r[10] or '');deed_ids.append(r[0])

 if et in ('all','Location'):
  for r in _kuzu_exec(f"MATCH (d:Deed)-[:INVOLVES_LOCATION]->(l:Location) WHERE lower(l.name) CONTAINS $q{d_and} RETURN d.id, d.notary_no, d.inventory_id, d.deed_no, d.work_date, d.year, d.summary, d.is_wreck, d.first_text, l.name LIMIT {limit}",params):
   gb.add_deed(*r[:9]);gb.add_edge(f'Deed:{r[0]}','INVOLVES_LOCATION',gb.add_location(r[9]));deed_ids.append(r[0])

 if et in ('all','Cargo'):
  for r in _kuzu_exec(f"MATCH (d:Deed)-[:CARRIED_CARGO]->(c:Cargo) WHERE lower(c.name) CONTAINS $q{d_and} RETURN d.id, d.notary_no, d.inventory_id, d.deed_no, d.work_date, d.year, d.summary, d.is_wreck, d.first_text, c.name LIMIT {limit}",params):
   gb.add_deed(*r[:9]);gb.add_edge(f'Deed:{r[0]}','CARRIED_CARGO',gb.add_cargo(r[9]));deed_ids.append(r[0])

 if et in ('all','Deed'):
  for r in _kuzu_exec(f"MATCH (d:Deed) WHERE (lower(d.summary) CONTAINS $q OR lower(d.first_text) CONTAINS $q OR lower(d.id) CONTAINS $q OR lower(d.inventory_id) CONTAINS $q){d_and} RETURN d.id, d.notary_no, d.inventory_id, d.deed_no, d.work_date, d.year, d.summary, d.is_wreck, d.first_text LIMIT {limit}",params):
   gb.add_deed(*r);deed_ids.append(r[0])

 if et in ('all','Notary'):
  for nno,nname in _kuzu_exec("MATCH (ntr:Notary) WHERE lower(ntr.name) CONTAINS $q OR ntr.number = $q RETURN ntr.number, ntr.name",params):
   gb.add_notary(nno,nname)

 unique_deeds=list(dict.fromkeys(deed_ids))[:55]
 _enrich_deeds_subgraph(gb,unique_deeds,include_persons=(et=='Person'),edge_cap=60)
 return gb.payload({'query':q_clean,'type':et,'notary':notary_filter,'wrecks_only':bool(wrecks_only)})

def kg_api_expand(node_id, limit=40):
 raw=str(node_id or '').strip()
 if ':' not in raw:
  raise ValueError('Ongeldig node_id formaat (verwacht Type:Sleutel)')
 ntype,key=raw.split(':',1)
 limit=max(10,min(80,int(limit or 40)))
 gb=_GraphBuilder()
 p={'k':key}
 deed_ids=[]
 if ntype=='Deed':
  rows=_kuzu_exec("MATCH (d:Deed {id: $k}) RETURN d.id, d.notary_no, d.inventory_id, d.deed_no, d.work_date, d.year, d.summary, d.is_wreck, d.first_text",p)
  for r in rows:
   gb.add_deed(*r);deed_ids.append(r[0])
  _enrich_deeds_subgraph(gb,deed_ids,include_persons=True,edge_cap=limit)
 elif ntype=='Ship':
  gb.add_ship(key)
  for skn in _kuzu_exec("MATCH (sk:Skipper)-[:COMMANDED]->(s:Ship {name: $k}) RETURN sk.name LIMIT 30",p):
   gb.add_edge(gb.add_skipper(skn[0]),'COMMANDED',f'Ship:{key}')
  for r in _kuzu_exec(f"MATCH (d:Deed)-[rel:MENTIONS_SHIP]->(s:Ship {{name: $k}}) RETURN d.id, d.notary_no, d.inventory_id, d.deed_no, d.work_date, d.year, d.summary, d.is_wreck, d.first_text, rel.raw_name LIMIT {limit}",p):
   gb.add_deed(*r[:9]);gb.add_edge(f'Deed:{r[0]}','MENTIONS_SHIP',f'Ship:{key}',r[9] or '');deed_ids.append(r[0])
  _enrich_deeds_subgraph(gb,deed_ids[:30],include_persons=False,edge_cap=35)
 elif ntype=='Skipper':
  gb.add_skipper(key)
  for sn in _kuzu_exec("MATCH (sk:Skipper {name: $k})-[:COMMANDED]->(s:Ship) RETURN s.name LIMIT 30",p):
   gb.add_edge(f'Skipper:{key}','COMMANDED',gb.add_ship(sn[0]))
  for r in _kuzu_exec(f"MATCH (d:Deed)-[rel:MENTIONS_SKIPPER]->(sk:Skipper {{name: $k}}) RETURN d.id, d.notary_no, d.inventory_id, d.deed_no, d.work_date, d.year, d.summary, d.is_wreck, d.first_text, rel.raw_name LIMIT {limit}",p):
   gb.add_deed(*r[:9]);gb.add_edge(f'Deed:{r[0]}','MENTIONS_SKIPPER',f'Skipper:{key}',r[9] or '');deed_ids.append(r[0])
  _enrich_deeds_subgraph(gb,deed_ids[:30],include_persons=False,edge_cap=35)
 elif ntype=='Person':
  gb.add_person(key)
  for r in _kuzu_exec(f"MATCH (d:Deed)-[rel:MENTIONS_PERSON]->(p:Person {{name: $k}}) RETURN d.id, d.notary_no, d.inventory_id, d.deed_no, d.work_date, d.year, d.summary, d.is_wreck, d.first_text, rel.role LIMIT {limit}",p):
   gb.add_deed(*r[:9]);gb.add_edge(f'Deed:{r[0]}','MENTIONS_PERSON',f'Person:{key}',r[9] or '');deed_ids.append(r[0])
  _enrich_deeds_subgraph(gb,deed_ids[:25],include_persons=False,edge_cap=30)
 elif ntype=='Location':
  gb.add_location(key)
  for r in _kuzu_exec(f"MATCH (d:Deed)-[:INVOLVES_LOCATION]->(l:Location {{name: $k}}) RETURN d.id, d.notary_no, d.inventory_id, d.deed_no, d.work_date, d.year, d.summary, d.is_wreck, d.first_text LIMIT {limit}",p):
   gb.add_deed(*r);gb.add_edge(f'Deed:{r[0]}','INVOLVES_LOCATION',f'Location:{key}');deed_ids.append(r[0])
  _enrich_deeds_subgraph(gb,deed_ids[:25],include_persons=False,edge_cap=30)
 elif ntype=='Cargo':
  gb.add_cargo(key)
  for r in _kuzu_exec(f"MATCH (d:Deed)-[:CARRIED_CARGO]->(c:Cargo {{name: $k}}) RETURN d.id, d.notary_no, d.inventory_id, d.deed_no, d.work_date, d.year, d.summary, d.is_wreck, d.first_text LIMIT {limit}",p):
   gb.add_deed(*r);gb.add_edge(f'Deed:{r[0]}','CARRIED_CARGO',f'Cargo:{key}');deed_ids.append(r[0])
  _enrich_deeds_subgraph(gb,deed_ids[:25],include_persons=False,edge_cap=30)
 elif ntype=='Notary':
  nrows=_kuzu_exec("MATCH (ntr:Notary {number: $k}) RETURN ntr.number, ntr.name",p)
  gb.add_notary(key,nrows[0][1] if nrows else '')
  for r in _kuzu_exec(f"MATCH (d:Deed {{is_wreck: true}})-[:RECORDED_BY]->(ntr:Notary {{number: $k}}) RETURN d.id, d.notary_no, d.inventory_id, d.deed_no, d.work_date, d.year, d.summary, d.is_wreck, d.first_text LIMIT {limit}",p):
   gb.add_deed(*r);gb.add_edge(f'Deed:{r[0]}','RECORDED_BY',f'Notary:{key}');deed_ids.append(r[0])
  if len(deed_ids)<limit//2:
   for r in _kuzu_exec(f"MATCH (d:Deed)-[:RECORDED_BY]->(ntr:Notary {{number: $k}}) WHERE exists((d)-[:MENTIONS_SHIP]->(:Ship)) RETURN d.id, d.notary_no, d.inventory_id, d.deed_no, d.work_date, d.year, d.summary, d.is_wreck, d.first_text LIMIT {limit-len(deed_ids)}",p):
    gb.add_deed(*r);gb.add_edge(f'Deed:{r[0]}','RECORDED_BY',f'Notary:{key}');deed_ids.append(r[0])
  _enrich_deeds_subgraph(gb,deed_ids[:30],include_persons=False,edge_cap=35)
 return gb.payload({'expanded':raw})

def kg_api_deed_preview(deed_id):
 did=str(deed_id or '').strip()
 if did.startswith('Deed:'):did=did.split(':',1)[1]
 krows=_kuzu_exec("MATCH (d:Deed {id: $id}) RETURN d.id, d.notary_no, d.inventory_id, d.deed_no, d.work_date, d.year, d.summary, d.is_wreck, d.first_text",{'id':did})
 if not krows:
  raise ValueError(f'Akte {did} niet gevonden in kennisgraaf.')
 kd=krows[0]
 notary_no=str(kd[1] or '')
 inv_id=str(kd[2] or '')
 dno_str=did.split('_',3)[3] if did.startswith('AMS_5075_') and len(did.split('_',3))==4 else str(kd[3])
 dno_num=deed_no_value(dno_str)

 res=_resolve_notary_resources(notary_no)
 same_active=bool(SESSION_PROJECT_OPEN and str(NOTARY_NO)==notary_no)
 out={
  'deed_id':did,'notary_no':notary_no,'notary_name':res['notary_name'] if res else '',
  'folder':res['folder'] if res else '','inventory_id':inv_id,'deed_no':dno_num,'deed_no_label':dno_str,
  'work_date':str(kd[4] or ''),'year':int(kd[5] or 0),'summary':str(kd[6] or ''),
  'is_wreck':bool(kd[7]),'first_text':str(kd[8] or ''),'source_text':'','modern_nederlands':'',
  'type_akte':'','reisroute':'','scheepsincident':'','ai_wrak_toelichting':'',
  'pages':[],'same_active_project':same_active,'jpg_available':bool(res and res.get('jpg_dir'))
 }
 if res and res.get('db_path') and Path(res['db_path']).exists():
  rc=sqlite3.connect(f"file:{Path(res['db_path']).as_posix()}?mode=ro",uri=True,timeout=5)
  rc.row_factory=sqlite3.Row
  try:
   tables={r[0] for r in rc.execute("SELECT name FROM sqlite_master WHERE type='table'")}
   drow=rc.execute("SELECT * FROM deeds WHERE inventory_id=? AND (deed_no=? OR CAST(deed_no AS TEXT)=?) LIMIT 1",(inv_id,dno_num,dno_str)).fetchone()
   if drow:
    dkeys=set(drow.keys())
    out['source_text']=str(drow['source_text'] or '') if 'source_text' in dkeys else ''
    out['work_date']=str(drow['work_date'] or out['work_date']) if 'work_date' in dkeys else out['work_date']
    out['start_file']=str(drow['start_file'] or '') if 'start_file' in dkeys else ''
    out['page_count']=int(drow['page_count'] or 0) if 'page_count' in dkeys else 0
    out['line_count']=int(drow['line_count'] or 0) if 'line_count' in dkeys else 0
   if 'deed_pages' in tables and 'pages' in tables:
    prows=rc.execute("""SELECT p.id, p.jpg, p.scan, p.side
                        FROM deed_pages dp JOIN pages p ON p.id = dp.page_id
                        WHERE dp.inventory_id=? AND (dp.deed_no=? OR CAST(dp.deed_no AS TEXT)=?)
                        ORDER BY dp.seq""",(inv_id,dno_num,dno_str)).fetchall()
    for pr in prows:
     jname=Path(str(pr['jpg'] or '')).name
     out['pages'].append({'id':pr['id'],'jpg':jname,'scan':pr['scan'],'side':pr['side']})
   if not out['pages'] and out.get('start_file'):
    j0=Path(out['start_file']).with_suffix('.jpg').name
    out['pages'].append({'id':None,'jpg':j0,'scan':'','side':''})
   if 'deed_ai_analysis' in tables:
    ai_cols={r[1] for r in rc.execute("PRAGMA table_info(deed_ai_analysis)")}
    arow=rc.execute("SELECT * FROM deed_ai_analysis WHERE inventory_id=? AND (deed_no=? OR CAST(deed_no AS TEXT)=?) LIMIT 1",(inv_id,dno_num,dno_str)).fetchone()
    if arow:
     for k in ('samenvatting','modern_nederlands','type_akte','reisroute','scheepsincident','ai_wrak_toelichting'):
      if k in ai_cols and arow[k]:
       if k=='samenvatting':out['summary']=str(arow[k])
       else:out[k]=str(arow[k])
  finally:
   rc.close()
 return out

def kg_api_deed_scan(notary_no, jpg_name, maxw=900):
 res=_resolve_notary_resources(notary_no)
 if not res or not res.get('jpg_dir'):
  return None
 safe_name=Path(unquote(str(jpg_name or ''))).name
 if not safe_name:return None
 p=Path(res['jpg_dir'])/safe_name
 if not p.exists():
  # Case-insensitive fallback voor .JPG / .jpg
  low=safe_name.lower()
  hit=next((x for x in Path(res['jpg_dir']).iterdir() if x.is_file() and x.name.lower()==low),None)
  if hit is None:return None
  p=hit
 maxw=int(maxw or 0)
 if maxw<=0:
  return p.read_bytes()
 maxw=max(320,min(2200,maxw))
 st=p.stat()
 key=f"kg_{res['notary_no']}_"+re.sub(r'[^A-Za-z0-9_.-]+','_',p.stem)+f'_{st.st_size}_{int(st.st_mtime)}_{maxw}.jpg'
 tp=THUMB_DIR/key
 if tp.exists():return tp.read_bytes()
 with Image.open(p) as im:
  im=im.convert('RGB')
  if im.width>maxw:
   nh=max(1,round(im.height*maxw/im.width))
   im.thumbnail((maxw,nh),Image.Resampling.LANCZOS)
  buf=io.BytesIO()
  im.save(buf,'JPEG',quality=80,optimize=True)
  data=buf.getvalue()
  try:
   tmp=tp.with_suffix('.tmp');tmp.write_bytes(data);tmp.replace(tp)
  except Exception:pass
  return data

# ==============================================================================
# PROBABILISTIC NAME MATCHING & TRIANGULATION (ENTITY RESOLUTION) API
# ==============================================================================
_ER_LOCK=threading.RLock()

def _load_er_module():
 """Importeer entity_resolution.py vanuit de hoofdmap zonder vaste schijfletter."""
 import importlib,sys
 er_dir=str(ROOT)
 if er_dir not in sys.path:sys.path.insert(0,er_dir)
 if 'entity_resolution' in sys.modules:
  return sys.modules['entity_resolution']
 return importlib.import_module('entity_resolution')

def er_apply_to_graph():
 """Herbouw Kùzu kennisgraaf met bevestigde en goedgekeurde naam-aliassen."""
 import importlib,sys
 er_dir=str(ROOT)
 if er_dir not in sys.path:sys.path.insert(0,er_dir)
 with _ER_LOCK:
  with _KUZU_LOCK:
   if 'ingest_kuzu_graph' in sys.modules:
    ing=importlib.reload(sys.modules['ingest_kuzu_graph'])
   else:
    ing=importlib.import_module('ingest_kuzu_graph')
   t0=time.time()
   ing.run_ingestion()
   _KG_STATS_CACHE['mtime']=None
   _KG_STATS_CACHE['data']=None
   stats=kg_api_stats()
   return {'ok':True,'duration_sec':round(time.time()-t0,2),'graph_stats':stats}

class H(BaseHTTPRequestHandler):
 def out(self,b,t='text/html; charset=utf-8',code=200,cache=False):
  self.send_response(code);self.send_header('Content-Type',t)
  if cache:
   self.send_header('Cache-Control','public, max-age=300')
  else:
   self.send_header('Cache-Control','no-store, no-cache, must-revalidate, max-age=0');self.send_header('Pragma','no-cache')
  self.send_header('Content-Length',str(len(b)));self.end_headers()
  try:self.wfile.write(b)
  except (BrokenPipeError,ConnectionResetError,ConnectionAbortedError,OSError):pass
 def do_GET(self):
  # Alleen project-open is exclusief. Alle overige GETs blijven onderling parallel.
  _u0=urlparse(self.path);_exclusive=(_u0.path in ('/api/project-open','/api/project-prepare','/api/project-new','/api/project-close','/api/select-source-root','/api/project-relink','/api/project-reimport','/api/select-project-path','/api/project-paths-save'))
  _project_request_enter(_exclusive)
  try:return self._do_GET_impl()
  finally:_project_request_exit(_exclusive)
 def _do_GET_impl(self):
  u=urlparse(self.path);q=parse_qs(u.query)
  if u.path=='/':
   try:return self.out(Path(__file__).with_name('viewer.html').read_bytes())
   except Exception:return self.out(HTML.encode())
  if u.path=='/api/graph/stats':
   try:return self.out(json.dumps(kg_api_stats(),ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'available':False,'error':str(e)},ensure_ascii=False).encode(),'application/json',500)
  if u.path=='/api/graph/preset':
   try:
    kind=q.get('kind',['wrecks'])[0].strip();notary=q.get('notary',['all'])[0].strip();lim=int(q.get('limit',['36'])[0] or 36)
    return self.out(json.dumps(kg_api_preset(kind,notary,lim),ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/graph/search':
   try:
    term=q.get('q',[''])[0];etype=q.get('type',['all'])[0];notary=q.get('notary',['all'])[0]
    wo=q.get('wrecks_only',['0'])[0] in ('1','true','yes','Y')
    yfrom=int(q.get('year_from',['0'])[0] or 0);yto=int(q.get('year_to',['0'])[0] or 0)
    lim=int(q.get('limit',['45'])[0] or 45)
    return self.out(json.dumps(kg_api_search(term,etype,notary,wo,yfrom,yto,lim),ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/graph/expand':
   try:
    nid=q.get('node_id',[''])[0];lim=int(q.get('limit',['40'])[0] or 40)
    return self.out(json.dumps(kg_api_expand(nid,lim),ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/graph/deed-preview':
   try:
    did=q.get('id',[''])[0]
    return self.out(json.dumps(kg_api_deed_preview(did),ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/graph/deed-scan':
   try:
    nno=q.get('notary',[''])[0];jname=q.get('name',[''])[0];mw=int(q.get('w',['900'])[0] or 900)
    data=kg_api_deed_scan(nno,jname,mw)
    return self.out(data,'image/jpeg',cache=True) if data is not None else self.out(b'not found','text/plain',404)
   except Exception as e:return self.out(('scan fout: '+str(e)).encode(),'text/plain',500)
  if u.path=='/api/er/summary':
   try:
    er=_load_er_module()
    with _ER_LOCK:res=er.get_er_summary(ROOT)
    return self.out(json.dumps(res,ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'available':False,'error':str(e)},ensure_ascii=False).encode(),'application/json',500)
  if u.path=='/api/er/pairs':
   try:
    er=_load_er_module()
    etype=q.get('type',['all'])[0].strip()
    bucket=q.get('bucket',['needs_review'])[0].strip()
    term=q.get('q',[''])[0]
    min_sc=int(q.get('min_score',['0'])[0] or 0)
    lim=int(q.get('limit',['80'])[0] or 80)
    off=int(q.get('offset',['0'])[0] or 0)
    with _ER_LOCK:res=er.query_er_pairs(ROOT,entity_type=etype,bucket=bucket,q=term,min_score=min_sc,limit=lim,offset=off)
    return self.out(json.dumps(res,ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'available':False,'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/er/pair-detail':
   try:
    er=_load_er_module()
    pid=int(q.get('pair_id',['0'])[0] or 0)
    with _ER_LOCK:res=er.get_er_pair_detail(pid,ROOT)
    if res is None:return self.out(json.dumps({'error':'Pair niet gevonden'}).encode(),'application/json',404)
    return self.out(json.dumps(res,ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/app-version':return self.out(json.dumps({'version':'29.345','port':self.server.server_address[1],'session_id':SESSION_ID,'pid':os.getpid()}).encode(),'application/json')
  if u.path=='/api/reports':
   c=con();vr=c.execute('select variant_id,title,base_report from report_variants order by title collate nocase').fetchall();c.close();items=[{'id':k,'title':v[0],'base':k,'custom':False} for k,v in REPORT_DEFS.items()]+[{'id':x[0],'title':x[1],'base':x[2],'custom':True} for x in vr];return self.out(json.dumps({'reports':items},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/report-key-diagnose':
   try:
    inv=q.get('inv',[''])[0].strip();c=con()
    def norm_inv(v):return str(v if v is not None else '').strip().casefold()
    def norm_no(v):
     raw=str(v if v is not None else '').strip()
     try:
      f=float(raw.replace(',','.'))
      return str(int(f)) if f.is_integer() else (('%0.12f'%f).rstrip('0').rstrip('.'))
     except:return raw
    dsql="select inventory_id,deed_no,typeof(deed_no) as no_type from deeds";asql="select inventory_id,deed_no,typeof(deed_no) as no_type,status,samenvatting,type_akte from deed_ai_analysis";args=[]
    if inv:
     dsql+=" where lower(trim(inventory_id))=lower(trim(?))";asql+=" where lower(trim(inventory_id))=lower(trim(?))";args=[inv]
    drows=c.execute(dsql,args).fetchall();arows=c.execute(asql,args).fetchall()
    amap={}
    for r in arows:amap.setdefault((norm_inv(r[0]),norm_no(r[1])),[]).append(r)
    exact={(str(r[0]),str(r[1])) for r in arows}
    rows=[];matched=exact_matched=0
    for d in drows:
     k=(norm_inv(d[0]),norm_no(d[1]));aa=amap.get(k,[]);m=bool(aa);matched+=int(m);em=(str(d[0]),str(d[1])) in exact;exact_matched+=int(em)
     a=aa[0] if aa else None
     rows.append({'deeds_inventory_id':d[0],'deeds_deed_no':d[1],'deeds_deed_no_type':d[2],'genormaliseerde_sleutel':k[0]+' | '+k[1],'exacte_match':em,'genormaliseerde_match':m,'ai_inventory_id':a[0] if a else None,'ai_deed_no':a[1] if a else None,'ai_deed_no_type':a[2] if a else None,'ai_status':a[3] if a else None,'samenvatting_gevuld':bool(a and str(a[4] or '').strip()),'type_akte_gevuld':bool(a and str(a[5] or '').strip())})
    # AI-rijen waarvoor geen overeenkomstige akte bestaat, plus decimalen zoals 220.1.
    dkeys={(norm_inv(r[0]),norm_no(r[1])) for r in drows}
    orphan=[{'ai_inventory_id':r[0],'ai_deed_no':r[1],'ai_deed_no_type':r[2],'genormaliseerde_sleutel':norm_inv(r[0])+' | '+norm_no(r[1])} for r in arows if (norm_inv(r[0]),norm_no(r[1])) not in dkeys]
    split=[x for x in rows if '.' in str(x['deeds_deed_no']) or (x['ai_deed_no'] is not None and '.' in str(x['ai_deed_no']))]
    c.close();data={'database':str(DB),'inventory_filter':inv or 'ALLE','counts':{'akten':len(drows),'ai_rijen':len(arows),'exacte_matches':exact_matched,'genormaliseerde_matches':matched,'zonder_ai_match':len(drows)-matched,'ai_zonder_akte_match':len(orphan),'gesplitste_akten':len(split)},'rows':rows[:500],'split_rows':split[:100],'ai_zonder_akte':orphan[:100]}
    return self.out(json.dumps(data,ensure_ascii=False,indent=2,default=str).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/report-ai-diagnose':
   try:
    inv=q.get('inv',[''])[0].strip();c=con()
    schema=[dict(name=x[1],type=x[2],pk=x[5]) for x in c.execute('pragma table_info(deed_ai_analysis)').fetchall()]
    wh=' where inventory_id=?' if inv else '';args=[inv] if inv else []
    total=c.execute('select count(*) from deed_ai_analysis'+wh,args).fetchone()[0]
    ok=c.execute("select count(*) from deed_ai_analysis"+wh+(" and " if wh else " where ")+"lower(coalesce(status,'')) in ('ok','success','succes','successful','done','gereed')",args).fetchone()[0]
    summ=c.execute('select count(*) from deed_ai_analysis'+wh+(" and " if wh else " where ")+"coalesce(trim(samenvatting),'')<>''",args).fetchone()[0]
    typ=c.execute('select count(*) from deed_ai_analysis'+wh+(" and " if wh else " where ")+"coalesce(trim(type_akte),'')<>''",args).fetchone()[0]
    raw=c.execute('select count(*) from deed_ai_analysis'+wh+(" and " if wh else " where ")+"coalesce(trim(raw_json),'')<>''",args).fetchone()[0]
    invrows=c.execute("select inventory_id,count(*),sum(case when coalesce(trim(samenvatting),'')<>'' then 1 else 0 end),sum(case when coalesce(trim(type_akte),'')<>'' then 1 else 0 end),sum(case when coalesce(trim(raw_json),'')<>'' then 1 else 0 end) from deed_ai_analysis group by inventory_id order by inventory_id").fetchall()
    samples=[]
    sql="select inventory_id,deed_no,status,model,analyzed_at,samenvatting,type_akte,raw_json from deed_ai_analysis"+wh+" order by inventory_id,deed_no limit 12"
    for r in c.execute(sql,args).fetchall():
     keys=[];rawvals={}
     try:
      z=json.loads(r[7] or '{}');keys=list(z.keys()) if isinstance(z,dict) else []
      if isinstance(z,dict):
       for k,v in z.items():
        nk=re.sub(r'[^a-z0-9]','',str(k).casefold())
        if nk in ('samenvatting','typeakte','modernnederlands','modernenederlandsehertaling'):rawvals[k]=v
     except Exception as e: keys=['JSON FOUT: '+str(e)]
     samples.append({'inventory_id':r[0],'deed_no':r[1],'status':r[2],'model':r[3],'analyzed_at':r[4],'samenvatting':r[5],'type_akte':r[6],'raw_json_keys':keys,'relevante_raw_json':rawvals})
    c.close();data={'database':str(DB),'inventory_filter':inv or 'ALLE','schema':schema,'counts':{'ai_rows':total,'succes_status':ok,'samenvatting_kolom_gevuld':summ,'type_akte_kolom_gevuld':typ,'raw_json_gevuld':raw},'per_inventory':[{'inventory_id':x[0],'ai_rows':x[1],'samenvatting':x[2] or 0,'type_akte':x[3] or 0,'raw_json':x[4] or 0} for x in invrows],'samples':samples}
    return self.out(json.dumps(data,ensure_ascii=False,indent=2,default=str).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/report-settings':
   try:
    kind=q.get('report',['akten'])[0];c=con();vr=c.execute('select title,base_report,settings_json,updated_at from report_variants where variant_id=?',(kind,)).fetchone();row=c.execute('select settings_json,updated_at from report_settings where report_id=?',(kind,)).fetchone() if not vr else None;c.close();
    if vr:return self.out(json.dumps({'saved':True,'settings':json.loads(vr[2] or '{}'),'updated_at':vr[3],'custom':True,'title':vr[0],'base':vr[1]},ensure_ascii=False).encode(),'application/json')
    data=json.loads(row[0]) if row and row[0] else {};data['saved']=bool(row);data['updated_at']=(row[1] if row else None);return self.out(json.dumps(data,ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/report-pipeline-diagnose':
   try:
    kind=q.get('report',['akten'])[0];inv=q.get('inv',[''])[0];opts=_report_opts_from_query(q)
    title,cols,rows=report_rows(kind,inv,opts);before=len(rows);d0=[dict(zip(cols,r)) for r in rows]
    f=opts.get('filters') or {};kept=d0
    for col,val in f.items():
     val=str(val or '').strip()
     if val and col in cols:kept=[r for r in kept if val.casefold() in str(r.get(col,'') or '').casefold()]
    sample=[]
    for r in d0[:500]:
     ok=True;reasons=[]
     for col,val in f.items():
      val=str(val or '').strip()
      if val and col in cols:
       hit=val.casefold() in str(r.get(col,'') or '').casefold();ok=ok and hit
       if not hit:reasons.append(col+' bevat niet '+val)
     sample.append({'Inventarisnummer':r.get('Inventarisnummer'),'Aktenummer':r.get('Aktenummer'),'Samenvatting_gevuld':bool(str(r.get('Samenvatting','') or '').strip()),'Type_akte':r.get('Type_akte',''),'Maritiem_analyse':r.get('Maritiem_analyse',''),'blijft_na_filters':ok,'reden_uitval':'; '.join(reasons)})
    return self.out(json.dumps({'filters':f,'sort':opts.get('sort') or [],'group':opts.get('group') or [],'columns':opts.get('columns') or [],'extra_fields':opts.get('extra_fields') or [],'before':before,'after':len(kept),'sample':sample[:200]},ensure_ascii=False,default=str).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/report-preview':
   try:
    kind=q.get('report',['akten'])[0];inv=q.get('inv',[''])[0];opts=_report_opts_from_query(q);title,cols,rows=report_rows(kind,inv,opts);cols,rows=_report_options(cols,rows,opts);return self.out(json.dumps({'title':title,'columns':cols,'available_fields':report_available_fields(),'rows':rows[:500],'total':len(rows),'limited':len(rows)>500},ensure_ascii=False,default=str).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/report-export.xlsx':
   try:
    kind=q.get('report',['akten'])[0];inv=q.get('inv',[''])[0];title,data=report_xlsx(kind,inv,_report_opts_from_query(q));self.send_response(200);self.send_header('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');self.send_header('Content-Disposition','attachment; filename=rapport_'+kind+('_'+re.sub(r'[^A-Za-z0-9_-]','_',inv) if inv else '')+'.xlsx');self.send_header('Content-Length',str(len(data)));self.end_headers();self.wfile.write(data);return
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/session-project':
   # Lichtgewicht endpoint voor de hoofdviewer. Haalt GEEN projectencatalogus op.
   # Zo kan een trage/onbereikbare bronmap nooit een reeds geopend project als fout markeren.
   active=None
   if SESSION_PROJECT_OPEN:
    active={'notary_no':NOTARY_NO,'notary_name':NOTARY_DISPLAY,'folder':NOTARY_NAME,'status':'actief','session_id':SESSION_ID,'database':str(DB)}
   return self.out(json.dumps({'active':active,'session_id':SESSION_ID,'port':SESSION_PORT},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/project':
   # Projectenlijst moet direct openen: geen poortscan en geen projectactivatie.
   active=None
   if SESSION_PROJECT_OPEN:
    active={'notary_no':NOTARY_NO,'notary_name':NOTARY_DISPLAY,'folder':NOTARY_NAME,'status':'actief','in_use_elsewhere':False,'other_sessions':[],'session_id':SESSION_ID,'database':str(DB),'source_root':str(current_source_dirs()[0]) if current_source_dirs()[0].exists() else ''}
   prepared=None
   if SESSION_PROJECT_PREPARED:
    prepared={'notary_no':NOTARY_NO,'notary_name':NOTARY_DISPLAY,'folder':NOTARY_NAME,'status':'nog niet ingeladen','source_root':(SESSION_SELECTED_SOURCE_ROOT or (str(NOTARY_SOURCE) if NOTARY_SOURCE.exists() else ''))}
   data={'active':active,'prepared':prepared,'projects':project_catalog(),'session_id':SESSION_ID,'port':SESSION_PORT}
   return self.out(json.dumps(data,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/project-close':
   globals()['SESSION_PROJECT_OPEN']=False;globals()['SESSION_PROJECT_PREPARED']=False
   return self.out(json.dumps({'ok':True,'active':None},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/project-new':
   no=q.get('no',[''])[0].strip();name=q.get('name',[''])[0].strip()
   if not no or not name:return self.out(json.dumps({'error':'nummer en naam verplicht'}).encode(),'application/json',400)
   folder=f"{no}_{re.sub(r'[^a-z0-9]+','_',name.lower()).strip('_')}"
   pd=PROJECTS_DIR/folder;pd.mkdir(parents=True,exist_ok=True)
   info={'notary_no':no,'notary_name':name,'folder':folder,'status':'nog niet ingeladen','database':str(pd/'project.db'),'created_at':time.strftime('%Y-%m-%d %H:%M:%S')}
   (pd/'project.json').write_text(json.dumps(info,ensure_ascii=False,indent=2),encoding='utf-8')
   try:
    data=prepare_project(folder)
    return self.out(json.dumps({'ok':True,'restart':False,'project':data,'needs_initial_load':True},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',409)
  if u.path=='/api/project-open':
   folder=q.get('folder',[''])[0].strip()
   try:
    infofile=PROJECTS_DIR/folder/'project.json';meta=json.loads(infofile.read_text(encoding='utf-8')) if infofile.exists() else {}
    st=_project_db_info(folder,meta)
    if not st['loaded']:
     return self.out(json.dumps({'error':'Project is nog niet ingeladen. Gebruik "Voor eerste keer inladen".','needs_initial_load':True},ensure_ascii=False).encode(),'application/json',409)
    data=activate_project(folder)
    return self.out(json.dumps({'ok':True,'restart':False,'project':data,'pages':st['pages']},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',409)
  if u.path=='/api/project-prepare':
   folder=q.get('folder',[''])[0].strip()
   try:
    data=prepare_project(folder)
    return self.out(json.dumps({'ok':True,'project':data},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',409)
  if u.path=='/api/select-source-root':
   try:
    if SESSION_PROJECT_OPEN:
     raise RuntimeError(f'Deze sessie is vast gekoppeld aan project {NOTARY_NO}; bronmap van een ander project kan hier niet worden gekozen.')
    if not SESSION_PROJECT_PREPARED:
     raise RuntimeError('Kies eerst Voor eerste keer inladen bij het gewenste project.')
    path=choose_source_folder()
    print(f'[v29.345][picker-api] RESULT session={SESSION_ID} port={SESSION_PORT} path={path!r}', flush=True)
    if not path:
     print(f'[v29.345][picker-api] CANCELLED session={SESSION_ID} port={SESSION_PORT}', flush=True)
     return self.out(json.dumps({'cancelled':True,'diagnostic':'askdirectory returned empty','session_id':SESSION_ID,'port':SESSION_PORT},ensure_ascii=False).encode(),'application/json')
    # v29.345: leg de keuze EERST vast in precies deze serverprocessessie en
    # stuur het pad altijd terug naar de frontend. Validatie komt daarna.
    chosen=str(Path(path).resolve())
    globals()['SESSION_SELECTED_SOURCE_ROOT']=chosen
    globals()['NOTARY_SOURCE']=Path(chosen);globals()['CASE']=Path(chosen)
    _,_jpg,_xml=source_dirs(Path(chosen));globals()['JPG']=_jpg or Path(chosen)/'jpg';globals()['XML']=_xml or Path(chosen)/'page';globals()['ANA']=Path(chosen)/'pagina_analyse'
    if PROJECT_INFO and Path(PROJECT_INFO).exists():
     meta=json.loads(Path(PROJECT_INFO).read_text(encoding='utf-8'));meta['source_root']=chosen;meta['updated_at']=time.strftime('%Y-%m-%d %H:%M:%S');Path(PROJECT_INFO).write_text(json.dumps(meta,ensure_ascii=False,indent=2),encoding='utf-8')
    # v29.345: NIET meer de volledige bronmap synchronisch scannen voordat
    # de picker-response naar de browser gaat. Bij grote notarismappen hield
    # preview_source_folder() de HTTP-call minutenlang vast, waardoor de
    # frontend op 'Mapkiezer openen...' bleef staan. Alleen een zeer lichte
    # structuurcontrole; de echte telling/import gebeurt pas na expliciete start.
    rootp=Path(chosen)
    _,_jpg_dir,_xml_dir=source_dirs(rootp)
    valid=bool(rootp.is_dir() and _jpg_dir is not None and _xml_dir is not None)
    validation_error='' if valid else 'In deze map zijn de vereiste submappen jpg en page/xml niet gevonden.'
    info={'source_root':chosen,'valid':valid,'validation_error':validation_error,
          'jpg_files':None,'xml_files':None,'inventories':None,'inventory_ids':[],
          'preview_deferred':True}
    picker_response={'cancelled':False,'session_id':SESSION_ID,'port':SESSION_PORT,'diagnostic':'picker path stored; deep preview deferred',**info}
    print(f'[v29.345][picker-api] RESPONSE session={SESSION_ID} port={SESSION_PORT} source_root={picker_response.get("source_root")!r} valid={picker_response.get("valid")!r}', flush=True)
    return self.out(json.dumps(picker_response,ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/select-project-path':
   try:
    kind=q.get('kind',['root'])[0];folder=q.get('folder',[''])[0].strip()
    meta={}
    if folder:
     f=PROJECTS_DIR/folder/'project.json'
     if f.exists():meta=json.loads(f.read_text(encoding='utf-8'))
    initial=meta.get({'root':'source_root','jpg':'jpg_root','xml':'xml_root'}.get(kind,'source_root'),'') or meta.get('source_root','') or str(ROOT)
    title={'root':'Kies hoofdmap van de bronbestanden','jpg':'Kies map met JPG-bestanden','xml':'Kies map met PAGE/XML-bestanden'}.get(kind,'Kies map')
    path=choose_any_folder(title,initial)
    return self.out(json.dumps({'cancelled':not bool(path),'path':path,'kind':kind},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/project-paths-save':
   try:
    z=update_project_paths(q.get('folder',[''])[0],q.get('root',[''])[0],q.get('jpg',[''])[0],q.get('xml',[''])[0])
    return self.out(json.dumps({'ok':True,**z},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/source-preview':
   try:
    path=q.get('root',[''])[0].strip();info=preview_source_folder(path)
    return self.out(json.dumps(info,ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/project-relink':
   source_root=q.get('root',[''])[0].strip()
   try:
    info=set_project_source_root(source_root)
    return self.out(json.dumps({'ok':True,**info},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/resume-audit':
   try:
    root=q.get('root',[''])[0].strip() or str(NOTARY_SOURCE)
    z=start_resume_audit(root)
    return self.out(json.dumps(z,ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/resume-audit-status':
   return self.out(json.dumps(_resume_audit_snapshot(),ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/resume-incomplete':
   try:
    root=q.get('root',[''])[0].strip() or str(NOTARY_SOURCE)
    if project_background_busy(): raise RuntimeError('Er loopt al achtergrondverwerking in deze sessie.')
    z=resume_incomplete_project(root)
    return self.out(json.dumps({'queued':True,**z},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/inventory-reload':
   inv=q.get('inv',[''])[0].strip();source_root=q.get('root',[''])[0].strip() or str(NOTARY_SOURCE)
   try:
    preview_source_folder(source_root)
    if not any((inventory_from_filename(x.name) or '')==inv for x in (source_dirs(Path(source_root))[2] or Path(source_root)/'page').iterdir() if x.is_file() and x.suffix.lower()=='.xml'):
     raise RuntimeError(f'Geen PAGE XML gevonden voor inventaris {inv}')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
   key='__inv__'+inv
   with JOB_LOCK:
    if JOBS.get(key,{}).get('status')=='bezig':return self.out(json.dumps({'queued':False,'already_running':True}).encode(),'application/json')
    JOBS[key]={'inventory_id':key,'status':'wachten','current':0,'total':0,'percent':0,'message':'in wachtrij'}
   EXECUTOR.submit(reload_inventory_job,inv,source_root)
   return self.out(json.dumps({'queued':True,'inventory_id':inv},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/project-reimport':
   source_root=q.get('root',[''])[0].strip()
   requested_folder=q.get('folder',[''])[0].strip()
   try:
    # v29.345: een eerste import mag NOOIT afgeleid worden uit de tekst
    # "Geen project geopend". Hij moet expliciet horen bij het project dat
    # in deze serverprocessessie met Voor eerste keer inladen is voorbereid.
    if not SESSION_PROJECT_PREPARED or SESSION_PROJECT_OPEN:
     raise RuntimeError('Geen project voor eerste inlading voorbereid in deze sessie.')
    if requested_folder and requested_folder!=NOTARY_NAME:
     raise RuntimeError(f'Projectcontext komt niet overeen: sessie bereidt {NOTARY_NAME} voor, aanvraag noemt {requested_folder}.')
    if not source_root:
     raise RuntimeError('Kies eerst de hoofdmap van de notaris.')
    chosen=str(Path(source_root).resolve())
    if SESSION_SELECTED_SOURCE_ROOT and str(Path(SESSION_SELECTED_SOURCE_ROOT).resolve())!=chosen:
     raise RuntimeError('De bronmap in de aanvraag wijkt af van de bronmap die in deze sessie is gekozen.')
    # v29.345: géén diepe preview hier. Die blokkeerde de HTTP-request vóórdat
    # de voortgangstaak bestond. De worker scant de bronmap nu zelf en rapporteert live.
    _,_jpgdir,_xmldir=source_dirs(Path(chosen))
    if _jpgdir is None or _xmldir is None:
     raise RuntimeError('De gekozen map moet een submap jpg en een submap page of xml bevatten.')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
   # Leg identiteit vast vóór de achtergrondtaak start; de bevestiging en API
   # gebruiken dus 85/Jacob en nooit projectLabel=Geen project geopend.
   import_identity={'notary_no':NOTARY_NO,'notary_name':NOTARY_DISPLAY,'folder':NOTARY_NAME,'source_root':chosen,'session_id':SESSION_ID,'port':SESSION_PORT}
   with JOB_LOCK:
    old=JOBS.get('__import__',{})
    if old.get('status') in ('bezig','wachten'):
     return self.out(json.dumps({'queued':False,'already_running':True,**import_identity},ensure_ascii=False).encode(),'application/json')
    JOBS['__import__']={'inventory_id':'__import__','status':'wachten','current':0,'total':0,'percent':0,'message':f"project {NOTARY_NO} · {NOTARY_DISPLAY} in wachtrij",'project':dict(import_identity)}
   IMPORT_EXECUTOR.submit(reimport_project_job,chosen)
   return self.out(json.dumps({'queued':True,**import_identity},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/startup-status':
   c=con();inv=q.get('inv',[''])[0].strip()
   if not inv:
    r=c.execute("select inventory_id from pages where inventory_id<>'' order by id limit 1").fetchone();inv=(r['inventory_id'] if r else '')
   st=deed_cache_status(c,inv) if inv else {'dirty':0}
   c.close()
   return self.out(json.dumps({'inventory_id':inv,'needs_rebuild':bool(st.get('dirty')),'engine':DEED_ENGINE_VERSION},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/header-stats':
   c=con()
   try:
    inv=q.get('inv',[''])[0].strip()
    total_scans=int(c.execute("select count(distinct lower(jpg)) from pages where coalesce(jpg,'')<>''").fetchone()[0] or 0)
    total_deeds=int(c.execute('select count(*) from deeds').fetchone()[0] or 0)
    inventory_scans=int(c.execute("select count(distinct lower(jpg)) from pages where inventory_id=? and coalesce(jpg,'')<>''",(inv,)).fetchone()[0] or 0) if inv else 0
    inventory_deeds=int(c.execute('select count(*) from deeds where inventory_id=?',(inv,)).fetchone()[0] or 0) if inv else 0
    return self.out(json.dumps({'total_scans':total_scans,'inventory_scans':inventory_scans,'total_deeds':total_deeds,'inventory_deeds':inventory_deeds,'inventory_id':inv},ensure_ascii=False).encode(),'application/json')
   finally:c.close()
  if u.path=='/api/inventory-stats':
   c=con()
   try:
    deedcols=[x[1] for x in c.execute('pragma table_info(deeds)')]
    month_read_sql=("sum(case when source_month is not null and source_month_origin='gelezen' then 1 else 0 end)" if 'source_month_origin' in deedcols else "sum(case when source_month is not null then 1 else 0 end)")
    rows=[]
    invs=inventory_ids_in_project(c)
    for inv in invs:
     m=c.execute('select identifier,van,tot,rubriek,aktetype from inventory where identifier=?',(inv,)).fetchone()
     scans=c.execute("select count(distinct jpg) n from pages where inventory_id=? and coalesce(jpg,'')<>''",(inv,)).fetchone()['n']
     pages=c.execute('select count(*) n from pages where inventory_id=?',(inv,)).fetchone()['n']
     a=c.execute(f"select count(*) akten, sum(case when date_status in ('inschatting','gecorrigeerde inschatting','afgeleid') then 1 else 0 end) estimated, sum(case when coalesce(has_closing,0)=0 then 1 else 0 end) noclose, sum(case when source_year is not null and source_year_origin='gelezen' then 1 else 0 end) year_read, sum(case when source_year is not null and source_year_origin='berekend' then 1 else 0 end) year_calc, sum(case when source_year is null then 1 else 0 end) year_blank, {month_read_sql} month_read, sum(case when source_month is null then 1 else 0 end) month_blank, sum(case when source_day is not null then 1 else 0 end) day_read, sum(case when source_day is null then 1 else 0 end) day_blank from deeds where inventory_id=?",(inv,)).fetchone()
     rows.append({'inventory_id':inv,'van':m['van'] if m else '','tot':m['tot'] if m else '',
      'omschrijving':((m['rubriek'] if m and m['rubriek'] else '') or (m['aktetype'] if m and m['aktetype'] else '')),
      'scans':int(scans or 0),'pages':int(pages or 0),'deeds':int(a['akten'] or 0),'estimated':int(a['estimated'] or 0),'no_closing':int(a['noclose'] or 0),
      'year_read':int(a['year_read'] or 0),'year_calc':int(a['year_calc'] or 0),'year_blank':int(a['year_blank'] or 0),
      'month_read':int(a['month_read'] or 0),'month_calc':int(c.execute("select count(*) from deeds where inventory_id=? and source_month is not null and source_month_origin='berekend'",(inv,)).fetchone()[0] or 0),'month_blank':int(a['month_blank'] or 0),
      'day_read':int(a['day_read'] or 0),'day_calc':0,'day_blank':int(a['day_blank'] or 0),
      'year_actual':' · '.join(f"{r['v']} ({r['n']})" for r in c.execute("select source_year v,count(*) n from deeds where inventory_id=? and source_year is not null group by source_year order by source_year",(inv,))),
      'month_actual':' · '.join(f"{r['v']} ({r['n']})" for r in c.execute("select source_month v,count(*) n from deeds where inventory_id=? and source_month is not null group by source_month order by source_month",(inv,))),
      'day_actual':' · '.join(f"{r['v']} ({r['n']})" for r in c.execute("select source_day v,count(*) n from deeds where inventory_id=? and source_day is not null group by source_day order by source_day",(inv,)))})
    totals={k:sum(int(r[k]) for r in rows) for k in ('scans','pages','deeds','estimated','no_closing','year_read','year_calc','year_blank','month_read','month_calc','month_blank','day_read','day_calc','day_blank')}
    return self.out(json.dumps({'rows':rows,'totals':totals},ensure_ascii=False).encode(),'application/json')
   finally:c.close()
  if u.path=='/api/language-short-reset':
   c=con();rows=c.execute('select inventory_id,deed_no,source_text from deeds').fetchall();n=0
   for r in rows:
    body=_deed_body(r['source_text'] or '');words=re.findall(r"(?u)\b[^\W\d_][^\W_]*\b",body);letters=sum(ch.isalpha() for ch in body)
    if len(words)<8 or letters<40:
     if c.execute('select 1 from deed_language where inventory_id=? and deed_no=?',(r['inventory_id'],r['deed_no'])).fetchone():
      c.execute('delete from deed_language_segments where inventory_id=? and deed_no=?',(r['inventory_id'],r['deed_no']))
      c.execute('delete from deed_language where inventory_id=? and deed_no=?',(r['inventory_id'],r['deed_no']));n+=1
   c.commit();c.close()
   return self.out(json.dumps({'ok':True,'reset':n},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/language-job-start':
   with JOB_LOCK:
    cur=JOBS.get(LANG_JOB_KEY,{})
    if cur.get('status') in ('bezig','wachten'):
     return self.out(json.dumps({'ok':True,'already_running':True},ensure_ascii=False).encode(),'application/json')
   job_update(LANG_JOB_KEY,status='wachten',phase='wachten',current=0,total=0,percent=0,message='Taalanalyse wordt gestart')
   force=q.get('force',['0'])[0]=='1';threading.Thread(target=language_all_job,args=(force,),daemon=True).start()
   return self.out(json.dumps({'ok':True,'started':True},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/language-job-status':
   with JOB_LOCK:z=dict(JOBS.get(LANG_JOB_KEY,{'status':'niet gestart','percent':0}))
   return self.out(json.dumps(z,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/keyword-analysis-job-status':
   return self.out(json.dumps(_keyword_job_snapshot(),ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/jobs':
   with JOB_LOCK:data=list(JOBS.values())
   return self.out(json.dumps(data,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/rebuild-pending':
   # v29.345: bereken alleen inventarisnummers die nog niet met succes zijn afgerond.
   # deed_cache.dirty=0 + de bijbehorende engine-marker worden uitsluitend door
   # save_deeds() na een volledige, gecommitte berekening gezet. Dit is dus
   # betrouwbaarder dan alleen kijken of er toevallig al akten bestaan.
   c=con(); all_invs=inventory_ids_in_project(c); queued=[]; skipped=[]
   for inv in all_invs:
    st=deed_cache_status(c,inv)
    if not bool(st.get('dirty')):
     skipped.append(inv)
    else:
     queued.append(inv)
   c.close()
   workers=max(1,min(12,int(q.get('workers',['3'])[0] or 3)))
   for inv in queued:
    job_update(inv,status='wachten',current=0,total=0,percent=0,message=f'nog niet afgerond · in wachtrij · max {workers} parallel')
   submit_rebuild_batch(queued,workers)
   _ilog('QUEUE',f'ALLEEN NOG NIET BEREKEND queued={len(queued)} skipped={len(skipped)} parallel={workers}')
   return self.out(json.dumps({'queued':queued,'skipped':skipped,'queued_count':len(queued),'skipped_count':len(skipped),'parallel':workers},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/rebuild-all':
   workers=max(1,min(12,int(q.get('workers',['3'])[0] or 3)))
   c=con();invs=inventory_ids_in_project(c);c.close()
   for inv in invs:
    job_update(inv,status='wachten',current=0,total=0,percent=0,message=f'in wachtrij · max {workers} parallel')
   submit_rebuild_batch(invs,workers)
   return self.out(json.dumps({'queued':invs,'parallel':workers},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/deed-detail':
   c=con();inv=q.get('inv',[''])[0].strip();no=deed_no_value(q.get('no',['0'])[0] or 0)
   deed=c.execute('select * from deeds where inventory_id=? and deed_no=?',(inv,no)).fetchone()
   if not deed:
    c.close();return self.out(json.dumps({'error':'akte niet gevonden'}).encode(),'application/json',404)
   # Handmatig gesplitste subakten (bijv. 220.1) delen de bronpagina's met de moederakte.
   # De brontekst zelf staat veilig als afgeleide tekst in deeds.source_text.
   if isinstance(no,float) and not no.is_integer():
    pids=[x['page_id'] for x in c.execute('select page_id from deed_pages where inventory_id=? and deed_no=? order by seq',(inv,no))]
    pages=[]
    for pid in pids:
     p=c.execute('select * from pages where id=?',(pid,)).fetchone();pages.append({'id':pid,'scan':p['scan'],'side':p['side'],'jpg':Path(p['jpg'] or '').name,'regions':[]})
    out={'deed':dict(deed),'pages':pages,'previous_deed':None,'next_context':None};c.close()
    return self.out(json.dumps(out,ensure_ascii=False).encode(),'application/json')
   # Bepaal de aktegrens op TextRegion-niveau, niet alleen via deed_pages.
   # Een fysieke pagina mag gedeeld zijn door twee akten.
   allp=[r['id'] for r in c.execute('select id from pages where inventory_id=? order by id',(inv,))]
   flat=[]
   for pid in allp:
    for rr in page_snapshot_readonly(c,pid): flat.append(rr)
   ranges=deed_ranges(flat,allp)
   if no<1 or no>len(ranges):
    c.close();return self.out(json.dumps({'error':'aktegrens niet gevonden'}).encode(),'application/json',404)
   st,en,_raw_en=ranges[no-1]
   own=flat[st:en]
   pages=[];by_page={}
   for rr in own: by_page.setdefault(rr['pid'],[]).append(rr)
   for pid,recs in by_page.items():
    p=c.execute('select * from pages where id=?',(pid,)).fetchone();regs=[]
    for rr in recs:
     lines=[dict(x) for x in c.execute('select seq,region_id,line_id,text from lines where page_id=? and region_id=? order by seq',(pid,rr['rid']))]
     regs.append({'region_id':rr['rid'],'kind':rr.get('kind'),'begin':rr.get('begin',{}),'closing_lines':rr.get('closing_lines',0),'lines':lines})
    pages.append({'id':pid,'scan':p['scan'],'side':p['side'],'jpg':Path(p['jpg'] or '').name,'regions':regs})
   prev_deed=c.execute('select deed_no,work_date,start_file from deeds where inventory_id=? and deed_no<? order by deed_no desc limit 1',(inv,no)).fetchone()
   next_deed=c.execute('select * from deeds where inventory_id=? and deed_no>? order by deed_no limit 1',(inv,no)).fetchone()
   next_context=None
   if next_deed:
    nlines=[]
    next_index=no
    if next_index < len(ranges):
     for rr in flat[ranges[next_index][0]:]:
      # stop if another deed begins after context has started
      if nlines and rr.get('kind')=='begin': break
      for x in c.execute('select seq,region_id,line_id,text from lines where page_id=? and region_id=? order by seq',(rr['pid'],rr['rid'])):
       nlines.append(dict(x))
       if len(nlines)>=10:break
      if len(nlines)>=10:break
    next_context={'deed_no':next_deed['deed_no'],'work_date':next_deed['work_date'],'date_status':next_deed['date_status'],
                  'start_file':next_deed['start_file'],'lines':nlines}
   out={'deed':dict(deed),'pages':pages,'previous_deed':dict(prev_deed) if prev_deed else None,'next_context':next_context};c.close()
   return self.out(json.dumps(out,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/deed-text':
   c=con();inv=q.get('inv',[''])[0].strip()
   try:no=deed_no_value(q.get('no',['0'])[0])
   except:no=0
   rr=c.execute('select deed_no,work_date,start_file,source_files,source_text,search_text from deeds where inventory_id=? and deed_no=?',(inv,no)).fetchone()
   if not rr:
    c.close();return self.out(json.dumps({'error':'akte niet gevonden'},ensure_ascii=False).encode(),'application/json',404)
   out=dict(rr)
   trs=[dict(x) for x in c.execute("""select segment_no,source_language,source_text,translation_nl,provider,model,translated_at,audit_json
                                      from deed_translations where inventory_id=? and deed_no=? and status='ok' order by segment_no""",(inv,no)).fetchall()]
   out['translations']=trs
   vr=c.execute("""select source_language,interpreted_source,translation_nl,translated_at,prompt_version,model
                    from deed_translation_versions where inventory_id=? and deed_no=? and interpreted_source is not null
                    order by id desc limit 1""",(inv,no)).fetchone()
   out['latest_interpretation']=dict(vr) if vr else None
   body=out.get('source_text') or ''
   dutch=body
   if trs:
    whole=next((x for x in trs if int(x.get('segment_no') or 0)==0),None)
    if whole:dutch=whole.get('translation_nl') or body
    else:
     # Vervang alleen exact opgeslagen anderstalige bronfragmenten; overige/Nederlandse tekst blijft origineel.
     for x in sorted(trs,key=lambda z:len(z.get('source_text') or ''),reverse=True):
      src=x.get('source_text') or '';tr=x.get('translation_nl') or ''
      if src and src in dutch:dutch=dutch.replace(src,tr,1)
   out['dutch_reading_text']=dutch
   ar=c.execute('select * from deed_keyword_analysis where inventory_id=? and deed_no=?',(inv,no)).fetchone()
   out['keyword_analysis']=dict(ar) if ar else None
   out['keyword_analysis_current_version']=keyword_pattern_version().get('hash','')
   c.close()
   return self.out(json.dumps(out,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/keyword-analysis-stats':
   c=con();v=keyword_pattern_version();cats=['wrakken','schip','plaats','maritiem','contract','afmetingen','goederen']
   total=c.execute('select count(*) from deeds').fetchone()[0]; analyzed=c.execute('select count(*) from deed_keyword_analysis').fetchone()[0]
   counts={cat:int(c.execute(f"select count(*) from deed_keyword_analysis where found_{cat}_analyse='Y'").fetchone()[0] or 0) for cat in cats}
   maritime=int(c.execute("select count(*) from deed_keyword_analysis where upper(trim(coalesce(maritiem_analyse,'')))='Y'").fetchone()[0] or 0)
   stale=int(c.execute("select count(*) from deed_keyword_analysis where coalesce(analyse_versie,'')<>?",(v.get('hash',''),)).fetchone()[0] or 0)
   top={}
   for cat in cats:
    freq={}
    for r in c.execute(f"select gevonden_{cat}_analyse v from deed_keyword_analysis where coalesce(gevonden_{cat}_analyse,'')<>''"):
     for w in (r['v'] or '').split(','):
      w=w.strip();
      if w:freq[w]=freq.get(w,0)+1
    top[cat]=sorted(freq.items(),key=lambda x:(-x[1],x[0].lower()))[:15]
   c.close();return self.out(json.dumps({'total':total,'analyzed':analyzed,'missing':max(0,total-analyzed),'stale':stale,'counts':counts,'maritiem_analyse':maritime,'top':top},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/keyword-analysis-status':
   c=con();v=keyword_pattern_version();total=c.execute('select count(*) from deeds').fetchone()[0];done=c.execute('select count(*) from deed_keyword_analysis').fetchone()[0];stale=c.execute("select count(*) from deed_keyword_analysis where coalesce(analyse_versie,'')<>?",(v['hash'],)).fetchone()[0] if v['hash'] else done;c.close()
   return self.out(json.dumps({'version':v,'total':total,'done':done,'stale':stale,'missing':max(0,total-done)},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/keyword-patterns':
   v=keyword_pattern_version();files={}
   for fp in _keyword_pattern_files():files[fp.name]=fp.read_text(encoding='utf-8-sig') if fp.exists() else ''
   return self.out(json.dumps({'version':v,'files':files},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/keyword-analysis-detail':
   c=con();inv=q.get('inv',[''])[0];no=deed_no_value(q.get('no',['0'])[0] or 0);r=c.execute('select * from deed_keyword_analysis where inventory_id=? and deed_no=?',(inv,no)).fetchone();v=keyword_pattern_version();c.close()
   return self.out(json.dumps({'analysis':dict(r) if r else None,'current_version':v},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/analysis-workbench':
   c=con();v=keyword_pattern_version();limit=max(20,min(50000,int(q.get('limit',['100'])[0] or 100)));offset=max(0,int(q.get('offset',['0'])[0] or 0))
   where=[];args=[]
   inv=(q.get('inv') or [''])[0].strip(); marakte=(q.get('maritiem_akte') or [''])[0].strip().upper(); wrakreview=(q.get('scheepswrak') or [''])[0].strip().upper(); aiwrak=(q.get('ai_wrak') or [''])[0].strip().upper(); repertoire=(q.get('repertoire') or [''])[0].strip().upper(); status=(q.get('status') or [''])[0].strip(); word=(q.get('found_word') or [''])[0].strip(); textq=(q.get('text') or [''])[0].strip()
   if inv:where.append('d.inventory_id=?');args.append(inv)
   for cat in ('wrakken','schip','plaats','maritiem','contract','afmetingen','goederen'):
    val=(q.get(cat) or [''])[0].strip().upper()
    if val in ('Y','N'):where.append(f"coalesce(a.found_{cat}_analyse,'N')=?");args.append(val)
   if marakte in ('Y','N'):where.append("upper(trim(coalesce(a.maritiem_analyse,'')))=?");args.append(marakte)
   if repertoire in ('Y','N'):where.append("coalesce(d.repertoire,0)=?");args.append(1 if repertoire=='Y' else 0)
   if wrakreview in ('Y','N'):where.append("upper(trim(coalesce(r.scheepswrak_beoordeling,'')))=?");args.append(wrakreview)
   elif wrakreview=='OPEN':where.append("coalesce(trim(r.scheepswrak_beoordeling),'')=''")
   if aiwrak in ('Y','N','?'):where.append("upper(trim(coalesce(ai.ai_wrak,'')))=?");args.append(aiwrak)
   elif aiwrak=='OPEN':where.append("coalesce(trim(ai.ai_wrak),'')=''")
   if status=='actueel':where.append("a.deed_no is not null and coalesce(a.analyse_versie,'')=?");args.append(v.get('hash',''))
   elif status=='verouderd':where.append("a.deed_no is not null and coalesce(a.analyse_versie,'')<>?");args.append(v.get('hash',''))
   elif status=='niet_geanalyseerd':where.append('a.deed_no is null')
   if word:
    where.append("("+' or '.join([f"lower(coalesce(a.gevonden_{x}_analyse,'')) like ?" for x in ('wrakken','schip','plaats','maritiem','contract','afmetingen','goederen')])+")");args.extend(['%'+word.lower()+'%']*7)
   ws=(' where '+' and '.join(where)) if where else ''
   rows=c.execute('select d.inventory_id,d.deed_no,d.start_file,d.work_date,a.*,r.scheepswrak_beoordeling,r.scheepswrak_beoordeeld_at,ai.ai_wrak,ai.ai_wrak_toelichting from deeds d left join deed_keyword_analysis a on lower(trim(a.inventory_id))=lower(trim(d.inventory_id)) and a.deed_no=d.deed_no left join deed_manual_review r on lower(trim(r.inventory_id))=lower(trim(d.inventory_id)) and r.deed_no=d.deed_no left join deed_ai_analysis ai on ai.inventory_id=d.inventory_id and ai.deed_no=d.deed_no'+ws+' order by d.inventory_id,d.deed_no',args).fetchall()
   out=[]
   for r in rows:
    rr=dict(r);txt,bron=dutch_deed_text(c,rr['inventory_id'],rr['deed_no'])
    if textq and textq.lower() not in txt.lower():continue
    rr['dutch_text']=txt;rr['analyse_bron']=rr.get('analyse_bron') or bron;rr['analyse_status']='niet_geanalyseerd' if rr.get('analyse_datum') is None else ('actueel' if rr.get('analyse_versie')==v.get('hash','') else 'verouderd')
    out.append(rr)
   total=len(out);out=out[offset:offset+limit];c.close()
   return self.out(json.dumps({'rows':out,'total':total,'offset':offset,'limit':limit,'version':v},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/inventory-ids':
   c=con();ids=[x['inventory_id'] for x in c.execute("select distinct inventory_id from deeds where inventory_id is not null and trim(inventory_id)<>'' order by inventory_id")];c.close()
   return self.out(json.dumps({'inventory_ids':ids},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/inventory-year-range':
   q=parse_qs(u.query);inv=(q.get('inv') or [''])[0]
   cc=con()
   mr=cc.execute("select * from inventory where upper(trim(identifier))=upper(trim(?))",(str(inv).strip(),)).fetchone()
   y1,y2=inventory_year_range(cc,inv);cc.close()
   return self.out(json.dumps({'inventory_id':inv,'van':y1,'tot':y2,'van_raw':(mr['van'] if mr else ''),'tot_raw':(mr['tot'] if mr else ''),'ok':bool(y1 is not None and y2 is not None)},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/patch-days-from-text':
   try:
    z=patch_days_from_text()
    return self.out(json.dumps(z,ensure_ascii=False).encode(),'application/json')
   except Exception as e:
    return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',500)
  if u.path=='/api/patch-alpha-months':
   try:return self.out(json.dumps(patch_months_from_text_protected(),ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',500)
  if u.path=='/api/patch-months-from-text':
   try:
    z=patch_months_from_text()
    return self.out(json.dumps(z,ensure_ascii=False).encode(),'application/json')
   except Exception as e:
    return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',500)
  if u.path=='/api/patch-months-chronological':
   try:
    z=patch_months_chronological()
    return self.out(json.dumps(z,ensure_ascii=False).encode(),'application/json')
   except Exception as e:
    return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',500)
  if u.path=='/api/patch-years-chronological':
   try:
    z=patch_years_chronological()
    return self.out(json.dumps(z,ensure_ascii=False).encode(),'application/json')
   except Exception as e:
    return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',500)
  if u.path=='/api/patch-deed-dates':
   try:
    z=recalculate_all_deed_dates()
    return self.out(json.dumps(z,ensure_ascii=False).encode(),'application/json')
   except Exception as e:
    return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',500)
  if u.path=='/api/deed-search':
   c=con();inv=q.get('inv',[''])[0].strip();term=q.get('q',[''])[0].strip();mode=q.get('mode',['all'])[0]
   parts=re.findall(r'"([^"]+)"|(\S+)',term)
   terms=[normalize_search_text(a or b).casefold() for a,b in parts if (a or b)]
   if inv:
    rows0=c.execute('select inventory_id,deed_no,work_date,start_file,source_files,search_text from deeds where inventory_id=? order by deed_no',(inv,)).fetchall()
   else:
    rows0=c.execute('select inventory_id,deed_no,work_date,start_file,source_files,search_text from deeds order by inventory_id,deed_no').fetchall()
   out=[]
   for rr in rows0:
    rinv=rr['inventory_id'];txt=(rr['search_text'] or '').casefold()
    ok=bool(terms) and (all(w in txt for w in terms) if mode!='any' else any(w in txt for w in terms))
    if not ok:continue
    poss=[txt.find(w) for w in terms if txt.find(w)>=0];pos=min(poss) if poss else 0
    plain=rr['search_text'] or '';lo=max(0,pos-90);hi=min(len(plain),pos+240)
    snippet=('…' if lo else '')+plain[lo:hi]+('…' if hi<len(plain) else '')
    first_page_id=None;first_line_seq=None;first_jpg=None
    page_ids=[x['page_id'] for x in c.execute('select page_id from deed_pages where inventory_id=? and deed_no=? order by seq',(rinv,rr['deed_no']))]
    for pid in page_ids:
     for ln in c.execute('select seq,text from lines where page_id=? order by seq',(pid,)):
      lnorm=normalize_search_text(ln['text'] or '').casefold()
      if any(w in lnorm for w in terms):
       first_page_id=pid;first_line_seq=ln['seq']
       prow=c.execute('select jpg from pages where id=?',(pid,)).fetchone()
       first_jpg=prow['jpg'] if prow else None
       break
     if first_page_id is not None:break
    out.append({'inventory_id':rinv,'deed_no':rr['deed_no'],'work_date':rr['work_date'],'start_file':rr['start_file'],
                'source_files':rr['source_files'],'snippet':snippet,'first_page_id':first_page_id,'first_line_seq':first_line_seq,'first_jpg':first_jpg})
   ninv=len(set(x['inventory_id'] for x in out));c.close()
   return self.out(json.dumps({'query':term,'terms':terms,'count':len(out),'inventory_count':ninv,'results':out},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/date-knowledge':
   kc=knowledge_con();rows=[dict(x) for x in kc.execute("select * from date_knowledge order by component,value,pattern")];kc.close()
   return self.out(json.dumps({'rows':rows},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/date-unknown':
   component=(q.get('component') or ['month'])[0]
   if component not in ('year','month','day'):component='month'
   c=con();ensure_text_read_columns(c);rows=[]
   # 'Niet herkend' betekent voortaan: de ACTUELE datumcomponent is werkelijk leeg.
   valcol={'year':'source_year','month':'source_month','day':'source_day'}[component]
   total=c.execute(f"select count(*) from deeds where {valcol} is null").fetchone()[0]
   sql=(f"select inventory_id,deed_no,start_file,source_text,source_year,source_month,source_day,"
        f"text_year,text_month,text_day,{valcol} as current_value from deeds where {valcol} is null "
        f"order by inventory_id,deed_no limit 2500")
   for r in c.execute(sql):
    body=_deed_body(r['source_text']) or ''
    lines=[x.strip() for x in body.splitlines() if x.strip()]
    begin=' '.join(lines[:18])[:4500]
    # Zelfde vroege datumcontext als de datumlezers; nooit een willekeurig later fragment.
    ctx=date_context_text(begin)
    shown=(ctx or begin)[:1400]
    rows.append({'inventory_id':r['inventory_id'],'deed_no':r['deed_no'],'start_file':r['start_file'],'text':shown,
                 'year':r['source_year'],'month':r['source_month'],'day':r['source_day'],
                 'text_year':r['text_year'],'text_month':r['text_month'],'text_day':r['text_day'],'current_value':r['current_value']})
   c.close();return self.out(json.dumps({'component':component,'count':total,'shown':len(rows),'rows':rows},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/date-knowledge-impact':
   component=(q.get('component') or [''])[0];pattern=(q.get('pattern') or [''])[0];scope=(q.get('scope') or ['global'])[0]
   if component not in ('year','month','day') or not pattern:return self.out(json.dumps({'count':0,'rows':[]}).encode(),'application/json')
   c=con();rows=[];count=0
   for r in c.execute("select inventory_id,deed_no,start_file,source_text from deeds order by inventory_id,deed_no"):
    body=_deed_body(r['source_text']) or ''
    if _knowledge_rule_hits_deed(component,pattern,body):
     count+=1
     if len(rows)<2500:
      lines=[x.strip() for x in body.splitlines() if x.strip()];ctx=date_context_text(' '.join(lines[:18])[:4500])
      rows.append({'inventory_id':r['inventory_id'],'deed_no':r['deed_no'],'start_file':r['start_file'],'text':(ctx or ' '.join(lines[:8]))[:1200]})
   c.close();return self.out(json.dumps({'count':count,'shown':len(rows),'rows':rows},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/date-knowledge.xlsx':
   kc=knowledge_con();kr=[dict(x) for x in kc.execute("select * from date_knowledge order by component,value,pattern")];kc.close()
   c=con();obs=[dict(x) for x in c.execute("select inventory_id,deed_no,source_year,source_year_raw,source_month,source_month_raw,source_day,substr(source_text,1,800) text from deeds order by inventory_id,deed_no")];c.close()
   hh=['id','component','pattern','value','pattern_type','scope','notary_no','note','created_at','last_seen','use_count']
   sheets=[('Kennisbank',[hh]+[[r.get(h,'') for h in hh] for r in kr]),('Waarnemingen',[['inventaris','akte','jaar','jaar_raw','maand','maand_raw','dag','tekst']]+[[r.get('inventory_id',''),r.get('deed_no',''),r.get('source_year',''),r.get('source_year_raw',''),r.get('source_month',''),r.get('source_month_raw',''),r.get('source_day',''),r.get('text','')] for r in obs])]
   data=simple_xlsx_bytes(sheets);self.send_response(200);self.send_header('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');self.send_header('Content-Disposition','attachment; filename="datum_kennisbank.xlsx"');self.send_header('Content-Length',str(len(data)));self.end_headers();self.wfile.write(data);return
  if u.path=='/api/language-settings':
   c=con()
   if 'min_words' in q or 'min_letters' in q or 'min_confidence' in q:
    cfg=language_settings(c)
    for key in ('min_words','min_letters','min_confidence'):
     if key in q:
      val=max(0,min(100,int(q[key][0]))) if key=='min_confidence' else max(0,int(q[key][0]));c.execute('insert into project_meta(key,value) values(?,?) on conflict(key) do update set value=excluded.value',('language_'+key,str(val)));cfg[key]=val
    c.commit()
    # v29.166: een gewijzigde controledrempel herbeoordeelt bestaande resultaten direct;
    # GlotLID hoeft daarvoor niet opnieuw te draaien.
    threshold=max(0,min(100,cfg['min_confidence']))/100.0
    rows=c.execute('select inventory_id,deed_no,main_language,main_score,mixed,method from deed_language').fetchall()
    plausible={'nld','fra','lat','deu','por','spa','eng','ita','dan','swe','nor'}
    for r in rows:
     lang=r['main_language'] or 'und';method=r['method'] or '';score=float(r['main_score'] or 0)
     short=(method=='too-short-for-language-id' or lang=='und')
     unexpected=lang not in plausible
     review=1 if (short or unexpected or bool(r['mixed']) or score<threshold) else 0
     c.execute('update deed_language set needs_review=? where inventory_id=? and deed_no=?',(review,r['inventory_id'],r['deed_no']))
    c.commit()
   else:cfg=language_settings(c)
   c.close();return self.out(json.dumps(cfg,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/language-status':
   return self.out(json.dumps({'model_exists':_glotlid_path().exists(),'model_path':str(_glotlid_path()),'model':'GlotLID V3'},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/ai-analysis-job-status':
   with AI_ANALYSIS_LOCK:z=dict(AI_ANALYSIS_JOB)
   return self.out(json.dumps(z,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/ai-analysis-detail':
   q=parse_qs(u.query);inv=q.get('inv',[''])[0];no=deed_no_value(q.get('no',['0'])[0] or 0);c=con();a=c.execute('select * from deed_ai_analysis where inventory_id=? and deed_no=?',(inv,no)).fetchone();ps=c.execute('select * from deed_ai_persons where inventory_id=? and deed_no=? order by person_no',(inv,no)).fetchall();ships=c.execute('select * from deed_ai_ships where inventory_id=? and deed_no=? order by ship_no',(inv,no)).fetchall();sk=c.execute('select * from deed_ai_skippers where inventory_id=? and deed_no=? order by skipper_no',(inv,no)).fetchall();locs=c.execute('select * from deed_ai_locations where inventory_id=? and deed_no=? order by location_no',(inv,no)).fetchall();goods=c.execute('select * from deed_ai_goods where inventory_id=? and deed_no=? order by goods_no',(inv,no)).fetchall();orgs=c.execute('select * from deed_ai_organizations where inventory_id=? and deed_no=? order by organization_no',(inv,no)).fetchall();arts=c.execute('select * from deed_ai_artworks where inventory_id=? and deed_no=? order by artwork_no',(inv,no)).fetchall();estate=c.execute('select * from deed_ai_estate_items where inventory_id=? and deed_no=? order by item_no',(inv,no)).fetchall();rev=c.execute('select scheepswrak_beoordeling from deed_manual_review where inventory_id=? and deed_no=?',(inv,no)).fetchone();c.close();return self.out(json.dumps({'analysis':dict(a) if a else None,'persons':[dict(x) for x in ps],'ships':[dict(x) for x in ships],'skippers':[dict(x) for x in sk],'locations':[dict(x) for x in locs],'goods':[dict(x) for x in goods],'organizations':[dict(x) for x in orgs],'artworks':[dict(x) for x in arts],'estate_items':[dict(x) for x in estate],'scheepswrak_beoordeling':(rev['scheepswrak_beoordeling'] if rev else '')},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/translation-job-status':
   with TRANSLATE_LOCK:z=dict(TRANSLATE_JOB)
   return self.out(json.dumps(z,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/lmstudio-settings':
   return self.out(json.dumps({'base_url':lmstudio_base_url(),'model':lmstudio_model(),'chunk_size':lmstudio_chunk_size()},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/lm-analysis-job-status':
   with LM_ANALYSIS_LOCK:z=dict(LM_ANALYSIS_JOB)
   now=time.monotonic();done=int(z.get('done') or 0);total=int(z.get('total') or 0);started=float(z.get('started_monotonic') or 0);times=list(z.get('completion_times') or [])
   elapsed=max(0.0,now-started) if started else 0.0
   rate=0.0
   if len(times)>=2 and times[-1]>times[0]:rate=(len(times)-1)/(times[-1]-times[0])
   elif done>0 and elapsed>0:rate=done/elapsed
   remaining=max(0,total-done);eta=(remaining/rate) if rate>0 else None
   z['elapsed_seconds']=round(elapsed,1);z['rate_per_minute']=round(rate*60,2) if rate else 0;z['seconds_per_deed']=round(1/rate,2) if rate else 0;z['eta_seconds']=round(eta) if eta is not None else None
   z['expected_ready']=time.strftime('%H:%M:%S',time.localtime(time.time()+eta)) if eta is not None else ''
   tc=max(1,int(z.get('timing_count') or 0));rq=max(1,int(z.get('lm_requests') or 0))
   z['avg_prepare_sec']=round(float(z.get('timing_prepare_sec') or 0)/tc,3);z['avg_lm_sec']=round(float(z.get('timing_lm_sec') or 0)/tc,3);z['avg_db_queue_sec']=round(float(z.get('timing_db_queue_sec') or 0)/max(1,int(z.get('saved') or 0)),3);z['avg_db_write_sec']=round(float(z.get('timing_db_write_sec') or 0)/max(1,int(z.get('saved') or 0)),3);z['avg_lm_request_sec']=round(float(z.get('lm_request_sec') or 0)/rq,3)
   z.pop('completion_times',None);z.pop('started_monotonic',None)
   return self.out(json.dumps(z,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/deepseek-model':
   return self.out(json.dumps({'ok':True,'model':deepseek_selected_model(),'models':[{'id':'deepseek-v4-pro','label':'V4 Pro'},{'id':'deepseek-flash','label':'V4.1 Flash (actueel)'}]},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/deepseek-settings':
   return self.out(json.dumps({'key_file':deepseek_key_file(),'configured':bool(deepseek_key())},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/translation-versions':
   inv=q.get('inv',[''])[0];no=deed_no_value(q.get('no',['0'])[0]);c=con()
   rows=[dict(r) for r in c.execute('select * from deed_translation_versions where inventory_id=? and deed_no=? order by id desc',(inv,no)).fetchall()]
   c.close();return self.out(json.dumps({'versions':rows},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/translation-status':
   inv=q.get('inv',[''])[0];no=deed_no_value(q.get('no',['0'])[0]);c=con()
   rows=[dict(r) for r in c.execute('select * from deed_translations where inventory_id=? and deed_no=? order by segment_no',(inv,no)).fetchall()]
   c.close();return self.out(json.dumps({'translations':rows,'configured':bool(deepseek_key())},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/language-detail':
   c=con();inv=q.get('inv',[''])[0].strip();no=deed_no_value(q.get('no',['0'])[0] or 0)
   h=c.execute('select * from deed_language where inventory_id=? and deed_no=?',(inv,no)).fetchone()
   seg=[dict(x) for x in c.execute('select * from deed_language_segments where inventory_id=? and deed_no=? order by segment_no',(inv,no))]
   out=dict(h) if h else {};out['segments']=seg
   d=c.execute('select source_text from deeds where inventory_id=? and deed_no=?',(inv,no)).fetchone()
   body=_deed_body(d['source_text'] if d else '')
   out['text_chars']=len(body);out['text_words']=len(re.findall(r"(?u)\b[^\W\d_][^\W_]*\b",body))
   try:out['raw']=json.loads(out.get('raw_json') or '{}')
   except:out['raw']={}
   c.close()
   return self.out(json.dumps(out,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/language-list':
   c=con()
   rows=c.execute("""select main_language,count(*) n from deed_language
                     where main_language is not null and trim(main_language)<>''
                     group by main_language order by main_language""").fetchall()
   mixed=c.execute("select count(*) n from deed_language where mixed=1").fetchone()['n']
   review=c.execute("select count(*) n from deed_language where needs_review=1").fetchone()['n']
   none=c.execute("""select count(*) n from deeds d left join deed_language l
                     on l.inventory_id=d.inventory_id and l.deed_no=d.deed_no where l.deed_no is null""").fetchone()['n']
   c.close();return self.out(json.dumps({'languages':[dict(r) for r in rows],'mixed':mixed,'review':review,'none':none},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/deeds-by-language':
   c=con();lang=q.get('language',[''])[0].strip();mode=q.get('mode',['language'])[0].strip()
   wh=[];args=[]
   if mode=='mixed':wh.append('coalesce(l.mixed,0)=1')
   elif mode=='review':wh.append('coalesce(l.needs_review,0)=1')
   elif mode=='none':wh.append('l.deed_no is null')
   elif lang:wh.append('l.main_language=?');args.append(lang)
   else:wh.append('l.deed_no is not null')
   sql='''select d.*,l.main_language language_main_language,l.main_score language_main_score,
          l.mixed language_mixed,l.needs_review language_needs_review,l.method language_method,l.analyzed_at language_analyzed_at
          from deeds d left join deed_language l on l.inventory_id=d.inventory_id and l.deed_no=d.deed_no
          where '''+' and '.join(wh)+' order by d.inventory_id,d.deed_no'
   rows=[dict(r) for r in c.execute(sql,tuple(args)).fetchall()]
   for d in rows:
    _b=_deed_body(d.get('source_text') or '');d['text_chars']=len(_b);d['text_words']=len(re.findall(r"(?u)\b[^\W\d_][^\W_]*\b",_b))
   c.close()
   return self.out(json.dumps({'deeds':rows,'count':len(rows)},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/deeds':
   cc=con();dc=[x[1] for x in cc.execute('pragma table_info(deeds)')]
   for col,typ in [('source_year','INTEGER'),('source_month','INTEGER'),('source_day','INTEGER'),('source_year_raw','INTEGER'),('source_year_origin','TEXT')]:
    if col not in dc:cc.execute(f'alter table deeds add column {col} {typ}')
   cc.commit();cc.close()

   c=con();inv=q.get('inv',[''])[0].strip();st=deed_cache_status(c,inv);deeds=cached_deeds(c,inv)
   total=c.execute('select count(*) n from pages where inventory_id=?',(inv,)).fetchone()['n']
   cached=c.execute('select count(*) n from page_analysis_cache where inventory_id=? and analysis_version=?',(inv,ANALYSIS_CACHE_VERSION)).fetchone()['n']
   c.close()
   return self.out(json.dumps({'status':st,'deeds':deeds,'page_cache':{'cached':cached,'total':total}},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/rebuild-deeds':
   inv=q.get('inv',[''])[0].strip();job_update(inv,status='wachten',current=0,total=0,percent=0,message='in wachtrij');EXECUTOR.submit(rebuild_job,inv)
   return self.out(json.dumps({'queued':True,'inventory_id':inv},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/deed-pages':
   c=con();inv=q.get('inv',[''])[0].strip();no=deed_no_value(q.get('no',['0'])[0] or 0)
   rows=[x['page_id'] for x in c.execute('select page_id from deed_pages where inventory_id=? and deed_no=? order by seq',(inv,no))]
   dr=c.execute('select * from deeds where inventory_id=? and deed_no=?',(inv,no)).fetchone();dd=dict(dr) if dr else {};dd['page_ids']=rows;c.close()
   return self.out(json.dumps(dd,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/page-context':
   # v29.166: uitsluitend opgeslagen deed_pages/deeds gebruiken; seq is al 1-based. De oude route
   # bouwde bij ELKE paginawissel alle aktegrenzen van het inventaris opnieuw op.
   c=con();pid=int(q.get('id',['0'])[0] or 0)
   p=c.execute('select * from pages where id=?',(pid,)).fetchone()
   if not p:
    c.close();return self.out(json.dumps({'error':'pagina niet gevonden'}).encode(),'application/json',404)
   inv=p['inventory_id'] or '';memberships=[];begins=[]
   for r in c.execute('select dp.deed_no,dp.seq,d.work_date,d.date_status,d.start_page_id from deed_pages dp join deeds d on d.inventory_id=dp.inventory_id and d.deed_no=dp.deed_no where dp.inventory_id=? and dp.page_id=? order by dp.deed_no',(inv,pid)):
    cnt=c.execute('select count(*) from deed_pages where inventory_id=? and deed_no=?',(inv,r['deed_no'])).fetchone()[0]
    memberships.append({'deed_no':r['deed_no'],'work_date':r['work_date'],'date_status':r['date_status'],'page_no':int(r['seq'] or 1),'page_count':int(cnt or 0)})
    if r['start_page_id']==pid:
     snap=page_snapshot_readonly(c,pid);rid=next((x.get('rid') for x in snap if x.get('kind')=='begin'),None)
     begins.append({'deed_no':r['deed_no'],'region_id':rid,'work_date':r['work_date']})
   out={'page_id':pid,'inventory_id':inv,'scan':p['scan'],'side':p['side'],'filename':Path(p['jpg'] or '').name,'deeds':memberships,'begins':begins}
   c.close();return self.out(json.dumps(out,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/deed-nav':
   c=con();inv=q.get('inv',[''])[0].strip();no=deed_no_value(q.get('no',['0'])[0] or 0)
   pr=c.execute('select deed_no,work_date,start_file from deeds where inventory_id=? and deed_no<? order by deed_no desc limit 1',(inv,no)).fetchone()
   nx=c.execute('select deed_no,work_date,start_file from deeds where inventory_id=? and deed_no>? order by deed_no limit 1',(inv,no)).fetchone();c.close()
   return self.out(json.dumps({'previous':dict(pr) if pr else None,'next':dict(nx) if nx else None},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/quick-pages':
   c=con();inv=q.get('inv',[''])[0].strip()
   sql="select id,scan,side,jpg,inventory_id from pages where coalesce(jpg,'')<>''";args=[]
   if inv:sql+=" and inventory_id=?";args.append(inv)
   sql+=" order by id"
   rows=[dict(x) for x in c.execute(sql,args)]
   groups=[];lookup={}
   for r in rows:
    key=r['jpg'] or ('scan:'+str(r['scan']))
    if key not in lookup:
     g={'jpg':Path(r['jpg'] or '').name,'scan':r['scan'],'inventory_id':r['inventory_id'],'page_ids':[],'sides':[],'begins':[],'ends':[]}
     lookup[key]=g;groups.append(g)
    g=lookup[key];g['page_ids'].append(r['id'])
    if r['side'] not in g['sides']:g['sides'].append(r['side'])
   for g in groups:
    if not g['page_ids']:continue
    ph=','.join('?'*len(g['page_ids']))
    aa=[g['inventory_id'],*g['page_ids']]
    g['begins']=[dict(x) for x in c.execute(f"select deed_no,work_date from deeds where inventory_id=? and start_page_id in ({ph}) order by deed_no",aa)]
    g['ends']=[dict(x) for x in c.execute(f"select deed_no,work_date from deeds where inventory_id=? and end_page_id in ({ph}) order by deed_no",aa)]
    meta=c.execute("select rubriek,aktetype from inventory where identifier=?",(g['inventory_id'],)).fetchone()
    g['rubriek']=meta['rubriek'] if meta else '';g['aktetype']=meta['aktetype'] if meta else ''
    tag=c.execute("select repertoire,tabel from page_tags where jpg=?",(g['jpg'],)).fetchone()
    g['repertoire']=int(tag['repertoire'] or 0) if tag else 0;g['tabel']=int(tag['tabel'] or 0) if tag else 0
    jt=[dict(x) for x in c.execute("select tag_type,tag_value from jpg_tags where jpg=? order by tag_type,tag_value",(g['jpg'],))]
    # oude repertoire/tabel-markeringen blijven zichtbaar en worden logisch meegenomen
    if g['repertoire'] and not any(x['tag_type']=='repertoire' for x in jt):jt.append({'tag_type':'repertoire','tag_value':''})
    if g['tabel'] and not any(x['tag_type']=='tabel' for x in jt):jt.append({'tag_type':'tabel','tag_value':''})
    g['tags']=jt
    g['wrak']=1 if any(x['tag_type']=='wrak' for x in jt) else 0
    g['merktekens']=1 if any(x['tag_type']=='merktekens' for x in jt) else 0
    g['onderwerpen']=[x['tag_value'] for x in jt if x['tag_type']=='onderwerp' and x['tag_value']]
    # page_ids blijven beschikbaar voor Snel JPG zoeknavigatie
   c.close();return self.out(json.dumps({'pages':groups},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/pages':
   c=con()
   # v29.345: de paginalijst heeft voor normale navigatie alleen page-id en
   # scannummer nodig. Gebruik daarom standaard uitsluitend de pages-tabel.
   # Dit voorkomt dat een oudere/afwijkende inventory-tabel de hele viewer blokkeert.
   inv=q.get('inv',[''])[0].strip();notary=q.get('notary',[''])[0].strip()
   typ=q.get('type',[''])[0].strip();rub=q.get('rubriek',[''])[0].strip()
   reg=q.get('register',[''])[0].strip();year=q.get('year',[''])[0].strip()
   need_inventory=bool(inv or notary or typ or rub or reg or year)
   sql='select p.id,p.scan from pages p';args=[]
   icols=set()
   if need_inventory:
    has_inventory=c.execute("select 1 from sqlite_master where type='table' and name='inventory'").fetchone()
    if not has_inventory:
     c.close();return self.out(b'[]','application/json')
    icols={x[1] for x in c.execute('pragma table_info(inventory)')}
    sql+=' left join inventory i on i.identifier=p.inventory_id'
   sql+=' where 1=1'
   f=q.get('filter',[''])[0]
   if f=='two':sql+=" and p.side in ('links','rechts')"
   filters=[('inv','identifier',inv),('notary','series_title',notary),('type','aktetype',typ),('rubriek','rubriek',rub)]
   for key,col,val in filters:
    if val:
     if col not in icols:sql+=' and 1=0'
     else:sql+=f" and lower(coalesce(i.{col},'')) like lower(?)";args.append('%'+val+'%')
   if reg:
    if 'register_code' in icols:sql+=" and upper(coalesce(i.register_code,''))=upper(?)";args.append(reg)
    else:sql+=" and 1=0"
   if year:
    if 'van' in icols and 'tot' in icols:sql+=' and (i.van<=? and i.tot>=?)';args.extend([year,year])
    else:sql+=' and 1=0'
   sql+=' order by p.id'
   try:
    r=[dict(x) for x in c.execute(sql,args)]
    _ilog('PAGELOAD',f'database={DB} rows={len(r)} filters={int(need_inventory)}')
   except Exception as e:
    _ilog('PAGELOAD',f'ERROR database={DB} sql={sql!r} args={args!r} error={type(e).__name__}: {e}')
    c.close();raise
   c.close()
   return self.out(json.dumps(r,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/meta-options':
   # v29.345: de viewer kan dit endpoint al vragen vóór een nieuw project is
   # geïnitialiseerd. Geef dan lege filters terug in plaats van een traceback.
   c=con()
   try:
    has_inventory=c.execute("select 1 from sqlite_master where type='table' and name='inventory'").fetchone()
    if not has_inventory:
     data={'inv':[],'notary':[],'type':[],'rubriek':[],'register':[]}
    else:
     icols={x[1] for x in c.execute('pragma table_info(inventory)')}
     def vals(col):
      if col not in icols:return []
      return [x[0] for x in c.execute(f"select distinct {col} from inventory where coalesce({col},'')<>'' order by {col}")]
     data={'inv':vals('identifier'),'notary':vals('series_title'),'type':vals('aktetype'),'rubriek':vals('rubriek'),'register':vals('register_code')}
   finally:
    c.close()
   return self.out(json.dumps(data,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/inventory-registers':
   c=con()
   # Projects that were never re-imported lack this table; build it from the bundled invnr-*.xlsx on first use.
   if not c.execute("select 1 from sqlite_master where type='table' and name='inventory_register_rows'").fetchone():
    with _SCHEMA_MIGRATION_LOCK:
     sync_inventory_registers(c);c.commit()
   reg=q.get('register',[''])[0].strip();term=q.get('q',[''])[0].strip();sql='select * from inventory_register_rows where 1=1';args=[]
   if reg:sql+=' and upper(register_code)=upper(?)';args.append(reg)
   if term:
    sql+=" and (coalesce(register_code,'') like ? or coalesce(identifier,'') like ? or coalesce(series_code,'') like ? or coalesce(series_title,'') like ? or coalesce(van,'') like ? or coalesce(tot,'') like ? or coalesce(rubriek,'') like ? or coalesce(aktetype,'') like ?)";args.extend(['%'+term+'%']*8)
   allowed={'register_code','identifier','series_code','series_title','van','tot','rubriek','aktetype'}
   for col in allowed:
    val=q.get('f_'+col,[''])[0].strip()
    if val: sql+=f" and coalesce({col},'') like ?";args.append('%'+val+'%')
   sort=q.get('sort',['register_code'])[0].strip();direction=q.get('dir',['asc'])[0].strip().lower()
   if sort not in allowed: sort='register_code'
   direction='desc' if direction=='desc' else 'asc'
   # Numerieke inventaris-/jaarvelden natuurlijk sorteren; tekstvelden alfabetisch.
   if sort in {'identifier','series_code','van','tot'}:
    order=f"case when trim(coalesce({sort},'')) glob '[0-9]*' then cast({sort} as integer) end {direction}, {sort} collate nocase {direction}"
   else:
    order=f"{sort} collate nocase {direction}"
   sql+=' order by '+order+', register_code collate nocase, length(identifier), identifier limit 5000';rows=[dict(x) for x in c.execute(sql,args)]
   regs=[x[0] for x in c.execute('select distinct register_code from inventory_register_rows order by register_code')]
   c.close();return self.out(json.dumps({'registers':regs,'rows':rows,'count':len(rows)},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/page':
   try:
    page_id=int(q['id'][0]);data=payload(page_id)
    return self.out(json.dumps(data,ensure_ascii=False).encode(),'application/json')
   except Exception as e:
    _ilog('PAGE',f'ERROR id={q.get("id",["?"])[0]} database={DB} {type(e).__name__}: {e}')
    raise
  if u.path=='/api/result-preview-build':
   inv=q.get('inv',[''])[0].strip()
   term=q.get('q',[''])[0].strip();mode=q.get('mode',['all'])[0]
   parts=re.findall(r'"([^"]+)"|(\S+)',term)
   terms=[normalize_search_text(a or b).casefold() for a,b in parts if (a or b)]
   c=con()
   if inv: rows0=c.execute('select inventory_id,deed_no,search_text from deeds where inventory_id=? order by deed_no',(inv,)).fetchall()
   else: rows0=c.execute('select inventory_id,deed_no,search_text from deeds order by inventory_id,deed_no').fetchall()
   names=[];seen=set()
   for rr in rows0:
    txt=(rr['search_text'] or '').casefold()
    ok=bool(terms) and (all(w in txt for w in terms) if mode!='any' else any(w in txt for w in terms))
    if not ok:continue
    page_ids=[x['page_id'] for x in c.execute('select page_id from deed_pages where inventory_id=? and deed_no=? order by seq',(rr['inventory_id'],rr['deed_no']))]
    found=None
    for pid in page_ids:
     for ln in c.execute('select text from lines where page_id=? order by seq',(pid,)):
      lt=normalize_search_text(ln['text'] or '').casefold()
      if any(w in lt for w in terms):
       pr=c.execute('select jpg from pages where id=?',(pid,)).fetchone()
       found=pr['jpg'] if pr else None;break
     if found:break
    if found and found not in seen:seen.add(found);names.append(found)
   c.close()
   made=0;existing=0;errors=[]
   for name in names:
    try:
     p=JPG/Path(name).name
     if not p.exists():errors.append(name+' ontbreekt');continue
     st=p.stat();key=re.sub(r'[^A-Za-z0-9_.-]+','_',p.stem)+f'_{st.st_size}_{int(st.st_mtime)}_800.jpg'
     tp=THUMB_DIR/key
     if tp.exists():existing+=1
     else:thumb_bytes(name,800);made+=1
    except Exception as e:errors.append(f'{name}: {e}')
   return self.out(json.dumps({'total':len(names),'made':made,'existing':existing,'errors':errors[:10]},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/thumb-warm':
   name=q.get('name',[''])[0]
   try:
    data=thumb_bytes(name,650)
    return self.out(json.dumps({'ok':bool(data),'jpg':name}).encode(),'application/json')
   except Exception as e:
    return self.out(json.dumps({'ok':False,'jpg':name,'error':str(e)},ensure_ascii=False).encode(),'application/json',500)
  if u.path=='/thumb':
   name=q.get('name',[''])[0];maxw=q.get('w',['800'])[0]
   try:data=thumb_bytes(name,maxw)
   except Exception as e:return self.out(('thumbnail fout: '+str(e)).encode(),'text/plain',500)
   return self.out(data,'image/jpeg',cache=True) if data is not None else self.out(b'not found','text/plain',404)
  if u.path=='/image':
   p=JPG/Path(unquote(q.get('name',[''])[0])).name
   # Bron-JPG's veranderen niet tijdens een sessie: browser mag ze echt cachen.
   return self.out(p.read_bytes(),mimetypes.guess_type(p.name)[0] or 'image/jpeg',cache=True) if p.exists() else self.out(b'not found','text/plain',404)
  self.out(b'not found','text/plain',404)
 def do_POST(self):
  _project_request_enter(False)
  try:return self._do_POST_impl()
  finally:_project_request_exit(False)
 def _do_POST_impl(self):
  u=urlparse(self.path);n=int(self.headers.get('Content-Length','0'));d=json.loads(self.rfile.read(n) or b'{}')
  if u.path=='/api/er/decision':
   try:
    er=_load_er_module()
    pid=int(d.get('pair_id') or 0)
    dec=str(d.get('decision') or '').strip()
    note=str(d.get('note') or '')
    with _ER_LOCK:res=er.set_er_decision(pid,dec,note,ROOT)
    return self.out(json.dumps(res,ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/er/run':
   try:
    er=_load_er_module()
    with _ER_LOCK:stats=er.run_entity_resolution(ROOT)
    return self.out(json.dumps({'ok':True,'stats':stats},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',500)
  if u.path=='/api/er/apply-to-graph':
   try:
    res=er_apply_to_graph()
    return self.out(json.dumps(res,ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',500)
  if u.path=='/api/report-settings':
   try:
    kind=str(d.get('report') or '').strip();settings=d.get('settings') or {}
    if _report_kind(kind) not in REPORT_DEFS:raise ValueError('Onbekend rapport')
    if not isinstance(settings,dict):raise ValueError('Ongeldige rapportinstellingen')
    c=con();vr=c.execute('select 1 from report_variants where variant_id=?',(kind,)).fetchone()
    if vr:
     c.execute('update report_variants set settings_json=?,updated_at=CURRENT_TIMESTAMP where variant_id=?',(json.dumps(settings,ensure_ascii=False),kind));c.commit();c.close();return self.out(b'{"ok":true}','application/json')
    c.execute("insert into report_settings(report_id,settings_json,updated_at) values(?,?,CURRENT_TIMESTAMP) on conflict(report_id) do update set settings_json=excluded.settings_json,updated_at=CURRENT_TIMESTAMP",(kind,json.dumps(settings,ensure_ascii=False)));c.commit();c.close();
    return self.out(json.dumps({'ok':True},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/report-save-as':
   try:
    d=json.loads(body or '{}');base=_report_kind(str(d.get('report') or 'akten'));title=str(d.get('title') or '').strip();settings=d.get('settings') or {}
    if base not in REPORT_DEFS or not title:raise ValueError('Titel ontbreekt')
    vid='custom_'+datetime.now().strftime('%Y%m%d%H%M%S%f');c=con();c.execute('insert into report_variants(variant_id,title,base_report,settings_json) values(?,?,?,?)',(vid,title,base,json.dumps(settings,ensure_ascii=False)));c.commit();c.close();return self.out(json.dumps({'ok':True,'id':vid,'title':title,'base':base},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/report-rename':
   try:
    d=json.loads(body or '{}');vid=str(d.get('report') or '');title=str(d.get('title') or '').strip();
    if not title:raise ValueError('Titel ontbreekt')
    c=con();cur=c.execute('update report_variants set title=?,updated_at=CURRENT_TIMESTAMP where variant_id=?',(title,vid));c.commit();c.close();
    if not cur.rowcount:raise ValueError('Alleen gekopieerde rapporten kunnen worden hernoemd')
    return self.out(b'{"ok":true}','application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/report-variant-delete':
   try:
    d=json.loads(body or '{}');vid=str(d.get('report') or '');c=con();cur=c.execute('delete from report_variants where variant_id=?',(vid,));c.commit();c.close();
    if not cur.rowcount:raise ValueError('Alleen gekopieerde rapporten kunnen worden verwijderd')
    return self.out(b'{"ok":true}','application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/report-settings-delete':
   try:
    kind=str(d.get('report') or '').strip();c=con();c.execute('delete from report_settings where report_id=?',(kind,));c.commit();c.close();return self.out(b'{"ok":true}','application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/date-knowledge-delete':
   try:
    rid=int(d.get('id'));kc=knowledge_con();kc.execute("delete from date_knowledge where id=?",(rid,));kc.commit();kc.close()
    return self.out(b'{"ok":true}','application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/date-knowledge':
   try:
    comp=d.get('component');pat=d.get('pattern');val=d.get('value');scope=d.get('scope','global')
    add_knowledge(comp,pat,val,scope,d.get('note',''));changed=reapply_knowledge_rule(comp,pat,val,scope)
    return self.out(json.dumps({'ok':True,'changed':changed},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/scheepswrak-beoordeling':
   try:
    inv=str(d.get('inventory_id') or '').strip();no=deed_no_value(d.get('deed_no') or 0);val=str(d.get('value') or '').strip().upper()
    if not inv or not no:raise ValueError('Akte ontbreekt')
    if val not in ('Y','N',''):raise ValueError('Ongeldige beoordeling')
    c=con()
    if val:
     c.execute("insert into deed_manual_review(inventory_id,deed_no,scheepswrak_beoordeling,scheepswrak_beoordeeld_at) values(?,?,?,CURRENT_TIMESTAMP) on conflict(inventory_id,deed_no) do update set scheepswrak_beoordeling=excluded.scheepswrak_beoordeling,scheepswrak_beoordeeld_at=CURRENT_TIMESTAMP",(inv,no,val))
    else:c.execute('delete from deed_manual_review where inventory_id=? and deed_no=?',(inv,no))
    c.commit();c.close();return self.out(json.dumps({'ok':True,'value':val},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/deed-split':
   try:
    inv=str(d.get('inventory_id') or '').strip();base=deed_no_value(d.get('deed_no'));cuts=sorted(set(int(x) for x in (d.get('cuts') or []) if str(x).isdigit()))
    if not inv or not base:raise ValueError('Inventarisnummer of aktenummer ontbreekt')
    if isinstance(base,float) and not base.is_integer():raise ValueError('Splits een hoofdakte (bijv. 220), niet een bestaande subakte.')
    c=con();row=c.execute('select * from deeds where inventory_id=? and deed_no=?',(inv,base)).fetchone()
    if not row:raise ValueError('Akte niet gevonden')
    body=_deed_body(row['source_text'] or '');lines=body.splitlines()
    cuts=[x for x in cuts if 0<x<len(lines)]
    if not cuts:raise ValueError('Plaats minimaal één knippunt.')
    bounds=[0]+cuts+[len(lines)];parts=['\n'.join(lines[bounds[i]:bounds[i+1]]).strip() for i in range(len(bounds)-1)]
    if any(not x for x in parts):raise ValueError('Een knippunt levert een lege akte op.')
    # Oude handmatige kinderen van dezelfde hoofdakte vervangen.
    lo=float(base);hi=lo+1
    oldkids=[r['deed_no'] for r in c.execute('select deed_no from deeds where inventory_id=? and deed_no>? and deed_no<?',(inv,lo,hi))]
    for kn in oldkids:
     for t in ('deed_pages','deed_language','deed_language_segments','deed_translations','deed_keyword_analysis','deed_manual_review','deed_ai_analysis','deed_ai_persons','deed_ai_ships','deed_ai_skippers','deed_ai_locations','deed_ai_goods','deed_ai_organizations','deed_ai_artworks','deed_ai_estate_items'):
      try:c.execute(f'delete from {t} where inventory_id=? and deed_no=?',(inv,kn))
      except sqlite3.Error:pass
     c.execute('delete from deeds where inventory_id=? and deed_no=?',(inv,kn))
    # Afgeleide analyse van de hoofdakte ongeldig maken; brondata/pages blijven behouden.
    for t in ('deed_language','deed_language_segments','deed_translations','deed_keyword_analysis','deed_ai_analysis','deed_ai_persons','deed_ai_ships','deed_ai_skippers','deed_ai_locations','deed_ai_goods','deed_ai_organizations','deed_ai_artworks','deed_ai_estate_items'):
     try:c.execute(f'delete from {t} where inventory_id=? and deed_no=?',(inv,base))
     except sqlite3.Error:pass
    pageids=[x['page_id'] for x in c.execute('select page_id from deed_pages where inventory_id=? and deed_no=? order by seq',(inv,base))]
    def src_for(no,txt):
     return f"Akte {deed_no_label(no)}\nDatum: {row['work_date'] or 'onbekend'}\nBestand: {row['source_files'] or row['start_file'] or ''}\n\n{txt}"
    # Hoofdakte houdt nummer; nieuwe delen krijgen .1, .2, ...
    c.execute('update deeds set source_text=?,search_text=?,first_text=?,line_count=? where inventory_id=? and deed_no=?',(src_for(base,parts[0]),normalize_search_text(parts[0]),parts[0][:500],len(parts[0].splitlines()),inv,base))
    cols=[x[1] for x in c.execute('pragma table_info(deeds)') if x[1] not in ('id','inventory_id','deed_no','source_text','search_text','first_text','line_count')]
    for i,txt in enumerate(parts[1:],1):
     no=float(f'{int(base)}.{i}')
     vals=[row[x] for x in cols]
     names=['inventory_id','deed_no']+cols+['source_text','search_text','first_text','line_count']
     values=[inv,no]+vals+[src_for(no,txt),normalize_search_text(txt),txt[:500],len(txt.splitlines())]
     c.execute('insert into deeds('+','.join(names)+') values('+','.join('?' for _ in names)+')',values)
     for seq,pid in enumerate(pageids,1):c.execute('insert or ignore into deed_pages(inventory_id,deed_no,page_id,seq) values(?,?,?,?)',(inv,no,pid,seq))
    c.execute("insert into project_meta(key,value) values(?,?) on conflict(key) do update set value=excluded.value",('manual_split:'+inv+':'+deed_no_label(base),json.dumps({'cuts':cuts,'parts':len(parts),'at':datetime.now().isoformat(timespec='seconds')})))
    refresh_global_deed_ids(c,inv)
    c.commit();c.close()
    return self.out(json.dumps({'ok':True,'inventory_id':inv,'base':base,'deeds':[deed_no_value(f'{int(base)}.{i}') if i else base for i in range(len(parts))]},ensure_ascii=False).encode(),'application/json')
   except Exception as e:
    try:c.rollback();c.close()
    except:pass
    return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/keyword-analysis-run':
   try:
    scope=str(d.get('scope') or 'stale');inv=str(d.get('inventory_id') or '').strip()
    with KEYWORD_JOB_LOCK:
     if KEYWORD_JOB.get('running'):return self.out(json.dumps({'ok':True,'already_running':True},ensure_ascii=False).encode(),'application/json')
     KEYWORD_JOB.update(running=True,status='wachten',total=0,done=0,inventories_total=0,inventories_done=0,workers=3,active={},errors=[],n_to_y=0,y_to_n=0,ai_candidates=0)
    threading.Thread(target=keyword_analysis_job,args=(scope,inv),daemon=True).start()
    return self.out(json.dumps({'ok':True,'started':True},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/keyword-pattern-add':
   try:
    cat=str(d.get('category') or '').strip();kw=str(d.get('keyword') or '').strip();whole=bool(d.get('whole_word'));nots=str(d.get('exclude') or '').strip()
    if cat not in KEYWORD_PATTERN_FILES:raise ValueError('Ongeldige patrooncategorie')
    if not kw:raise ValueError('Geen woord of tekstdeel opgegeven')
    fp=PATTERN_DIR/KEYWORD_PATTERN_FILES[cat];PATTERN_DIR.mkdir(parents=True,exist_ok=True)
    existing=fp.read_text(encoding='utf-8-sig') if fp.exists() else ''
    line=kw+('#H' if whole else '')+(('#'+nots) if nots else '')
    normalized=[x.strip().lower() for x in existing.splitlines() if x.strip() and not x.lstrip().startswith('#')]
    if line.lower() not in normalized:
     with fp.open('a',encoding='utf-8') as f:
      if existing and not existing.endswith('\n'):f.write('\n')
      f.write(line+'\n')
    return self.out(json.dumps({'ok':True,'line':line,'file':fp.name,'version':keyword_pattern_version()},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/keyword-pattern-save':
   try:
    name=Path(str(d.get('name') or '')).name
    allowed=set(KEYWORD_PATTERN_FILES.values())|{SELECT_PATTERN_FILE}
    if name not in allowed:raise ValueError('Ongeldig patroonbestand')
    PATTERN_DIR.mkdir(parents=True,exist_ok=True);(PATTERN_DIR/name).write_text(str(d.get('content') or ''),encoding='utf-8')
    return self.out(json.dumps({'ok':True,'version':keyword_pattern_version()},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/lmstudio-settings':
   base=str(d.get('base_url') or 'http://127.0.0.1:1234/v1').strip().rstrip('/');model=str(d.get('model') or '').strip();chunk_size=max(250,min(12000,int(d.get('chunk_size') or 1500)))
   c=con();c.execute("insert into project_meta(key,value) values('lmstudio_base_url',?) on conflict(key) do update set value=excluded.value",(base,));c.execute("insert into project_meta(key,value) values('lmstudio_model',?) on conflict(key) do update set value=excluded.value",(model,));c.execute("insert into project_meta(key,value) values('lmstudio_chunk_size',?) on conflict(key) do update set value=excluded.value",(str(chunk_size),));c.commit();c.close();return self.out(json.dumps({'ok':True,'chunk_size':chunk_size}).encode(),'application/json')
  if u.path=='/api/lmstudio-test':
   return self.out(json.dumps(lmstudio_connection_test(),ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/lm-analysis-preview':
   scope=str(d.get('scope') or 'all');inv=str(d.get('inventory_id') or '');items=d.get('items') or [];skip=bool(d.get('skip_existing',True))
   allj=lm_analysis_candidates(scope,inv,items,False);jobs=lm_analysis_candidates(scope,inv,items,skip)
   return self.out(json.dumps({'ok':True,'found':len(allj),'existing_ok':len(allj)-len(jobs),'to_process':len(jobs)},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/lm-analysis-job-stop':
   with LM_ANALYSIS_LOCK:LM_ANALYSIS_JOB['stop_requested']=True;LM_ANALYSIS_JOB['message']='Stop aangevraagd'
   return self.out(json.dumps({'ok':True}).encode(),'application/json')
  if u.path=='/api/lm-analysis-job-start':
   scope=str(d.get('scope') or 'all');inv=str(d.get('inventory_id') or '');items=d.get('items') or [];skip=bool(d.get('skip_existing',True));workers=max(1,min(24,int(d.get('workers') or 1)))
   try:jobs=lm_analysis_candidates(scope,inv,items,skip)
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
   with LM_ANALYSIS_LOCK:
    if LM_ANALYSIS_JOB['running']:return self.out(json.dumps({'error':'Lokale analyse draait al.'},ensure_ascii=False).encode(),'application/json',409)
    LM_ANALYSIS_JOB.update(running=bool(jobs),stop_requested=False,done=0,total=len(jobs),errors=0,lm_errors=0,db_errors=0,db_retries=0,saved=0,repaired=0,retried=0,current='',message=(f'{len(jobs)} akten geselecteerd' if jobs else 'Geen passende akten gevonden'),workers=workers,last_errors=[],scope=scope,active=[],chunk_size=lmstudio_chunk_size(),started_monotonic=(time.monotonic() if jobs else 0.0),completion_times=[],timing_count=0,timing_prepare_sec=0.0,timing_lm_sec=0.0,timing_db_queue_sec=0.0,timing_db_write_sec=0.0,lm_requests=0,lm_request_sec=0.0,lm_full_deeds=0,lm_fallback_deeds=0,lm_fallback_requests=0,lm_main_requests=0,lm_json_repair_requests=0,lm_extra_requests=0)
   job_db=str(DB)
   with LM_ANALYSIS_LOCK: LM_ANALYSIS_JOB['database']=job_db;LM_ANALYSIS_JOB['project_no']=NOTARY_NO
   if jobs:threading.Thread(target=lm_analysis_job_run,args=(jobs,workers,skip,job_db),daemon=True).start()
   return self.out(json.dumps({'ok':True,'total':len(jobs),'workers':workers},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/ai-connection-test':
   try:
    mode=str(d.get('mode') or 'basic').strip().lower();model=str(d.get('model') or '').strip() or None
    if model and model not in ('deepseek-flash','deepseek-v4-pro'):raise ValueError('Ongeldig model')
    return self.out(json.dumps(deepseek_connection_test(mode,model),ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'ok':False,'error':str(e)},ensure_ascii=False).encode(),'application/json',500)
  if u.path=='/api/ai-analysis-job-stop':
   with AI_ANALYSIS_LOCK:AI_ANALYSIS_JOB['stop_requested']=True;AI_ANALYSIS_JOB['message']='Stop aangevraagd'
   return self.out(json.dumps({'ok':True}).encode(),'application/json')
  if u.path=='/api/ai-analysis-preview':
   scope=str(d.get('scope') or 'all');inv=str(d.get('inventory_id') or '');no=d.get('deed_no');items=d.get('items') or [];mar=bool(d.get('maritime_only',True));skip_existing=bool(d.get('skip_existing',True))
   if scope not in ('all','inventory','selected'):return self.out(json.dumps({'error':'Ongeldig bereik'},ensure_ascii=False).encode(),'application/json',400)
   if scope=='selected':mar=False
   try:
    all_jobs=ai_analysis_candidates(scope,inv,no,mar,items,False)
    jobs=ai_analysis_candidates(scope,inv,no,mar,items,skip_existing)
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
   return self.out(json.dumps({'ok':True,'found':len(all_jobs),'existing_ok':len(all_jobs)-len(jobs) if skip_existing else 0,'to_process':len(jobs),'skip_existing':skip_existing},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/ai-analysis-job-start':
   if not deepseek_key():return self.out(json.dumps({'error':'Geen AI API-sleutel beschikbaar.'},ensure_ascii=False).encode(),'application/json',400)
   scope=str(d.get('scope') or 'all');inv=str(d.get('inventory_id') or '');no=d.get('deed_no');items=d.get('items') or [];mar=bool(d.get('maritime_only',True));skip_existing=bool(d.get('skip_existing',True));workers=max(1,min(25,int(d.get('workers') or 6)))
   if scope not in ('all','inventory','selected'):return self.out(json.dumps({'error':'Ongeldig bereik'},ensure_ascii=False).encode(),'application/json',400)
   if scope=='selected':mar=False
   try:jobs=ai_analysis_candidates(scope,inv,no,mar,items,skip_existing)
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
   with AI_ANALYSIS_LOCK:
    if AI_ANALYSIS_JOB['running']:return self.out(json.dumps({'error':'AI-analyse draait al.'},ensure_ascii=False).encode(),'application/json',409)
    AI_ANALYSIS_JOB.update(running=bool(jobs),stop_requested=False,done=0,total=len(jobs),errors=0,current='',message=(f'{len(jobs)} akten geselecteerd' if jobs else 'Geen passende akten gevonden'),workers=workers,last_errors=[],scope=scope,maritime_only=mar,skip_existing=skip_existing,active=[],timeout_seconds=180)
   if jobs:threading.Thread(target=ai_analysis_job_run,args=(jobs,workers),daemon=True).start()
   return self.out(json.dumps({'ok':True,'total':len(jobs),'workers':workers},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/translation-job-stop':
   with TRANSLATE_LOCK:
    TRANSLATE_JOB['stop_requested']=True
    TRANSLATE_JOB['message']='Stop aangevraagd · lopende DeepSeek-aanvragen worden nog afgemaakt'
   return self.out(json.dumps({'ok':True},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/translation-job-start':
   if not deepseek_key():return self.out(json.dumps({'error':'Geen DeepSeek API-sleutel beschikbaar.'},ensure_ascii=False).encode(),'application/json',400)
   with TRANSLATE_LOCK:
    if TRANSLATE_JOB['running']:return self.out(json.dumps({'ok':True,'already_running':True},ensure_ascii=False).encode(),'application/json')
   workers=max(1,min(12,int(d.get('workers') or 6)))
   try:jobs,stats=translation_candidates()
   except Exception as e:return self.out(json.dumps({'error':'Kandidaten tellen mislukt: '+str(e)},ensure_ascii=False).encode(),'application/json',500)
   with TRANSLATE_LOCK:
    TRANSLATE_JOB.update(running=bool(jobs),stop_requested=False,done=0,total=len(jobs),errors=0,current='',
     message=(f"{len(jobs)} te vertalen akten gevonden" if jobs else 'Geen te vertalen teksten gevonden'),
     workers=workers,full_foreign=stats.get('full_foreign',0),mixed_foreign=stats.get('mixed_foreign',0),
     already_translated=stats.get('already_translated',0),legacy_language_used=0,stale_language=0,last_errors=[])
   if jobs:threading.Thread(target=translation_all_job,args=(jobs,workers,stats),daemon=True).start()
   return self.out(json.dumps({'ok':True,'workers':workers,'total':len(jobs),'stats':stats},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/deepseek-model':
   model=str(d.get('model','')).strip()
   if model not in ('deepseek-flash','deepseek-v4-pro'): return self.out(json.dumps({'ok':False,'error':'Ongeldig DeepSeek-model'},ensure_ascii=False).encode(),'application/json',400)
   c=con();c.execute("insert into project_meta(key,value) values('deepseek_model',?) on conflict(key) do update set value=excluded.value",(model,));c.commit();c.close()
   return self.out(json.dumps({'ok':True,'model':model},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/deepseek-settings':
   p=str(d.get('key_file') or '').strip()
   if p and not Path(p).is_file():return self.out(json.dumps({'error':'Bestand niet gevonden: '+p},ensure_ascii=False).encode(),'application/json',400)
   c=con();c.execute("insert into project_meta(key,value) values('deepseek_key_file',?) on conflict(key) do update set value=excluded.value",(p,));c.commit();c.close()
   return self.out(json.dumps({'ok':True,'key_file':p,'configured':bool(deepseek_key())},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/deepseek-translate-selected':
   items=d.get('items') or [];results=[];errors=[]
   for x in items:
    try:
     inv=str(x.get('inventory_id') or '');no=int(x.get('deed_no') or 0);rr=translate_selected_deed(inv,no)
     results.append({'inventory_id':inv,'deed_no':no,'count':len(rr)})
    except Exception as e:errors.append({'inventory_id':x.get('inventory_id'),'deed_no':x.get('deed_no'),'error':str(e)})
   return self.out(json.dumps({'ok':not errors,'results':results,'errors':errors},ensure_ascii=False).encode(),'application/json',200 if not errors else 207)
  if u.path=='/api/deepseek-translate':
   inv=str(d.get('inventory_id') or '');no=deed_no_value(d.get('deed_no') or 0);c=con()
   try:
    targets=translation_targets(c,inv,no)
    if not targets:raise RuntimeError('Geen inhoudelijk anderstalige tekstblokken gevonden om te vertalen.')
    results=[]
    for seg,lg,txt in targets:
     if not txt.strip():continue
     tr,model=deepseek_translate(txt,lg)
     c.execute("""insert into deed_translations(inventory_id,deed_no,segment_no,source_language,source_text,translation_nl,provider,model,translated_at,status)
      values(?,?,?,?,?,?,?, ?,CURRENT_TIMESTAMP,'ok') on conflict(inventory_id,deed_no,segment_no) do update set
      source_language=excluded.source_language,source_text=excluded.source_text,translation_nl=excluded.translation_nl,
      provider=excluded.provider,model=excluded.model,translated_at=CURRENT_TIMESTAMP,status='ok'""",(inv,no,seg,lg,txt,tr,'DeepSeek',model))
     c.commit();results.append({'segment_no':seg,'language':lg,'translation_nl':tr,'model':model})
    c.close();return self.out(json.dumps({'ok':True,'count':len(results),'results':results},ensure_ascii=False).encode(),'application/json')
   except Exception as e:
    c.close();return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',500)
  if u.path=='/api/language-analyze':
   try:
    inv=str(d.get('inventory_id') or '').strip();scope=str(d.get('scope') or 'deed');no=d.get('deed_no');skip=bool(d.get('skip_existing',True))
    if scope=='all':
     done,ninv=analyze_language_all(skip);return self.out(json.dumps({'ok':True,'count':done,'inventories':ninv},ensure_ascii=False).encode(),'application/json')
    if not inv:raise ValueError('inventarisnummer ontbreekt')
    done=analyze_language_inventory(inv,deed_no_value(no) if scope=='deed' and no is not None else None,skip)
    return self.out(json.dumps({'ok':True,'count':done},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/quick-tags':
   try:
    jpgs=[Path(str(x)).name for x in (d.get('jpgs') or []) if str(x).strip()]
    field=str(d.get('field') or '').strip();value=1 if d.get('value',True) else 0;tag_value=str(d.get('tag_value') or '').strip()
    if field not in ('repertoire','tabel','wrak','merktekens','onderwerp'):raise ValueError('ongeldig veld')
    if field=='onderwerp' and value and not tag_value:raise ValueError('vul een onderwerp in')
    c=con()
    for jpg in jpgs:
     if field in ('repertoire','tabel'):
      c.execute("insert into page_tags(jpg,repertoire,tabel,updated_at) values(?,0,0,CURRENT_TIMESTAMP) on conflict(jpg) do nothing",(jpg,))
      c.execute(f"update page_tags set {field}=?,updated_at=CURRENT_TIMESTAMP where jpg=?",(value,jpg))
     if value:
      c.execute("insert into jpg_tags(jpg,tag_type,tag_value,updated_at) values(?,?,?,CURRENT_TIMESTAMP) on conflict(jpg,tag_type,tag_value) do update set updated_at=CURRENT_TIMESTAMP",(jpg,field,tag_value))
     else:
      if field=='onderwerp' and tag_value:c.execute("delete from jpg_tags where jpg=? and tag_type=? and tag_value=?",(jpg,field,tag_value))
      else:c.execute("delete from jpg_tags where jpg=? and tag_type=?",(jpg,field))
    c.commit();c.close()
    return self.out(json.dumps({'ok':True,'count':len(jpgs)}).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  c=con();c.execute('insert into corrections(page_id,region_id,kind) values(?,?,?) on conflict(page_id,region_id) do update set kind=excluded.kind',(d['page_id'],d['region_id'],d['kind']));c.commit();c.close();self.out(b'{"ok":true}','application/json')
 def log_message(self,*a):pass
if __name__=='__main__':
 init()
 server=make_server(H)
 port=server.server_address[1]
 SESSION_PORT=port
 url=f'http://127.0.0.1:{port}'
 print(f'Akteherkenning v29.345: {url}')
 print(f'Sessie-ID: {SESSION_ID} · poort {port} · PID {os.getpid()}')
 print('LET OP: een tweede sessie moet een ANDERE poort tonen (bijv. 9283).')
 print('Vrije lokale poort automatisch gekozen; meerdere projectsessies kunnen naast elkaar draaien.')
 print('Bronbestanden worden niet gewijzigd. Stoppen: Ctrl+C')
 threading.Thread(target=lambda:(time.sleep(.6),webbrowser.open(url+'/?v=29.345&session='+SESSION_ID)),daemon=True).start()
 server.serve_forever()