import queue
import zlib
from pathlib import Path, PureWindowsPath
from contextlib import closing, contextmanager
from functools import lru_cache
from tempfile import TemporaryDirectory
import difflib
import unicodedata
from http.server import ThreadingHTTPServer,BaseHTTPRequestHandler
from urllib.parse import urlparse,parse_qs,unquote,quote
import sqlite3,csv,json,mimetypes,webbrowser,threading,time,re,zipfile,shutil,io,os,random,hashlib,urllib.request,urllib.error,xml.etree.ElementTree as ET,queue,subprocess,socket
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, Alignment
from PIL import Image
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import date,timedelta,datetime
from analysis import classify,classify_lines,detect_beginnings,detect_dates
from splitproef import (
 DATE_START, MARKER, NOTARY_START, boundary_prompt, propose_cuts, source_token, summary_signal, validate_boundary_reply,
)
import naamkoppeling_patch
from canonieke_namen import normalize_role_labels
# v29.419: bepaal de installatie-root dynamisch vanaf de map waarin app.py staat.
# Hierdoor blijft Akteherkenning werken wanneer Windows een externe schijf een andere
# stationsletter geeft (bijv. E: -> D:). Verwachte layout:
#   <ROOT>\Akteherkenning_app\app.py
#   <ROOT>\projecten
APP_VERSION='29.713'
_IIIF_SCAN_LOOKUP_CACHE = {}
_IIIF_SCAN_LOOKUP_CACHE_LOCK = threading.Lock()
# v29.575: een inventaris uit de centrale scandatabase maar één keer lezen.
_IIIF_INVENTORY_CACHE_DONE = set()
_IIIF_CENTRAL_INDEX_CHECKED = set()
_IIIF_CENTRAL_INDEX_LOCK = threading.Lock()
_IIIF_INVENTORY_LOAD_LOCK = threading.Lock()
APP_DIR=Path(__file__).resolve().parent
ROOT=APP_DIR.parent
PROJECTS_DIR=ROOT/'projecten'; PROJECTS_DIR.mkdir(parents=True,exist_ok=True)
# v29.419: NOOIT meer een gedeeld active_project.json gebruiken om een nieuwe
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
# gebruiken als bij Projecten > Open. v29.419 deed dit alleen tijdens de switch,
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

# v29.419: projectswitch-gate. Normale HTTP-requests mogen parallel lopen,
# maar een projectswitch wacht tot alle lopende requests klaar zijn en blokkeert
# nieuwe requests totdat alle globale projectpaden/DB-verwijzingen atomair zijn omgezet.
_PROJECT_GATE_COND=threading.Condition(threading.RLock())
_PROJECT_GATE_READERS=0
_PROJECT_GATE_SWITCHING=False
# v29.419: actief is uitsluitend sessiestatus. Bij programma-start is geen project geopend.
SESSION_PROJECT_OPEN=False
SESSION_PROJECT_PREPARED=False
SESSION_SELECTED_SOURCE_ROOT=''
SESSION_ID=f'{os.getpid()}-{int(time.time())}'
SESSION_PORT=None

def _project_request_enter(exclusive=False, *, drain=False):
 global _PROJECT_GATE_READERS,_PROJECT_GATE_SWITCHING
 with _PROJECT_GATE_COND:
  if exclusive:
   t0=time.perf_counter()
   while _PROJECT_GATE_SWITCHING:
    _PROJECT_GATE_COND.wait(timeout=.1)
   _PROJECT_GATE_SWITCHING=True
   # v29.492: een project-open mag niet minutenlang wachten op een oude, trage
   # viewer-GET (bijv. pagina/image). Geef normale requests kort de kans af te ronden;
   # daarna schakelen we door. De browser wordt direct na Open volledig herladen.
   deadline=time.perf_counter()+1.0
   while _PROJECT_GATE_READERS and (drain or time.perf_counter()<deadline):
    _PROJECT_GATE_COND.wait(timeout=.05)
   waited=time.perf_counter()-t0
   if waited>.05 or _PROJECT_GATE_READERS:
    _ilog('PROJECT-OPEN-TIMING',f'gate_wait={waited:.3f}s readers_over={_PROJECT_GATE_READERS}')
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
# v29.524: projectoverstijgende kennistabel met tekstuele afsluitwoorden/-frasen.
# Deze staat bewust naast de bestaande geometrische afsluiterlogica; niets daarvan wordt vervangen.
CLOSING_KNOWLEDGE_DB=ROOT/'afsluittekst_kennisbank.sqlite'

def closing_knowledge_con():
 c=sqlite3.connect(CLOSING_KNOWLEDGE_DB);c.row_factory=sqlite3.Row
 c.execute("create table if not exists closing_text_knowledge(id integer primary key autoincrement,pattern text not null unique,active integer not null default 1,note text,created_at text default current_timestamp,use_count integer not null default 0,last_seen text)")
 defaults=[('getuigen','historische afsluitterm'),('getuijgen','historische afsluitterm'),('getuygen','historische afsluitterm'),('getuijghen','historische afsluitterm'),('getuyghen','historische afsluitterm')]
 for pat,note in defaults:c.execute("insert or ignore into closing_text_knowledge(pattern,note) values(?,?)",(pat,note))
 c.commit();return c

def _closing_pattern_regex(pattern):
 # * is een eenvoudige wildcard, net als bij de steekwoordenanalyse. Hoofdletterongevoelig.
 parts=[re.escape(x) for x in str(pattern or '').strip().split('*')]
 if not parts or not str(pattern or '').strip():return None
 return r'(?<![0-9A-Za-zÀ-ÖØ-öø-ÿ])'+r'[0-9A-Za-zÀ-ÖØ-öø-ÿ]*'.join(parts)+r'(?![0-9A-Za-zÀ-ÖØ-öø-ÿ])'

def closing_text_match(text):
 # Alleen het slot van een tekstblok telt: maximaal de laatste 30 woorden / circa 500 tekens.
 raw=re.sub(r'\s+',' ',str(text or '')).strip()
 words=raw.split();tail=' '.join(words[-30:])[-500:]
 if not tail:return None
 c=closing_knowledge_con();rows=c.execute("select id,pattern from closing_text_knowledge where active=1 order by length(pattern) desc,id").fetchall()
 for r in rows:
  rx=_closing_pattern_regex(r['pattern'])
  try:ok=bool(rx and re.search(rx,tail,re.I))
  except re.error:ok=False
  if ok:
   c.execute("update closing_text_knowledge set use_count=use_count+1,last_seen=current_timestamp where id=?",(r['id'],));c.commit();pat=r['pattern'];c.close();return pat
 c.close();return None

def apply_textual_closings(snapshots,progress=None):
 # v29.524: laad de projectoverstijgende afsluitkennis één keer per inventaris in RAM.
 # Voorheen opende closing_text_match voor vrijwel ieder tekstblok opnieuw SQLite; bij
 # grote inventarissen leek de worker daardoor na 100% cache-opslag stil te staan.
 with CLOSING_KNOWLEDGE_LOCK:
  kc=closing_knowledge_con(); rows=kc.execute("select id,pattern from closing_text_knowledge where active=1 order by length(pattern) desc,id").fetchall(); kc.close()
 pats=[]
 for r in rows:
  try:
   rx=_closing_pattern_regex(r['pattern'])
   if rx:pats.append((int(r['id']),str(r['pattern']),re.compile(rx,re.I)))
  except re.error:pass
 hits={}
 total=len(snapshots)
 for i,rr in enumerate(snapshots):
  if progress and (i==0 or (i+1)%50==0 or i+1==total):progress(i+1,max(total,1),'afsluiters/aktegrenzen')
  if int(rr.get('closing_lines',0) or 0)>0:continue
  raw=re.sub(r'\s+',' ',str(rr.get('tail_text') or rr.get('first_text') or '')).strip()
  words=raw.split(); tail=' '.join(words[-30:])[-500:]
  if not tail:continue
  match=None
  for rid,pat,rx in pats:
   if rx.search(tail):match=(rid,pat);break
  if not match:continue
  rid,pat=match
  nxt=None
  for j in range(i+1,len(snapshots)):
   q=snapshots[j]
   txt=str(q.get('first_text') or '').strip();lc=int(q.get('line_count',0) or 0)
   if q.get('kind') in ('noise','margin','pagenumber','nondeed') or (lc<=1 and len(txt)<=18):continue
   nxt=q;break
  if not nxt:continue
  bb=nxt.get('begin') or {};score=int(bb.get('matrix_score',0) or 0)
  if score>=10 and not bb.get('nondeed'):
   rr['closing_lines']=max(1,int(rr.get('closing_lines',0) or 0));rr['textual_closing']=True;rr['closing_text_pattern']=pat
   hits[rid]=hits.get(rid,0)+1
   _ilog('AKTEGRENS',f"tekstuele afsluiter '{pat}' + zeer sterk volgend begin score={score}")
 if hits:
  try:
   with CLOSING_KNOWLEDGE_LOCK:
    kc=closing_knowledge_con()
    now=datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    kc.executemany("update closing_text_knowledge set use_count=use_count+?,last_seen=? where id=?",[(n,now,rid) for rid,n in hits.items()]);kc.commit();kc.close()
  except Exception as e:_ilog('AKTEGRENS',f'afsluitkennis gebruiksteller niet bijgewerkt: {e}')
 return snapshots

def knowledge_con():
 c=sqlite3.connect(KNOWLEDGE_DB,timeout=30,check_same_thread=False);c.row_factory=sqlite3.Row
 c.execute('PRAGMA busy_timeout=30000')
 c.execute("create table if not exists date_knowledge(id integer primary key autoincrement,component text not null,pattern text not null,value integer not null,pattern_type text not null default 'literal',scope text not null default 'global',notary_no text,note text,created_at text default current_timestamp,last_seen text,use_count integer not null default 0,unique(component,pattern,value,scope,notary_no))")
 c.execute("create table if not exists date_knowledge_batch(id integer primary key autoincrement,knowledge_id integer,component text not null,pattern text not null,value integer not null,scope text not null,notary_no text,created_at text default current_timestamp,changed_count integer not null default 0,rolled_back_at text)")
 c.execute("create table if not exists date_knowledge_batch_item(id integer primary key autoincrement,batch_id integer not null,inventory_id text not null,deed_no integer not null,start_file text,context_text text,old_text_value integer,old_text_raw text,old_source_value integer,old_source_raw text,old_source_origin text,new_value integer not null,rolled_back integer not null default 0,unique(batch_id,inventory_id,deed_no))")
 # Remove accidental overly-generic rule created during testing.
 c.execute("delete from date_knowledge where component='month' and lower(trim(pattern))='mij' and value=5")
 c.commit();return c

def _knorm(x):
 x=unicodedata.normalize('NFKD',str(x or '').lower())
 return ''.join(ch for ch in x if not unicodedata.combining(ch)).strip()

def _date_knowledge_norm(x):
 """v29.650: datumkennis negeert alleen afsluitende interpunctie.
 '5e' en '5e.' zijn dezelfde kennisvorm; '5e' en '5en' blijven verschillend.
 """
 return re.sub(r'[\s\.,;:]+$','',_knorm(x)).strip()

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



def cleanup_stale_knowledge_months():
 """v29.634: verwijder projectwaarden die uitsluitend door inmiddels verwijderde maandkennis zijn gezet."""
 if not DB or not Path(DB).exists(): return 0
 kc=knowledge_con()
 rows=kc.execute("select pattern from date_knowledge where component='month' and (scope='global' or (scope='notary' and notary_no=?))",(NOTARY_NO,)).fetchall()
 kc.close()
 valid={str(r['pattern'] or '').strip().casefold() for r in rows if str(r['pattern'] or '').strip()}
 c=con(); cols={x[1] for x in c.execute('pragma table_info(deeds)')}
 if not {'source_month_origin','source_month_raw'}.issubset(cols): c.close(); return 0
 stale=[]
 for r in c.execute("select inventory_id,deed_no,source_month_raw from deeds where lower(coalesce(source_month_origin,''))='kennisbank' and trim(coalesce(source_month_raw,''))<>''").fetchall():
  if str(r['source_month_raw']).strip().casefold() not in valid: stale.append((r['inventory_id'],r['deed_no']))
 for inv,no in stale:
  sets=['source_month=NULL','source_month_raw=NULL','source_month_origin=NULL']
  if 'text_month' in cols: sets.append('text_month=NULL')
  if 'text_month_raw' in cols: sets.append('text_month_raw=NULL')
  c.execute('update deeds set '+','.join(sets)+' where inventory_id=? and deed_no=?',(inv,no))
 if stale:c.commit();_ilog('DATUMKENNIS',f'verweesde maandkennis opgeschoond={len(stale)}')
 c.close();return len(stale)

def add_knowledge(component,pattern,value,scope='global',note=''):
 component=str(component).lower().strip()
 if component not in ('year','month','day'):raise ValueError('component moet year/month/day zijn')
 value=int(value)
 if component=='month' and not 1<=value<=12:raise ValueError('maand moet 1-12 zijn')
 if component=='day' and not 1<=value<=31:raise ValueError('dag moet 1-31 zijn')
 if component=='year' and not 1000<=value<=2500:raise ValueError('ongeldig jaar')
 pattern=str(pattern or '').strip()
 if not pattern:raise ValueError('lege tekstselectie')
 # v29.650: punt/komma/puntkomma/dubbele punt aan het einde is interpunctie, geen nieuwe kennisvorm.
 pattern=re.sub(r'[\s\.,;:]+$','',pattern).strip()
 if not pattern:raise ValueError('lege tekstselectie')
 scope='notary' if scope=='notary' else 'global'; kn=(NOTARY_NO if scope=='notary' else None)
 c=knowledge_con(); canon=_date_knowledge_norm(pattern)
 existing=c.execute("select id,pattern from date_knowledge where component=? and value=? and scope=? and notary_no is ?",(component,value,scope,kn)).fetchall()
 if not any(_date_knowledge_norm(r['pattern'])==canon for r in existing):
  c.execute("insert or ignore into date_knowledge(component,pattern,value,pattern_type,scope,notary_no,note) values(?,?,?,'literal',?,?,?)",(component,pattern,value,scope,kn,note))
 # v29.650: geef exact terug welke canonieke regel werkelijk in de centrale kennisbank staat.
 row=c.execute("select id,pattern,value,scope,notary_no from date_knowledge where component=? and value=? and scope=? and notary_no is ? order by id",(component,value,scope,kn)).fetchall()
 stored=next((r for r in row if _date_knowledge_norm(r['pattern'])==canon),None)
 c.commit()
 result={'id':int(stored['id']) if stored else 0,'component':component,'pattern':str(stored['pattern']) if stored else pattern,'value':value,'scope':scope,'notary_no':kn}
 c.close();return result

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
  # v29.655: een expliciet geleerde dagterm uit de Dag-niet-herkend-werklijst
  # mag niet opnieuw afhankelijk zijn van de automatische maand/dagparser.
  # Zoek de canonieke term rechtstreeks in de lokale datum/openingscontext;
  # afsluitende interpunctie is daarbij betekenisloos (16e == 16e.).
  canon=_date_knowledge_norm(pattern)
  ctx=(date_context_text(head) or head[:1400])
  if canon:
   # v29.656: datumkennis mag ook uit meerdere woorden bestaan. Zoek de volledige
   # frase in de openingscontext; willekeurige witruimte is toegestaan en
   # afsluitende interpunctie hoort niet bij de kennisvorm.
   words=[w for w in re.split(r'\s+',canon) if w]
   if words:
    phrase_rx=r'(?<!\w)'+r'\s+'.join(re.escape(w) for w in words)+r'(?!\w)(?:[\.,;:])?'
    if re.search(phrase_rx,_knorm(ctx),re.I):return True
  # Bestaande strengere slotroute blijft als tweede mogelijkheid behouden.
  slot=_day_slot_before_month(head)
  if not slot:return False
  if _date_knowledge_norm(slot)==canon:return True
  rx=_roman_day_pattern_regex(pattern)
  return bool(rx and re.fullmatch(rx,slot,re.I))
 return pattern_in_date_context(component,pattern,body)

def reapply_knowledge_rule(component,pattern,value,scope='global'):
 """v29.643: pas nieuwe kennis uitsluitend toe op de HUIDIGE onbekend-werklijst en leg elke wijziging vast."""
 last_error=None
 for attempt in range(1,7):
  c=None
  try:
   c=con();c.execute('PRAGMA busy_timeout=10000');ensure_text_read_columns(c)
   return _reapply_knowledge_rule_with_connection(c,component,pattern,value,scope)
  except sqlite3.OperationalError as e:
   if c:
    try:c.rollback();c.close()
    except:pass
   last_error=e
   if 'locked' not in str(e).lower() and 'busy' not in str(e).lower():raise
   _ilog('DATUMKENNIS',f'database bezet; leeractie poging {attempt}/6 wordt opnieuw geprobeerd')
   if attempt<6:time.sleep(0.75*attempt)
  except Exception:
   if c:
    try:c.rollback();c.close()
    except:pass
   raise
 raise sqlite3.OperationalError(f'database bleef vergrendeld na 6 pogingen: {last_error}')

def _reapply_knowledge_rule_with_connection(c,component,pattern,value,scope='global'):
 ensure_text_read_columns(c)
 cols={x[1] for x in c.execute('pragma table_info(deeds)')}
 textcol={'year':'text_year','month':'text_month','day':'text_day'}[component]
 textraw={'year':'text_year_raw','month':'text_month_raw','day':'text_day_raw'}[component]
 sourcecol={'year':'source_year','month':'source_month','day':'source_day'}[component]
 sourceraw={'year':'source_year_raw','month':'source_month_raw','day':'source_day_raw'}[component]
 origin={'year':'source_year_origin','month':'source_month_origin','day':'source_day_origin'}[component]
 # Exact dezelfde definitie als /api/date-unknown: reeds herkende records worden nooit geraakt.
 unknown_where=f"{sourcecol} is null and {textcol} is null and ({sourceraw} is null or trim(cast({sourceraw} as text))='')"
 kc=knowledge_con()
 kn=(NOTARY_NO if scope=='notary' else None)
 kr=kc.execute("select id from date_knowledge where component=? and pattern=? and value=? and scope=? and notary_no is ? order by id limit 1",(component,pattern,int(value),scope,kn)).fetchone()
 knowledge_id=int(kr['id']) if kr else None
 cur=kc.execute("insert into date_knowledge_batch(knowledge_id,component,pattern,value,scope,notary_no) values(?,?,?,?,?,?)",(knowledge_id,component,pattern,int(value),scope,kn))
 batch_id=int(cur.lastrowid);kc.commit()
 changed=0
 try:
  rows=c.execute(f"select inventory_id,deed_no,start_file,source_text,{textcol} old_text_value,{textraw} old_text_raw,{sourcecol} old_source_value,{sourceraw} old_source_raw,{origin} old_source_origin from deeds where {unknown_where} order by inventory_id,deed_no").fetchall()
  for r in rows:
   body=_deed_body(r['source_text']) or ''
   if not _knowledge_rule_hits_deed(component,pattern,body):continue
   ctx=(date_context_text(body) or body[:1400])[:1400]
   kc.execute("insert or ignore into date_knowledge_batch_item(batch_id,inventory_id,deed_no,start_file,context_text,old_text_value,old_text_raw,old_source_value,old_source_raw,old_source_origin,new_value) values(?,?,?,?,?,?,?,?,?,?,?)",(batch_id,r['inventory_id'],r['deed_no'],r['start_file'],ctx,r['old_text_value'],r['old_text_raw'],r['old_source_value'],r['old_source_raw'],r['old_source_origin'],int(value)))
   sets=[f'{textcol}=?',f'{textraw}=?'];vals=[int(value),pattern]
   if sourcecol in cols:sets.append(f'{sourcecol}=?');vals.append(int(value))
   if sourceraw in cols:sets.append(f'{sourceraw}=?');vals.append(pattern)
   if origin in cols:sets.append(f'{origin}=?');vals.append('kennisbank')
   vals.extend([r['inventory_id'],r['deed_no']])
   c.execute(f"update deeds set {','.join(sets)} where inventory_id=? and deed_no=?",vals);changed+=1
  c.commit()
  if changed:
   kc.execute("update date_knowledge_batch set changed_count=? where id=?",(changed,batch_id));kc.commit()
  else:
   # v29.650: geen lege auditbatch bewaren wanneer de actuele onbekend-werklijst niets raakt.
   kc.execute("delete from date_knowledge_batch_item where batch_id=?",(batch_id,))
   kc.execute("delete from date_knowledge_batch where id=?",(batch_id,));kc.commit();batch_id=0
 finally:
  c.close();kc.close()
 return {'changed':changed,'batch_id':batch_id,'knowledge_id':knowledge_id}

def correct_selected_deed_date(component,pattern,value,inventory_id,deed_no,scope='global'):
 """v29.645: expliciete correctie van precies de geselecteerde akte; apart audit-batchje, ook als er al een (foute) datumwaarde stond."""
 component=str(component or '').strip().lower(); pattern=str(pattern or '').strip(); value=int(value)
 if component not in ('year','month','day'): raise ValueError('Ongeldige datumcomponent')
 if not pattern: raise ValueError('Lege kennisregel')
 inventory_id=str(inventory_id or '').strip(); deed_no=deed_no_value(deed_no)
 if not inventory_id or not deed_no: raise ValueError('Akte ontbreekt')
 c=con(); c.execute('PRAGMA busy_timeout=10000'); ensure_text_read_columns(c)
 cols={x[1] for x in c.execute('pragma table_info(deeds)')}
 textcol={'year':'text_year','month':'text_month','day':'text_day'}[component]; textraw={'year':'text_year_raw','month':'text_month_raw','day':'text_day_raw'}[component]
 sourcecol={'year':'source_year','month':'source_month','day':'source_day'}[component]; sourceraw={'year':'source_year_raw','month':'source_month_raw','day':'source_day_raw'}[component]; origin={'year':'source_year_origin','month':'source_month_origin','day':'source_day_origin'}[component]
 r=c.execute(f"select inventory_id,deed_no,start_file,source_text,{textcol} old_text_value,{textraw} old_text_raw,{sourcecol} old_source_value,{sourceraw} old_source_raw,{origin} old_source_origin from deeds where inventory_id=? and deed_no=?",(inventory_id,deed_no)).fetchone()
 if not r: c.close(); raise ValueError('Geselecteerde akte niet gevonden')
 # Geen zinloze wijzigingsbatch als deze akte al exact deze kenniswaarde heeft.
 if r['old_text_value']==value and r['old_source_value']==value and str(r['old_text_raw'] or '')==pattern and str(r['old_source_raw'] or '')==pattern:
  c.close(); return {'changed':0,'batch_id':0,'old_value':r['old_source_value'],'new_value':value,'already_exact':True}
 kc=knowledge_con(); kn=(NOTARY_NO if scope=='notary' else None)
 kr=kc.execute("select id from date_knowledge where component=? and pattern=? and value=? and scope=? and notary_no is ? order by id limit 1",(component,pattern,value,scope,kn)).fetchone(); knowledge_id=int(kr['id']) if kr else None
 cur=kc.execute("insert into date_knowledge_batch(knowledge_id,component,pattern,value,scope,notary_no) values(?,?,?,?,?,?)",(knowledge_id,component,pattern,value,scope,kn)); batch_id=int(cur.lastrowid)
 ctx=(date_context_text(_deed_body(r['source_text']) or '') or (_deed_body(r['source_text']) or '')[:1400])[:1400]
 kc.execute("insert into date_knowledge_batch_item(batch_id,inventory_id,deed_no,start_file,context_text,old_text_value,old_text_raw,old_source_value,old_source_raw,old_source_origin,new_value) values(?,?,?,?,?,?,?,?,?,?,?)",(batch_id,inventory_id,deed_no,r['start_file'],ctx,r['old_text_value'],r['old_text_raw'],r['old_source_value'],r['old_source_raw'],r['old_source_origin'],value))
 sets=[f'{textcol}=?',f'{textraw}=?']; vals=[value,pattern]
 if sourcecol in cols: sets.append(f'{sourcecol}=?'); vals.append(value)
 if sourceraw in cols: sets.append(f'{sourceraw}=?'); vals.append(pattern)
 if origin in cols: sets.append(f'{origin}=?'); vals.append('kennisbank')
 vals.extend([inventory_id,deed_no]); c.execute(f"update deeds set {','.join(sets)} where inventory_id=? and deed_no=?",vals); c.commit()
 kc.execute("update date_knowledge_batch set changed_count=1 where id=?",(batch_id,)); kc.commit(); kc.close(); c.close()
 return {'changed':1,'batch_id':batch_id,'old_value':r['old_source_value'],'new_value':value,'already_exact':False}

def rollback_knowledge_batch(batch_id):
 kc=knowledge_con();batch=kc.execute("select * from date_knowledge_batch where id=?",(int(batch_id),)).fetchone()
 if not batch:kc.close();raise ValueError('Batch niet gevonden')
 if batch['rolled_back_at']:kc.close();return {'restored':0,'skipped':0,'already_rolled_back':True}
 component=str(batch['component']);pattern=str(batch['pattern']);new_value=int(batch['value'])
 textcol={'year':'text_year','month':'text_month','day':'text_day'}[component];textraw={'year':'text_year_raw','month':'text_month_raw','day':'text_day_raw'}[component]
 sourcecol={'year':'source_year','month':'source_month','day':'source_day'}[component];sourceraw={'year':'source_year_raw','month':'source_month_raw','day':'source_day_raw'}[component];origin={'year':'source_year_origin','month':'source_month_origin','day':'source_day_origin'}[component]
 items=kc.execute("select * from date_knowledge_batch_item where batch_id=? and rolled_back=0 order by id",(int(batch_id),)).fetchall()
 c=con();restored=skipped=0
 for x in items:
  cur=c.execute(f"select {textcol} tv,{textraw} tr,{sourcecol} sv,{sourceraw} sr,{origin} so from deeds where inventory_id=? and deed_no=?",(x['inventory_id'],x['deed_no'])).fetchone()
  # Alleen terugzetten als de batchwaarden nog ongewijzigd aanwezig zijn. Latere handmatige correcties blijven intact.
  if not cur or cur['tv']!=new_value or cur['sv']!=new_value or str(cur['tr'] or '')!=pattern or str(cur['sr'] or '')!=pattern or str(cur['so'] or '')!='kennisbank':skipped+=1;continue
  c.execute(f"update deeds set {textcol}=?,{textraw}=?,{sourcecol}=?,{sourceraw}=?,{origin}=? where inventory_id=? and deed_no=?",(x['old_text_value'],x['old_text_raw'],x['old_source_value'],x['old_source_raw'],x['old_source_origin'],x['inventory_id'],x['deed_no']))
  kc.execute("update date_knowledge_batch_item set rolled_back=1 where id=?",(x['id'],));restored+=1
 c.commit();c.close();kc.execute("update date_knowledge_batch set rolled_back_at=current_timestamp where id=?",(int(batch_id),));kc.commit();kc.close();return {'restored':restored,'skipped':skipped,'already_rolled_back':False}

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

JOBS={}; JOB_LOCK=threading.Lock(); DEED_SAVE_LOCK=threading.Lock(); PAGE_CACHE_SAVE_LOCK=threading.Lock(); CLOSING_KNOWLEDGE_LOCK=threading.Lock(); EXECUTOR=ThreadPoolExecutor(max_workers=3); IMPORT_EXECUTOR=ThreadPoolExecutor(max_workers=1)
RESUME_AUDIT={'running':False,'started_at':'','updated_at':'','current':'','done':0,'total':0,'rows':[],'error':''}; RESUME_AUDIT_LOCK=threading.Lock()
# v29.419: de projectimport heeft een eigen executor. Anders kan de importtaak dezelfde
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

# v29.479: read-only koppeling met centrale 5075-scantelling.
# De centrale DB blijft extern; later kan een compacte metadata-snapshot per project
# worden opgeslagen voor overdracht aan derden.
def _amsterdam_count_db_candidates(custom=''):
 home=Path.home()
 for q in [custom, os.environ.get('AMSTERDAM_5075_SCANTELLING',''),
           str(home/'tel5075'/'5075_scantelling.sqlite'),
           str(home/'Documents'/'tel5075'/'5075_scantelling.sqlite'),
           str(ROOT/'5075_scantelling.sqlite'),
           str(APP_DIR/'5075_scantelling.sqlite'),
           str(PROJECT_DIR/'5075_scantelling.sqlite')]:
  if q:
   try:
    pp=Path(q).expanduser()
    if pp.is_file() and pp.name.lower()=='5075_scantelling.sqlite':yield pp
   except (OSError,ValueError):pass

def amsterdam_inventory_metadata(inv,custom=''):
 inv=normalize_inventory_identifier(inv)
 if not inv:raise ValueError('Inventarisnummer ontbreekt')
 c=con()
 try:
  local=c.execute('select * from inventory where upper(trim(identifier))=upper(trim(?))',(inv,)).fetchone()
  project=dict(local) if local else {}
 finally:c.close()
 data={'inventory_id':inv,'accession':'5075','project':project,'central':None,'central_path':'',
       'external_url':'','source':'project','message':''}
 # Alleen een bronlink uit de bestaande metadata gebruiken; geen URL-structuur gokken.
 link=str(project.get('link') or '').strip()
 if link.startswith(('https://archief.amsterdam/','https://beta.archief.amsterdam/')):
  data['external_url']=link
 for db in _amsterdam_count_db_candidates(custom):
  try:
   uri='file:'+str(db.resolve()).replace('\\','/')+'?mode=ro'
   cx=sqlite3.connect(uri,uri=True,timeout=5)
   cx.row_factory=sqlite3.Row
   try:
    cols={x[1] for x in cx.execute('pragma table_info(files)')}
    if not {'uuid','inventaris'}.issubset(cols):continue
    wh="upper(trim(inventaris))=upper(trim(?))"
    if 'toegang' in cols:wh+=" and (toegang='5075' or toegang is null or toegang='')"
    sql='select * from files where '+wh+' order by '+("case when status='ok' then 0 else 1 end," if 'status' in cols else '')+'rowid limit 1'
    row=cx.execute(sql,(inv,)).fetchone()
    if not row:continue
    rec=dict(row);data['central']=rec;data['central_path']=str(db);data['source']='5075_scantelling.sqlite'
    lnk=str(rec.get('link') or '').strip()
    if lnk.startswith(('https://archief.amsterdam/','https://beta.archief.amsterdam/')):
     data['external_url']=lnk
    break
   finally:cx.close()
  except (sqlite3.Error,OSError,ValueError) as e:
   data['message']=f'Centrale DB niet leesbaar: {e}'
 if not data['central']:
  data['message']=data['message'] or 'Geen inventarisrecord gevonden in de centrale scantelling. Controleer eventueel het databasepad.'
 return data

def initial_load_archive_audit(custom=''):
 """Vergelijk PAGE/XML-aantallen per inventaris met de centrale 5075-scantelling.
 Alleen lezen/tellen: deze controle wijzigt project of bronbestanden niet.
 """
 try:
  meta=json.loads(PROJECT_INFO.read_text(encoding='utf-8')) if PROJECT_INFO.exists() else {}
 except Exception: meta={}
 xmldir=Path(str(meta.get('xml_root') or ''))
 if not xmldir.is_dir(): raise RuntimeError('PAGE/XML-bron is niet ingesteld of niet bereikbaar.')
 counts={}
 for x in xmldir.iterdir():
  if x.is_file() and x.suffix.lower()=='.xml':
   inv=normalize_inventory_identifier(inventory_from_filename(x.name))
   if inv: counts[inv]=counts.get(inv,0)+1
 db=next(_amsterdam_count_db_candidates(custom),None)
 if not db:
  raise RuntimeError('5075_scantelling.sqlite niet gevonden. Zet deze in C:\\Users\\<naam>\\tel5075 of stel AMSTERDAM_5075_SCANTELLING in.')
 uri='file:'+str(db.resolve()).replace('\\','/')+'?mode=ro'
 cx=sqlite3.connect(uri,uri=True,timeout=5);cx.row_factory=sqlite3.Row
 try:
  cols={x[1] for x in cx.execute('pragma table_info(files)')}
  if not {'inventaris'}.issubset(cols): raise RuntimeError('Tabel files in 5075_scantelling.sqlite bevat geen kolom inventaris.')
  scan_col=next((c for c in ('scans','aantal_scans','scan_count','jpg','jpgs','aantal_jpg') if c in cols),None)
  if not scan_col: raise RuntimeError('Geen kolom met scantelling gevonden in tabel files.')
  rows={}
  sql=f"select inventaris,{scan_col} as scans from files" + (" where toegang='5075' or toegang is null or toegang=''" if 'toegang' in cols else '')
  for r in cx.execute(sql):
   inv=normalize_inventory_identifier(r['inventaris'])
   if not inv: continue
   try:n=int(r['scans'] or 0)
   except:n=0
   rows[inv]=max(rows.get(inv,0),n)
 finally: cx.close()
 keys=sorted(set(counts)|set(rows),key=lambda v:(int(re.match(r'\\d+',v).group()) if re.match(r'\\d+',v) else 10**12,v))
 # Beperk tot inventarissen die in deze PAGE/XML-bron aanwezig zijn; centrale DB bevat heel 5075.
 keys=sorted(counts,key=lambda v:(int(re.match(r'\\d+',v).group()) if re.match(r'\\d+',v) else 10**12,v))
 out=[]
 for inv in keys:
  xmln=counts.get(inv,0); arch=rows.get(inv)
  diff=None if arch is None else xmln-arch
  status='geen archieftelling' if arch is None else ('compleet' if diff==0 else ('PAGE/XML ontbreekt' if diff<0 else 'meer PAGE/XML'))
  out.append({'inventory':inv,'archive_scans':arch,'page_xml':xmln,'difference':diff,'status':status,'ok':diff==0})
 return {'ok':True,'count_db':str(db),'xml_root':str(xmldir),'inventories':out,'total_inventories':len(out),
         'total_archive_scans':sum(x['archive_scans'] or 0 for x in out),'total_page_xml':sum(x['page_xml'] for x in out),
         'matching':sum(1 for x in out if x['ok']),'differences':sum(1 for x in out if not x['ok'])}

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

_REGISTER_BUILD_LOCK=threading.Lock()

def ensure_inventory_register_rows():
 """Bouw het XLSX-register maximaal één keer tegelijk op, zonder wachtende DB-connecties."""
 with _REGISTER_BUILD_LOCK:
  c=con()
  try:
   exists=c.execute("select 1 from sqlite_master where type='table' and name='inventory_register_rows'").fetchone()
   count=c.execute("select count(*) from inventory_register_rows").fetchone()[0] if exists else 0
   if count:
    return count
   files=inventory_register_files()
   if not files:
    return 0
   _ilog('REGISTER',f'geserialiseerde opbouw gestart uit '+', '.join(p.name for p in files.values()))
   sync_inventory_registers(c)
   count=c.execute("select count(*) from inventory_register_rows").fetchone()[0]
   _ilog('REGISTER',f'geserialiseerde opbouw gereed rows={count}')
   return count
  finally:
   c.close()

def sync_inventory_registers(c):
 """v29.419: laad invnr-*.xlsx in bulk; geen 32k losse SQLite execute-calls."""
 c.row_factory=sqlite3.Row
 c.execute("""CREATE TABLE IF NOT EXISTS inventory_register_rows(
  register_code TEXT NOT NULL,identifier TEXT NOT NULL,series_code TEXT,series_title TEXT,link TEXT,
  source_id TEXT,van TEXT,tot TEXT,rubriek TEXT,aktetype TEXT,source_file TEXT,
  PRIMARY KEY(register_code,identifier))""")
 icols={r[1] for r in c.execute('PRAGMA table_info(inventory)')}
 if icols and 'register_code' not in icols:
  c.execute('ALTER TABLE inventory ADD COLUMN register_code TEXT')
 files=inventory_register_files()
 bulk=[]
 for reg,path in files.items():
  try: rows=read_inventory_xlsx(path)
  except Exception as e:
   _ilog('REGISTER',f'{reg} overslaan: {e}'); continue
  for r in rows:
   ident=normalize_inventory_identifier(r.get('Identifier',''))
   if ident:
    bulk.append((reg,ident,r.get('Series Code',''),r.get('Series Title',''),r.get('Link',''),r.get('ID',''),r.get('Van',''),r.get('Tot',''),r.get('rubriekomschrijving',''),r.get('aktetype',''),path.name))
 if bulk:
  _ilog('REGISTER',f'bulk schrijven rows={len(bulk)}')
  c.executemany("""INSERT INTO inventory_register_rows(register_code,identifier,series_code,series_title,link,source_id,van,tot,rubriek,aktetype,source_file)
   VALUES(?,?,?,?,?,?,?,?,?,?,?) ON CONFLICT(register_code,identifier) DO UPDATE SET
   series_code=excluded.series_code,series_title=excluded.series_title,link=excluded.link,source_id=excluded.source_id,
   van=excluded.van,tot=excluded.tot,rubriek=excluded.rubriek,aktetype=excluded.aktetype,source_file=excluded.source_file""",bulk)

 # Alleen de rijen van de huidige notaris koppelen, eveneens in één bulkactie.
 nrows=c.execute("""SELECT identifier,series_code,series_title,link,source_id,van,tot,rubriek,aktetype,register_code
                    FROM inventory_register_rows WHERE trim(series_code)=trim(?)""",(str(NOTARY_NO),)).fetchall()
 if nrows:
  c.executemany("""INSERT INTO inventory(identifier,series_code,series_title,link,source_id,van,tot,rubriek,aktetype,register_code)
   VALUES(?,?,?,?,?,?,?,?,?,?) ON CONFLICT(identifier) DO UPDATE SET
   series_code=excluded.series_code,series_title=excluded.series_title,link=excluded.link,source_id=excluded.source_id,
   van=excluded.van,tot=excluded.tot,rubriek=excluded.rubriek,aktetype=excluded.aktetype,register_code=excluded.register_code""",
   [tuple(x) for x in nrows])

 # Vermijd de oude gecorreleerde UPDATE over alle 32k registerregels.
 # Koppel alleen bestaande projectinventarissen via een compacte lookup in Python.
 current=c.execute("SELECT identifier FROM inventory WHERE coalesce(register_code,'')=''").fetchall()
 if current:
  regs=c.execute("SELECT register_code,identifier FROM inventory_register_rows").fetchall()
  by_ident={}
  for r in regs:
   key=normalize_inventory_identifier(r['identifier']).upper()
   by_ident.setdefault(key,set()).add(r['register_code'])
  updates=[]
  for r in current:
   key=normalize_inventory_identifier(r['identifier']).upper()
   choices=by_ident.get(key,set())
   if len(choices)==1: updates.append((next(iter(choices)),r['identifier']))
  if updates:
   c.executemany("UPDATE inventory SET register_code=? WHERE identifier=?",updates)
 c.commit()
 _ilog('REGISTER',f'bulk import commit rows={len(bulk)} notarisregels={len(nrows)}')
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

# v29.419: achtergrondtaken krijgen een vaste database-snapshot per sessie/taak.
# Daardoor kan een andere Akteherkenning-sessie of een latere projectswitch nooit
# de database van een reeds lopende LM/AI-taak veranderen.
_TASK_CONTEXT=threading.local()

def _context_db():
 q=getattr(_TASK_CONTEXT,'db',None)
 return Path(q) if q else DB

def viewer_con(db_path=None):
 # v29.575: snelle viewerverbinding. Schema/migraties gebeuren bij project-open,
 # niet opnieuw bij iedere /api/page request.
 target=Path(db_path) if db_path else _context_db()
 c=sqlite3.connect(target,timeout=30,check_same_thread=False)
 c.row_factory=sqlite3.Row
 c.execute('PRAGMA busy_timeout=30000')
 c.execute('PRAGMA synchronous=NORMAL')
 return c

def _ensure_multiple_ship_fields(connection):
 fields=('multiple_ship_names','multiple_skippers')
 with _SCHEMA_MIGRATION_LOCK:
  cols={row[1] for row in connection.execute('PRAGMA table_info(deeds)')}
  for field in fields:
   if field not in cols:
    try:connection.execute(f'ALTER TABLE deeds ADD COLUMN {field} TEXT')
    except sqlite3.OperationalError as error:
     if 'duplicate column name' not in str(error).lower():raise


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
 # v29.419: taalschema per geopende projectdatabase, niet alleen bij programma-start.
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
 # v29.419: schema-upgrades zijn thread-safe/idempotent. De ThreadingHTTPServer kan
 # bij het openen van de viewer meerdere requests tegelijk starten. Zonder lock konden
 # twee requests beide audit_json missen en tegelijk ALTER TABLE uitvoeren.
 with _SCHEMA_MIGRATION_LOCK:
  # v29.419: exacte PAGE-XML geometrie hoort in de bestaande lines-tabel.
  # Dit moet per geopende projectdatabase gebeuren, niet alleen bij init().
  _lcols={r[1] for r in c.execute('PRAGMA table_info(lines)')}
  if _lcols:
   if 'coords' not in _lcols:
    try:c.execute('ALTER TABLE lines ADD COLUMN coords TEXT')
    except sqlite3.OperationalError as e:
     if 'duplicate column name' not in str(e).lower():raise
   if 'baseline' not in _lcols:
    try:c.execute('ALTER TABLE lines ADD COLUMN baseline TEXT')
    except sqlite3.OperationalError as e:
     if 'duplicate column name' not in str(e).lower():raise
  for table in ('deed_translations','deed_translation_versions'):
   cols={r[1] for r in c.execute('PRAGMA table_info('+table+')')}
   if 'audit_json' not in cols:
    try:
     c.execute('ALTER TABLE '+table+' ADD COLUMN audit_json TEXT')
    except sqlite3.OperationalError as e:
     # Ook veilig wanneer een ander proces (niet alleen een thread) de kolom net toevoegde.
     if 'duplicate column name' not in str(e).lower():
      raise
 # v29.419: projectoverstijgende steekwoordenanalyse. De patronen staan centraal in de appmap,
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
 # v29.419: handmatige, analyse-onafhankelijke beoordeling of de akte een scheepswrak betreft.
 # v29.419: Schilderij is een zelfstandige, niet-maritieme steekwoordcategorie.
 # Bestaande projectdatabases krijgen alleen de drie resultaatkolommen erbij.
 with _SCHEMA_MIGRATION_LOCK:
  _kcols={r[1] for r in c.execute('PRAGMA table_info(deed_keyword_analysis)')}
  for _name,_decl in (
   ('gevonden_schilderij_analyse','TEXT'),
   ('schilderij_tel_analyse','INTEGER DEFAULT 0'),
   ('found_schilderij_analyse',"TEXT DEFAULT 'N'")):
   if _name not in _kcols:
    try:c.execute('ALTER TABLE deed_keyword_analysis ADD COLUMN '+_name+' '+_decl)
    except sqlite3.OperationalError as e:
     if 'duplicate column name' not in str(e).lower():raise
 c.execute('''CREATE TABLE IF NOT EXISTS deed_manual_review(
 inventory_id TEXT NOT NULL,deed_no INTEGER NOT NULL,
 scheepswrak_beoordeling TEXT,scheepswrak_beoordeeld_at TEXT,
 PRIMARY KEY(inventory_id,deed_no))''')
 # v29.462: blijvende werklijststatus voor DeepSeek-signaal 'mogelijk meerdere akten'.
 c.execute('''CREATE TABLE IF NOT EXISTS deed_multiple_acts_review(
 inventory_id TEXT NOT NULL,deed_no NUMERIC NOT NULL,status TEXT NOT NULL DEFAULT 'te_controleren',
 reviewed_at TEXT,note TEXT,PRIMARY KEY(inventory_id,deed_no))''')
 # v29.419: audit van wijzigingen in de steekwoordenclassificatie (met name N -> Y en Y -> N).
 c.execute('''CREATE TABLE IF NOT EXISTS deed_keyword_analysis_changes(
 id INTEGER PRIMARY KEY AUTOINCREMENT,inventory_id TEXT NOT NULL,deed_no INTEGER NOT NULL,
 changed_at TEXT DEFAULT CURRENT_TIMESTAMP,old_maritiem TEXT,new_maritiem TEXT,
 old_version TEXT,new_version TEXT,analyse_bron TEXT)''')
 # v29.419: snelle rapportkolomfilters met 1 seconde debounce; Enter past direct toe.
 # v29.419: rapport-sleuteldiagnose voor inventory_id + deed_no, inclusief subakten zoals 220.1.
 # v29.419: rapportkoppeling AI-velden robuust voor alle inventarisnummers.
 # v29.659: drie scheepsvelden en normalisatie op akteniveau; bestaande waarden behouden.
 _deed_columns={r[1] for r in c.execute('PRAGMA table_info(deeds)').fetchall()}
 for _field,_type in [('scheepscategorie','TEXT'),('aantal_unieke_scheepsnamen','INTEGER'),('aantal_unieke_schippers','INTEGER'),('akte_hoofdgroep','TEXT'),('akte_type_genormaliseerd','TEXT'),('akte_type_bron','TEXT')]:
  if _field not in _deed_columns:c.execute('ALTER TABLE deeds ADD COLUMN '+_field+' '+_type)
 _ensure_multiple_ship_fields(c)
 c.execute('''CREATE TABLE IF NOT EXISTS akte_type_omzetting(bronlabel TEXT PRIMARY KEY,hoofdgroep TEXT NOT NULL,genormaliseerd TEXT NOT NULL,nevenlabels TEXT,beoordeling TEXT,herkomst TEXT NOT NULL DEFAULT 'Excel',updated_at TEXT DEFAULT CURRENT_TIMESTAMP)''')
 c.execute('''CREATE TABLE IF NOT EXISTS akte_type_onbekend(bronlabel TEXT PRIMARY KEY,aantal INTEGER NOT NULL DEFAULT 0,status TEXT DEFAULT 'nieuw',suggestie_hoofdgroep TEXT,suggestie_type TEXT,ai_model TEXT,laatst_gezien TEXT DEFAULT CURRENT_TIMESTAMP)''')
 c.execute('''CREATE TABLE IF NOT EXISTS report_settings(
 report_id TEXT PRIMARY KEY,settings_json TEXT NOT NULL,updated_at TEXT DEFAULT CURRENT_TIMESTAMP)''')
 c.execute('''CREATE TABLE IF NOT EXISTS report_variants(
 variant_id TEXT PRIMARY KEY,title TEXT NOT NULL,base_report TEXT NOT NULL,settings_json TEXT NOT NULL,updated_at TEXT DEFAULT CURRENT_TIMESTAMP)''')
 # v29.419: inklapbare rapportpanelen; v29.419 opslag; v29.419 projectvelden + verstelbare kolommen.
 c.execute('''CREATE TABLE IF NOT EXISTS deed_ai_analysis(
 inventory_id TEXT NOT NULL,deed_no INTEGER NOT NULL,status TEXT,analyzed_at TEXT,provider TEXT,model TEXT,prompt_version TEXT,raw_json TEXT,
 modern_nederlands TEXT,samenvatting TEXT,datum TEXT,type_akte TEXT,goederen TEXT,locaties TEXT,scheepsnamen TEXT,schippers TEXT,reisroute TEXT,scheepsincident TEXT,type_schip TEXT,afmetingen TEXT,lasten TEXT,incident_locatie TEXT,scheepswerf_of_scheepsbouw TEXT,analyse_status TEXT,ai_wrak TEXT,ai_wrak_toelichting TEXT,
 PRIMARY KEY(inventory_id,deed_no))''')
 # v29.422: goedkope tweede controlelaag voor mogelijke gemiste aktegrenzen.
 # Alleen lokaal verdachte, afgewezen beginpunten gaan naar DeepSeek; identieke
 # kandidaten worden via fingerprint nooit opnieuw betaald gecontroleerd.
 c.execute('''CREATE TABLE IF NOT EXISTS deed_split_ai_review(
 inventory_id TEXT NOT NULL,deed_no INTEGER NOT NULL,page_id INTEGER,region_id TEXT,
 matrix_score INTEGER,local_reason TEXT,fingerprint TEXT NOT NULL,status TEXT,
 nieuwe_akte INTEGER,zekerheid INTEGER,beginregel INTEGER,reden TEXT,provider TEXT,model TEXT,
 checked_at TEXT,raw_json TEXT,PRIMARY KEY(inventory_id,fingerprint))''')
 c.execute('CREATE INDEX IF NOT EXISTS idx_split_ai_review_inv ON deed_split_ai_review(inventory_id,deed_no,status)')
 c.execute('''CREATE TABLE IF NOT EXISTS deed_manual_boundaries(
  inventory_id TEXT NOT NULL,deed_no REAL NOT NULL,start_page_id INTEGER,start_region_id TEXT,start_line_id TEXT,start_line_seq INTEGER,start_text TEXT,created_at TEXT,
  PRIMARY KEY(inventory_id,deed_no))''')
 # v29.462: volledige veiligheidskopie van alle aktegerelateerde rijen vóór handmatig splitsen.
 c.execute('''CREATE TABLE IF NOT EXISTS deed_split_backups(
  backup_id INTEGER PRIMARY KEY AUTOINCREMENT,inventory_id TEXT NOT NULL,base_deed_no REAL NOT NULL,
  created_at TEXT DEFAULT CURRENT_TIMESTAMP,reason TEXT,snapshot_json TEXT NOT NULL)''')
 c.execute('CREATE INDEX IF NOT EXISTS idx_deed_split_backups_inv ON deed_split_backups(inventory_id,base_deed_no,created_at)')
 c.execute("CREATE TABLE IF NOT EXISTS deed_translation_boundaries(inventory_id TEXT NOT NULL,base_deed_no REAL NOT NULL,new_deed_no REAL,source_line INTEGER,source_preview TEXT,translation_preview TEXT,score INTEGER NOT NULL DEFAULT 0,status TEXT NOT NULL DEFAULT 'candidate',reason TEXT,created_at TEXT DEFAULT CURRENT_TIMESTAMP,applied_at TEXT,PRIMARY KEY(inventory_id,base_deed_no,source_line))")
 c.execute('CREATE INDEX IF NOT EXISTS idx_translation_boundaries_status ON deed_translation_boundaries(status,inventory_id)')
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
 # v29.419: instelbare LM Studio chunkgrootte + adaptieve fallback: lokaal repareren en bij mislukking één volledige heranalyse.
 c.execute('''CREATE TABLE IF NOT EXISTS deed_ai_organizations(
 inventory_id TEXT NOT NULL,deed_no INTEGER NOT NULL,organization_no INTEGER NOT NULL,naam TEXT,moderne_naam TEXT,type TEXT,vestigingsplaats TEXT,betrokken_personen TEXT,bronvermelding TEXT,
 PRIMARY KEY(inventory_id,deed_no,organization_no))''')
 c.execute('''CREATE TABLE IF NOT EXISTS deed_ai_artworks(
 inventory_id TEXT NOT NULL,deed_no INTEGER NOT NULL,artwork_no INTEGER NOT NULL,historische_omschrijving TEXT,moderne_omschrijving TEXT,soort TEXT,maker TEXT,onderwerp TEXT,materiaal_drager TEXT,aantal TEXT,waarde TEXT,valuta TEXT,eigenaar TEXT,koper TEXT,verkoper TEXT,bronvermelding TEXT,
 PRIMARY KEY(inventory_id,deed_no,artwork_no))''')
 c.execute('''CREATE TABLE IF NOT EXISTS deed_ai_estate_items(
 inventory_id TEXT NOT NULL,deed_no INTEGER NOT NULL,item_no INTEGER NOT NULL,categorie TEXT,historische_omschrijving TEXT,moderne_omschrijving TEXT,aantal TEXT,waarde TEXT,valuta TEXT,toegewezen_aan TEXT,relatie TEXT,bronvermelding TEXT,
 PRIMARY KEY(inventory_id,deed_no,item_no))''')
 # v29.419: schema-uitbreidingen voor moderne hertaling en genormaliseerde entiteiten.
 with _SCHEMA_MIGRATION_LOCK:
  for table,column,definition in (('deed_multiple_acts_review','split_source_hash','TEXT'),('deed_ai_analysis','modern_nederlands','TEXT'),('deed_ai_ships','moderne_scheepsnaam','TEXT'),('deed_ai_analysis','ai_wrak','TEXT'),('deed_ai_analysis','ai_wrak_toelichting','TEXT'),('deed_ai_persons','beroep','TEXT'),('deed_ai_persons','moderne_beroep','TEXT'),('deed_ai_persons','plaats','TEXT'),('deed_ai_persons','bronvermelding','TEXT')):
   cols={r[1] for r in c.execute('PRAGMA table_info('+table+')')}
   if column not in cols:
    try:c.execute('ALTER TABLE '+table+' ADD COLUMN '+column+' '+definition)
    except sqlite3.OperationalError as e:
     if 'duplicate column name' not in str(e).lower():raise
 # v29.419: repertoire is een afgeleid aktelabel op basis van de JPG's van de akte.
 with _SCHEMA_MIGRATION_LOCK:
  deedcols={r[1] for r in c.execute('PRAGMA table_info(deeds)')}
  if deedcols:
   if 'repertoire' not in deedcols:
    try:c.execute('ALTER TABLE deeds ADD COLUMN repertoire INTEGER DEFAULT 0')
    except sqlite3.OperationalError as e:
     if 'duplicate column name' not in str(e).lower():raise
   deedcols={r[1] for r in c.execute('PRAGMA table_info(deeds)')}
   for column in ('institution','accession','global_akte_id','deed_uid','content_hash','boundary_hash'):
    if column not in deedcols:
     try:c.execute('ALTER TABLE deeds ADD COLUMN '+column+' TEXT')
     except sqlite3.OperationalError as e:
      if 'duplicate column name' not in str(e).lower():raise
   c.execute('CREATE UNIQUE INDEX IF NOT EXISTS idx_deeds_global_akte_id ON deeds(global_akte_id) WHERE global_akte_id IS NOT NULL AND global_akte_id<>""')
   refresh_global_deed_ids(c)
  ensure_deed_identity_schema(c)
 c.commit()
 return c

def ensure_current_project_schema(c):
 """v29.419: breng een database die bewust wordt (her)ingeladen naar het actuele kernschema.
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
 """v29.419: minimale kernmigratie via een kale SQLite-verbinding.
 Dit draait VOOR con(), zodat con() nooit eerst refresh_global_deed_ids op een oud schema hoeft te proberen.
 """
 target=Path(db_path) if db_path else DB
 _ilog('SCHEMA',f'PRECHECK database={target}')
 c=sqlite3.connect(target,timeout=30,check_same_thread=False)
 try:
  c.execute('PRAGMA busy_timeout=30000')
  # v29.419: een ECHT nieuw project moet vóór de eerste con() het volledige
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
CREATE TABLE IF NOT EXISTS project_scan_links(
 toegang TEXT NOT NULL,inventaris TEXT NOT NULL,positie INTEGER NOT NULL,
 asset_id TEXT,bestandsnaam TEXT,iiif_info TEXT,bijgewerkt TEXT,
 PRIMARY KEY(toegang,inventaris,positie));
CREATE INDEX IF NOT EXISTS idx_page_analysis_inventory ON page_analysis_cache(inventory_id);
CREATE INDEX IF NOT EXISTS idx_lines_page_seq ON lines(page_id,seq);
CREATE INDEX IF NOT EXISTS idx_pages_inventory_id ON pages(inventory_id,id);
''')
  # v29.419: bewaar de volledige PAGE-XML TextLine-geometrie naast de bestaande bbox.
  _linecols={r[1] for r in c.execute("PRAGMA table_info(lines)")}
  if 'coords' not in _linecols:c.execute("ALTER TABLE lines ADD COLUMN coords TEXT")
  if 'baseline' not in _linecols:c.execute("ALTER TABLE lines ADD COLUMN baseline TEXT")
  c.commit()

  _ilog('SCHEMA','BASE TABLES READY')
  # v29.542: inventory eerst op dezelfde importverbinding migreren.
  # sync_inventory_registers() schrijft zelf rubriek/aktetype/register_code en mag
  # daarom nooit vóór deze migratie draaien bij een oud/minimaal projectschema.
  inv_defs={
   'series_code':'TEXT','series_title':'TEXT','link':'TEXT','source_id':'TEXT',
   'van':'TEXT','tot':'TEXT','rubriek':'TEXT','aktetype':'TEXT','register_code':'TEXT'
  }
  invcols={r[1] for r in c.execute('PRAGMA table_info(inventory)')}
  for column,definition in inv_defs.items():
   if column not in invcols:
    _ilog('SCHEMA',f'ADD inventory.{column}')
    c.execute('ALTER TABLE inventory ADD COLUMN '+column+' '+definition)
  c.commit()
  _ilog('SCHEMA','INVENTORY COLUMNS READY')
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
 ensure_project_schema_before_con()
 c=con()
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
 engine='v29.583'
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
 # v29.487: een ontbrekende lokale bronmap mag de viewer nooit laten crashen.
 folder=Path(folder)
 if not folder.is_dir():return None
 p=folder/Path(name).name
 if p.exists():return p
 a=[x for x in folder.iterdir() if x.suffix.lower() in exts and sk(x.stem)==scan];return a[0] if len(a)==1 else None
_XMLINFO_CACHE={}
_XMLINFO_CACHE_LOCK=threading.Lock()
def xmlinfo(p):
 """PAGE XML geometrie + fysieke leesvolgorde van TextRegions.
 De XML-volgorde/UUID is niet leidend: op één fysieke pagina worden regions
 primair van boven naar beneden gerangschikt. Dit voorkomt dat een lager
 hoofdtekstblok vóór het bovenste beginblok wordt verwerkt.
 """
 _key=(str(p['xml'] or ''),str(p['scan'] or ''),str(p['side'] or ''))
 with _XMLINFO_CACHE_LOCK:
  _hit=_XMLINFO_CACHE.get(_key)
 if _hit is not None:return _hit
 xp=find(XML,p['xml'],p['scan'],{'.xml'}); order={};polys=[]
 if not xp:
  out=(order,polys,0,0)
  with _XMLINFO_CACHE_LOCK:_XMLINFO_CACHE[_key]=out
  return out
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
 out=(order,polys,iw,ih)
 with _XMLINFO_CACHE_LOCK:_XMLINFO_CACHE[_key]=out
 return out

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
 _rc=_ram_ctx(); p=(_rc.get('pages',{}).get(int(pid)) if _rc else None)
 if p is None:p=c.execute('select * from pages where id=?',(pid,)).fetchone()
 if not p:return begins
 inv=p['inventory_id'] or ''
 lines=[dict(x) for x in (_rc.get('lines',{}).get(int(pid),[]) if _rc else c.execute('select * from lines where page_id=? order by seq',(pid,)))]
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
 _previd=(_rc.get('prev',{}).get(int(pid)) if _rc else None)
 prev=({'id':_previd} if _previd is not None else (None if _rc else c.execute('select id from pages where inventory_id=? and id<? order by id desc limit 1',(inv,pid)).fetchone()))
 prev_closing=False;prev_white=False;prev_tail_begin=False
 if prev:
  pp=(_rc.get('pages',{}).get(int(prev['id'])) if _rc else None)
  if pp is None:pp=c.execute('select * from pages where id=?',(prev['id'],)).fetchone()
  pl=[dict(x) for x in (_rc.get('lines',{}).get(int(prev['id']),[]) if _rc else c.execute('select * from lines where page_id=? order by seq',(prev['id'],)))]
  if pl:
   po,_,_,pph=xmlinfo(pp);pk,_=classify(pl,po);plc=classify_lines(pl,po,pk)
   # v29.462: een afsluiter op de vorige pagina telt alleen als hij werkelijk
   # aan het EINDE van de leesvolgorde staat. Voorheen was `any(signature)`
   # voldoende; daardoor kon een afsluiter van een eerdere akte hoger op de
   # vorige pagina ten onrechte het eerste tekstblok van deze pagina tot Begin maken.
   # Zoek daarom de laatste inhoudelijke region/regel van de vorige pagina en
   # accepteer alleen een afsluiter die daar zelf in zit.
   pby={}
   for _x in pl:pby.setdefault(_x.get('region_id',''),[]).append(_x)
   pordered=sorted(pby,key=lambda r:po.get(r,999999))
   plast_content=None
   for _rid in reversed(pordered):
    _rs=pby.get(_rid,[]); _txt=' '.join((_x.get('text') or '') for _x in _rs).strip()
    _k=pk.get(_rid,'other')
    if _k in ('noise','margin','pagenumber') or (len(_rs)<=2 and len(_txt)<=30):continue
    plast_content=_rid;break
   if plast_content is not None:
    # v29.462: bepaal EERST het laatste geldige begin op de vorige fysieke pagina.
    # Een afsluiter die VOOR dat begin ligt, mag nooit als 'Afsluiter voorafgaand'
    # voor de huidige pagina worden gebruikt. Dit was de fout bij 1407 scan 0019
    # rechts -> 0020 links: de afsluiting van de vorige akte stond boven het nieuwe
    # begin onderaan 0019 en werd toch als voorafgaande afsluiter van 0020 geteld.
    # v29.462: gebruik voor de vorige pagina bij voorkeur de reeds tijdens DEZE
    # herberekening opgeslagen definitieve pagina-analyse. Die bevat exact dezelfde
    # candidate/kind-beslissing als waarmee deeds worden gebouwd. Een tweede kale
    # detect_beginnings()-aanroep kon het echte korte Begin onderaan de vorige pagina
    # missen en vervolgens een oudere afsluiter ten onrechte als 'voorafgaand' zien.
    _begin_rids=[]
    _precs_ram=(_rc.get('analysis',{}).get(int(prev['id'])) if _rc else None)
    _pcache=None if _precs_ram is not None else c.execute('select result_json,analysis_version from page_analysis_cache where page_id=?',(prev['id'],)).fetchone()
    if _precs_ram is not None or (_pcache and str(_pcache['analysis_version'] or '')==ANALYSIS_CACHE_VERSION):
     try:
      _precs=_precs_ram if _precs_ram is not None else json.loads(_pcache['result_json'] or '[]')
      for _pr in _precs:
       if _pr.get('kind')=='begin' or ((_pr.get('begin') or {}).get('candidate')):
        _rr=_pr.get('rid')
        if _rr in pordered:_begin_rids.append(_rr)
     except Exception:
      _begin_rids=[]
    if not _begin_rids:
     _pb=detect_beginnings(pl,po,pk,Path(__file__).parent / 'patronen' / 'beginpatronen.txt')
     for _rid in pordered:
      _bi=(_pb.get(_rid) or {})
      _mm=_bi.get('matches') or []; _dd=_bi.get('dates') or []
      _strong=any(str(_m.get('strength') or '').lower()=='strong' for _m in _mm)
      _dated=any(_d.get('level') in ('volledig','gedeeltelijk','dag-maand','componenten') for _d in _dd)
      if _bi.get('candidate') or (_strong and _dated): _begin_rids.append(_rid)
    _last_begin=_begin_rids[-1] if _begin_rids else None
    _last_begin_pos=pordered.index(_last_begin) if _last_begin in pordered else -1
    _last_content_pos=pordered.index(plast_content) if plast_content in pordered else -1
    # Laat begin = het laatste inhoudelijke region, of alleen nog ruis/korte blokjes erna.
    _after_begin_content=[]
    if _last_begin_pos>=0:
     for _rid in pordered[_last_begin_pos+1:]:
      _rs=pby.get(_rid,[]); _txt=' '.join((_x.get('text') or '') for _x in _rs).strip(); _k=pk.get(_rid,'other')
      if _k in ('noise','margin','pagenumber') or (len(_rs)<=2 and len(_txt)<=30): continue
      _after_begin_content.append(_rid)
    prev_tail_begin=bool(_last_begin and not _after_begin_content)

    # v29.472: bepaal de LAATSTE structurele gebeurtenis op de vorige pagina.
    # Een korte afsluitings-/handtekeningregel mag hierbij niet als 'ruis' verdwijnen.
    # Dat gebeurde o.a. bij 1407 scan 0027 rechts: na het Begin van akte 19 stond
    # onderaan nog een kleine echte afsluiting ('Thien man ijaeggens'). De oude code
    # zag alleen het eerdere Begin en gaf de volgende pagina daardoor ten onrechte -6.
    _closing_positions=[]
    for _ri,_rid in enumerate(pordered):
     _rs=pby.get(_rid,[])
     if any(plc.get(_x.get('line_id',''),{}).get('kind')=='signature' for _x in _rs):
      _closing_positions.append(_ri)
    _last_closing_pos=max(_closing_positions) if _closing_positions else -1
    _closing_after_begin=bool(_last_closing_pos > _last_begin_pos)
    if _closing_after_begin:
     prev_tail_begin=False
     prev_closing=True
    else:
     # Geen afsluiting na het laatste Begin: alleen dan kan dat Begin structureel
     # nog openstaan aan het pagina-einde. Een afsluiter vóór dat Begin telt niet.
     prev_closing=False
     prev_tail_begin=bool(_last_begin and not _after_begin_content)
   ys=[float(x.get('y2',0) or 0) for x in pl if float(x.get('y2',0) or 0)>0]
   if ys and pph:prev_white=(float(pph)-max(ys))>=float(pph)*.18

 # v29.475: als de vorige fysieke pagina echt met een afsluiter eindigt, mag een
 # los voorblok van maximaal 2 regels op de nieuwe pagina NIET het bewijsblok
 # voor de beginmatrix worden. Gebruik voor de bewijsberekening dan het direct
 # volgende grotere inhoudelijke blok. Als dat sterk genoeg blijkt, wordt de
 # fysieke aktegrens verderop teruggelegd vóór het kleine voorblok, zodat die
 # 1-2 regels wél bij de nieuwe akte horen.
 if prev_closing:
  _fc_meaningful=[]
  for _rid in ordered:
   _rs=by.get(_rid,[]); _txt=' '.join((_x.get('text') or '') for _x in _rs).strip(); _k=kinds.get(_rid,'other')
   if _k in ('noise','margin','pagenumber') or not _txt: continue
   _fc_meaningful.append((_rid,_rs,_txt))
  if len(_fc_meaningful)>=2 and len(_fc_meaningful[0][1])<=2 and len(_fc_meaningful[1][1])>=3:
   first_content=_fc_meaningful[1][0]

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
  # v29.579: gebruik óók de tijdens akteherkenning opgebouwde datumkennisbank.
  # Iedere component blijft onafhankelijk: een bekende dag/jaar mag dus worden
  # toegevoegd wanneer de maand ontbreekt of onleesbaar is (en omgekeerd).
  _rhead=' '.join((x.get('text') or '') for x in sorted(by.get(rid,[]),key=lambda z:int(z.get('seq',0)))[:6])
  for _comp in ('day','month','year'):
   _entry=next((m for m in mat if m.get('key')==_comp),None)
   if _entry is not None and _entry.get('value') in (None,'',False):
    try:_kv,_kp=knowledge_matches(_comp,_rhead)
    except Exception:_kv,_kp=None,None
    if _kv is not None:
     _entry['value']=int(_kv)
     _entry['label']={'day':'Dag uit tekst/datumtabel','month':'Maand uit tekst/datumtabel','year':'Jaar uit tekst/datumtabel'}[_comp]
     _entry['detail']='datumtabel/kennisbank: '+str(_kp or _kv)
     b.setdefault('date_parts',{})[_comp]=int(_kv)
  # Oude generieke page_start vervangen door inhoudelijk paginabegin.
  for m in mat:
   if m.get('key')=='page_start':
    m['label']='Eerste inhoudelijke tekstblok pagina'
    m['value']=bool(rid==first_content)
   elif m.get('key')=='previous_closing':m['value']=bool(prev_closing and rid==first_content)
   elif m.get('key')=='previous_white':m['value']=bool(prev_white and rid==first_content)
  mat.insert(4,{'key':'same_page_closing','label':'Afsluiter eerder op dezelfde pagina','value':bool(same_closing),'weight':3})
  mat.insert(5,{'key':'same_page_gap','label':'Witruimte na afsluiter op dezelfde pagina','value':bool(same_gap),'weight':1})
  mat.insert(6,{'key':'previous_page_tail_begin','label':'Vorige pagina eindigt met nieuw aktebegin','value':bool(prev_tail_begin and rid==first_content),'weight':-6})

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

  # v29.419: een hoge som van layout- en datumpunten mag NOOIT zelfstandig
  # een akte maken. Er moet onafhankelijk openingsbewijs in hetzelfde tekstblok
  # aanwezig zijn. Een los datumblok zoals 'September 1656' blijft dus datum-
  # informatie, maar is geen aktegrens.
  # v29.462: losse aanvullende patroonwoorden zijn alleen ondersteunend.
  # Zonder frasepatroon mogen ze uitsluitend als openingsanker dienen wanneer er
  # óók een echte voorafgaande afsluiter én datumcontext is. Woorden als
  # presentie/notaris/binnen/stede/getuigen komen immers ook in aktesloten voor.
  opening_evidence=bool(vals.get('pattern') or (structural and vals.get('pattern_words') and has_date))
  # v29.419: een ZEER STERK/STERK notarieel beginpatroon direct na duidelijke
  # witruimte is eveneens gecombineerd beginbewijs. Dit vangt o.a. "Op heden den
  # 3 maart 1672 ... Notaris ..." wanneer HTR de datumcomponenten niet afzonderlijk
  # heeft kunnen uitlezen. Witruimte alléén blijft nadrukkelijk onvoldoende.
  continuation_from_prev_begin=bool(vals.get('previous_page_tail_begin') and rid==first_content and not same_closing)
  # Alleen echt onafhankelijk hard bewijs mag direct na zo'n laat begin opnieuw
  # splitsen: volledige datum + sterk frasepatroon. Een losse maand, getuigen,
  # compareerde e.d. is daarvoor onvoldoende.
  independent_hard_begin=bool(has_date and vals.get('day') and vals.get('month') and strongpat)
  # v29.472: uitzonderlijk sterk zelfstandig openingsbewijs mag een fout/zwak
  # 'vorige pagina eindigt met nieuw aktebegin' overrulen. Vier of meer frasehits
  # plus minimaal zes aanvullende patroonwoorden op het eerste inhoudelijke blok
  # is veel sterker dan een gewone voortzetting. De eerdere 0019->0020-casus blijft
  # beschermd: daar ontbrak juist een frasepatroon.
  _phrase_hits=len(b.get('matches') or [])
  try:_pattern_word_count=int(vals.get('pattern_words') or 0)
  except Exception:_pattern_word_count=0
  overwhelming_opening=bool(freshpage and strongpat and _phrase_hits>=4 and _pattern_word_count>=6)
  # v29.548: een ZEER STERKE bewijsmatrix op het eerste inhoudelijke
  # tekstblok van de pagina is zelfstandig voldoende voor een harde aktegrens.
  # Een ontbrekende voorafgaande afsluiter/witruimte mag zo'n klassiek notarieel
  # begin niet blokkeren. Alleen expliciet voortzettingsbewijs blijft veto.
  very_strong_first_content=bool(freshpage and total>=10 and opening_evidence and not vals.get('continuation'))
  matrix_begin = bool(
    very_strong_first_content or (
    opening_evidence and not vals.get('continuation') and (not continuation_from_prev_begin or independent_hard_begin or overwhelming_opening) and (
      (has_date and (
        total>=7 or
        (strongpat and structural) or
        (strongpat and freshpage and white)
      )) or
      # v29.419: een sterk notarieel begin direct na een echte afsluiter is ook
      # zonder afzonderlijk leesbare datum een aktegrens. Dit is nodig wanneer de HTR
      # bijvoorbeeld 'Inden Jaere...' niet in dag/maand/jaar kan ontleden, terwijl
      # patroon + afsluiting samen zeer sterk beginbewijs geven.
      (strongpat and bool(vals.get('same_page_gap')) and total>=4) or
      (strongpat and structural and total>=7) or
      overwhelming_opening
    )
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

 # v29.475: klein voorblok op de nieuwe fysieke pagina mag een nieuw aktebegin
 # niet blokkeren. Zeer specifiek patroon: de VORIGE fysieke pagina eindigt met
 # een echte afsluiting; deze pagina begint met een los blok van max. 2 regels;
 # het direct daaropvolgende grotere blok bevat sterk gecombineerd beginbewijs.
 # Dan hoort het kleine voorblok bij de NIEUWE akte. We verplaatsen de grens dus
 # naar dat kleine blok, zodat de vorige akte netjes op zijn afsluiting eindigt.
 if prev_closing:
  _meaningful=[]
  for _rid in ordered:
   _rs=by.get(_rid,[]); _txt=' '.join((_x.get('text') or '') for _x in _rs).strip(); _k=kinds.get(_rid,'other')
   if _k in ('noise','margin','pagenumber') or not _txt: continue
   _meaningful.append((_rid,_rs,_txt))
  if len(_meaningful)>=2:
   _tiny_rid,_tiny_rs,_tiny_txt=_meaningful[0]
   _next_rid,_next_rs,_next_txt=_meaningful[1]
   _nb=begins.get(_next_rid) or {}; _tb=begins.get(_tiny_rid) or {}
   _nm=_nb.get('matrix') or []; _nv={_m.get('key'):_m.get('value') for _m in _nm}
   try:_npw=int(_nv.get('pattern_words') or 0)
   except Exception:_npw=0
   _nphr=len(_nb.get('matches') or [])
   _nscore=int(_nb.get('matrix_score',0) or 0)
   _nstrong=str(_nv.get('pattern') or '').strip().lower() in ('sterk','zeer sterk')
   _strong_follow=bool(_nscore>=7 and ((_nstrong and _nphr>=1) or (_nphr>=2 and _npw>=4)))
   if len(_tiny_rs)<=2 and len(_next_rs)>=3 and _strong_follow:
    _tb['candidate']=True
    _tb['matrix_conclusion']='NIEUWE AKTE'
    _tb['matrix_level']='ZEER STERK' if _nscore>=10 else 'STERK'
    _tb['matrix_score']=_nscore
    # De matrix bij het fysieke beginblok toont bewust het BEWIJS uit het grote
    # blok eronder; het kleine voorblok zelf is voor de bewijsberekening genegeerd.
    _tb['matrix']=[dict(_m) for _m in _nm]
    _tb['matches']=list(_nb.get('matches') or [])
    _tb['dates']=list(_nb.get('dates') or [])
    _tb['matrix_explanation']='Bewijs berekend op het grotere tekstblok direct eronder; het kleine voorblok (max. 2 regels) is genegeerd als bewijsblok maar hoort wel bij de nieuwe akte.'
    _tb.setdefault('reasons',[]).append('klein voorblok genegeerd voor bewijs; grens teruggelegd vanaf sterk beginblok eronder')
    _tb.setdefault('matrix',[]).append({'key':'promoted_small_lead','label':'Bewijsblok onder klein voorblok; grens teruggelegd','value':True,'weight':0})
    begins[_tiny_rid]=_tb
    # Dezelfde grens niet nogmaals bij het grote bewijsblok leggen.
    _nb['candidate']=False
    _nb['matrix_conclusion']='BEWIJS VOOR BEGIN IN VOORBLOK'
    _nb['matrix_explanation']='Sterk beginbewijs; de aktegrens is naar het kleine voorblok direct erboven verplaatst.'
    begins[_next_rid]=_nb
 return begins

ANALYSIS_CACHE_VERSION='date-gap-boundary-v18-independent-date-components'

def _analysis_cache_compatible(v):
 # Appversies 29.407 t/m 29.416 gebruikten inhoudelijk dezelfde begin/datum-analyse.
 # Een UI-versie-update mag deze dure, opgeslagen analyse daarom niet ongeldig maken.
 v=str(v or '')
 return v==ANALYSIS_CACHE_VERSION or v.endswith('-date-gap-boundary')

def _refresh_cached_begin_decisions(c,pid,recs):
 """v29.419: herleid het Begin-label goedkoop uit de al opgeslagen bewijsmatrix.
 Geen XML, buurpagina- of datumanalyse; dit repareert caches uit 29.407-29.418
 waarvan matrix_score/matrixwaarden goed waren maar candidate/kind nog oud was.
 Handmatige region-correcties blijven leidend.
 """
 if not recs:return recs
 corrected={x['region_id'] for x in c.execute('select region_id from corrections where page_id=?',(pid,))}
 for rr in recs:
  b=rr.get('begin') or {}; mat=b.get('matrix') or []
  if not mat:continue
  vals={m.get('key'):m.get('value') for m in mat}
  total=int(b.get('matrix_score',0) or 0)
  has_date=bool(vals.get('day') or vals.get('month') or vals.get('year'))
  strongpat=str(vals.get('pattern') or '').strip().lower() in ('sterk','zeer sterk')
  structural=bool(vals.get('previous_closing') or vals.get('same_page_closing'))
  freshpage=bool(vals.get('page_start'))
  white=bool(vals.get('previous_white') or vals.get('same_page_gap'))
  # v29.462: aanvullende patroonwoorden zijn geen zelfstandig beginbewijs.
  opening=bool(vals.get('pattern') or (structural and vals.get('pattern_words') and has_date))
  continuation_from_prev_begin=bool(vals.get('previous_page_tail_begin') and freshpage and not vals.get('same_page_closing'))
  independent_hard_begin=bool(has_date and vals.get('day') and vals.get('month') and strongpat)
  _phrase_hits=len(b.get('matches') or [])
  try:_pattern_word_count=int(vals.get('pattern_words') or 0)
  except Exception:_pattern_word_count=0
  overwhelming_opening=bool(freshpage and strongpat and _phrase_hits>=4 and _pattern_word_count>=6)
  very_strong_first_content=bool(freshpage and total>=10 and opening and not vals.get('continuation'))
  candidate=bool(very_strong_first_content or (opening and not vals.get('continuation') and (not continuation_from_prev_begin or independent_hard_begin or overwhelming_opening) and (
    (has_date and (total>=7 or (strongpat and structural) or (strongpat and freshpage and white))) or
    (strongpat and bool(vals.get('same_page_gap')) and total>=4) or
    (strongpat and structural and total>=7) or
    overwhelming_opening
  )))
  b['candidate']=candidate
  if candidate:
   b['matrix_conclusion']='NIEUWE AKTE'
   b['matrix_explanation']='Voldoende gecombineerd beginbewijs uit opgeslagen bewijsmatrix.'
  elif b.get('matrix_conclusion')=='NIEUWE AKTE':
   b['matrix_conclusion']='GEEN HARDE AKTEGRENS'
  rr['begin']=b
  if rr.get('rid') not in corrected:
   if candidate:rr['kind']='begin'
   elif rr.get('kind')=='begin':rr['kind']='text'
 return recs

# v29.492: per rebuild-worker een inventaris volledig in RAM.
# Hierdoor doen 1 t/m 6 parallelle workers tijdens de pagina-analyse geen losse
# pages/lines SELECTs meer. Iedere worker heeft uitsluitend zijn eigen cache.
_REBUILD_RAM=threading.local()

def _ram_ctx():
 return getattr(_REBUILD_RAM,'ctx',None)

def _ram_prepare_inventory(c,inv):
 t0=time.perf_counter()
 pages=[dict(r) for r in c.execute('select * from pages where inventory_id=? order by id',(inv,))]
 page_by_id={int(r['id']):r for r in pages}
 pids=[int(r['id']) for r in pages]
 lines_by_pid={pid:[] for pid in pids}
 # Eén lineaire query voor alle regels van dit inventarisnummer.
 for r in c.execute('select l.* from lines l join pages p on p.id=l.page_id where p.inventory_id=? order by l.page_id,l.seq',(inv,)):
  d=dict(r); lines_by_pid.setdefault(int(d['page_id']),[]).append(d)
 prev_by_pid={pid:(pids[i-1] if i else None) for i,pid in enumerate(pids)}
 ctx={'inv':str(inv or ''),'pages':page_by_id,'pids':pids,'lines':lines_by_pid,'prev':prev_by_pid,'analysis':{}}
 _REBUILD_RAM.ctx=ctx
 _ilog('REBUILD-RAM',f'inventaris={inv} paginas={len(pids)} regels={sum(len(v) for v in lines_by_pid.values())} laden={time.perf_counter()-t0:.3f}s')
 return ctx

def _ram_clear_inventory():
 try:delattr(_REBUILD_RAM,'ctx')
 except Exception:pass

def page_snapshot_readonly(c,pid):
 r=c.execute('select result_json,analysis_version from page_analysis_cache where page_id=?',(pid,)).fetchone()
 if not r or not _analysis_cache_compatible(r['analysis_version']):return []
 try:return _refresh_cached_begin_decisions(c,pid,json.loads(r['result_json']))
 except:return []

_PAGE_PROFILE_LOCK=threading.Lock()
_PAGE_PROFILE={}

def _page_profile_add(inv, parts):
 key=str(inv or '')
 with _PAGE_PROFILE_LOCK:
  st=_PAGE_PROFILE.setdefault(key,{'n':0,'sum':{}})
  st['n']+=1
  for k,v in parts.items():st['sum'][k]=st['sum'].get(k,0.0)+float(v or 0)
  n=st['n']
  if n==1 or n%25==0:
   sums=dict(st['sum'])
   total=sum(sums.values())
   avg=total/max(n,1)
   detail=' · '.join(f"{k}={v/max(n,1):.3f}s" for k,v in sorted(sums.items(), key=lambda kv:kv[1], reverse=True))
   _ilog('PAGE-ANALYSE-PROFILE',f"inventaris={key} paginas={n} gemiddeld={avg:.3f}s · {detail}")

def _is_minuten_register_heading(lines, rid):
 """v29.496: herken een los register/minutenkopje, niet een zelfstandige akte.
 Zeer bewust smal: max 4 korte regels, 'minuten' + datum + notaris-afkorting,
 zonder normale notariële akteformules. Echte korte akten blijven daardoor intact.
 """
 rs=[x for x in lines if x.get('region_id')==rid]
 if not rs or len(rs)>4:return False
 txt=' '.join((x.get('text') or '').strip() for x in rs).strip()
 norm=re.sub(r'[^0-9a-zà-ÿ]+',' ',txt.lower()).strip()
 if len(norm)>90:return False
 if not re.search(r'\bminut(?:en|e)?\b',norm):return False
 has_date=bool(re.search(r'\b(?:[0-3]?\d)\s+(?:jan(?:uar[ijy])?|feb(?:ruar[ijy])?|maart|mrt|apr(?:il)?|mei|jun[ijy]?|jul[ijy]?|aug(?:ustus)?|sept(?:ember)?|oct(?:ober)?|okt(?:ober)?|nov(?:ember)?|dec(?:ember)?)\s+1[5-9]\d{2}\b',norm))
 has_nots=bool(re.search(r'\b(?:nots?|notaris|not)\b',norm))
 deed_formula=bool(re.search(r'\b(compareerde|comparant|verscheen|bekende|verklaarde|constitueert|procuratie|testament|contract|obligatie)\b',norm))
 return has_date and has_nots and not deed_formula

def page_snapshot_cache(c,pid,force=False):
 """Dure XML/layout-herkenning één keer; daarna alleen SQLite/JSON. v29.492 meet interne analysetijd."""
 _prof={}; _t=time.perf_counter()
 _rc=_ram_ctx(); p=(_rc.get('pages',{}).get(int(pid)) if _rc else None)
 if p is None:p=c.execute('select * from pages where id=?',(pid,)).fetchone()
 _prof['DB pagina']=time.perf_counter()-_t
 if not p:return []
 if not force:
  _t=time.perf_counter(); row=c.execute('select result_json,analysis_version from page_analysis_cache where page_id=?',(pid,)).fetchone(); _prof['cache lezen']=time.perf_counter()-_t
  if row and _analysis_cache_compatible(row['analysis_version']):
   try:return _refresh_cached_begin_decisions(c,pid,json.loads(row['result_json']))
   except:pass
 _t=time.perf_counter(); lines=[dict(x) for x in (_rc.get('lines',{}).get(int(pid),[]) if _rc else c.execute('select * from lines where page_id=? order by seq',(pid,)))]; _prof['DB regels']=time.perf_counter()-_t
 if not lines:return []
 _t=time.perf_counter(); order,polys,iw,ih=xmlinfo(p); _prof['XML/geometrie']=time.perf_counter()-_t
 _t=time.perf_counter(); lines.sort(key=lambda x:(order.get(x.get('region_id'),999999),x.get('y1',0),x.get('x1',0),x.get('seq',0))); _prof['sorteren']=time.perf_counter()-_t
 _t=time.perf_counter(); kinds,stats=classify(lines,order); _prof['classify regions']=time.perf_counter()-_t
 _t=time.perf_counter(); lineclasses=classify_lines(lines,order,kinds); _prof['classify regels']=time.perf_counter()-_t
 _t=time.perf_counter(); begins=detect_beginnings(lines,order,kinds,Path(__file__).parent / 'patronen' / 'beginpatronen.txt'); _prof['begindetectie']=time.perf_counter()-_t
 # v29.496: losse 'Minuten / datum / nots.' registerkopjes zijn geen aktebegin.
 for _rid,_bb in list(begins.items()):
  if (_bb or {}).get('candidate') and _is_minuten_register_heading(lines,_rid):
   _bb=dict(_bb);_bb['candidate']=False;_bb['matrix_conclusion']='GEEN AKTEGRENS';_bb['matrix_level']='REGISTERKOP';_bb['suppressed_reason']='los minuten/registerkopje';_bb['nondeed']=True;begins[_rid]=_bb
   _ilog('AKTEGRENS',f'pagina={pid} region={_rid} register/minutenkopje buiten aktenopbouw gehouden')
 _t=time.perf_counter(); begins=enrich_begin_matrix_context(c,pid,begins); _prof['begincontext']=time.perf_counter()-_t
 _t=time.perf_counter(); corr={x['region_id']:x['kind'] for x in c.execute('select * from corrections where page_id=?',(pid,))}; _prof['correcties DB']=time.perf_counter()-_t
 kinds.update(corr)
 _t=time.perf_counter(); by={}
 for x in lines:by.setdefault(x['region_id'],[]).append(x)
 # v29.500: herken een korte slotpagina: weinig tekst, een echte kleine afsluiter
 # en daarna een groot leeg vlak tot de onderkant van de scan. Dit is sterk
 # eindbewijs, ook zonder klassieke lange slotformule.
 _meaningful_page_lines=[x for x in lines if kinds.get(x.get('region_id'),'other') not in ('noise','margin','pagenumber')]
 _page_text_y2=max([float(x.get('y2',0) or 0) for x in _meaningful_page_lines] or [0])
 _page_h=float(ih or 0)
 _large_blank_below=bool(_page_h>0 and _page_text_y2>0 and (_page_h-_page_text_y2)>=_page_h*.28)
 _short_page=bool(len(_meaningful_page_lines)<=14)
 out=[]
 for rid in sorted(by,key=lambda r:order.get(r,999999)):
  rs=by[rid];bb=begins.get(rid,{})
  kind=kinds.get(rid,'other')
  if rid not in corr:
   if bb.get('candidate'):kind='begin'
   elif kind=='begin':kind='text'
  raw_closing=sum(1 for x in rs if lineclasses.get(x.get('line_id',''),{}).get('kind','text')=='signature')
  # v29.499: een kort ondertekeningsblok met notaris/jaar onderaan is nooit een nieuw aktebegin.
  # De afsluitingsherkenning wint hier van de begindetectie.
  _rtxt=' '.join((x.get('text') or '') for x in rs).strip()
  _rnorm=re.sub(r'[^0-9a-zà-ÿ]+',' ',_rtxt.lower())
  _notary_year=bool(re.search(r'\b(?:notaris|nots?|not)\b',_rnorm) and re.search(r'\b(?:ao\s*)?1[5-9]\d{2}\b',_rnorm))
  if bb.get('candidate') and raw_closing>0 and len(rs)<=6 and _notary_year:
   bb=dict(bb);bb['candidate']=False;bb['matrix_conclusion']='GEEN AKTEGRENS';bb['matrix_level']='AFSLUITING';bb['suppressed_reason']='ondertekeningsblok/notaris+jaar';begins[rid]=bb;kind='text'
   _ilog('AKTEGRENS',f'pagina={pid} region={rid} begin onderdrukt: afsluitingsblok notaris+jaar')
  if bb.get('nondeed'):kind='nondeed'
  closing_lines=0 if kind=='begin' or bb.get('candidate') else raw_closing
  # v29.508: op zeer korte/schaarse slotpagina's mist de regelclassifier soms de
  # handtekeningen volledig. Accepteer daarom ook notarieel slotbewijs uit de HTR
  # wanneer daarna een groot leeg vlak tot de onderkant volgt. Dit dekt o.a.
  # 'gedaan ... ter presentie', 'quod attestor', 'Nots. Publ.' en 'gestelt'.
  _closing_words=bool(re.search(r'\b(?:quod\s+attest\w*|attest\w*|nots?|notaris|publ\w*|presentie|presentibus|getuigen?|gestelt|gesteld|gedaan|oprecht\s+gedaan)\b',_rnorm))
  _sparse_closing=bool(_short_page and _large_blank_below and _closing_words and len(_rnorm.split())<=45)
  _short_blank_close=bool((raw_closing>0 and _short_page and _large_blank_below) or _sparse_closing)
  if _short_blank_close:
   # Bij tekstueel slotbewijs telt minimaal één afsluitingsregel, ook wanneer de
   # geometrische signature-classifier nul oplevert.
   closing_lines=max(closing_lines,raw_closing,1 if _sparse_closing else 0)
   if bb.get('candidate'):
    bb=dict(bb);bb['candidate']=False;bb['matrix_conclusion']='GEEN AKTEGRENS';bb['matrix_level']='AFSLUITING';bb['suppressed_reason']='kort slotblok + groot wit vlak';begins[rid]=bb;kind='text'
  out.append({'pid':pid,'page':dict(p),'rid':rid,
    'line_count':len(rs),'kind':kind,'begin':bb,
    'closing_lines':closing_lines,'raw_closing_lines':raw_closing,
    'short_blank_closing':_short_blank_close,
    'first_text':' '.join((x.get('text') or '') for x in rs)[:180],
    'tail_text':' '.join((x.get('text') or '') for x in rs)[-900:]})
 _prof['resultaat bouwen']=time.perf_counter()-_t
 _t=time.perf_counter(); c.execute("insert into page_analysis_cache(page_id,inventory_id,analysis_version,analyzed_at,result_json) values(?,?,?,datetime('now'),?) on conflict(page_id) do update set inventory_id=excluded.inventory_id,analysis_version=excluded.analysis_version,analyzed_at=excluded.analyzed_at,result_json=excluded.result_json",
   (pid,p['inventory_id'] or '',ANALYSIS_CACHE_VERSION,json.dumps(out,ensure_ascii=False))); _prof['cache schrijven']=time.perf_counter()-_t
 _t=time.perf_counter(); c.commit(); _prof['COMMIT per pagina']=time.perf_counter()-_t
 if _rc is not None:_rc.setdefault('analysis',{})[int(pid)]=out
 _page_profile_add(p['inventory_id'] or '',_prof)
 return out

def _add_inventory_periods(c,rows):
 """Voeg de geregistreerde Van–Tot-waarden toe, eenmaal opgezocht per inventaris."""
 periods={}
 for row in rows:
  key=str(row.get('inventory_id') or '').strip().casefold()
  if key not in periods:
   record=c.execute("select van,tot from inventory where "+_inv_read_clause('identifier'),(key,)).fetchone() if key else None
   periods[key]={'van':record[0],'tot':record[1]} if record else None
  row['inventory_period']=periods[key]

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


def deed_ranges(snapshots,page_order,progress=None):
 """Centrale aktegrenzen v29.419.
 Harde lege-pagina-scheiding:
 - lege/marginale fysieke pagina hoort bij geen akte;
 - eerste volgende fysieke pagina met inhoud start automatisch een nieuwe akte,
   ook zonder expliciete Begin-akte-detectie.
 """
 apply_textual_closings(snapshots,progress)
 pagepos={pid:i for i,pid in enumerate(page_order)}
 byp={pid:[] for pid in page_order}
 for i,r in enumerate(snapshots):
  byp.setdefault(r['pid'],[]).append((i,r))

 def marginal_page(pid):
  recs=[r for _,r in byp.get(pid,[])]
  if not recs:return True
  for rr in recs:
   txt=(rr.get('first_text') or '').strip(); lc=int(rr.get('line_count',0) or 0)
   if rr.get('kind') in ('noise','margin','pagenumber','nondeed'):continue
   if rr.get('kind')!='begin' and int(rr.get('closing_lines',0) or 0)==0 and lc<=2 and len(txt)<=30:continue
   return False
  return True

 # Expliciete starts + synthetische starts na een inhoudelijk lege fysieke pagina.
 # v29.462: een hoge ruwe matrixscore is niet zelfstandig een aktegrens.
 # Alleen de uiteindelijke candidate/kind-beslissing mag een start maken.
 starts={i for i,r in enumerate(snapshots) if r.get('kind')=='begin' or (r.get('begin') or {}).get('candidate')}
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
    ismargin=rr.get('kind') in ('noise','margin','pagenumber','nondeed') or (rr.get('kind')!='begin' and int(rr.get('closing_lines',0) or 0)==0 and lc<=2 and len(txt)<=30)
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

  # Afsluitingspagina mag normaal niet doorlopen naar latere fysieke pagina's.
  # v29.462 BRONDEKKING IN DE BEREKENING: de bestaande afsluitingsherkenning blijft
  # volledig intact, maar een voorlopige afkapgrens mag geen betekenisvolle HTR-tekst
  # tussen deze akte en het volgende echte Begin verweesd achterlaten. In dat geval
  # loopt de huidige akte door tot het volgende geldige begin. Dit vangt o.a. een
  # kort tekstblok onderaan een JPG + vervolgtekst op de volgende fysieke pagina.
  chunk=snapshots[st:en]
  close_pids=[]
  for r in chunk:
   if int(r.get('closing_lines',0) or 0)>0 and r['pid'] not in close_pids:close_pids.append(r['pid'])
  if close_pids and raw_en<len(snapshots):
   cp=close_pids[-1]; cp_pos=pagepos.get(cp,-1)
   if pagepos.get(snapshots[raw_en]['pid'],-1)>cp_pos:
    proposed=min(en,next((i for i in range(st,raw_en) if pagepos.get(snapshots[i]['pid'],-1)>cp_pos),raw_en))
    def _meaningful_gap_region(rr):
     if rr.get('kind') in ('noise','margin','pagenumber','nondeed'):return False
     txt=re.sub(r'\s+',' ',str(rr.get('first_text') or '')).strip()
     words=re.findall(r"(?u)\b[^\W\d_][^\W_]*\b",txt)
     return int(rr.get('line_count',0) or 0)>=2 and len(words)>=4
    uncovered=[rr for rr in snapshots[proposed:raw_en] if _meaningful_gap_region(rr)]
    if uncovered:
     gap_lines=sum(int(rr.get('line_count',0) or 0) for rr in uncovered)
     _ilog('BRONDEKKING',f'inventaris={snapshots[st].get("page",{}).get("inventory_id","")} voorlopige afsluitgrens verworpen: {gap_lines} betekenisvolle HTR-regels zouden vóór het volgende echte begin buiten een akte vallen; akte loopt door')
     en=raw_en
    else:
     en=proposed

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
  # v29.419: Loghi/PAGE gebruikt ¬ vaak als woordafbreking aan het regeleinde.
  # Bewaar in de leesbare brontekst dus ook het herstelde woord over de regelgrens.
  if raw and raw[-1].endswith('¬') and re.match(r'^[A-Za-zÀ-ÖØ-öø-ÿ]',t):
   raw[-1]=raw[-1][:-1]+t
  else:
   raw.append(t)
  if not joined:joined=t;continue
  if re.search(r'[\wÀ-ÖØ-öø-ÿ][-¬]$',joined) and re.match(r'^[A-Za-zÀ-ÖØ-öø-ÿ]',t):
   joined=joined[:-1]+t
  else:joined+=' '+t
 return '\n'.join(raw),normalize_search_text(joined)

def deed_text_for_snapshot_range(c,chunk,deed_no,work_date,start_file,page_jpg_cache=None,region_lines_cache=None,page_lines_cache=None,page_region_count_cache=None):
 """Bouw aktetekst exact uit de vastgestelde region-grens. v29.419 kan volledig uit RAM-caches lezen."""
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
 sql+=" order by id"
 _rc=_ram_ctx(); pids=(list(_rc.get('pids',[])) if _rc and str(_rc.get('inv',''))==str(inventory_id or '') else [r['id'] for r in c.execute(sql,args)])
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

 # v29.419: volledige datumcontext/bewijsresultaten één keer tijdens expliciete
 # herberekening bepalen en IN de pagina-cache opslaan. De viewer hoeft dit daarna
 # nooit tijdens bladeren opnieuw uit te rekenen.
 cache_by_pid={}
 for rec in snapshots:
  bb=rec.get('begin') or {}
  if bb:
   dates=bb.get('dates') or []
   bb['date_context']=date_context_fast(
    dates,prevmap.get(rec['pid'],[]),nextmap.get(rec['pid'],[]),year_min,year_max)
   rec['begin']=bb
  cache_by_pid.setdefault(rec['pid'],[]).append(rec)
 if force_analysis:
  # v29.524: meerdere rebuild-workers kwamen hier tegelijk in een lange SQLite-write terecht.
  # Daardoor leken workers na 100% datumindex stil te staan. Bouw de payload eerst volledig
  # in RAM, schrijf hem daarna in één executemany onder een korte centrale cache-writelock.
  now=datetime.now().strftime('%Y-%m-%d %H:%M:%S')
  if progress:progress(0,max(len(cache_by_pid),1),'cache-opslag')
  payload=[]
  for cpid,recs in cache_by_pid.items():
   payload.append((cpid,str(inventory_id or ''),ANALYSIS_CACHE_VERSION,now,json.dumps(recs,ensure_ascii=False)))
  with PAGE_CACHE_SAVE_LOCK:
   c.executemany("insert into page_analysis_cache(page_id,inventory_id,analysis_version,analyzed_at,result_json) values(?,?,?,?,?) on conflict(page_id) do update set inventory_id=excluded.inventory_id,analysis_version=excluded.analysis_version,analyzed_at=excluded.analyzed_at,result_json=excluded.result_json",payload)
   c.commit()
  if progress:progress(len(payload),max(len(payload),1),'cache-opslag')

 ranges=deed_ranges(snapshots,pids,progress)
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
  # v29.496: has_closing volgt de werkelijk herkende afsluitingsregels in de akte.
  # Oud gedrag kon afsluitingsregels verliezen wanneer een region tevens als begin was gelabeld.
  closing=0
  for _ci,_x in enumerate(chunk):
   _stored=int(_x.get('closing_lines',0) or 0);_raw=int(_x.get('raw_closing_lines',_stored) or 0)
   # v29.499: de aktelijst volgt de werkelijk gedetecteerde afsluitingsregels in de akte.
   # Ook wanneer een region eerder tevens begin-kandidaat was, mag de ruwe afsluiting niet verdwijnen.
   closing+=max(_stored,_raw)
  startpg,endpg=first['page'],lastrec['page']
  # v29.502: een bewezen kort slot op de fysieke eindpagina telt ook voor de akte,
  # zelfs wanneer de grensrange het kleine slotregion net buiten de chunk heeft gelegd.
  # Alleen short_blank_closing wordt als fallback gebruikt; gewone afsluiters van een
  # volgende akte op dezelfde scan mogen hierdoor niet teruglekken.
  if closing==0:
   _endpid=lastrec['pid']
   _slot=[r for r in snapshots if r.get('pid')==_endpid and r.get('short_blank_closing')]
   if _slot:
    closing=sum(max(int(r.get('closing_lines',0) or 0),int(r.get('raw_closing_lines',0) or 0)) for r in _slot)
    if closing:_ilog('AKTEGRENS',f'inventaris={startpg.get("inventory_id") or ""} akte={n+1} korte-slotafsluiting overgenomen van eindpagina {_endpid}: {closing} regel(s)')
  deeds.append({'deed_no':n+1,'inventory_id':startpg.get('inventory_id') or '',
   'start_page_id':first['pid'],'end_page_id':lastrec['pid'],
   'start_scan':startpg.get('scan'),'start_side':startpg.get('side'),
   'end_scan':endpg.get('scan'),'end_side':endpg.get('side'),
   'start_file':Path(startpg.get('jpg') or '').name or str(startpg.get('scan')),
   'work_date':ctx.get('work_date'),'date_status':ctx.get('work_status'),'date_basis':ctx.get('work_basis'),
   'line_count':sum(int(x.get('line_count',0)) for x in chunk),'page_count':len(pages),
   'closing_lines':closing,'has_closing':bool(closing),'repertoire':repertoire,'page_ids':pages,'first_text':first.get('first_text','')[:180], '_snapshot_chunk':chunk})
 # v29.419: de eerdere 100%-weergave bleek vóór deze kostbare tekst-opbouw te staan.
 # Maak deze verborgen fase zichtbaar zodat duidelijk is dat de worker nog werkt.
 text_total=len(deeds)
 if progress:progress(0,max(text_total,1),'tekst-opbouw')
 _ilog('BUILD',f'inventaris={inventory_id} AKTEN LOOP READY deeds={text_total}; TEXT BUILD START')
 text_started=time.monotonic()
 # v29.419: voorkom duizenden kleine SQLite-queries tijdens TEXT BUILD.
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
 # v29.535: zeer korte tekstfragmenten/notities zijn geen zelfstandige akten.
 # Tel alleen de echte akte-inhoud (dus niet de door de viewer toegevoegde kopregels).
 # Grens is inclusief: 5 woorden mag blijven; 0-4 woorden wordt niet als akte opgeslagen.
 min_deed_words=5
 kept=[]
 removed=[]
 for dd in deeds:
  body=_deed_body(dd.get('source_text','')) if '_deed_body' in globals() else str(dd.get('source_text','') or '')
  wc=len(re.findall(r"[0-9A-Za-zÀ-ÿ]+",body))
  dd['_word_count']=wc
  if wc < min_deed_words:
   removed.append((dd.get('deed_no'),wc,dd.get('start_file',''),re.sub(r'\s+',' ',body).strip()[:120]))
  else:
   kept.append(dd)
 if removed:
  for oldno,wc,start_file,preview in removed:
   _ilog('AKTEGRENS-KORT',f'inventaris={inventory_id} kandidaat_akte={oldno} NIET opgeslagen: {wc} woord(en) < {min_deed_words} · bestand={start_file or "-"} · tekst={preview}')
  # Zichtbare aktenummers moeten na het verwijderen weer aaneengesloten zijn.
  for newno,dd in enumerate(kept,1):dd['deed_no']=newno
  deeds=kept
 _ilog('BUILD',f'inventaris={inventory_id} TEXT BUILD READY deeds={len(deeds)} korte_fragmenten_verwijderd={len(removed)} minimum_woorden={min_deed_words} elapsed={time.monotonic()-text_started:.1f}s')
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
 # v29.419: omzeil fasttext.FastText.predict volledig. Die wrapper maakt onder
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

def analyze_deed_language(text,cfg=None):
 # v29.559: cfg kan per worker eenmaal worden opgehaald. Voorheen opende iedere
 # akte hiervoor opnieuw SQLite en liep ook de volledige con()-schema-check.
 body=_deed_body(text or '')
 words=re.findall(r"(?u)\b[^\W\d_][^\W_]*\b",body);letters=sum(ch.isalpha() for ch in body);cfg=cfg or language_settings()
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
def _language_row_status(c,inv,no,uid,content_hash):
 """v29.472: taalresultaat hoort bij permanente UID én exact dezelfde broninhoud."""
 row=None
 if uid is not None:
  row=c.execute("select deed_no,deed_uid,analysis_source_hash from deed_language where lower(trim(inventory_id))=lower(trim(?)) and deed_uid=? order by analyzed_at desc limit 1",(inv,uid)).fetchone()
 if row is None:
  row=c.execute("select deed_no,deed_uid,analysis_source_hash from deed_language where lower(trim(inventory_id))=lower(trim(?)) and deed_no=? and deed_uid is null order by analyzed_at desc limit 1",(inv,no)).fetchone()
 if row is None:return ('missing',None)
 ah=(row['analysis_source_hash'] or '').strip(); ch=(content_hash or '').strip()
 if ah and ch and ah==ch:return ('current',row)
 return ('stale',row)

def store_deed_language(c,inv,no,result):
 d=c.execute('select deed_uid,content_hash from deeds where inventory_id=? and deed_no=?',(inv,no)).fetchone()
 uid=(d['deed_uid'] if d else None); source_hash=((d['content_hash'] or '').strip() if d else '')
 # v29.472: een nieuwe taalanalyse maakt vertalingen van de oude bron voor DEZE akte ongeldig.
 if uid is not None:
  c.execute('delete from deed_translations where inventory_id=? and deed_uid=?',(inv,uid))
 else:
  c.execute('delete from deed_translations where inventory_id=? and deed_no=?',(inv,no))
 # translation_versions is historisch nog deed_no-gebaseerd.
 c.execute('delete from deed_translation_versions where inventory_id=? and deed_no=?',(inv,no))
 # Bij hernummering eerst het bestaande UID-record bijwerken; zo blijft de permanente identiteit leidend.
 existing=c.execute('select deed_no from deed_language where inventory_id=? and deed_uid=? limit 1',(inv,uid)).fetchone() if uid is not None else None
 if existing and existing['deed_no']!=no:
  # Een eventueel legacy-record op het nieuwe zichtnummer mag de UID-rij niet blokkeren.
  c.execute('delete from deed_language_segments where inventory_id=? and deed_no=? and (deed_uid is null or deed_uid<>?)',(inv,no,uid))
  c.execute('delete from deed_language where inventory_id=? and deed_no=? and (deed_uid is null or deed_uid<>?)',(inv,no,uid))
  c.execute('update deed_language set deed_no=? where inventory_id=? and deed_uid=?',(no,inv,uid))
 c.execute("""insert into deed_language(inventory_id,deed_no,main_language,main_score,mixed,needs_review,method,model_version,analyzed_at,raw_json,deed_uid,analysis_source_hash)
 values(?,?,?,?,?,?,?,?,CURRENT_TIMESTAMP,?,?,?) on conflict(inventory_id,deed_no) do update set
 main_language=excluded.main_language,main_score=excluded.main_score,mixed=excluded.mixed,needs_review=excluded.needs_review,
 method=excluded.method,model_version=excluded.model_version,analyzed_at=CURRENT_TIMESTAMP,raw_json=excluded.raw_json,
 deed_uid=excluded.deed_uid,analysis_source_hash=excluded.analysis_source_hash""",
 (inv,no,result['main_language'],result['main_score'],int(result['mixed']),int(result['needs_review']),result['method'],'GlotLID V3 / regels v29.472',
  json.dumps({k:v for k,v in result.items() if k!='segments'},ensure_ascii=False),uid,source_hash))
 c.execute('delete from deed_language_segments where inventory_id=? and (deed_no=? or (? is not null and deed_uid=?))',(inv,no,uid,uid))
 for z in result['segments']:
  c.execute("""insert into deed_language_segments(inventory_id,deed_no,segment_no,char_start,char_end,text,language,score,top_json,deed_uid,analysis_source_hash)
  values(?,?,?,?,?,?,?,?,?,?,?)""",(inv,no,z['segment_no'],z['char_start'],z['char_end'],z['text'],z['language'],z['score'],json.dumps({'top':z['top'],'eligible':z.get('eligible',True),'word_count':z.get('word_count'),'letter_count':z.get('letter_count')},ensure_ascii=False),uid,source_hash))
 _ilog('TAAL-OPSLAAN',f"inv={inv} akte={deed_no_label(no)} uid={uid} hash={source_hash[:12]}")

def _store_deed_language_atomic(inv,no,result,max_attempts=8):
 # v29.472: precies één korte schrijftransactie per akte. De GlotLID-berekening
 # gebeurt vóór deze functie, dus er staat nooit een writer open tijdens modelwerk.
 for attempt in range(1,max_attempts+1):
  c=None
  try:
   c=con()
   c.execute('BEGIN IMMEDIATE')
   store_deed_language(c,inv,no,result)
   c.commit()
   return
  except sqlite3.OperationalError as e:
   if c:
    try:c.rollback()
    except:pass
   if 'locked' not in str(e).lower() or attempt>=max_attempts:raise
   wait=min(0.25*(2**(attempt-1)),4.0)
   _ilog('TAAL-DB-RETRY',f"inv={inv} akte={deed_no_label(no)} poging={attempt}/{max_attempts} wacht={wait:.2f}s fout={e}")
   time.sleep(wait)
  finally:
   if c:
    try:c.close()
    except:pass

def _store_deed_language_reuse_connection(c,inv,no,result,max_attempts=8):
 # v29.559: hergebruik de reeds geopende worker-verbinding. Dit vermijdt per akte
 # con() + PRAGMA + CREATE/ALTER-schema-controles; de transactie blijft even kort.
 for attempt in range(1,max_attempts+1):
  try:
   c.execute('BEGIN IMMEDIATE')
   store_deed_language(c,inv,no,result)
   c.commit();return
  except sqlite3.OperationalError as e:
   try:c.rollback()
   except:pass
   if 'locked' not in str(e).lower() or attempt>=max_attempts:raise
   wait=min(0.25*(2**(attempt-1)),4.0)
   _ilog('TAAL-DB-RETRY',f"inv={inv} akte={deed_no_label(no)} poging={attempt}/{max_attempts} wacht={wait:.2f}s fout={e}")
   time.sleep(wait)

def analyze_language_inventory(inv,only_no=None,skip_existing=True,progress=None):
 # v29.472: selecteren/lezen en schrijven zijn gescheiden. Geen langdurige
 # schrijftransactie meer over een heel inventarisnummer. De optionele callback
 # voedt de zichtbare voortgang zonder de korte DB-transacties te verlengen.
 c=con();args=[inv];where=['d.inventory_id=?']
 if only_no is not None:where.append('d.deed_no=?');args.append(only_no)
 rows=c.execute('select d.deed_no,d.deed_uid,d.content_hash,d.source_text from deeds d where '+' and '.join(where)+' order by d.deed_no',tuple(args)).fetchall()
 selected=[];current_count=0;empty_count=0
 for r in rows:
  if not _deed_body(r['source_text'] or '').strip():empty_count+=1;continue
  status,_=_language_row_status(c,inv,r['deed_no'],r['deed_uid'],r['content_hash'])
  if skip_existing and only_no is None and status=='current':current_count+=1;continue
  reason='nieuw' if status=='missing' else ('bronhash gewijzigd' if status=='stale' else 'handmatig')
  selected.append((dict(r),reason))
 cfg=language_settings(c);c.close();done=0;total=len(selected)
 if progress:progress(0,total,None,'selectie gereed',current_count,empty_count)
 for r,reason in selected:
  _ilog('TAAL-SELECTIE',f"inv={inv} akte={deed_no_label(r['deed_no'])} uid={r['deed_uid']} reden={reason}")
  if progress:progress(done,total,r['deed_no'],'analyseren',current_count,empty_count)
  res=analyze_deed_language(r['source_text'],cfg)
  _store_deed_language_atomic(inv,r['deed_no'],res)
  done+=1
  if progress:progress(done,total,r['deed_no'],'opgeslagen',current_count,empty_count)
 return done

LANG_INV_JOB_PREFIX='__language_inventory__:'
def language_inventory_job(inv,skip_existing=True):
 key=LANG_INV_JOB_PREFIX+str(inv)
 started=time.time()
 try:
  def prog(cur,total,no,phase,current_count,empty_count):
   msg=f'inventaris {inv} · {cur}/{total}'
   if no is not None:msg+=f' · akte {deed_no_label(no)}'
   msg+=f' · {phase}'
   job_update(key,status='bezig',phase='taalanalyse',inventory=str(inv),current=cur,total=total,
              inventory_current=cur,inventory_total=total,inventory_done=0,inventory_count=1,
              skipped_current=current_count,skipped_empty=empty_count,message=msg)
  job_update(key,status='wachten',phase='voorbereiden',inventory=str(inv),current=0,total=0,percent=0,message=f'inventaris {inv} voorbereiden')
  done=analyze_language_inventory(inv,None,skip_existing,prog)
  with JOB_LOCK: snap=dict(JOBS.get(key,{}))
  total=int(snap.get('total') or done);current_count=int(snap.get('skipped_current') or 0);empty_count=int(snap.get('skipped_empty') or 0)
  elapsed=time.time()-started
  job_update(key,status='gereed',phase='gereed',inventory=str(inv),current=total,total=total,
             inventory_current=total,inventory_total=total,inventory_done=1,inventory_count=1,
             message=f'Gereed · {done} geanalyseerd · {current_count} actueel/overgeslagen · {empty_count} zonder tekst · {elapsed:.1f} sec')
 except Exception as e:
  _ilog('TAAL-FOUT',f'inv={inv} fout={e}')
  job_update(key,status='fout',phase='fout',inventory=str(inv),message=str(e))

def analyze_language_all(skip_existing=True):
 c=con();invs=[r[0] for r in c.execute("select distinct inventory_id from deeds where coalesce(inventory_id,'')<>'' order by inventory_id")];c.close()
 total=0
 for inv in invs:total+=analyze_language_inventory(inv,None,skip_existing)
 return total,len(invs)

LANG_JOB_KEY='__language_all__'
def language_all_job(force=False,workers=6,mode=None):
 key=LANG_JOB_KEY
 mode=(mode or ('all' if force else 'missing')).strip().lower()
 workers=max(1,min(int(workers or 6),12))
 try:
  c=con()
  invs=[r[0] for r in c.execute("select distinct inventory_id from deeds where coalesce(inventory_id,'')<>'' order by inventory_id")]
  if force:
   total=c.execute("select count(*) from deeds where length(trim(coalesce(source_text,'')))>0").fetchone()[0]
   # Volledige heranalyse: eerst eenmaal centraal de oude afgeleide taal/vertalingsdata wissen.
   c.execute('delete from deed_translation_versions');c.execute('delete from deed_translations')
   c.execute('delete from deed_language_segments');c.execute('delete from deed_language');c.commit()
  elif mode=='invalid':
   total=c.execute("""select count(*) from deeds d left join deed_language l
    on l.inventory_id=d.inventory_id and l.deed_uid=d.deed_uid
    where length(trim(coalesce(d.source_text,'')))>0 and (l.deed_no is null or coalesce(l.analysis_source_hash,'')<>coalesce(d.content_hash,'')
      or lower(trim(coalesce(l.main_language,''))) in ('','und') or coalesce(l.needs_review,1)<>0 or coalesce(l.method,'')='too-short-for-language-id')""").fetchone()[0]
  else:
   total=c.execute("""select count(*) from deeds d left join deed_language l
    on l.inventory_id=d.inventory_id and l.deed_uid=d.deed_uid
    where length(trim(coalesce(d.source_text,'')))>0 and (l.deed_no is null or coalesce(l.analysis_source_hash,'')<>coalesce(d.content_hash,''))""").fetchone()[0]
  already=c.execute("select count(*) from deed_language").fetchone()[0];c.close()
  started_at=time.time();state_lock=threading.RLock();state={'done':0,'inv_done':0,'counts':{},'active':{}}
  job_update(key,status='bezig',phase='taalanalyse-parallel',current=0,total=total,percent=0,workers=workers,active_workers=[],
             message=(f'Start heranalyse · {total} akten · {workers} parallelle workers' if force else (f'Start · {total} akten zonder geldige taalanalyse · {workers} parallelle workers' if mode=='invalid' else f'Start · {total} nog te analyseren · {already} al opgeslagen · {workers} parallelle workers')))
  def run_inv(slot,inv):
   c=con()
   if force:
    rows=c.execute("select deed_no,source_text from deeds where inventory_id=? and length(trim(coalesce(source_text,'')))>0 order by deed_no",(inv,)).fetchall()
   elif mode=='invalid':
    rows=c.execute("""select d.deed_no,d.source_text from deeds d left join deed_language l
     on l.inventory_id=d.inventory_id and l.deed_uid=d.deed_uid
     where d.inventory_id=? and length(trim(coalesce(d.source_text,'')))>0 and (l.deed_no is null or coalesce(l.analysis_source_hash,'')<>coalesce(d.content_hash,'')
       or lower(trim(coalesce(l.main_language,''))) in ('','und') or coalesce(l.needs_review,1)<>0 or coalesce(l.method,'')='too-short-for-language-id') order by d.deed_no""",(inv,)).fetchall()
   else:
    rows=c.execute("""select d.deed_no,d.source_text from deeds d left join deed_language l
     on l.inventory_id=d.inventory_id and l.deed_uid=d.deed_uid
     where d.inventory_id=? and length(trim(coalesce(d.source_text,'')))>0 and (l.deed_no is null or coalesce(l.analysis_source_hash,'')<>coalesce(d.content_hash,'')) order by d.deed_no""",(inv,)).fetchall()
   cfg=language_settings(c);inv_total=len(rows)
   for ix,r in enumerate(rows,1):
    with state_lock:
     state['active'][slot]={'worker':slot,'inventory':str(inv),'current':ix,'total':inv_total,'deed_no':r['deed_no']}
    res=analyze_deed_language(r['source_text'],cfg);_store_deed_language_reuse_connection(c,inv,r['deed_no'],res)
    with state_lock:
     state['done']+=1;lang=res.get('main_language') or 'und';state['counts'][lang]=state['counts'].get(lang,0)+1
     if res.get('mixed'):state['counts']['__mixed']=state['counts'].get('__mixed',0)+1
     if res.get('needs_review'):state['counts']['__review']=state['counts'].get('__review',0)+1
     active=list(state['active'].values());done=state['done'];counts=state['counts'].copy();inv_done=state['inv_done']
    elapsed=max(0.001,time.time()-started_at);rate=done/elapsed;remaining=max(0,total-done);eta=(remaining/rate if rate>0 else None)
    job_update(key,status='bezig',phase='taalanalyse-parallel',current=done,total=total,percent=round(100*done/max(total,1),1),
               inventory=str(inv),inventory_current=ix,inventory_total=inv_total,inventory_done=inv_done,inventory_count=len(invs),
               workers=workers,active_workers=active,counts=counts,elapsed_seconds=round(elapsed,1),
               rate_per_second=round(rate,3),rate_per_minute=round(rate*60,1),eta_seconds=(round(eta) if eta is not None else None),
               message=f'{workers} parallel · totaal {done}/{total} · {rate*60:.1f} akten/min')
   with state_lock:
    state['inv_done']+=1;state['active'].pop(slot,None);inv_done=state['inv_done'];active=list(state['active'].values())
   job_update(key,inventory_done=inv_done,inventory_count=len(invs),active_workers=active)
   c.close()
   return inv
  # Iedere worker pakt inventarisnummers uit de gedeelde wachtrij; binnen een inventaris blijft de aktevolgorde intact.
  from concurrent.futures import ThreadPoolExecutor,wait,FIRST_COMPLETED
  pending=list(invs);running={}
  with ThreadPoolExecutor(max_workers=workers,thread_name_prefix='Taal') as ex:
   slot_free=list(range(workers))
   while pending or running:
    while pending and slot_free:
     slot=slot_free.pop(0);inv=pending.pop(0);running[ex.submit(run_inv,slot,inv)]=slot
    if running:
     donef,_=wait(list(running),return_when=FIRST_COMPLETED)
     for f in donef:
      slot=running.pop(f);f.result();slot_free.append(slot);slot_free.sort()
  with state_lock:done=state['done'];counts=state['counts'].copy();inv_done=state['inv_done']
  job_update(key,status='gereed',phase='gereed',current=done,total=total,percent=100,inventory_done=inv_done,inventory_count=len(invs),
             workers=workers,active_workers=[],counts=counts,message=(f'Gereed · {done} akten opnieuw geanalyseerd met {workers} workers' if force else (f'Gereed · {done} akten zonder geldige taalanalyse verwerkt met {workers} workers' if mode=='invalid' else f'Gereed · {done} nieuwe akten geanalyseerd met {workers} workers')))
 except Exception as e:
  _ilog('TAAL-FOUT',f'parallelle taalanalyse fout={e}')
  job_update(key,status='fout',phase='fout',message=str(e))

# ================== v29.419 STEEKWOORDENANALYSE ==================
PATTERN_DIR=Path(__file__).parent/'patronen'
KEYWORD_PATTERN_FILES={
 'wrakken':'wrakarchieven.txt','schip':'schiparchieven.txt','plaats':'plaatsarchieven.txt',
 'maritiem':'maritiemarchieven.txt','contract':'contractarchieven.txt',
 'afmetingen':'afmetingenarchieven.txt','goederen':'goederenarchieven.txt',
 'schilderij':'schilderijarchieven.txt'}
SELECT_PATTERN_FILE='selectarchieven.txt'
# v29.419: niet alleen patroonbestanden maar ook wijzigingen in de analysecode maken resultaten verouderd.
KEYWORD_ENGINE_VERSION='v29.477-wildcard-star-ci'
KEYWORD_ENGINE_MODIFIED_AT='2026-10-13 11:40:00'

# v29.419: aparte voortgang voor de steekwoordenanalyse. Maximaal drie
# inventarisnummers worden tegelijk verwerkt; iedere worker gebruikt een eigen DB-verbinding.
KEYWORD_JOB_LOCK=threading.RLock()
KEYWORD_WRITE_LOCK=threading.Lock()
KEYWORD_JOB={'running':False,'status':'niet gestart','total':0,'done':0,'inventories_total':0,'inventories_done':0,'workers':3,'active':{},'errors':[],'n_to_y':0,'y_to_n':0,'ai_candidates':0}

def _keyword_job_snapshot():
 with KEYWORD_JOB_LOCK:
  z=dict(KEYWORD_JOB);z['active']=[dict(x) for x in KEYWORD_JOB.get('active',{}).values()];z['errors']=list(KEYWORD_JOB.get('errors',[]))
  return z

def _keyword_inventory_worker(inv, deed_nos, version):
 c=viewer_con();total=len(deed_nos);done=0
 try:
  with KEYWORD_JOB_LOCK:KEYWORD_JOB['active'][inv]={'inventory_id':inv,'current':0,'total':total,'percent':0,'message':f'0/{total} akten'}
  for no in deed_nos:
   dr=c.execute('select deed_uid from deeds where inventory_id=? and deed_no=?',(inv,no)).fetchone(); uid=(dr['deed_uid'] if dr else None)
   _ilog('STEEKWOORDEN-START',f'inv={inv} akte={deed_no_label(no)} uid={uid}')
   analyze_keywords_deed(c,inv,no,version)
   _ilog('STEEKWOORDEN-KLAAR',f'inv={inv} akte={deed_no_label(no)} uid={uid}')
   done+=1
   with KEYWORD_JOB_LOCK:
    KEYWORD_JOB['done']+=1;KEYWORD_JOB['active'][inv].update(current=done,percent=round(100*done/max(total,1),1),message=f'{done}/{total} akten')
  return inv,total,None
 except Exception as e:
  return inv,done,f"akte {deed_no_label(no)} na {done}/{total} opgeslagen akten: {e}"
 finally:c.close()

def _keyword_stale_selection(c, version, log_rows=False):
 """Snelle bulkselectie voor Nieuwe/verouderde steekwoordenanalyse (v29.583).

 Leest deeds en deed_keyword_analysis elk één keer. Daarna gebeurt de vergelijking
 in RAM. Ontbrekende analysis_source_hash maakt een bestaande analyse niet op
 zichzelf verouderd.
 """
 out=[]; counts={'nieuw':0,'verouderd':0,'actueel':0}
 deeds=c.execute("select inventory_id,deed_no,deed_uid,content_hash from deeds order by inventory_id,deed_no").fetchall()
 analyses=c.execute("select inventory_id,deed_no,deed_uid,analyse_versie,analysis_source_hash,analyse_datum from deed_keyword_analysis").fetchall()
 by_uid={}; by_legacy={}
 for a in analyses:
  invk=str(a['inventory_id'] or '').strip().lower()
  if a['deed_uid'] is not None:
   by_uid[(invk,str(a['deed_uid']))]=a
  else:
   by_legacy[(invk,deed_no_value(a['deed_no']))]=a
 current_version=str((version or {}).get('hash') or '')
 pm=str((version or {}).get('pattern_modified_at') or '').strip()
 for d in deeds:
  inv=str(d['inventory_id'] or ''); invk=inv.strip().lower(); uid=d['deed_uid']
  a=by_uid.get((invk,str(uid))) if uid is not None else None
  if a is None:a=by_legacy.get((invk,deed_no_value(d['deed_no'])))
  reason=''; stale=False
  if a is None:
   reason='geen analyse voor UID'; stale=True; counts['nieuw']+=1
  else:
   ah=str(a['analysis_source_hash'] or '').strip(); ch=str(d['content_hash'] or '').strip(); av=str(a['analyse_versie'] or '').strip()
   if ah and ch and ah!=ch:
    reason='bronhash gewijzigd'; stale=True; counts['verouderd']+=1
   elif current_version and av!=current_version:
    ad=str(a['analyse_datum'] or '').strip()
    if pm and (not ad or pm>ad):
     reason='patroonbestanden gewijzigd'; stale=True; counts['verouderd']+=1
    else:counts['actueel']+=1
   else:counts['actueel']+=1
  if stale:
   out.append(d)
   if log_rows:_ilog('STEEKWOORDEN-SELECTIE',f"inv={inv} akte={deed_no_label(d['deed_no'])} uid={uid} reden={reason}")
 return out,counts

def keyword_analysis_job(scope='stale',inv='',selected=None):
 try:
  c=con();v=keyword_pattern_version()
  if not v['files']:raise RuntimeError('Geen *archieven.txt patroonbestanden gevonden in de map patronen.')
  if scope=='stale':
   rows,counts=_keyword_stale_selection(c,v,log_rows=True)
   _ilog('STEEKWOORDEN-SELECTIE',f"nieuw={counts['nieuw']} verouderd={counts['verouderd']} actueel={counts['actueel']} geselecteerd={len(rows)}")
  elif scope=='inventory':rows=c.execute('select inventory_id,deed_no from deeds where lower(trim(coalesce(inventory_id,\'\')))=lower(trim(?)) order by deed_no',(inv,)).fetchall()
  elif scope=='selected':
   wanted=[]
   for x in (selected or []):
    try:wanted.append((str(x.get('inventory_id') or '').strip(),deed_no_value(x.get('deed_no'))))
    except:pass
   rows=[]
   for iv,no in wanted:
    if not iv:continue
    r=c.execute('select inventory_id,deed_no from deeds where lower(trim(coalesce(inventory_id,\'\')))=lower(trim(?)) and deed_no=?',(iv,no)).fetchone()
    if r:rows.append(r)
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
     KEYWORD_JOB['active'].pop(key,None)
     if err:KEYWORD_JOB['errors'].append(f'Inventaris {iv}: {err}')
     else:KEYWORD_JOB['inventories_done']+=1
  # v29.575: de oude eindtelling gebruikte een LOWER/TRIM/OR-join over de volledige
  # deed-, keyword- en AI-tabellen. Bij herstelruns konden alle workers al klaar zijn
  # (100%) terwijl deze slotquery minutenlang bleef draaien. Tel lineair in Python:
  # dezelfde semantiek, maar zonder cartesische/ongeindexeerde eindjoin.
  cc=viewer_con()
  try:
   ok_status={'ok','success','succes','successful','done','gereed'}
   ai_uid=set(); ai_legacy=set()
   for a in cc.execute("select inventory_id,deed_no,deed_uid,status from deed_ai_analysis"):
    if str(a['status'] or '').strip().lower() not in ok_status:continue
    invk=str(a['inventory_id'] or '').strip().lower()
    if a['deed_uid'] is not None:ai_uid.add((invk,str(a['deed_uid'])))
    else:ai_legacy.add((invk,deed_no_value(a['deed_no'])))
   ai_candidates=0
   for k in cc.execute("select inventory_id,deed_no,deed_uid,maritiem_analyse from deed_keyword_analysis where upper(trim(coalesce(maritiem_analyse,'')))='Y'"):
    invk=str(k['inventory_id'] or '').strip().lower()
    hit=((invk,str(k['deed_uid'])) in ai_uid) if k['deed_uid'] is not None else ((invk,deed_no_value(k['deed_no'])) in ai_legacy)
    if not hit:ai_candidates+=1
  finally:
   cc.close()
  with KEYWORD_JOB_LOCK:KEYWORD_JOB.update(running=False,status=('gereed met fouten' if KEYWORD_JOB['errors'] else 'gereed'),ai_candidates=int(ai_candidates or 0))
  _ilog('STEEKWOORDEN-KLAAR',f"eindstatus={KEYWORD_JOB['status']} akten={KEYWORD_JOB['done']}/{KEYWORD_JOB['total']} inventarissen={KEYWORD_JOB['inventories_done']}/{KEYWORD_JOB['inventories_total']} ai_kandidaten={ai_candidates}")
 except Exception as e:
  with KEYWORD_JOB_LOCK:KEYWORD_JOB.update(running=False,status='fout',errors=[str(e)])

def _keyword_pattern_path(filename):
 return PATTERN_DIR/filename

def _keyword_pattern_files():
 return [_keyword_pattern_path(x) for x in KEYWORD_PATTERN_FILES.values()]+[PATTERN_DIR/SELECT_PATTERN_FILE]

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

def _keyword_regex(kw,whole=False):
 """v29.477: * is een eenvoudige, hoofdletterongevoelige wildcard binnen een trefwoord.
 Bestaande #/#H/##-syntaxis wordt al door load_keyword_file afgehandeld en blijft ongewijzigd.
 Voorbeeld: sch*pper vindt schipper, schiepper, Schiepper en SCHIEPPER.
 De wildcard mag niet over witruimte heen lopen.
 """
 parts=str(kw or '').split('*')
 body=r'[^\s]*'.join(re.escape(x) for x in parts)
 if whole:body=r'(?<!\w)'+body+r'(?!\w)'
 return re.compile(body,re.I)

def _find_keyword_hits(text,items):
 found={}
 for kw,whole,nots in items:
  # Uitsluitingen behouden bewust hun bestaande letterlijke betekenis.
  if any(n and re.search(re.escape(n),text,re.I) for n in nots):continue
  pat=_keyword_regex(kw,whole)
  n=sum(1 for _ in pat.finditer(text))
  if n:found[kw]=n
 return found

def keyword_deed_texts(c,inv,no):
 """UID-veilige tekstbronnen voor cumulatieve steekwoordenanalyse.
 De actuele deed bepaalt eerst de permanente UID; afgeleide teksten worden daarna
 alleen via die UID opgehaald. Legacy deed_no-fallback geldt uitsluitend voor records zonder UID.
 """
 sources=[]
 d=c.execute('select deed_uid,source_text from deeds where inventory_id=? and deed_no=?',(inv,no)).fetchone()
 if not d:return sources
 uid=d['deed_uid']; body=_deed_body(d['source_text'] or '')
 if body.strip():sources.append(('origineel',body.strip()))
 link="inventory_id=? and ((deed_uid=? and ? is not null) or (deed_uid is null and deed_no=?))"
 args=(inv,uid,uid,no)
 whole=c.execute(f"""select translation_nl from deed_translations where {link}
  and segment_no=0 and length(trim(coalesce(translation_nl,'')))>0
  order by case when deed_uid is not null then 0 else 1 end, translated_at desc limit 1""",args).fetchone()
 if whole and str(whole['translation_nl'] or '').strip():
  sources.append(('vertaling',str(whole['translation_nl']).strip()))
 else:
  trs=[dict(x) for x in c.execute(f"""select segment_no,translation_nl from deed_translations where {link}
   and length(trim(coalesce(translation_nl,'')))>0 order by case when deed_uid is not null then 0 else 1 end,segment_no""",args)]
  translated='\n'.join(str(x.get('translation_nl') or '').strip() for x in trs if str(x.get('translation_nl') or '').strip())
  if translated.strip():sources.append(('vertaling',translated.strip()))
 ai=c.execute(f"""select modern_nederlands,status from deed_ai_analysis where {link}
  and length(trim(coalesce(modern_nederlands,'')))>0
  order by case when deed_uid is not null then 0 else 1 end, analyzed_at desc limit 1""",args).fetchone()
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
 version=version or keyword_pattern_version()
 deed_sql='select deed_uid,content_hash,source_files,start_file,source_text from deeds where inventory_id=? and deed_no=?'
 deed=c.execute(deed_sql,(inv,no)).fetchone()
 if deed is None:raise ValueError('Akte bestaat niet meer')
 sources=keyword_deed_texts(c,inv,no)
 cats={};vals={};source_hits={};original_patterns={}
 for cat,fn in KEYWORD_PATTERN_FILES.items():
  items=load_keyword_file(_keyword_pattern_path(fn));hits={};hit_sources={}
  # Cumulatief: origineel eerst. In vertaling/hertaling zoeken we alleen patronen
  # die voor deze categorie nog geen hit hadden.
  for source_name,text in sources:
   remaining=[item for item in items if item[0] not in hits]
   if not remaining:break
   newhits=_find_keyword_hits(text,remaining)
   for kw,n in newhits.items():
    hits[kw]=n;hit_sources[kw]=source_name
   if source_name=='origineel':
    for kw,whole,_ in remaining:
     if kw in newhits:original_patterns.setdefault(kw,set()).add(whole)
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
 patterns=[(kw,whole) for kw,variants in original_patterns.items() for whole in variants]
 geometry=prepare_keyword_word_geometry(c,inv,no,(word for hits in cats.values() for word in hits),deed,patterns)
 # Tekst en XML zijn al verwerkt. Bewaar resultaat en coördinaten atomair.
 for attempt in range(3):
  try:
   with KEYWORD_WRITE_LOCK,c:
    c.execute('BEGIN IMMEDIATE')
    current=c.execute(deed_sql,(inv,no)).fetchone()
    if current is None or tuple(current)!=tuple(deed):
     raise ValueError('Akte gewijzigd tijdens de analyse. Analyseer deze akte opnieuw.')
    oldrow=c.execute('select maritiem_analyse,analyse_versie from deed_keyword_analysis where inventory_id=? and deed_no=?',(inv,no)).fetchone()
    c.execute(sql,(inv,no,*[vals[x] for x in cols]))
    c.execute('update deed_keyword_analysis set deed_uid=?,analysis_source_hash=? where inventory_id=? and deed_no=?',(deed['deed_uid'],deed['content_hash'],inv,no))
    write_keyword_word_geometry(c,inv,no,geometry)
    oldmar=str(oldrow['maritiem_analyse'] or '').strip().upper() if oldrow else ''
    newmar=str(vals.get('maritiem_analyse') or '').strip().upper()
    changed=oldmar in ('Y','N') and newmar in ('Y','N') and oldmar!=newmar
    if changed:
     c.execute('insert into deed_keyword_analysis_changes(inventory_id,deed_no,old_maritiem,new_maritiem,old_version,new_version,analyse_bron) values(?,?,?,?,?,?,?)',(inv,no,oldmar,newmar,oldrow['analyse_versie'] or '',version['hash'],bron))
   break
  except sqlite3.OperationalError as error:
   code=getattr(error,'sqlite_errorcode',0)&255
   busy=code in (sqlite3.SQLITE_BUSY,sqlite3.SQLITE_LOCKED) or 'database is locked' in str(error).lower()
   if not busy or attempt==2:raise
   _ilog('STEEKWOORDEN-RETRY',f'inv={inv} akte={deed_no_label(no)} SQLite bezet, poging {attempt+2}/3')
   time.sleep(0.25*(2**attempt))
 if changed:
  direction='n_to_y' if newmar=='Y' else 'y_to_n'
  with KEYWORD_JOB_LOCK:KEYWORD_JOB[direction]=int(KEYWORD_JOB.get(direction) or 0)+1
 _ilog('STEEKWOORDEN-OPSLAAN',f"inv={inv} akte={deed_no_label(no)} uid={deed['deed_uid']} hash={str(deed['content_hash'] or '')[:12]} · {sum(len(_read_word_payload(row[-1])) for row in geometry)} woordpolygonen op {len(geometry)} scans")
 return vals

def analyze_keywords(scope='all',inv='',selected=None):
 c=con();v=keyword_pattern_version()
 try:
  if not v['files']:raise RuntimeError('Geen *archieven.txt patroonbestanden gevonden in de map patronen.')
  if scope=='stale':
   rows,_counts=_keyword_stale_selection(c,v,log_rows=True)
  elif scope=='inventory':rows=c.execute('select inventory_id,deed_no from deeds where lower(trim(coalesce(inventory_id,'')))=lower(trim(?)) order by deed_no',(inv,)).fetchall()
  elif scope=='selected':
   wanted=[]
   for x in (selected or []):
    try:wanted.append((str(x.get('inventory_id') or '').strip(),deed_no_value(x.get('deed_no'))))
    except:pass
   rows=[]
   for iv,no in wanted:
    if not iv:continue
    r=c.execute('select inventory_id,deed_no from deeds where lower(trim(coalesce(inventory_id,'')))=lower(trim(?)) and deed_no=?',(iv,no)).fetchone()
    if r:rows.append(r)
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
 v29.419: never assume source_files exists merely because deeds exists. Older/not-yet-imported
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
  print('[v29.419] global deed-id refresh overgeslagen; database='+str(dbname)+'; ontbrekende kolommen='+','.join(missing))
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

def _inv_read_clause(column='inventory_id'):
 # v29.419: robuuste inventarisvergelijking voor LEZEN (spaties/case).
 return f"lower(trim(coalesce({column},'')))=lower(trim(?))"

def cached_deeds(c,inventory_id):
 # v29.501: bulk laden. Oud: per akte 3 extra SELECTs (taal, steekwoorden,
 # deed_pages), waardoor de aktetabel bij honderden akten onnodig traag werd.
 _t0=time.monotonic()
 rows=c.execute("select * from deeds where "+_inv_read_clause('inventory_id')+" order by deed_no",(inventory_id,)).fetchall()
 actual_invs={str(r['inventory_id'] or inventory_id) for r in rows}
 # Een inventaris hoort hier normaal exact één opgeslagen schrijfwijze te hebben.
 # Gebruik dezelfde robuuste leesvergelijking voor de bulkqueries.
 langs={}
 try:
  for lr in c.execute("select * from deed_language where "+_inv_read_clause('inventory_id'),(inventory_id,)).fetchall():
   langs[deed_no_value(lr['deed_no'])]=dict(lr)
 except sqlite3.Error:pass
 kw_by_uid={};kw_by_no={}
 try:
  # Nieuwste eerst; setdefault bewaart dus de nieuwste analyse per sleutel.
  for ar in c.execute("select * from deed_keyword_analysis where "+_inv_read_clause('inventory_id')+" order by analyse_datum desc",(inventory_id,)).fetchall():
   ad=dict(ar);uid=ad.get('deed_uid');no=deed_no_value(ad.get('deed_no'))
   if uid is not None:kw_by_uid.setdefault(str(uid),ad)
   else:kw_by_no.setdefault(no,ad)
 except sqlite3.Error:pass
 pages_by_no={}
 try:
  for pr in c.execute("select deed_no,page_id from deed_pages where "+_inv_read_clause('inventory_id')+" order by deed_no,seq",(inventory_id,)).fetchall():
   pages_by_no.setdefault(deed_no_value(pr['deed_no']),[]).append(pr['page_id'])
 except sqlite3.Error:pass
 try:_kwver=keyword_pattern_version()['hash']
 except Exception:_kwver=''
 out=[]
 for r in rows:
  d=dict(r);no=deed_no_value(d.get('deed_no'))
  d['has_closing']=bool(d.get('has_closing'))
  _body=_deed_body(d.get('source_text') or '');d['text_chars']=len(_body);d['text_words']=len(re.findall(r"(?u)\b[^\W\d_][^\W_]*\b",_body))
  lr=langs.get(no)
  if lr:d.update({'language_'+k:lr[k] for k in ('main_language','main_score','mixed','needs_review','method','analyzed_at') if k in lr})
  uid=d.get('deed_uid');ar=kw_by_uid.get(str(uid)) if uid is not None else kw_by_no.get(no)
  if ar:
   for k,v in ar.items():
    if k not in ('inventory_id','deed_no'):d[k]=v
   d['analyse_status']='actueel' if (ar.get('analyse_versie') or '')==_kwver else 'verouderd'
  else:d['analyse_status']='niet_geanalyseerd'
  d['page_ids']=pages_by_no.get(no,[])
  out.append(d)
 _ilog('AKTELIST-TIMING',f'inventaris={inventory_id} akten={len(out)} bulk_total={time.monotonic()-_t0:.3f}s')
 return out


def _split_review_candidate(bb):
 """v29.424: lokale beginbewijsmatrix blijft de eerste, goedkope voorselectie."""
 if not bb or bb.get('candidate'):return False,''
 mat=bb.get('matrix') or []; vals={m.get('key'):m.get('value') for m in mat}
 score=int(bb.get('matrix_score',0) or 0)
 opening=bool(vals.get('pattern') or vals.get('pattern_words'))
 strong=str(vals.get('pattern') or '').strip().lower() in ('sterk','zeer sterk')
 structural=bool(vals.get('previous_closing') or vals.get('same_page_closing'))
 gap=bool(vals.get('same_page_gap') or vals.get('previous_white'))
 suspicious=opening and (score>=7 or (strong and structural and score>=4) or (strong and gap and score>=5))
 reason=f"score={score}; patroon={vals.get('pattern') or '-'}; afsluiter={structural}; witruimte={gap}"
 return suspicious,reason

def _split_region_text_profile(c,pid,rid):
 """v29.424: bepaal of een region echte lopende tekst is of alleen witruimte/HTR-ruis.
 Lege regels en regels met hooguit één woord tellen voor deze grenscontrole als witruimte.
 """
 rows=c.execute('select text from lines where page_id=? and region_id=? order by seq',(pid,rid)).fetchall()
 meaningful=0; words=0; nonempty=0
 for r in rows:
  txt=str(r['text'] or '').strip()
  if not txt:continue
  nonempty+=1
  ws=re.findall(r"(?u)\b[^\W\d_][^\W_]*\b",txt)
  if len(ws)<=1:continue
  meaningful+=1;words+=len(ws)
 return {'lines':len(rows),'nonempty':nonempty,'meaningful':meaningful,'words':words,
         'substantial':bool(meaningful>=3 or words>=12),
         'noise':bool(meaningful==0)}

def _split_has_closing_then_text(c,chunk,pos):
 """v29.424: dure AI alleen bij afsluiting -> (witruimte/ruis) -> nieuw substantieel tekstblok."""
 if pos<=0 or pos>=len(chunk):return False,''
 cur=chunk[pos]; cp=_split_region_text_profile(c,cur.get('pid'),cur.get('rid') or cur.get('region_id'))
 if not cp['substantial']:
  return False,f"kandidaattekst te klein ({cp['meaningful']} echte regels/{cp['words']} woorden)"
 # Loop terug over lege/éénwoord-regions. De eerste echte voorganger moet een afsluiter zijn.
 skipped=0
 for j in range(pos-1,-1,-1):
  rr=chunk[j]; prof=_split_region_text_profile(c,rr.get('pid'),rr.get('rid') or rr.get('region_id'))
  if prof['noise']:
   skipped+=1;continue
  if int(rr.get('closing_lines',0) or 0)>0:
   return True,f"afsluiting -> {skipped} witruimte/ruisblok(ken) -> substantiële tekst ({cp['meaningful']} regels/{cp['words']} woorden)"
  return False,'eerste inhoudelijke voorganger is geen afsluiting'
 return False,'geen voorafgaande afsluiting'

def _split_review_snippet(c,pid,rid,before=10,after=18):
 rows=[dict(x) for x in c.execute('select seq,region_id,text from lines where page_id=? order by seq',(pid,))]
 if not rows:return '',1
 idx=[i for i,x in enumerate(rows) if x.get('region_id')==rid]
 if not idx:return '',1
 a=max(0,idx[0]-before); b=min(len(rows),idx[-1]+after+1)
 out=[]
 for n,x in enumerate(rows[a:b],1):
  mark=' <KANDIDAAT>' if x.get('region_id')==rid and (a+n-1)==idx[0] else ''
  out.append(f"{n}: {(x.get('text') or '').strip()}{mark}")
 return '\n'.join(out),max(1,idx[0]-a+1)

def _deepseek_split_boundary(snippet,candidate_line,timeout_seconds=35):
 key=deepseek_key()
 if not key:raise RuntimeError('Geen DeepSeek API-sleutel beschikbaar')
 # Kosten eerst: gebruik flash voor deze kleine binaire classificatie. Alleen wanneer
 # flash technisch faalt, valt de bestaande ingestelde provider/modelkeuze terug.
 models=['deepseek-flash']
 fallback=deepseek_selected_model()
 if fallback not in models:models.append(fallback)
 prompt=("Bepaal uitsluitend of bij <KANDIDAAT> een NIEUWE zelfstandige notariële akte begint. "
  "Een nieuwe datum of formule alleen is onvoldoende als de tekst inhoudelijk doorloopt. "
  "Antwoord uitsluitend JSON met nieuwe_akte (boolean), zekerheid (0-100), beginregel (integer) en reden (max 20 woorden).\n"
  f"Kandidaatregel ongeveer {candidate_line}.\nTEKST:\n{snippet}")
 last=None
 for model in models:
  try:
   payload={'model':model,'messages':[{'role':'system','content':'Je controleert vroegmoderne notariële aktegrenzen conservatief. Geen samenvatting, geen entiteiten, alleen grensclassificatie.'},{'role':'user','content':prompt}], 'temperature':0.0,'max_tokens':220,'stream':False,'thinking':{'type':'disabled'},'response_format':{'type':'json_object'}}
   req=urllib.request.Request('https://api.deepseek.com/chat/completions',data=json.dumps(payload,ensure_ascii=False).encode('utf-8'),headers={'Content-Type':'application/json','Accept':'application/json','Authorization':'Bearer '+key},method='POST')
   with urllib.request.urlopen(req,timeout=timeout_seconds) as r:data=json.loads(r.read().decode('utf-8'))
   raw=_deepseek_content(data) or '{}'
   try:
    z=json.loads(raw)
   except json.JSONDecodeError:
    # v29.462: sommige modellen zetten ondanks response_format nog tekst voor/na JSON.
    # Pak conservatief het eerste volledige JSON-object in plaats van de hele controle te verliezen.
    dec=json.JSONDecoder(); start=raw.find('{')
    if start<0: raise
    z,_=dec.raw_decode(raw[start:])
   return {'nieuwe_akte':bool(z.get('nieuwe_akte')),'zekerheid':max(0,min(100,int(z.get('zekerheid') or 0))),'beginregel':int(z.get('beginregel') or candidate_line),'reden':str(z.get('reden') or '')[:240],'model':str(data.get('model') or model),'raw':z}
  except Exception as e:last=e
 raise RuntimeError(str(last) if last else 'DeepSeek grenscontrole mislukt')

def run_ai_split_review(c,inventory_id,deeds,progress=None):
 """v29.462: lange akten onafhankelijk controleren op afsluiting -> ruis/witruimte -> nieuw tekstblok.
 Een lokaal beginpatroon is hiervoor NIET vereist: juist een gemist begin moet zo bij DeepSeek terechtkomen.
 Reeds geaccepteerde aktegrenzen zitten aan het begin van een nieuwe deed (pos 0) en worden uitgesloten.
 """
 stats={'candidates':0,'cached':0,'checked':0,'confirmed':0,'uncertain':0,'errors':0}
 candidates=[]; seen=set()
 total_deeds=max(1,len(deeds))
 for deed_idx,d in enumerate(deeds,1):
  # v29.495: ook het zoeken naar AI-grenskandidaten zichtbaar maken. Dit kan bij
  # grote inventarissen merkbaar duren en stond voorheen ten onrechte als finaliseren.
  if progress and (deed_idx==1 or deed_idx%10==0 or deed_idx==len(deeds)):
   progress(deed_idx,total_deeds,'ai-grenskandidaten')
  chunk=d.get('_snapshot_chunk') or []
  # 1-4 fysieke pagina's: standaard goed. Vanaf 5 pagina's zoeken we naar een interne gemiste grens.
  try: deed_pages=int(d.get('page_count') or len(d.get('page_ids') or []))
  except Exception: deed_pages=len(d.get('page_ids') or [])
  if deed_pages < 5:continue
  for pos,rr in enumerate(chunk):
   # pos 0 is de reeds geaccepteerde start van deze akte en dus nooit een gemiste interne grens.
   if pos==0:continue
   structural_ok,structural_why=_split_has_closing_then_text(c,chunk,pos)
   if not structural_ok:continue
   pid=rr.get('pid');rid=rr.get('rid') or rr.get('region_id')
   if not pid or not rid:continue
   # v29.462: de structurele regel alleen bleek veel te breed (1412: 175 kandidaten).
   # DeepSeek krijgt alleen een kandidaat als de lokale beginmatrix daarnaast sterk genoeg is.
   # Een bekend beginpatroon is NIET verplicht: score >=7 met echte afsluiter/gap volstaat,
   # zodat onbekende beginformules nog steeds gevonden kunnen worden.
   bb=rr.get('begin') or {}
   matrix_ok,matrix_why=_split_review_candidate(bb)
   mat=bb.get('matrix') or []; vals={m.get('key'):m.get('value') for m in mat}
   mscore=int(bb.get('matrix_score',0) or 0)
   mstruct=bool(vals.get('previous_closing') or vals.get('same_page_closing'))
   mgap=bool(vals.get('same_page_gap') or vals.get('previous_white'))
   if not (matrix_ok or (mscore>=7 and (mstruct or mgap))):
    continue
   why=("AFSLUITING->RUIS/WITRUIMTE->NIEUW_TEKSTBLOK + STERKE_BEGINMATRIX; "+structural_why)
   if matrix_why: why += '; beginmatrix: '+matrix_why
   snippet,line_no=_split_review_snippet(c,pid,rid)
   if not snippet:continue
   fp=hashlib.sha256((str(inventory_id)+'|'+str(pid)+'|'+str(rid)+'|'+snippet).encode('utf-8')).hexdigest()
   if fp in seen:continue
   seen.add(fp)
   candidates.append((d,pid,rid,bb,why,snippet,line_no,fp))
   try:
    pp=c.execute('select scan,side,jpg from pages where id=?',(pid,)).fetchone()
    scan=(pp['scan'] if pp else '') or ''; side=(pp['side'] if pp else '') or ''; jpg=Path((pp['jpg'] if pp else '') or '').name
    where=f"scan/JPG {scan or '?'}"+(f" · {side}" if side else '')+(f" · {jpg}" if jpg else '')
   except Exception: where=f"page_id={pid}"
   _ilog('AI-KANDIDAAT',f"inventaris={inventory_id} akte={d.get('deed_no')} paginas={deed_pages} {where} regio={rid} reden={why}")
 stats['candidates']=len(candidates)
 # Verwijder oude kandidaten die na de huidige lokale herberekening niet meer verdacht zijn.
 # Huidige fingerprints blijven staan en behouden hun DeepSeek-cache.
 current_fps=[x[7] for x in candidates]
 if current_fps:
  ph=','.join('?' for _ in current_fps)
  c.execute(f'delete from deed_split_ai_review where inventory_id=? and fingerprint not in ({ph})',[inventory_id]+current_fps)
 else:
  c.execute('delete from deed_split_ai_review where inventory_id=?',(inventory_id,))
 c.commit()
 if not candidates:return stats
 if not deepseek_key():
  stats['errors']=len(candidates);return stats
 for i,(d,pid,rid,bb,why,snippet,line_no,fp) in enumerate(candidates,1):
  if progress:progress(i,len(candidates),'ai-grenscontrole')
  old=c.execute('select status,nieuwe_akte,zekerheid from deed_split_ai_review where inventory_id=? and fingerprint=?',(inventory_id,fp)).fetchone()
  if old and str(old['status'] or '')!='fout':
   stats['cached']+=1
   if int(old['nieuwe_akte'] or 0) and int(old['zekerheid'] or 0)>=90:stats['confirmed']+=1
   continue
  if old and str(old['status'] or '')=='fout':
   c.execute('delete from deed_split_ai_review where inventory_id=? and fingerprint=?',(inventory_id,fp));c.commit()
  try:
   z=_deepseek_split_boundary(snippet,line_no)
   certainty=int(z['zekerheid']); new=1 if z['nieuwe_akte'] else 0
   status='gemiste_grens' if new and certainty>=90 else ('onzeker' if certainty<80 else 'akkoord')
   c.execute("""insert into deed_split_ai_review(inventory_id,deed_no,page_id,region_id,matrix_score,local_reason,fingerprint,status,nieuwe_akte,zekerheid,beginregel,reden,provider,model,checked_at,raw_json) values(?,?,?,?,?,?,?,?,?,?,?,?,?,?,datetime('now'),?)""",(inventory_id,d['deed_no'],pid,rid,int(bb.get('matrix_score',0) or 0),why,fp,status,new,certainty,int(z['beginregel']),z['reden'],'DeepSeek',z['model'],json.dumps(z['raw'],ensure_ascii=False)))
   c.commit();stats['checked']+=1
   if status=='gemiste_grens':stats['confirmed']+=1
   elif status=='onzeker':stats['uncertain']+=1
  except Exception as e:
   stats['errors']+=1
   try:
    pp=c.execute('select scan,side,jpg from pages where id=?',(pid,)).fetchone()
    scan=(pp['scan'] if pp else '') or ''; side=(pp['side'] if pp else '') or ''; jpg=Path((pp['jpg'] if pp else '') or '').name
    where=f"scan/JPG {scan or '?'}"+(f" · {side}" if side else '')+(f" · {jpg}" if jpg else '')
   except Exception: where=f"interne page_id={pid}"
   _ilog('AI-SPLIT-FOUT',f"inventaris={inventory_id} akte={d.get('deed_no')} {where} [page_id={pid}] regio={rid} fout={type(e).__name__}: {str(e)[:300]}")
   c.execute("""insert or replace into deed_split_ai_review(inventory_id,deed_no,page_id,region_id,matrix_score,local_reason,fingerprint,status,nieuwe_akte,zekerheid,reden,provider,checked_at,raw_json) values(?,?,?,?,?,?,?,?,0,0,?,'DeepSeek',datetime('now'),?)""",(inventory_id,d['deed_no'],pid,rid,int(bb.get('matrix_score',0) or 0),why,fp,'fout',str(e)[:240],json.dumps({'error':str(e)},ensure_ascii=False)))
   c.commit()
 return stats

# v29.462: stabiele akte-identiteit. deed_no is alleen een zichtbaar volgnummer.
_IDENTITY_TABLES=('deed_keyword_analysis','deed_ai_analysis','deed_language','deed_language_segments','deed_translations','deed_manual_review','deed_multiple_acts_review','deed_ai_persons','deed_ai_ships','deed_ai_skippers','deed_ai_locations','deed_ai_goods','deed_ai_organizations','deed_ai_artworks','deed_ai_estate_items')

def _content_hash_text(src):
 body=_deed_body(src or '') if '_deed_body' in globals() else (src or '')
 norm=re.sub(r'\s+',' ',body).strip()
 return hashlib.sha256(norm.encode('utf-8')).hexdigest()

def _boundary_hash_values(start_page_id,end_page_id,source_files=''):
 raw=f"{start_page_id or ''}|{end_page_id or ''}|{str(source_files or '').strip()}"
 return hashlib.sha256(raw.encode('utf-8')).hexdigest()

def _analysis_hash_status(c,inventory_id,deed_no,table):
 """v29.462: valideer afgeleide analyse tegen actuele akte-inhoud."""
 try:
  d=c.execute('select deed_uid,content_hash from deeds where inventory_id=? and deed_no=?',(inventory_id,deed_no)).fetchone()
  if not d:return ('missing',None,None)
  a=c.execute(f'''select deed_uid,analysis_source_hash from {table} where lower(trim(inventory_id))=lower(trim(?)) and ((deed_uid is not null and CAST(deed_uid AS INTEGER)=CAST(? AS INTEGER)) or (deed_uid is null and deed_no=?)) limit 1''',(inventory_id,d['deed_uid'],deed_no)).fetchone()
  if not d or not a:return ('missing',None,None)
  ah=(a['analysis_source_hash'] or '').strip(); ch=(d['content_hash'] or '').strip()
  if ah and ch and ah!=ch:return ('stale',ah,ch)
  if ah and ch and ah==ch:return ('current',ah,ch)
  return ('legacy-unverified',ah or None,ch or None)
 except Exception:return ('unknown',None,None)

def _next_deed_uid(c,inventory_id):
 """v29.462: permanent integer deed_uid, oplopend PER inventaris."""
 inv=str(inventory_id)
 c.execute("CREATE TABLE IF NOT EXISTS deed_identity_sequence(inventory_id TEXT PRIMARY KEY,last_uid INTEGER NOT NULL DEFAULT 0)")
 mx=c.execute('select coalesce(max(deed_uid),0) from deeds where inventory_id=?',(inv,)).fetchone()[0] or 0
 row=c.execute('select last_uid from deed_identity_sequence where inventory_id=?',(inv,)).fetchone()
 last=max(int(mx),int(row[0] if row else 0))
 uid=last+1
 c.execute('insert into deed_identity_sequence(inventory_id,last_uid) values(?,?) on conflict(inventory_id) do update set last_uid=excluded.last_uid',(inv,uid))
 return uid

def _migrate_deed_uids_per_inventory(c):
 """Eenmalige v29.462 migratie: uid wordt lokaal per inventaris.

 Bestaande hele akten krijgen waar mogelijk uid == oorspronkelijk zichtbaar aktenummer.
 Reeds aanwezige decimale/splitakten krijgen daarna het eerstvolgende vrije uid.
 Alle afgeleide tabellen worden via het OUDE uid mee omgezet.
 """
 marker='deed_uid_scheme:v29.439-per-inventory'
 if c.execute('select value from project_meta where key=?',(marker,)).fetchone(): return
 # Oude globale unique-index moet weg: dezelfde uid mag in verschillende inventarissen bestaan.
 c.execute('drop index if exists idx_deeds_uid')
 c.execute('CREATE UNIQUE INDEX IF NOT EXISTS idx_deeds_inventory_uid ON deeds(inventory_id,deed_uid) WHERE deed_uid IS NOT NULL')
 invs=[str(r[0]) for r in c.execute('select distinct inventory_id from deeds order by inventory_id').fetchall()]
 for inv in invs:
  rows=c.execute('select id,deed_no,deed_uid from deeds where inventory_id=? order by deed_no',(inv,)).fetchall()
  if not rows: continue
  used=set(); mapping=[]
  # Eerst hele akten: uid gelijk aan aktenummer wanneer dat een positief geheel getal is.
  for r in rows:
   no=float(r['deed_no']); rounded=int(round(no))
   if abs(no-rounded)<1e-9 and rounded>0 and rounded not in used:
    mapping.append([int(r['id']),int(r['deed_uid']) if r['deed_uid'] is not None else None,rounded,no]); used.add(rounded)
  next_uid=max(used or {0})+1
  mapped_ids={x[0] for x in mapping}
  # Decimale/overige akten krijgen een nieuw nooit dubbel gebruikt lokaal uid.
  for r in rows:
   if int(r['id']) in mapped_ids: continue
   while next_uid in used: next_uid+=1
   mapping.append([int(r['id']),int(r['deed_uid']) if r['deed_uid'] is not None else None,next_uid,float(r['deed_no'])])
   used.add(next_uid); next_uid+=1
  # Tijdelijke negatieve waarden voorkomen unique-conflicten tijdens herschrijven.
  for rowid,olduid,newuid,no in mapping:
   c.execute('update deeds set deed_uid=? where id=?',(-1000000000-rowid,rowid))
  for rowid,olduid,newuid,no in mapping:
   c.execute('update deeds set deed_uid=? where id=?',(newuid,rowid))
   if olduid is not None:
    try:c.execute('update deed_pages set deed_uid=? where inventory_id=? and deed_uid=?',(newuid,inv,olduid))
    except sqlite3.Error:pass
    for t in _IDENTITY_TABLES:
     try:
      cols={x[1] for x in c.execute('pragma table_info('+t+')')}
      if 'deed_uid' in cols:c.execute(f'update {t} set deed_uid=? where inventory_id=? and deed_uid=?',(newuid,inv,olduid))
     except sqlite3.Error:pass
  last=max(used or {0})
  c.execute('insert into deed_identity_sequence(inventory_id,last_uid) values(?,?) on conflict(inventory_id) do update set last_uid=max(last_uid,excluded.last_uid)',(inv,last))
  _ilog('DEED-ID-MIGRATIE',f'inventaris={inv} akten={len(rows)} uid_bereik=1..{last} schema=per-inventaris')
 c.execute('insert into project_meta(key,value) values(?,?)',(marker,datetime.now().isoformat(timespec='seconds')))

def ensure_deed_identity_schema(c):
 """v29.462: stabiele deed_uid per inventaris + bronhashes."""
 if not c.execute("select 1 from sqlite_master where type='table' and name='deeds'").fetchone(): return
 dcols={r[1] for r in c.execute('pragma table_info(deeds)')}
 for col,decl in (('deed_uid','INTEGER'),('content_hash','TEXT'),('boundary_hash','TEXT')):
  if col not in dcols:
   try:c.execute(f'alter table deeds add column {col} {decl}')
   except sqlite3.OperationalError as e:
    if 'duplicate column' not in str(e).lower():raise
 # Oude sequence uit v29.437/438 had id=1. Omzetten naar per-inventaris tabel.
 seqcols={r[1] for r in c.execute("pragma table_info(deed_identity_sequence)")} if c.execute("select 1 from sqlite_master where type='table' and name='deed_identity_sequence'").fetchone() else set()
 if seqcols and 'inventory_id' not in seqcols:
  c.execute('drop table deed_identity_sequence')
 c.execute("CREATE TABLE IF NOT EXISTS deed_identity_sequence(inventory_id TEXT PRIMARY KEY,last_uid INTEGER NOT NULL DEFAULT 0)")
 # Alleen voor een project dat nog nooit uid kende: initieel uid=aktenummer voor gehele akten.
 rows0=c.execute('select id,inventory_id,deed_no,deed_uid from deeds order by inventory_id,deed_no').fetchall()
 for r in rows0:
  if r['deed_uid'] is None:
   no=float(r['deed_no']); n=int(round(no))
   if abs(no-n)<1e-9 and n>0:
    exists=c.execute('select 1 from deeds where inventory_id=? and deed_uid=?',(r['inventory_id'],n)).fetchone()
    if not exists:c.execute('update deeds set deed_uid=? where id=?',(n,r['id']))
 # Nog lege uid's (bijv. bestaande decimalen) lokaal achteraan zetten.
 for invrow in c.execute('select distinct inventory_id from deeds order by inventory_id').fetchall():
  inv=str(invrow[0]); mx=c.execute('select coalesce(max(deed_uid),0) from deeds where inventory_id=?',(inv,)).fetchone()[0] or 0
  for r in c.execute('select id from deeds where inventory_id=? and deed_uid is null order by deed_no',(inv,)).fetchall():
   mx+=1;c.execute('update deeds set deed_uid=? where id=?',(mx,r['id']))
 # Hashes invullen.
 rows=c.execute('select id,source_text,start_page_id,end_page_id,source_files,content_hash,boundary_hash from deeds').fetchall()
 for r in rows:
  ch=r['content_hash'] or _content_hash_text(r['source_text'] or '')
  bh=r['boundary_hash'] or _boundary_hash_values(r['start_page_id'],r['end_page_id'],r['source_files'] or '')
  c.execute('update deeds set content_hash=?,boundary_hash=? where id=?',(ch,bh,r['id']))
 # Structurele en afgeleide koppelingen.
 pc={r[1] for r in c.execute('pragma table_info(deed_pages)')}
 if pc and 'deed_uid' not in pc:
  try:c.execute('alter table deed_pages add column deed_uid INTEGER')
  except sqlite3.OperationalError as e:
   if 'duplicate column' not in str(e).lower():raise
 if pc:c.execute('update deed_pages set deed_uid=(select d.deed_uid from deeds d where d.inventory_id=deed_pages.inventory_id and d.deed_no=deed_pages.deed_no) where deed_uid is null')
 for t in _IDENTITY_TABLES:
  try: cols={r[1] for r in c.execute('pragma table_info('+t+')')}
  except sqlite3.Error: continue
  if not cols: continue
  if 'deed_uid' not in cols:
   try:c.execute(f'alter table {t} add column deed_uid INTEGER')
   except sqlite3.OperationalError as e:
    if 'duplicate column' not in str(e).lower():raise
  if t in ('deed_keyword_analysis','deed_ai_analysis','deed_language','deed_language_segments') and 'analysis_source_hash' not in cols:
   try:c.execute(f'alter table {t} add column analysis_source_hash TEXT')
   except sqlite3.OperationalError as e:
    if 'duplicate column' not in str(e).lower():raise
  c.execute(f'update {t} set deed_uid=(select d.deed_uid from deeds d where d.inventory_id={t}.inventory_id and d.deed_no={t}.deed_no) where deed_uid is null')
 _migrate_deed_uids_per_inventory(c)
 # v29.462: alle afgeleide tabellen krijgen UID automatisch bij iedere nieuwe/gewijzigde rij.
 # deed_no blijft alleen het zichtbare nummer en wordt niet meer als permanente identiteit gebruikt.
 for t in _IDENTITY_TABLES:
  try:
   cols={r[1] for r in c.execute('pragma table_info('+t+')')}
   if not cols or 'deed_uid' not in cols: continue
   trig='uidfill_'+re.sub(r'[^A-Za-z0-9_]+','_',t)
   c.execute(f"DROP TRIGGER IF EXISTS {trig}_ins")
   c.execute(f"""CREATE TRIGGER {trig}_ins AFTER INSERT ON {t}
    WHEN NEW.deed_uid IS NULL BEGIN
     UPDATE {t} SET deed_uid=(SELECT d.deed_uid FROM deeds d WHERE lower(trim(d.inventory_id))=lower(trim(NEW.inventory_id)) AND d.deed_no=NEW.deed_no LIMIT 1)
     WHERE rowid=NEW.rowid; END""")
   c.execute(f"DROP TRIGGER IF EXISTS {trig}_upd")
   c.execute(f"""CREATE TRIGGER {trig}_upd AFTER UPDATE OF deed_no,inventory_id ON {t}
    WHEN NEW.deed_uid IS NULL BEGIN
     UPDATE {t} SET deed_uid=(SELECT d.deed_uid FROM deeds d WHERE lower(trim(d.inventory_id))=lower(trim(NEW.inventory_id)) AND d.deed_no=NEW.deed_no LIMIT 1)
     WHERE rowid=NEW.rowid; END""")
   c.execute(f'CREATE INDEX IF NOT EXISTS idx_{t}_uid ON {t}(inventory_id,deed_uid)')
  except sqlite3.Error: pass

def _derived_number_tables(c):
 return [table for table in _IDENTITY_TABLES
         if {'inventory_id','deed_uid','deed_no'}<={r[1] for r in c.execute(f'pragma table_info({table})')}]

def _migrate_derived_number(c,tables,inv,uid,old_no,new_no):
 """Reserveer tijdens een hernummering een plaats per permanente UID."""
 if deed_no_label(old_no)==deed_no_label(new_no):return
 temp=-naamkoppeling_patch.DEED_NUMBER_OFFSET-int(uid)
 for table in tables:
  c.execute(f'update {table} set deed_no=? where inventory_id=? and deed_uid=? and deed_no=?',(temp,inv,uid,old_no))

def _park_orphan_derived_rows(c,table,inv,new_no):
 """Bewaar afgeleide rijen van verdwenen akten onder hun eigen UID."""
 c.execute(f"""update {table} as x set deed_no=?-x.deed_uid
  where x.inventory_id=? and x.deed_no=? and x.deed_uid>0
   and not exists(select 1 from deeds d where d.inventory_id=x.inventory_id and d.deed_uid=x.deed_uid)
   and not exists(select 1 from {table} p where p.inventory_id=x.inventory_id
                  and p.deed_uid=x.deed_uid and p.deed_no=?-x.deed_uid)""",
  (-naamkoppeling_patch.DEED_NUMBER_OFFSET,inv,new_no,-naamkoppeling_patch.DEED_NUMBER_OFFSET))

@contextmanager
def _derived_number_savepoint(c):
 c.execute('savepoint derived_number')
 try:
  yield
 except BaseException:
  c.execute('rollback to derived_number')
  raise
 finally:
  c.execute('release derived_number')

def _finish_migrate_derived_number(c,tables,inv,uid,new_no,*,repair=False):
 temp=-naamkoppeling_patch.DEED_NUMBER_OFFSET-int(uid)
 uid_match='(deed_uid=? OR deed_uid IS NULL)' if repair else 'deed_uid=?'
 restored=0
 for table in tables:
  if not c.execute(f'select 1 from {table} where inventory_id=? and {uid_match} and deed_no=? limit 1',(inv,uid,temp)).fetchone():
   continue
  try:
   with _derived_number_savepoint(c):
    _park_orphan_derived_rows(c,table,inv,new_no)
    restored+=c.execute(f'update {table} set deed_no=?,deed_uid=? where inventory_id=? and {uid_match} and deed_no=?',
                        (new_no,uid,inv,uid,temp)).rowcount
  except sqlite3.IntegrityError:
   if not repair:raise
   _ilog('DEED-ID-HERSTEL',f'{table} inventaris={inv} uid={uid}: bestaande rijen botsen; beide bewaard')
 return restored

def _repair_parked_deed_numbers(c):
 marker='repair_parked_deed_numbers:v29.691'
 if c.execute('select 1 from project_meta where key=?',(marker,)).fetchone():return
 offset=naamkoppeling_patch.DEED_NUMBER_OFFSET
 restored=0
 for table in _derived_number_tables(c):
  candidates=c.execute(f"""select distinct d.inventory_id,d.deed_uid,d.deed_no
   from {table} x join deeds d on d.inventory_id=x.inventory_id and d.deed_uid=-?-x.deed_no
   where x.deed_no < -? and d.deed_no>0
     and (x.deed_uid is null or CAST(x.deed_uid AS INTEGER)=CAST(d.deed_uid AS INTEGER))""",(offset,offset)).fetchall()
  for inv,uid,new_no in candidates:
   restored+=_finish_migrate_derived_number(c,(table,),inv,uid,new_no,repair=True)
 with c:
  c.execute('insert or ignore into project_meta(key,value) values(?,CURRENT_TIMESTAMP)',(marker,))
 if restored:_ilog('DEED-ID-HERSTEL',f'{restored} analysevermeldingen teruggezet op het actuele aktenummer')

def save_deeds(c,inventory_id,deeds,stage=None):
 with c:
  _save_deeds(c,inventory_id,deeds,stage)

def _save_deeds(c,inventory_id,deeds,stage=None):
 def _stage(name,msg=''):
  if stage: stage(name,msg)
 # v29.419 veiligheidsstop: een inventaris met bronpagina's mag nooit zijn bestaande
 # akten verliezen doordat een mislukte herkenningsrun nul akten retourneert.
 if not deeds:
  page_count=c.execute('select count(*) from pages where inventory_id=?',(inventory_id,)).fetchone()[0]
  old_count=c.execute('select count(*) from deeds where inventory_id=?',(inventory_id,)).fetchone()[0]
  if page_count:
   msg=f'VEILIGHEIDSSTOP: inventaris {inventory_id} heeft {page_count} pagina(s), maar berekening leverde 0 akten op; {old_count} bestaande akten blijven ongewijzigd'
   _stage('veiligheidsstop',msg)
   raise RuntimeError(msg)
 _stage('opslaan-start',f'{len(deeds)} akten')
 ensure_deed_identity_schema(c)
 oldrows=c.execute('select deed_no,deed_uid,content_hash,source_text,start_page_id,start_scan,start_side,start_file from deeds where inventory_id=? order by deed_no',(inventory_id,)).fetchall()
 byhash={}
 for r in oldrows:
  h=r['content_hash'] or _content_hash_text(r['source_text'] or '')
  byhash.setdefault(h,[]).append((r['deed_uid'],r['deed_no']))
 # v29.462 identiteit in twee stappen:
 # 1. exact dezelfde inhoud houdt uid, ongeacht zichtbaar aktenummer;
 # 2. bij een echte automatische split/merge mag alleen het EERSTE gewijzigde deel
 #    de oude uid erven. Dit herkennen we conservatief aan dezelfde tekststart.
 #    Een extra afgesplitst deel krijgt altijd een nieuwe uid.
 assigned=[];used=set(); pending=[]
 for d in deeds:
  ch=_content_hash_text(d.get('source_text',''))
  # v29.462: normaliseer uid altijd naar int. SQLite kan bij oudere/migratie-DB's
  # dezelfde waarde als tekst ('75') of integer (75) teruggeven. Zonder normalisatie
  # zag de lineage-pass die als twee verschillende waarden en kon één uid dubbel
  # worden toegewezen.
  candidates=[(int(x[0]),x[1]) for x in byhash.get(ch,[]) if x[0] is not None and int(x[0]) not in used]
  if len(candidates)==1:
   uid,oldno=candidates[0]; uid=int(uid); used.add(uid); kind='behouden'; lineage=False
   d['_deed_uid']=uid;d['_content_hash']=ch;d['_old_no']=oldno;d['_identity_kind']=kind
   assigned.append((d['deed_no'],uid,oldno,kind))
  else:
   d['_content_hash']=ch; pending.append(d)
 # Alleen oude uid's die niet exact elders zijn teruggevonden zijn kandidaten voor lineage.
 unmatched_old=[r for r in oldrows if r['deed_uid'] is not None and int(r['deed_uid']) not in used]
 def _id_tokens(txt):
  body=_deed_body(txt or '') if '_deed_body' in globals() else (txt or '')
  return re.findall(r'[0-9A-Za-zÀ-ÿ]+',body.lower())
 def _same_start_score(a,b):
  # Streng genoeg om een toevallige formule niet als identiteit te beschouwen:
  # maximaal eerste 80 tokens; minimaal 18 vergelijkbare tokens.
  ta=_id_tokens(a); tb=_id_tokens(b); n=min(len(ta),len(tb),80)
  if n<18:return 0.0
  eq=sum(1 for i in range(n) if ta[i]==tb[i])
  return eq/float(n)
 # Verwerk in zichtbare volgorde. Daardoor kan bij old -> child1 + child2 alleen child1 erven.
 for d in pending:
  best=None
  for r in unmatched_old:
   uid=int(r['deed_uid'])
   if uid in used:continue
   score=_same_start_score(r['source_text'] or '',d.get('source_text',''))
   if score>=0.82 and (best is None or score>best[0]):best=(score,r)
  if best is not None:
   score,r=best; uid=int(r['deed_uid']); oldno=r['deed_no']; used.add(uid); kind='gewijzigd-lineage'
   d['_deed_uid']=uid;d['_old_no']=oldno;d['_identity_kind']=kind
   assigned.append((d['deed_no'],uid,oldno,kind))
   _ilog('DEED-ID-LINEAGE',f'inventaris={inventory_id} uid={uid} oude_akte={deed_no_label(oldno)} nieuwe_akte={deed_no_label(d["deed_no"])} inhoud=GEWIJZIGD startoverlap={score:.0%}; uid behouden, analyses ongeldig')
  else:
   # v29.462: ook nieuw uitgegeven uid's direct reserveren. De DB-sequence hoort
   # al uniek te zijn, maar deze extra guard maakt de one-to-one-eis expliciet.
   uid=int(_next_deed_uid(c,inventory_id))
   while uid in used:
    uid=int(_next_deed_uid(c,inventory_id))
   used.add(uid); oldno=None; kind='nieuw/gewijzigd'
   d['_deed_uid']=uid;d['_old_no']=None;d['_identity_kind']=kind
   assigned.append((d['deed_no'],uid,None,kind))
 # v29.462 harde invariant: binnen één inventaris mag elke uid exact één keer
 # aan de nieuw berekende aktenstructuur zijn toegewezen. Stop vóór enige mutatie
 # als dit ooit opnieuw geschonden wordt.
 assigned_uids=[int(x[1]) for x in assigned]
 if len(assigned_uids)!=len(set(assigned_uids)):
  dup=sorted({u for u in assigned_uids if assigned_uids.count(u)>1})
  raise RuntimeError(f'DEED-ID VEILIGHEIDSSTOP inventaris {inventory_id}: uid dubbel toegewezen: {dup}')
 # Zet legacy afgeleide nummers eerst op conflictvrije tijdelijke nummers.
 number_tables=_derived_number_tables(c)
 for newno,uid,oldno,kind in assigned:
  if oldno is not None:_migrate_derived_number(c,number_tables,inventory_id,uid,oldno,newno)
 # v29.462 audit: bepaal exact wat met de oude identiteit is gebeurd.
 old_by_uid={int(r['deed_uid']):r for r in oldrows if r['deed_uid'] is not None}
 reused={int(uid) for _,uid,oldno,_ in assigned if oldno is not None}
 vanished=[r for uid,r in old_by_uid.items() if uid not in reused]
 same_no=sum(1 for newno,uid,oldno,kind in assigned if oldno is not None and kind=='behouden' and deed_no_label(oldno)==deed_no_label(newno))
 moved=[(uid,oldno,newno,kind) for newno,uid,oldno,kind in assigned if oldno is not None and deed_no_label(oldno)!=deed_no_label(newno)]
 fresh=[(uid,newno) for newno,uid,oldno,_ in assigned if oldno is None]
 # v29.462: audit niet alleen identiteiten maar ook de feitelijke aktegrenzen.
 # Een grensanker combineert fysieke startpagina met het begin van de brontekst; zo
 # onderscheiden we ook meerdere akten die op dezelfde fysieke pagina beginnen.
 def _boundary_anchor(page_id,txt):
  toks=_id_tokens(txt or '')[:24]
  return (int(page_id or 0),' '.join(toks))
 old_boundaries={}
 for r in oldrows:
  old_boundaries.setdefault(_boundary_anchor(r['start_page_id'],r['source_text']),[]).append(r)
 new_boundaries={}
 for d in deeds:
  new_boundaries.setdefault(_boundary_anchor(d.get('start_page_id'),d.get('source_text','')),[]).append(d)
 added_boundary_keys=set(new_boundaries)-set(old_boundaries)
 removed_boundary_keys=set(old_boundaries)-set(new_boundaries)
 for key in sorted(added_boundary_keys,key=lambda k:(k[0],k[1])):
  for d in new_boundaries[key]:
   preview=' '.join(_id_tokens(d.get('source_text',''))[:18])
   _ilog('AKTEGRENS-NIEUW',f'inventaris={inventory_id} nieuwe_akte={deed_no_label(d["deed_no"])} pagina_id={d.get("start_page_id")} scan={d.get("start_scan") or "-"} zijde={d.get("start_side") or "-"} tekst={preview[:180]}')
 for key in sorted(removed_boundary_keys,key=lambda k:(k[0],k[1])):
  for r in old_boundaries[key]:
   preview=' '.join(_id_tokens(r['source_text'] or '')[:18])
   _ilog('AKTEGRENS-VERWIJDERD',f'inventaris={inventory_id} oude_akte={deed_no_label(r["deed_no"])} uid={r["deed_uid"]} pagina_id={r["start_page_id"]} scan={r["start_scan"] or "-"} zijde={r["start_side"] or "-"} tekst={preview[:180]}')
 # Een uid die via lineage behouden blijft heeft WEL andere inhoud. De oude analyse mag
 # dus nooit als actueel worden getoond; leg zo nodig eerst de oude bronhash vast.
 changed_lineage={int(uid) for _,uid,oldno,kind in assigned if oldno is not None and kind=='gewijzigd-lineage'}
 for olduid in changed_lineage:
  r=old_by_uid.get(olduid)
  if not r:continue
  oldhash=(r['content_hash'] or _content_hash_text(r['source_text'] or ''))
  for t in ('deed_keyword_analysis','deed_ai_analysis'):
   try:c.execute(f'update {t} set analysis_source_hash=? where inventory_id=? and deed_uid=? and coalesce(analysis_source_hash,\'\')=\'\'',(oldhash,inventory_id,olduid))
   except sqlite3.Error:pass
 # Oude afgeleide analyses van een niet-hergebruikte uid zijn vanaf nu aantoonbaar verouderd.
 # Ook legacy analyses zonder hash krijgen hier de OUDE content-hash, zodat ze niet bij de nieuwe akte kunnen doorglippen.
 for r in vanished:
  olduid=int(r['deed_uid']); oldhash=(r['content_hash'] or _content_hash_text(r['source_text'] or ''))
  for t in ('deed_keyword_analysis','deed_ai_analysis'):
   try:
    c.execute(f'update {t} set analysis_source_hash=? where inventory_id=? and deed_uid=? and coalesce(analysis_source_hash,\'\')=\'\'',(oldhash,inventory_id,olduid))
   except sqlite3.Error:pass
 for uid,oldno,newno,kind in moved:
  if kind=='behouden': _ilog('DEED-ID-MOVE',f'inventaris={inventory_id} uid={uid} oude_akte={deed_no_label(oldno)} nieuwe_akte={deed_no_label(newno)} content_hash=GELIJK analyses behouden')
  else: _ilog('DEED-ID-MOVE',f'inventaris={inventory_id} uid={uid} oude_akte={deed_no_label(oldno)} nieuwe_akte={deed_no_label(newno)} content_hash=GEWIJZIGD analyses ongeldig')
 _ilog('DEED-ID-SAMENVATTING',f'inventaris={inventory_id} totaal_nieuw={len(deeds)} ongewijzigd_zelfde_nummer={same_no} ongewijzigd_hernummerd={sum(1 for _,_,_,kind in moved if kind=="behouden")} nieuw={len(fresh)} inhoud_gewijzigd={len(changed_lineage)} nieuw_of_gewijzigd={len(fresh)+len(changed_lineage)} grenzen_nieuw={sum(len(new_boundaries[k]) for k in added_boundary_keys)} grenzen_verwijderd={sum(len(old_boundaries[k]) for k in removed_boundary_keys)} oude_identiteiten_vervallen={len(vanished)}')
 c.execute('delete from deed_pages where inventory_id=?',(inventory_id,))
 c.execute('delete from deeds where inventory_id=?',(inventory_id,))
 _stage('oude-akten-verwijderd')
 sql='insert into deeds(inventory_id,deed_no,deed_uid,content_hash,boundary_hash,start_page_id,end_page_id,start_scan,start_side,end_scan,end_side,start_file,work_date,date_status,date_basis,line_count,page_count,closing_lines,has_closing,repertoire,first_text,source_text,search_text,source_files) values(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)'
 for d in deeds:
  bh=_boundary_hash_values(d['start_page_id'],d['end_page_id'],d.get('source_files',''))
  c.execute(sql,(inventory_id,d['deed_no'],d['_deed_uid'],d['_content_hash'],bh,d['start_page_id'],d['end_page_id'],d['start_scan'],d['start_side'],d['end_scan'],d['end_side'],d['start_file'],d.get('work_date'),d.get('date_status'),d.get('date_basis'),d['line_count'],d['page_count'],d['closing_lines'],1 if d['has_closing'] else 0,1 if d.get('repertoire') else 0,d.get('first_text',''),d.get('source_text',''),d.get('search_text',''),d.get('source_files','')))
  for seq,pid in enumerate(d.get('page_ids',[]),1):
   c.execute('insert into deed_pages(inventory_id,deed_no,page_id,seq,deed_uid) values(?,?,?,?,?)',(inventory_id,d['deed_no'],pid,seq,d['_deed_uid']))
 # Alle actuele UID's bestaan voordat vrijgekomen nummers aan nieuwe akten worden toegekend.
 for newno,uid,oldno,kind in assigned:
  if oldno is not None and deed_no_label(oldno)!=deed_no_label(newno):
   _finish_migrate_derived_number(c,number_tables,inventory_id,uid,newno)
 for newno,uid,oldno,kind in assigned:
  if oldno is not None and deed_no_label(oldno)!=deed_no_label(newno):_ilog('DEED-ID',f'inventaris={inventory_id} uid={uid} akte {deed_no_label(oldno)} -> {deed_no_label(newno)} '+('analyses behouden' if kind=='behouden' else 'inhoud gewijzigd; analyses opnieuw nodig'))
  elif oldno is None:_ilog('DEED-ID',f'inventaris={inventory_id} uid={uid} akte {deed_no_label(newno)} nieuw/inhoud gewijzigd; nieuwe analyses nodig')
 _stage('akten-ingevoegd',f'{len(deeds)} akten')
 c.execute("insert into deed_cache(inventory_id,built_at,dirty,deed_count) values(?,datetime('now'),0,?) on conflict(inventory_id) do update set built_at=datetime('now'),dirty=0,deed_count=excluded.deed_count",(inventory_id,len(deeds)))
 c.execute("insert into project_meta(key,value) values(?,?) on conflict(key) do update set value=excluded.value",('deed_engine:'+str(inventory_id),DEED_ENGINE_VERSION))
 _stage('global-id-start')
 refresh_global_deed_ids(c,inventory_id)
 _stage('global-id-gereed')
 _stage('commit-start')
 c.commit()
 _stage('commit-gereed')

DEED_ENGINE_VERSION='v29.497-page-payload-image-meta'
DEED_ENGINE_COMPAT_PREVIOUS='v29.497-page-payload-image-meta'  # v29.462 wijzigt alleen UID-koppelingen, niet de aktegrenzen

def deed_cache_status(c,inventory_id):
 r=c.execute('select * from deed_cache where inventory_id=?',(inventory_id,)).fetchone()
 out=dict(r) if r else {'inventory_id':inventory_id,'dirty':1,'deed_count':0,'built_at':None}
 key='deed_engine:'+str(inventory_id)
 vr=c.execute('select value from project_meta where key=?',(key,)).fetchone()
 if not vr or vr['value'] not in (DEED_ENGINE_VERSION,DEED_ENGINE_COMPAT_PREVIOUS): out['dirty']=1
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
 print(f'[{_clock()}][v{APP_VERSION}][{section}] {message}', flush=True)

def _pmsg(progress,cur,total,phase,message):
 if progress: progress(cur,total,phase,f'[{_clock()}] {message}')

def _record_dashboard_run(c, step):
 c.execute("""insert into project_meta(key,value) values(?,CURRENT_TIMESTAMP)
  on conflict(key) do update set value=excluded.value""",('dashboard_run:'+step,))

def _dashboard_run_dates(c, tables):
 def latest(table,column,where='1'):
  if table not in tables or column not in {r[1] for r in c.execute(f'pragma table_info({table})')}:
   return None
  return c.execute(f'select max(datetime({column})) from {table} where {where}').fetchone()[0]

 built_at=latest('deed_cache','built_at')
 dates={
  'recognition':built_at,
  'closing':built_at,
  'language':latest('deed_language','analyzed_at'),
  'translation':latest('deed_translations','translated_at',"lower(trim(coalesce(status,'')))='ok'"),
  'translation_boundaries':latest('deed_translation_boundaries','applied_at',"status='applied'"),
  'keywords':latest('deed_keyword_analysis','analyse_datum'),
  'wreck_review':latest('deed_manual_review','scheepswrak_beoordeeld_at',"trim(coalesce(scheepswrak_beoordeling,''))<>''"),
 }
 steps=('sources','year','month','day','ships','types','translation_boundaries')
 recorded={}
 if 'project_meta' in tables:
  recorded=dict(c.execute("select substr(key,15),datetime(value) from project_meta where key glob 'dashboard_run:*'"))
 for step in steps:
  dates[step]=max(filter(None,(dates.get(step),recorded.get(step))),default=None)
 return dates

def _dashboard_name_patch(c,tables,db_path):
 status='not_run';finished_at=None;mentions=names=0
 if 'person_name_patch_state' in tables:
  columns={row[1] for row in c.execute('pragma table_info(person_name_patch_state)')}
  if {'id','source_revision','result_revision','finished_at'}<=columns:
   saved=c.execute("""select source_revision,result_revision,datetime(finished_at)
       from person_name_patch_state where id=1""").fetchone()
   if saved is not None and saved[2]:
    finished_at=saved[2]
    status='current' if saved[0]==saved[1] else 'stale'
    if 'person_name_results' in tables:
     mentions=c.execute('select count(*) from person_name_results').fetchone()[0]
    if 'person_name_roles' in tables:
     names=c.execute('select count(*) from person_name_roles').fetchone()[0]
 run=naamkoppeling_patch.get_progress(Path(db_path).resolve())
 if run['state'] in ('running','failed'):
  status=run['state']
 return {'status':status,'finished_at':finished_at,'mentions':mentions,'names':names,
         'step':run.get('step',0),'steps':run.get('steps',0)}

def _dashboard_deed_filters(c,tables,columns):
 def linked(table,alias,condition='1',by_uid=True):
  if table not in tables:return '0'
  table_columns={r[1] for r in c.execute(f'pragma table_info({table})')}
  key=f'{alias}.deed_no=d.deed_no'
  if by_uid and 'deed_uid' in table_columns and 'deed_uid' in columns:
   key=f'({alias}.deed_uid=d.deed_uid or ({alias}.deed_uid is null and {key}))'
  return f'exists(select 1 from {table} {alias} where {alias}.inventory_id=d.inventory_id and {key} and {condition})'
 text_present="length(trim(coalesce(d.source_text,'')))>0"
 language=linked('deed_language','l',"""coalesce(l.analysis_source_hash,'')=coalesce(d.content_hash,'')
   and lower(trim(coalesce(l.main_language,''))) not in ('','und') and coalesce(l.needs_review,1)=0
   and coalesce(l.method,'')<>'too-short-for-language-id'""")
 foreign=linked('deed_language','l',"""lower(trim(coalesce(l.main_language,'')))
   not in ('','und','nl','nld','dut','dutch','nederlands') and coalesce(l.needs_review,1)=0""")
 translated=linked('deed_translations','tr',"lower(trim(coalesce(tr.status,'')))='ok'",by_uid=False)
 keyword=linked('deed_keyword_analysis','k')
 maritime=linked('deed_keyword_analysis','k',"upper(trim(coalesce(k.maritiem_analyse,'')))='Y'")
 ai_ok="lower(trim(coalesce(a.status,''))) in ("+','.join("'"+status+"'" for status in _AI_SUCCESS_STATUSES)+')'
 deepseek=linked('deed_ai_analysis','a',ai_ok+" and lower(trim(coalesce(a.provider,''))) like '%deepseek%'")
 wreck=linked('deed_manual_review','m',"trim(coalesce(m.scheepswrak_beoordeling,''))<>''",by_uid=False)
 wreck_yes=linked('deed_manual_review','m',"upper(trim(coalesce(m.scheepswrak_beoordeling,'')))='Y'",by_uid=False)
 dates={}
 for component in ('year','month','day'):
  fields=[f'd.{prefix}_{component}' for prefix in ('source','text') if f'{prefix}_{component}' in columns]
  dates[component]='coalesce('+','.join(fields)+')' if len(fields)==2 else next(iter(fields),'NULL')
 boundary="exists(select 1 from deed_translation_boundaries b where b.inventory_id=d.inventory_id and b.base_deed_no=d.deed_no and b.status='candidate')" if 'deed_translation_boundaries' in tables else '0'
 names=linked('deed_ai_persons','p',"trim(coalesce(p.naam,''))<>'' or trim(coalesce(p.moderne_naam,''))<>''")
 skippers=linked('deed_ai_skippers','s',"trim(coalesce(s.naam,''))<>'' or trim(coalesce(s.moderne_naam,''))<>''")
 filters={
  'recognition':'0',
  'closing':'coalesce(d.has_closing,0)=0',
  **{component:expr+' is null' for component,expr in dates.items()},
  'language':f'{text_present} and not ({language})',
  'translation':f'{foreign} and not ({translated})',
  'translation_boundaries':boundary,
  'keywords':f'not ({keyword})',
  'deepseek':f'{maritime} and not ({deepseek})',
  'ships':"coalesce(d.scheepscategorie,'') not in ('A','B','C','D')" if 'scheepscategorie' in columns else '1',
  'types':"trim(coalesce(d.akte_type_genormaliseerd,''))=''" if 'akte_type_genormaliseerd' in columns else '1',
  'names':f'({names}) or ({skippers})',
  'wreck_review':f'not ({wreck})',
 }
 return filters,dates,foreign,maritime,wreck_yes


def _project_import_sources(source_root=None):
 """De opgeslagen broninstellingen zijn leidend, ook bij import per inventaris."""
 meta=json.loads(PROJECT_INFO.read_text(encoding='utf-8')) if PROJECT_INFO.is_file() else {}
 root=Path(source_root or meta.get('source_root') or NOTARY_SOURCE)
 root,auto_jpg,auto_xml=source_dirs(root)
 # Oudere sessies konden per ongeluk de JPG-map als hoofdmap opslaan.
 if auto_xml is None and root.name.casefold() in ('jpg','page','xml'):
  root,auto_jpg,auto_xml=source_dirs(root.parent)
 xmldir=Path(meta.get('xml_root') or auto_xml or root/'page')
 jpg_setting=meta.get('jpg_root',str(auto_jpg or root/'jpg'))
 jpgdir=Path(jpg_setting) if jpg_setting else None
 mode=str(meta.get('jpg_source_mode') or 'iiif').lower()
 return root,jpgdir,xmldir,mode

def _validate_import_sources(jpgdir,xmldir,mode):
 if not xmldir.is_dir():
  raise RuntimeError(f'PAGE/XML-map niet gevonden: {xmldir}. Controleer Bronnen.')
 if mode=='local' and (jpgdir is None or not jpgdir.is_dir()):
  raise RuntimeError(f'Lokale JPG-map niet gevonden: {jpgdir or "niet ingesteld"}. Controleer Bronnen.')

def _image_name_for_xml(xp,image_name,inventory):
 # Na hernoemen kan imageFilename in PAGE nog 1586A bevatten terwijl het
 # bestand bij 1586 hoort. Gebruik dan de inventaris/scan uit de XML-bestandsnaam.
 name=PureWindowsPath(image_name).name
 stem=re.sub(r'(?i)([_-](page|xml))$','',xp.stem)
 if name and inventory_from_filename(name).casefold()==inventory.casefold():
  return name
 return stem+'.jpg'

def import_notary_source(progress=None, source_root=None):
 """Wis alle afgeleide projectdata en laad de volledige notaris rechtstreeks uit jpg/page.
 PNG-bestanden in page worden bewust genegeerd. Inventarisnummer komt uit de bestandsnaam.
 """
 source_root,jpgdir,xmldir,jpg_mode=_project_import_sources(source_root)
 _validate_import_sources(jpgdir,xmldir,jpg_mode)
 # v29.419: de directoryscan kan bij grote notarissen minuten duren. Maak die fase zichtbaar.
 xmls=[]
 for _n,x in enumerate(xmldir.iterdir(),1):
  if x.is_file() and x.suffix.lower()=='.xml': xmls.append(x)
  if progress and _n%250==0: _pmsg(progress,_n,0,'bronmap scannen',f'{_n} bestanden bekeken · {len(xmls)} XML gevonden')
 xmls.sort(key=lambda x:x.name.lower())
 if not xmls:raise RuntimeError(f'Geen PAGE XML gevonden in {xmldir}')
 _pmsg(progress,0,len(xmls),'JPG-index maken',f'{len(xmls)} XML gevonden · JPG-bestanden indexeren')
 jpgs={}
 if jpgdir is not None and jpgdir.is_dir():
  for _n,x in enumerate(jpgdir.iterdir(),1):
   if x.is_file() and x.suffix.lower() in ('.jpg','.jpeg'): jpgs[x.stem.lower()]=x
   if progress and _n%500==0: _pmsg(progress,0,len(xmls),'JPG-index maken',f'{len(xmls)} XML · {_n} JPG-bestanden bekeken')
 elif jpg_mode=='iiif':
  _pmsg(progress,0,len(xmls),'JPG-index maken',f'{len(xmls)} XML · Amsterdam IIIF: lokale JPG-index niet nodig')
 _pmsg(progress,0,len(xmls),'inventarisnummers bepalen',f'{len(xmls)} XML gevonden · inventarisnummers bepalen')
 # v29.419: maak vóór de import al echte voortgang per inventaris zichtbaar.
 # De eerste 10% van ieder inventaris staat voor het inlezen van de bronbestanden;
 # daarna neemt rebuild_job het over van 10% t/m 100%.
 inv_xml_totals={}
 for _xp in xmls:
  _inv=inventory_from_filename(_xp.name)
  if _inv: inv_xml_totals[_inv]=inv_xml_totals.get(_inv,0)+1
 inv_xml_done={k:0 for k in inv_xml_totals}
 for _inv,_n in inv_xml_totals.items():
  job_update(_inv,status='wachten',phase='bronbestanden',current=0,total=_n,percent=0,message=f'0/{_n} XML ingelezen')
 # v29.419: maak ook de stille fase tussen schema-check en de inventarisqueue zichtbaar.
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
 cleanup_tables=('deed_pages','deeds','deed_cache','page_analysis_cache','deed_manual_boundaries','corrections','lines','pages','project_meta')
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
   # v29.419: defensief voor half aangemaakte databases uit oudere tests.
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
   inv=inventory_from_filename(xp.name)
   if not inv:continue
   image_name=_image_name_for_xml(xp,pg.get('imageFilename') or '',inv)
   jp=jpgs.get(xp.stem.lower()) or jpgs.get(Path(image_name).stem.lower())
   if jp is None: missing.append(xp.name)
   jpgval=str(jp) if jp else image_name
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
     bl=ln.find('p:Baseline',ns);coords=(lc.get('points','') if lc is not None else '');baseline=(bl.get('points','') if bl is not None else '');per[side].append((seq[side],rid,ln.get('id',''),box[0],box[1],box[2],box[3],-1,txt,coords,baseline))
   for side in sides:
    rows=per[side]
    q=c.execute('insert into pages(scan,side,jpg,xml,textlines,inventory_id) values(?,?,?,?,?,?)',
      (sk(scan),side,jpgval,str(xp),len(rows),inv));pid=q.lastrowid;page_count+=1
    for row in rows:
     c.execute('insert into lines(page_id,seq,region_id,line_id,x1,y1,x2,y2,gap,text,coords,baseline) values(?,?,?,?,?,?,?,?,?,?,?,?)',(pid,*row));line_count+=1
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
 if page_count:_record_dashboard_run(c,'sources')
 c.commit();c.close()
 info=write_project_status('actief');info.update({'source_root':str(source_root),'inventories':len(invs),'inventory_ids':sorted(invs),'xml_files':total,'physical_pages':page_count,'lines':line_count,'missing_jpg':len(missing),'missing_jpg_examples':missing[:10]})
 PROJECT_INFO.write_text(json.dumps(info,ensure_ascii=False,indent=2),encoding='utf-8')
 return info



def _inv_sort(z):
 m=re.match(r'\d+',str(z));return (int(m.group()) if m else 10**12,str(z))

def _resume_audit_snapshot():
 with RESUME_AUDIT_LOCK:return json.loads(json.dumps(RESUME_AUDIT,ensure_ascii=False))

def _resume_audit_worker(source_root):
 """v29.419 live audit: DB inventory list appears immediately; source counts grow visibly."""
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
 """Koppel de bronpaden vanuit een nieuwe hoofdmap."""
 info=preview_source_folder(source_root)
 mode,scan_db=_image_source_settings()
 root=Path(info['source_root'])
 _,jpgdir,xmldir=source_dirs(root)
 status=update_project_paths(NOTARY_NAME,str(root),str(jpgdir or ''),str(xmldir),scan_db,mode)
 return {**info,**status}

def _quote_sql_identifier(name):
 return '"'+name.replace('"','""')+'"'

def _inventory_project_tables(c):
 tables={}
 for (name,) in c.execute("select name from sqlite_master where type='table' and name not like 'sqlite_%'"):
  table=_quote_sql_identifier(name)
  columns={row[1].casefold():row[1] for row in c.execute(f'pragma table_info({table})')}
  tables[name]=columns
 return tables

def _delete_inventory_rows(c,inv):
 tables=_inventory_project_tables(c)
 removed={}
 def count(table,cursor):
  if cursor.rowcount:
   removed[table]=removed.get(table,0)+cursor.rowcount

 # Fotolabels zijn gekoppeld aan de bestandsnaam. Bescherm gedeelde verwijzingen.
 if 'pages' in tables:
  photo_names=set();other_names=set()
  for row in c.execute("select distinct inventory_id,jpg from pages where coalesce(jpg,'')<>''"):
   key=PureWindowsPath(row['jpg']).name.casefold()
   (photo_names if str(row['inventory_id'] or '').strip().casefold()==inv.casefold() else other_names).add(key)
  for tag_table in ('page_tags','jpg_tags'):
   if tag_table not in tables:continue
   for (jpg,) in c.execute(f'select distinct jpg from {tag_table}').fetchall():
    name=PureWindowsPath(jpg or '').name
    if name.casefold() not in other_names and (name.casefold() in photo_names or
       inventory_from_filename(name).casefold()==inv.casefold()):
     count(tag_table,c.execute(f'delete from {tag_table} where jpg=?',(jpg,)))
  for name,columns in tables.items():
   if 'page_id' not in columns or name=='pages':continue
   table=_quote_sql_identifier(name);field=_quote_sql_identifier(columns['page_id'])
   legacy_only=" and coalesce(trim(inventory_id),'')=''" if 'inventory_id' in columns else ''
   count(name,c.execute(f'delete from {table} where {field} in (select id from pages where lower(trim(inventory_id))=lower(?)){legacy_only}',(inv,)))

 # Bewaar het officiële register. De projectkoppeling in inventory mag weg.
 # Alle eigen projecttabellen met inventarissleutel vallen hieronder, ook archieftabellen.
 for name in sorted(tables,key=lambda table:table in ('pages','deeds')):
  columns=tables[name]
  field=next((columns[key] for key in ('inventory_id','inventarisnummer','inventaris') if key in columns),None)
  if field:
   count(name,c.execute(f'delete from {_quote_sql_identifier(name)} where lower(trim({_quote_sql_identifier(field)}))=lower(?)',(inv,)))
 if 'project_meta' in tables:
  prefix='manual_split:'+inv+':'
  count('project_meta',c.execute("""delete from project_meta where lower(key)=lower(?)
   or lower(substr(key,1,?))=lower(?)""",('deed_engine:'+inv,len(prefix),prefix)))
 if not removed:raise ValueError(f'Inventaris {inv} heeft geen gegevens in dit project.')
 if 'inventory' in tables:
  count('inventory',c.execute('delete from inventory where lower(trim(identifier))=lower(?)',(inv,)))
 if 'person_name_results' in removed:
  naamkoppeling_patch.refresh_after_inventory_removal(c,tables)
 if any(name in removed for name in ('deeds','deed_ai_analysis')) and 'akte_type_onbekend' in tables:
  _refresh_unknown_akte_type_counts(c)
 return removed

def _refresh_unknown_akte_type_counts(c):
 if not c.execute('select 1 from akte_type_onbekend limit 1').fetchone():return
 counts={}
 for typ,raw in c.execute("""select a.type_akte,a.raw_json from deeds d join deed_ai_analysis a
     on (a.inventory_id,a.deed_no)=(d.inventory_id,d.deed_no)
     where d.akte_type_bron='niet gevonden' and (a.deed_uid is null or a.deed_uid=d.deed_uid)"""):
  label=re.sub(r'\s+',' ',str(typ or _ai_json_value(raw,'Type Akte','type_akte','type akte')).casefold()).strip()
  if label:counts[label]=counts.get(label,0)+1
 for (label,) in c.execute('select bronlabel from akte_type_onbekend').fetchall():
  if label in counts:
   c.execute('update akte_type_onbekend set aantal=? where bronlabel=?',(counts[label],label))
  else:
   c.execute('delete from akte_type_onbekend where bronlabel=?',(label,))

def delete_project_inventory(inv):
 inv=normalize_inventory_identifier(inv)
 if not inv:raise ValueError('Vul een inventarisnummer in.')
 target=_context_db()
 if not SESSION_PROJECT_OPEN or not target.is_file():raise ValueError('Open eerst een project.')
 if project_background_busy() or TRANSLATE_JOB.get('running') or TRANSLATION_QUALITY_JOB.get('running') or RESUME_AUDIT.get('running'):
  raise RuntimeError('Wacht tot de lopende achtergrondverwerking klaar is.')
 with closing(viewer_con(target)) as c,c:
  c.execute('BEGIN IMMEDIATE')
  removed=_delete_inventory_rows(c,inv)
 # Voortgang en lokale caches kunnen nog verwijzen naar de verwijderde inventaris.
 with JOB_LOCK:
  for key in (inv,'__inv__'+inv,LANG_INV_JOB_PREFIX+inv):JOBS.pop(key,None)
 with _PAGE_PROFILE_LOCK:_PAGE_PROFILE.pop(inv,None)
 with _XMLINFO_CACHE_LOCK:_XMLINFO_CACHE.clear()
 return {'inventory_id':inv,'pages':removed.get('pages',0),'deeds':removed.get('deeds',0),'removed':removed}

def import_inventory_source(inv,source_root=None,progress=None):
 """Verwijder uitsluitend één inventarisnummer uit het project en laad het opnieuw uit de bron."""
 inv=str(inv).strip()
 if not inv: raise RuntimeError('Inventarisnummer ontbreekt')
 _,jpgdir,xmldir,mode=_project_import_sources(source_root)
 _validate_import_sources(jpgdir,xmldir,mode)
 xmls=sorted([x for x in xmldir.iterdir() if x.is_file() and x.suffix.lower()=='.xml'
              and inventory_from_filename(x.name).casefold()==inv.casefold()],key=lambda x:x.name.lower())
 if not xmls:raise RuntimeError(f'Geen PAGE XML gevonden voor inventaris {inv} in {xmldir}')
 jpgs={x.stem.lower():x for x in jpgdir.iterdir() if x.is_file() and x.suffix.lower() in ('.jpg','.jpeg')} if jpgdir is not None and jpgdir.is_dir() else {}
 with closing(con()) as c,c:
  pids=[r['id'] for r in c.execute('select id from pages where inventory_id=?',(inv,))]
  if pids:
   marks=','.join('?'*len(pids))
   c.execute(f'delete from corrections where page_id in ({marks})',pids)
   c.execute(f'delete from page_analysis_cache where page_id in ({marks})',pids)
   c.execute(f'delete from lines where page_id in ({marks})',pids)
  c.execute('delete from deed_pages where inventory_id=?',(inv,));c.execute('delete from deeds where inventory_id=?',(inv,))
  c.execute('delete from deed_cache where inventory_id=?',(inv,));c.execute('delete from pages where inventory_id=?',(inv,))
  page_count=line_count=xml_count=0;missing=[]
  for ix,xp in enumerate(xmls,1):
   rootxml=ET.parse(xp).getroot();uri=rootxml.tag.split('}')[0].strip('{') if '}' in rootxml.tag else '';ns={'p':uri}
   pg=rootxml.find('.//p:Page',ns)
   if pg is None: continue
   xml_count+=1
   iw=float(pg.get('imageWidth','0') or 0);ih=float(pg.get('imageHeight','0') or 0);image_name=_image_name_for_xml(xp,pg.get('imageFilename') or '',inv)
   jp=jpgs.get(xp.stem.lower()) or jpgs.get(Path(image_name).stem.lower())
   if jp is None: missing.append(xp.name)
   jpgval=str(jp) if jp else image_name
   scanm=re.search(r'(\d+)(?!.*\d)',Path(jpgval).stem);scan=scanm.group(1) if scanm else str(ix)
   spread=bool(iw and ih and iw>ih*1.12);sides=['links','rechts'] if spread else ['p1']
   per={side:[] for side in sides};seq={side:0 for side in sides}
   for reg in rootxml.findall('.//p:TextRegion',ns):
    rid=reg.get('id','');co=reg.find('p:Coords',ns);rb=_pts_box(co.get('points','') if co is not None else '')
    rcx=(rb[0]+rb[2])/2 if rb[2] else 0;side=('links' if rcx<iw/2 else 'rechts') if spread else 'p1'
    for ln in reg.findall('p:TextLine',ns):
     lc=ln.find('p:Coords',ns);box=_pts_box(lc.get('points','') if lc is not None else '')
     seq[side]+=1;bl=ln.find('p:Baseline',ns);coords=(lc.get('points','') if lc is not None else '');baseline=(bl.get('points','') if bl is not None else '');per[side].append((seq[side],rid,ln.get('id',''),box[0],box[1],box[2],box[3],-1,_xml_text(ln,ns),coords,baseline))
   for side in sides:
    rows=per[side];q=c.execute('insert into pages(scan,side,jpg,xml,textlines,inventory_id) values(?,?,?,?,?,?)',(sk(scan),side,jpgval,str(xp),len(rows),inv))
    pid=q.lastrowid;page_count+=1
    for row in rows:c.execute('insert into lines(page_id,seq,region_id,line_id,x1,y1,x2,y2,gap,text,coords,baseline) values(?,?,?,?,?,?,?,?,?,?,?,?)',(pid,*row));line_count+=1
   if progress:progress(ix,len(xmls),'importeren')
  if not page_count:raise RuntimeError(f'Geen geldige PAGE-pagina’s voor inventaris {inv}.')
  c.execute('insert into deed_cache(inventory_id,dirty,deed_count) values(?,1,0) on conflict(inventory_id) do update set dirty=1,deed_count=0',(inv,))
  if page_count:_record_dashboard_run(c,'sources')
 return {'inventory_id':inv,'xml_files':xml_count,'physical_pages':page_count,'lines':line_count,'missing_jpg':len(missing),'missing_jpg_examples':missing[:10]}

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

def project_background_busy(exclude_job=None):
 """Voorkom projectswitch terwijl deze sessie zelf nog achtergrondwerk uitvoert."""
 try:
  if LM_ANALYSIS_JOB.get('running') or AI_ANALYSIS_JOB.get('running') or KEYWORD_JOB.get('running'):
   return True
 except Exception: pass
 with JOB_LOCK:
  if any(str(j.get('status','')).lower() in ('bezig','wachten') for key,j in JOBS.items() if key!=exclude_job): return True
 return False

def project_folder_metadata(folder):
 """Lees de projectbeschrijving, ook bij een gedeelde database zonder project.json."""
 directory=PROJECTS_DIR/folder
 infofile=directory/'project.json'
 if infofile.is_file():
  return json.loads(infofile.read_text(encoding='utf-8'))
 db=directory/'project.db'
 if not db.is_file():
  raise RuntimeError('Project niet gevonden')
 with closing(sqlite3.connect(db.resolve().as_uri()+'?mode=ro',uri=True)) as conn:
  try:row=conn.execute("select value from project_meta where key='deelbaar_project'").fetchone()
  except sqlite3.OperationalError:row=None
 if row:
  return json.loads(row[0])
 no,_,name=folder.partition('_')
 return {'notary_no':no,'notary_name':name.replace('_',' ') or folder,'jpg_source_mode':'iiif'}


def activate_project(folder):
 """v29.492: snelle projectswitch: alleen metadata + project.db activeren.
 Geen bronmapscan, import of herberekening. Herstel oude afgeleide nummers zo nodig eenmalig.
 """
 global ACTIVE,NOTARY_NO,NOTARY_DISPLAY,NOTARY_NAME,PROJECT_DIR,DB,PROJECT_INFO,NOTARY_SOURCE,CASE,ANA,JPG,XML,SESSION_PROJECT_OPEN,SESSION_PROJECT_PREPARED
 folder=str(folder or '').strip()
 if SESSION_PROJECT_OPEN and folder!=NOTARY_NAME:
  raise RuntimeError(f'Deze Akteherkenning-sessie is vast gekoppeld aan project {NOTARY_NO} ({NOTARY_DISPLAY}). Start voor project {folder} een tweede Akteherkenning-sessie.')
 if project_background_busy():
  raise RuntimeError('Deze sessie voert nog een achtergrondtaak uit. Wacht tot die klaar is voordat je van project wisselt.')
 pd=PROJECTS_DIR/folder; infofile=pd/'project.json'
 data=project_folder_metadata(folder)
 elsewhere=project_used_elsewhere(folder)
 if elsewhere:
  ports=', '.join(str(x.get('port')) for x in elsewhere)
  raise RuntimeError(f'Project is al geopend in een andere Akteherkenning-sessie (poort {ports}).')
 data['folder']=folder
 # Gebruik uitsluitend het expliciete projectpad; geen glob/count/source scan tijdens Open.
 raw=str(data.get('database') or '').strip()
 dbp=Path(raw) if raw else pd/'project.db'
 if raw and not dbp.is_absolute(): dbp=pd/dbp
 if not dbp.exists():
  local=pd/'project.db'
  if local.exists(): dbp=local
  else: raise RuntimeError(f'Project {data.get("notary_no","")} heeft geen bestaande project.db. Gebruik Voor eerste keer inladen.')
 ACTIVE=data;NOTARY_NO=str(data.get('notary_no',''));NOTARY_DISPLAY=data.get('notary_name','')
 NOTARY_NAME=folder;PROJECT_DIR=pd;PROJECT_INFO=infofile;DB=dbp
 saved=str(data.get('source_root') or '').strip()
 NOTARY_SOURCE=Path(saved) if saved else ROOT/NOTARY_NO
 CASE=NOTARY_SOURCE;ANA=CASE/'pagina_analyse'
 # Gebruik opgeslagen paden rechtstreeks. Geen root.iterdir() via source_dirs().
 jp=str(data.get('jpg_root') or '').strip(); xp=str(data.get('xml_root') or '').strip()
 JPG=Path(jp) if jp else CASE/'jpg'; XML=Path(xp) if xp else CASE/'page'
 # v29.575: viewer-indexen eenmalig/persistent in de projectdatabase.
 # Zonder lines(page_id,seq) kon de eerste pagina bij grote projecten 30-40 s kosten.
 _ix0=time.perf_counter()
 try:
  _ix=sqlite3.connect(DB,timeout=120)
  _ix.execute('PRAGMA busy_timeout=120000')
  _ensure_multiple_ship_fields(_ix)
  _ix.execute('CREATE INDEX IF NOT EXISTS idx_lines_page_seq ON lines(page_id,seq)')
  _ix.execute('CREATE INDEX IF NOT EXISTS idx_pages_inventory_id ON pages(inventory_id,id)')
  # v29.575: covering index voor de volledige viewer-paginalijst.
  _ix.execute('CREATE INDEX IF NOT EXISTS idx_pages_id_scan ON pages(id,scan)')
  _ix.commit()
  try:_repair_parked_deed_numbers(_ix)
  finally:_ix.close()
  _ilog('PROJECT-INDEX',f'viewer-indexen gereed tijd={time.perf_counter()-_ix0:.3f}s')
 except Exception as _ixe:
  _ilog('PROJECT-INDEX',f'viewer-index controle mislukt: {_ixe}')
 # v29.634: GEEN volledige datumkennis-opschoonscan bij projectstart.
 # Gerichte opschoning gebeurt uitsluitend bij verwijderen van een kennisbankregel.
 SESSION_PROJECT_OPEN=True;SESSION_PROJECT_PREPARED=False
 _ilog('PROJECT-OPEN',f'FAST folder={folder} database={DB}')
 return data

def _project_db_info(folder, data):
 """Snelle status voor projectenlijst + scans/akten/inventarisperiode uit lokale project-DB."""
 pd=PROJECTS_DIR/folder
 raw=str(data.get('database') or '').strip()
 q=Path(raw) if raw else pd/'project.db'
 if raw and not q.is_absolute(): q=pd/q
 candidates=[q]
 local_db=pd/'project.db'
 if local_db not in candidates:candidates.append(local_db)
 for extra in sorted(pd.glob('*.db')):
  if extra not in candidates:candidates.append(extra)
 best={'loaded':False,'pages':0,'scans':0,'deeds':0,'inventories':0,'year_from':None,'year_to':None,'period_complete':False,'database':str(q)}
 for cand in candidates:
  if not cand.exists():continue
  try:
   cc=sqlite3.connect(f'file:{cand.as_posix()}?mode=ro',uri=True,timeout=.5)
   tabs={r[0] for r in cc.execute("select name from sqlite_master where type='table'")}
   n=int(cc.execute('select count(*) from pages').fetchone()[0] or 0) if 'pages' in tabs else 0
   if n<=best['pages']:
    cc.close();continue
   scans=int(cc.execute("select count(distinct jpg) from pages where coalesce(jpg,'')<>''").fetchone()[0] or 0) if 'pages' in tabs else 0
   deeds=int(cc.execute("select count(*) from deeds").fetchone()[0] or 0) if 'deeds' in tabs else 0
   inv_count=0; years=[]; inv_with_year=0
   if 'inventory' in tabs:
    cols={r[1] for r in cc.execute("pragma table_info(inventory)")}
    if 'identifier' in cols:
     inv_count=int(cc.execute("select count(*) from inventory where trim(coalesce(identifier,''))<>''").fetchone()[0] or 0)
    if 'van' in cols or 'tot' in cols:
     sel=("van" if 'van' in cols else "''")+", "+("tot" if 'tot' in cols else "''")
     for a,b in cc.execute("select "+sel+" from inventory"):
      found=[]
      for v in (a,b):
       found += [int(y) for y in re.findall(r'(?<!\d)(1[4-9]\d{2}|20\d{2})(?!\d)',str(v or ''))]
      if found:
       years.extend(found);inv_with_year+=1
   if not inv_count and 'pages' in tabs:
    inv_count=int(cc.execute("select count(distinct inventory_id) from pages where trim(coalesce(inventory_id,''))<>''").fetchone()[0] or 0)
   cc.close()
   best={'loaded':n>0,'pages':n,'scans':scans,'deeds':deeds,'inventories':inv_count,
         'year_from':min(years) if years else None,'year_to':max(years) if years else None,
         'period_complete':bool(inv_count and inv_with_year>=inv_count),'database':str(cand)}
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
  if info.exists() or (folder/'project.db').is_file():
   try:
    x=project_folder_metadata(folder.name);x['folder']=folder.name;st=_project_db_info(folder.name,x);x.update(st);x['status']=('reeds ingeladen' if st['loaded'] else 'nog niet ingeladen')
    # v29.535: archief/toegang zijn echte projectmetadata. Bestaande notarisprojecten
    # zonder deze velden worden in de catalogus logisch onder Amsterdam 5075 getoond.
    x['archive_code']=str(x.get('archive_code') or 'SAA')
    x['archive_name']=str(x.get('archive_name') or 'Stadsarchief Amsterdam')
    x['accession']=str(x.get('accession') or '5075')
    x['accession_name']=str(x.get('accession_name') or 'Notariële archieven')
    # Projectenlijst moet direct openen: hier nooit de grote bronboom recursief tellen.
    # Alleen opgeslagen paden tonen; broncontrole gebeurt uitsluitend op expliciet verzoek.
    # v29.515: projectcatalogus mag NOOIT bronmappen onderzoeken.
    # Dat kon bij een nieuwe sessie elk project stilletjes uit de lijst laten verdwijnen
    # (de brede try/except hieronder sloeg zo'n project dan over). Gebruik hier uitsluitend
    # de paden die al in project.json staan en goedkope tekstuele defaults.
    base=Path(str(x.get('source_root') or ROOT))
    x['jpg_root']=str(x.get('jpg_root',base/'jpg') or '')
    x['xml_root']=str(x.get('xml_root') or (base/'page'))
    x['jpg_source_mode']=str(x.get('jpg_source_mode') or 'iiif');x['scan_db_path']=str(x.get('scan_db_path') or '')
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
 # v29.419: elke zichtbare jobstatus krijgt een kloktijd, zodat ook bij lange stappen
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
    """Native Windows mapkiezer v29.419 via Python/Tk.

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
            print(f'[v29.419][picker] OPEN session={SESSION_ID} port={SESSION_PORT} initial={initial!r}', flush=True)
            chosen=filedialog.askdirectory(
                parent=root,
                title='Kies hoofdmap van de notaris (met jpg + page of xml)',
                initialdir=initial,
                mustexist=True,
            )
            print(f'[v29.419][picker] RETURN session={SESSION_ID} port={SESSION_PORT} chosen={chosen!r}', flush=True)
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

def choose_scan_database(initial=None):
 """Kies centrale amsterdam_scans.sqlite."""
 initial=str(initial or ROOT)
 import tkinter as tk
 from tkinter import filedialog
 r=tk.Tk();r.withdraw()
 try:
  try:r.attributes('-topmost',True)
  except Exception:pass
  r.update_idletasks()
  return str(filedialog.askopenfilename(parent=r,title='Kies centrale amsterdam_scans.sqlite',initialdir=str(Path(initial).parent if Path(initial).suffix else Path(initial)),filetypes=[('SQLite database','*.sqlite *.db'),('Alle bestanden','*.*')]) or '').strip()
 finally:
  try:r.destroy()
  except Exception:pass

def update_project_paths(folder, source_root='', jpg_root='', xml_root='', scan_db_path='', jpg_source_mode='iiif'):

    """Wijzig alleen bronpaden van een project; importeer/herbereken niets."""
    folder=str(folder or '').strip(); pd=PROJECTS_DIR/folder; infofile=pd/'project.json'
    if not infofile.exists():raise RuntimeError('Project niet gevonden')
    data=json.loads(infofile.read_text(encoding='utf-8'))
    if source_root:data['source_root']=str(Path(source_root))
    if xml_root:data['xml_root']=str(Path(xml_root))
    data['jpg_root']=str(Path(jpg_root)) if jpg_root else ''
    data['scan_db_path']=str(Path(scan_db_path)) if scan_db_path else ''
    data['jpg_source_mode']='local' if str(jpg_source_mode).lower()=='local' else 'iiif'
    base=Path(data.get('source_root') or (Path(data['xml_root']).parent if data.get('xml_root') else ROOT))
    _,_,ax=source_dirs(base)
    jp=Path(data['jpg_root']) if data['jpg_root'] else None
    xp=Path(data.get('xml_root') or ax or base/'page')
    _validate_import_sources(jp,xp,data['jpg_source_mode'])
    data.update(source_root=str(base),xml_root=str(xp),updated_at=time.strftime('%Y-%m-%d %H:%M:%S'))
    infofile.write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding='utf-8')
    # Als dit het actieve project is, koppel bestaande page-paden veilig opnieuw op bestandsnaam.
    relinked=0;missing_jpg=missing_xml=0
    if SESSION_PROJECT_OPEN and folder==NOTARY_NAME and DB.exists():
        global NOTARY_SOURCE,CASE,ANA,JPG,XML
        NOTARY_SOURCE=CASE=base;ANA=base/'pagina_analyse';JPG=jp or base/'jpg';XML=xp
        c=con(); rows=c.execute('select id,jpg,xml from pages').fetchall()
        jm={x.name.lower():x for x in jp.iterdir() if x.is_file() and x.suffix.lower() in ('.jpg','.jpeg')} if jp is not None and jp.is_dir() else {}
        xm={x.name.lower():x for x in xp.iterdir() if x.is_file() and x.suffix.lower()=='.xml'} if xp.is_dir() else {}
        for r in rows:
            jn=PureWindowsPath(r['jpg'] or '').name;xn=PureWindowsPath(r['xml'] or '').name;jhit=jm.get(jn.lower());xhit=xm.get(xn.lower())
            if jn and not jhit:missing_jpg+=1
            if xn and not xhit:missing_xml+=1
            c.execute('update pages set jpg=?,xml=? where id=?',(str(jhit or (jp/jn if jp is not None else jn)) if jn else '',str(xhit or xp/xn) if xn else '',r['id']))
        c.commit();c.close();relinked=len(rows)
    if SESSION_PROJECT_OPEN and folder==NOTARY_NAME:
        with _IIIF_SCAN_LOOKUP_CACHE_LOCK:
            _IIIF_SCAN_LOOKUP_CACHE.clear()
            _IIIF_INVENTORY_CACHE_DONE.clear()
    return {'folder':folder,'source_root':str(base),'jpg_root':data['jpg_root'],'xml_root':str(xp),
            'scan_db_path':data['scan_db_path'],'jpg_source_mode':data['jpg_source_mode'],
            'source_exists':base.is_dir(),'jpg_exists':bool(jp is not None and jp.is_dir()),
            'xml_exists':xp.is_dir(),'scan_db_exists':bool(data['scan_db_path'] and Path(data['scan_db_path']).is_file()),
            'relinked_pages':relinked,'missing_existing_jpg':missing_jpg,'missing_existing_xml':missing_xml}

def preview_source_folder(source_root):
 root,jpgdir,pagedir=source_dirs(Path(source_root))
 if pagedir is None and root.name.casefold() in ('jpg','page','xml'):
  root,jpgdir,pagedir=source_dirs(root.parent)
 mode,_=_image_source_settings()
 _validate_import_sources(jpgdir,pagedir or root/'page',mode)
 xmls=[x for x in pagedir.iterdir() if x.is_file() and x.suffix.lower()=='.xml']
 jpgs=[x for x in jpgdir.iterdir() if x.is_file() and x.suffix.lower() in ('.jpg','.jpeg')] if jpgdir is not None else []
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
  # v29.419: de import draait in IMPORT_EXECUTOR; de drie EXECUTOR-workers zijn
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
    # Bronimport gebruikt standaard alleen de gewone grensbepaling; AI-grenscontrole
    # kan later bewust via Aktencontrole worden aangezet.
    EXECUTOR.submit(rebuild_job,inv,False)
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
 if read_count+blank_count:_record_dashboard_run(c,'year')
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
   month,raw,origin=_explicit_alpha_month_from_opening(head,None)
   if month is not None:
    read_count+=1
   else:
    month=None;raw=None;origin=None;blank_count+=1
   c.execute("update deeds set text_month=?,text_month_raw=?,source_month=?,source_month_raw=?,source_month_origin=? where inventory_id=? and deed_no=?",
             (month,raw,month,raw,origin,inv,r['deed_no']))
 if read_count+blank_count:_record_dashboard_run(c,'month')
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
 months=r'(?:jan\w*|jarij\w*|janu\w*|feb\w*|maart\w*|mart\w*|mert\w*|april\w*|apr\w*|may\w*|maij\w*|mei\w*|juni\w*|jun\w*|jali\w*|juli\w*|jul\w*|augusti\w*|aug\w*|sept\w*|7ber\w*|oct\w*|okt\w*|8ber\w*|nov\w*|9ber\w*|dec\w*|10ber\w*)'
 for pat in (r'\b(?:huijden|huyden|huiden|heden)\s*(?:den\s+)?(.{1,45}?)\s*('+months+r')\b',
             r'\bop\s+den\s*(.{1,45}?)\s*('+months+r')\b'):
  z=re.search(pat,ctx,re.I)
  if z:
   x=' '.join(z.group(1).strip(' ,.;:()[]').split())
   if x and len(x)<=40 and len(x.split())<=5:return x
 # v29.652: centrale dag-slotextractie mag niet afhankelijk zijn van een volledige vaste
 # maandwoordenlijst. Als de maand zelf een afwijkende/geleerde spelling heeft (bv. Jari.),
 # moet 'huijden den 5e. Jari. 1636' nog steeds slot '5e.' opleveren. Dit slot wordt daarna
 # centraal genormaliseerd en tegen de dagkennisbank gehouden.
 early=ctx[:900]
 generic_month=r'[A-Za-zÀ-ÖØ-öø-ÿ]{3,18}'
 for gpat in (
  r'\b(?:op\s+)?(?:huijden|huyden|huiden|heden)\s*(?:den\s+)?((?:[0-3]?\d(?:e|en|de|den|ste|sten)?|[ivxlj](?:\s*[ivxlj]){0,9}|[A-Za-z]+(?:\s+en\s+[A-Za-z]+)?))\s*[.,;:]?\s*('+generic_month+r')\s*[.,;:]?\s*(1[5-9]\d{2})(?!\d)',
  r'\b(?:op\s+den)\s+((?:[0-3]?\d(?:e|en|de|den|ste|sten)?|[ivxlj](?:\s*[ivxlj]){0,9}|[A-Za-z]+(?:\s+en\s+[A-Za-z]+)?))\s*[.,;:]?\s*('+generic_month+r')\s*[.,;:]?\s*(1[5-9]\d{2})(?!\d)'
 ):
  gz=re.search(gpat,early,re.I)
  if gz:
   return ' '.join(gz.group(1).strip().split())
 # v29.650: extra strenge datumankers. Dag moet direct bij maand+jaar staan;
 # cijfers verderop in de tekst (bv. 'Notario 8 Septe.') mogen nooit winnen.
 # Normale volgorde: 19en. Jarij. 1636 / 4 Jali 1636 / 22en Jani 1636.
 z=re.search(r'(?<!\d)([1-9]|[12][0-9]|3[01])\s*(?:e|en|de|den|ste|sten)?\s*[.,;:]?\s*('+months+r')\s*[.,;:]?\s*(1[5-9]\d{2})(?!\d)',early,re.I)
 if z:return z.group(1)
 # Omgekeerde historische volgorde: 'Inden Jare 1636: den 3 Januarij'.
 z=re.search(r'(?<!\d)(1[5-9]\d{2})(?!\d).{0,45}?\bden\s+([1-9]|[12][0-9]|3[01])\s*(?:e|en|de|den|ste|sten)?\s*[.,;:]?\s*('+months+r')\b',early,re.I)
 if z:return z.group(2)
 # Algemene vroege datum: bv. Minuten 21 April 1655.
 z=re.search(r'(?<!\w)((?:[0-3]?\d(?:e|de|ste|sten)?|[ivxlj](?:\s*[ivxlj]){0,9}|[A-Za-z]+(?:\s+en\s+[A-Za-z]+)?))\s*('+months+r')\b',early,re.I)
 if z:return ' '.join(z.group(1).strip().split())
 return None

def _knowledge_day_for_slot(slot):
 """Kennisbank uitsluitend tegen het volledige geïsoleerde dagfragment.
 v29.535: de datumkennisbank is centraal en mag nooit via een tweede project-DB
 verbinding worden gelezen terwijl de dagpatch naar project.db schrijft. Dat veroorzaakte
 de self-lock "database is locked" bij Dag uit tekst lezen.
 """
 if not slot:return None,None
 c=knowledge_con()
 try:rows=c.execute("select pattern,value from date_knowledge where component='day' order by length(pattern) desc").fetchall()
 except Exception:c.close();return None,None
 c.close()
 raw=' '.join(str(slot).strip().split());norm=_date_knowledge_norm(raw)
 for r in rows:
  try:ival=int(r['value'])
  except:continue
  if not 1<=ival<=31:continue
  pat=r['pattern'];rx=_roman_day_pattern_regex(pat)
  if rx and re.fullmatch(rx,raw,re.I):return ival,raw
  if _date_knowledge_norm(pat)==norm:return ival,raw
 return None,None

def _explicit_written_day_from_opening(text):
 """Lees uitgeschreven dag direct na huijden/huyden/heden den; geeft ook exact bronfragment terug."""
 ctx=date_context_text(text)
 units={'eerste':1,'eersten':1,'eerst':1,'tweede':2,'tweeden':2,'derde':3,'derden':3,
 'vierde':4,'vierden':4,'vijfde':5,'vijfden':5,'vyfde':5,'vyfden':5,'zesde':6,'zesden':6,
 'zevende':7,'zevenden':7,'achtste':8,'achtsten':8,'negende':9,'negenden':9,'tiende':10,'tienden':10,
 'elfde':11,'elfden':11,'twaalfde':12,'twaalfden':12,'twaelfde':12,'twaelfden':12}
 # Eerst directe historische/gewone ordinale vormen na 'den'.
 m=re.search(r'\b(?:huijden|huyden|huiden|heden)\s+(?:den\s+)?([a-z]+(?:\s+en\s+[a-z]+)?)\b',ctx,re.I)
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
  r'\b(?:huijden|huyden|huiden|heden)\s+(?:den\s+)?'+roman+r'(?=\s|[.,;:)]|$)'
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


def _direct_day_month_year_from_opening(text):
 """v29.655: harde parser voor de feitelijke openingsdatum.
 Herkent ook afwijkende maandspellingen die nog niet in de maandregex/kennisbank staan,
 bv. 'Op huijden den 5e. Jari. 1636' en 'Duijden 11 Jurij 1636'.
 Alleen 1-31 direct voor een alfabetisch maandwoord en een viercijferig jaar.
 """
 ctx=date_context_text(text)[:1000]
 # OCR/HTR kent veel varianten van huijden; 'Duijden' komt werkelijk voor.
 lead=r'(?:op\s+)?(?:huijden|huyden|huiden|heden|duijden|duyden|d[uijy]+den)'
 day=r'(?<!\d)([1-9]|[12][0-9]|3[01])\s*(e|en|de|den|ste|sten)?\s*[.,;:]?'
 month=r'([A-Za-zÀ-ÖØ-öø-ÿ]{3,18})\s*[.,;:]?'
 year=r'(1[5-9]\d{2})(?!\d)'
 for pat in (
  r'\b'+lead+r'\s*(?:den\s+)?'+day+r'\s*'+month+r'\s*'+year,
  r'\b(?:den\s+)'+day+r'\s*'+month+r'\s*'+year,
 ):
  m=re.search(pat,ctx,re.I)
  if m:
   # group 1 is day; preserve the historical suffix in raw.
   raw=m.group(1)+(m.group(2) or '')
   return int(m.group(1)),raw,m.group(3),int(m.group(4))
 return None,None,None,None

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
   # v29.655: eerst de feitelijke datumconstructie rechtstreeks lezen. Dit omzeilt
   # maandwoordenlijsten voor varianten als Jari./Jurij en leest uitsluitend een dag
   # direct vóór maandwoord + jaar.
   direct_day,direct_raw,direct_month,direct_year=_direct_day_month_year_from_opening(head)
   if direct_day is not None:
    day=direct_day;raw=direct_raw;source='arabisch-direct'
   # Daarna de bestaande slot/kennisbankroute als fallback.
   slot=_day_slot_before_month(head) if day is None else None
   if slot:
    sm=re.fullmatch(r'0?([1-9]|[12][0-9]|3[01])(?:e|en|de|den|ste|sten)?',slot,re.I)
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
    elif source in ('arabisch','arabisch-direct'):arabic_count+=1
   else:
    blank_count+=1
    # Gerichte diagnose in de console: toon echte opgeslagen opening als er wel een
    # dag+woord+jaar-achtige constructie staat maar geen dag kon worden gelezen.
    if re.search(r'(?<!\d)(?:[1-9]|[12][0-9]|3[01])\s*(?:e|en|de|den|ste|sten)?\s*[.,;:]?\s*[A-Za-zÀ-ÖØ-öø-ÿ]{3,18}\s*[.,;:]?\s*1[5-9]\d{2}',head,re.I):
     print(f"[v29.656][DAY-TRACE] inv={inv} deed={r['deed_no']} slot={slot!r} head={head[:500]!r}",flush=True)
   c.execute("update deeds set source_day=?,source_day_raw=?,source_day_origin=? where inventory_id=? and deed_no=?",
             (day,raw,origin,inv,r['deed_no']))
 if read_count+blank_count:_record_dashboard_run(c,'day')
 c.commit();c.close()
 return {'total':read_count+blank_count,'day_read':read_count,'day_blank':blank_count,
         'roman':roman_count,'written':written_count,'arabic':arabic_count,
         'mode':'dag uitsluitend uit datumcontext in eigen aktetekst'}

def _month_near_year_anchor(text, db=None):
 """v29.634: bepaal maand uitsluitend in de lokale datumzone rond een expliciet jaar.
 Een maandwoord/kennisbankterm elders in de akte mag nooit de aktedatum bepalen.
 """
 ctx=date_context_text(text)
 # Eerst het vroegste plausibele viercijferige jaar in de openingscontext.
 ym=re.search(r'(?<!\d)(1[5-9]\d{2})(?!\d)',ctx)
 if not ym:return None,None,None
 # Maand staat normaal direct voor het jaar; geef iets meer ruimte links dan rechts.
 lo=max(0,ym.start()-110); hi=min(len(ctx),ym.end()+35)
 zone=ctx[lo:hi]
 direct=[
  (1,r'janu(?:ari|arij|ary|ar|a)?'),(2,r'febr(?:uari|uarij|uary|uar|u)?'),
  (3,r'maart|mart|mert|maert|mar(?:t|ch)?'),(4,r'april|aprill?|aprilis|apr'),
  (5,r'maij|may|mei|mey'),(6,r'juni|junij|juny|jun'),(7,r'juli|julij|july|jul'),
  (8,r'augusti|augustus|augustij|augusty|aug'),(9,r'september|septemb(?:er)?|sept'),
  (10,r'october|oktober|octob(?:er)?|okt'),(11,r'november|novemb(?:er)?|nov'),
  (12,r'december|decemb(?:er)?|dec')]
 hits=[]
 for num,pat in direct:
  for mm in re.finditer(r'(?<![A-Za-z])('+pat+r')(?![A-Za-z])',zone,re.I):
   # voorkeur voor de maand het dichtst vóór/naast het jaar
   abspos=lo+mm.start(); dist=abs(ym.start()-abspos)
   hits.append((dist,abspos,num,mm.group(1),'gelezen'))
 if hits:
  _,_,num,raw,origin=min(hits,key=lambda x:(x[0],x[1]))
  return num,raw,origin
 # Alleen als geen ingebouwde maandnaam matcht: centrale kennisbank, maar eveneens
 # uitsluitend binnen dezelfde kleine jaarzone. Dit voorkomt aert/august elders.
 own_db=db is None; c=db if db is not None else knowledge_con()
 try: rows=c.execute("select pattern,value,pattern_type from date_knowledge where component='month' and (scope='global' or (scope='notary' and notary_no=?)) order by length(pattern) desc",(NOTARY_NO,)).fetchall()
 except Exception: rows=[]
 if own_db:c.close()
 nz=_knorm(zone)
 kh=[]
 for r in rows:
  try:iv=int(r['value'])
  except:continue
  if not 1<=iv<=12:continue
  pat=str(r['pattern'] or '')
  if not pat:continue
  if r['pattern_type']=='regex':
   try:
    for mm in re.finditer(pat,zone,re.I):kh.append((abs(ym.start()-(lo+mm.start())),lo+mm.start(),iv,mm.group(0)))
   except:pass
  else:
   np=_knorm(pat)
   # lettertermen als volledig woord/token; geen substring in persoonsnamen.
   rx=r'(?<![A-Za-z])'+re.escape(np)+r'(?![A-Za-z])'
   for mm in re.finditer(rx,nz,re.I):kh.append((abs(ym.start()-(lo+mm.start())),lo+mm.start(),iv,pat))
 if kh:
  _,_,iv,raw=min(kh,key=lambda x:(x[0],x[1]))
  return iv,raw,'kennisbank'
 return None,None,None


def _explicit_alpha_month_from_opening(text, db=None):
 """v29.634: jaar is het primaire anker. Alleen zonder viercijferig jaar volgt een
 zeer beperkte openingsfallback rond dag+maand; nooit meer zoeken door de hele akte.
 """
 anchored=_month_near_year_anchor(text,db)
 if anchored[0] is not None:return anchored
 ctx=date_context_text(text)[:500]
 # Geen jaar leesbaar: alleen een maandtoken direct na een plausibele dag in de eerste 500 tekens.
 direct=[(1,r'janu\w*'),(2,r'febr\w*'),(3,r'(?:maert|maart|mart|mert)\w*'),(4,r'apr\w*'),
         (5,r'(?:mei|mey|maij|may)\w*'),(6,r'jun\w*'),(7,r'jul\w*'),(8,r'aug\w*'),
         (9,r'sept\w*'),(10,r'(?:oct|okt)\w*'),(11,r'nov\w*'),(12,r'dec\w*')]
 day=r'(?:[0-3]?\d(?:e|de|ste|sten)?|[ivxlj](?:\s*[ivxlj]){0,9}(?:e|de|ste|sten)?)'
 for mm in re.finditer(r'(?<!\w)('+day+r')\s+([A-Za-z]{3,18})(?![A-Za-z])',ctx,re.I):
  tok=mm.group(2)
  for num,pat in direct:
   if re.fullmatch(pat,tok,re.I):return num,tok,'gelezen'
  # exacte KB-tokenmatch, niet een term ergens anders in de tekst
  c=knowledge_con()
  try:rows=c.execute("select pattern,value from date_knowledge where component='month' and (scope='global' or (scope='notary' and notary_no=?))",(NOTARY_NO,)).fetchall()
  finally:c.close()
  nt=_knorm(tok)
  for r in rows:
   try:iv=int(r['value'])
   except:continue
   if 1<=iv<=12 and _knorm(r['pattern'])==nt:return iv,tok,'kennisbank'
  break
 return None,None,None

def refresh_missing_months_from_text_and_knowledge():
 """v29.634: expliciete maandwoorden corrigeren ook oude automatische maandwaarden.
 Alleen aantoonbaar handmatige maandwaarden blijven beschermd. Dezelfde centrale
 datumkennisbank als de groene markering is leidend; daarna volgt vaste maandherkenning.
 """
 rc=viewer_con()
 try:
  rows=rc.execute("select inventory_id,deed_no,source_text,source_month,source_month_origin,text_month from deeds").fetchall()
 finally:rc.close()
 updates=[]; corrected=0; filled=0; protected=0
 manual_origins={'handmatig','manual','user','gecorrigeerd_handmatig','handmatige_correctie'}
 for r in rows:
  old_origin=str(r['source_month_origin'] or '').strip().lower()
  if old_origin in manual_origins:
   protected+=1;continue
  lines=[x.strip() for x in (_deed_body(r['source_text']) or '').splitlines() if x.strip()]
  head=' '.join(lines[:18])[:4500]
  # v29.634: uitsluitend lokale datumzone rond het herkende jaar; nooit een KB-term elders in de akte.
  mv,mraw,morigin=_explicit_alpha_month_from_opening(head,None)
  if mv is None:continue
  mv=int(mv)
  old=r['source_month']
  old_text=r['text_month']
  if old is not None and int(old)==mv and old_text is not None and int(old_text)==mv:
   continue
  if old is None:filled+=1
  elif int(old)!=mv:corrected+=1
  updates.append((mv,mraw,morigin or 'gelezen',mv,mraw,r['inventory_id'],r['deed_no']))
 if not updates:return {'checked':len(rows),'updated':0,'corrected':0,'filled':0,'protected':protected}
 last_error=None
 for attempt in range(1,7):
  c=None
  try:
   c=con();c.execute('PRAGMA busy_timeout=10000');ensure_text_read_columns(c)
   cols={x[1] for x in c.execute('pragma table_info(deeds)')}
   if 'source_month_raw' not in cols:c.execute('alter table deeds add column source_month_raw TEXT')
   if 'source_month_origin' not in cols:c.execute('alter table deeds add column source_month_origin TEXT')
   c.executemany("update deeds set source_month=?,source_month_raw=?,source_month_origin=?,text_month=?,text_month_raw=? where inventory_id=? and deed_no=?",updates)
   c.commit();c.close()
   if corrected or filled:_ilog('MAAND-CORRECTIE',f'expliciete maandtekst toegepast: gevuld={filled} oude automatische waarden gecorrigeerd={corrected} handmatig beschermd={protected}')
   return {'checked':len(rows),'updated':len(updates),'corrected':corrected,'filled':filled,'protected':protected}
  except sqlite3.OperationalError as e:
   if c:
    try:c.rollback();c.close()
    except:pass
   last_error=e
   if 'locked' not in str(e).lower() and 'busy' not in str(e).lower():raise
   if attempt<6:time.sleep(0.5*attempt)
 raise sqlite3.OperationalError(f'database bleef vergrendeld bij maand-correctie: {last_error}')

def patch_months_from_text_protected():
 """Vul maand opnieuw uit alfabetische tekst/kennisbank. Chronologische maandlogica blijft onaangeroerd."""
 # v29.634: eerst alle herkenning buiten de project-schrijftransactie uitvoeren.
 # Daarna één korte write + retry bij een tijdelijke SQLITE_BUSY/database-is-locked.
 rc=viewer_con()
 try:
  rows=rc.execute("select inventory_id,deed_no,source_text,source_month,source_month_origin from deeds").fetchall()
 finally:rc.close()
 read=kb=blank=0;updates=[]
 for r in rows:
  lines=[x.strip() for x in (_deed_body(r['source_text']) or '').splitlines() if x.strip()]
  head=' '.join(lines[:18])[:4500]
  mv,mraw,morigin=_explicit_alpha_month_from_opening(head,None)
  if mv is not None:
   updates.append((mv,mraw,morigin,r['inventory_id'],r['deed_no']))
   if morigin=='kennisbank':kb+=1
   else:read+=1
  else:blank+=1
 last_error=None
 for attempt in range(1,7):
  c=None
  try:
   c=con();c.execute('PRAGMA busy_timeout=10000')
   cols=[x[1] for x in c.execute('pragma table_info(deeds)')]
   for col,typ in [('source_month_raw','TEXT'),('source_month_origin','TEXT')]:
    if col not in cols:c.execute(f'alter table deeds add column {col} {typ}')
   if updates:c.executemany("update deeds set source_month=?,source_month_raw=?,source_month_origin=? where inventory_id=? and deed_no=?",updates)
   if rows:_record_dashboard_run(c,'month')
   c.commit();c.close();c=None
   return {'total':len(rows),'text_read':read,'knowledge':kb,'unchanged':blank,
           'mode':'maandpositie eerst; alfabetisch token; bestaande chronologie niet gewijzigd'}
  except sqlite3.OperationalError as e:
   if c:
    try:c.rollback();c.close()
    except:pass
   last_error=e
   if 'locked' not in str(e).lower() and 'busy' not in str(e).lower():raise
   _ilog('MAANDLEZING',f'database bezet; poging {attempt}/6 wordt opnieuw geprobeerd')
   if attempt<6:time.sleep(0.75*attempt)
 raise sqlite3.OperationalError(f'database bleef vergrendeld na 6 pogingen: {last_error}')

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
    if invs:_record_dashboard_run(c,'month')
    c.commit()
    c.close()
    return {'changed':changed,'unchanged':unchanged,'mode':'trend meerdere gelezen maandankers; geen fallback maand'}

def patch_years_chronological():
 """PATCH JAAR CHRONOLOGIE v29.535: combineer ruwe jaarlezing met lokale chronologie.

 Een gelezen jaar is een sterk anker, maar niet absoluut. Een geisoleerde afwijking tussen
 twee gelijkluidende betrouwbare jaarankers mag worden gecorrigeerd. Een december->januari
 overgang ondersteunt juist een overgang naar het volgende jaar. Ontbrekende jaren worden
 vanuit de lokale reeks ingevuld. Alles blijft binnen Van/Tot.
 """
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
  ymin,ymax=int(ymin),int(ymax)
  rows=[dict(r) for r in c.execute("select inventory_id,deed_no,source_year,source_year_raw,source_year_origin,source_month from deeds where inventory_id=? order by deed_no",(inv,))]
  if not rows:continue

  def raw_year(r):
   # source_year_raw blijft de letterlijke lezing, ook nadat een eerdere chronologiepatch
   # source_year heeft gecorrigeerd.
   v=r.get('source_year_raw')
   if v is None and r.get('source_year_origin')=='gelezen':v=r.get('source_year')
   try:v=int(v) if v is not None else None
   except:v=None
   return v if v is not None and ymin<=v<=ymax else None
  def month_of(r):
   try:
    m=int(r.get('source_month')) if r.get('source_month') is not None else None
   except:m=None
   return m if m is not None and 1<=m<=12 else None

  raws=[raw_year(r) for r in rows]
  months=[month_of(r) for r in rows]
  # Nabije letterlijke jaarlezingen zijn de ankers. 12 akten is lokaal genoeg om een
  # incidentele OCR-fout te herkennen zonder een heel inventaris plat te trekken.
  def near_raw(i,step):
   j=i+step;n=0
   while 0<=j<len(rows) and n<12:
    if raws[j] is not None:return j,raws[j]
    j+=step;n+=1
   return None,None

  # Begin bij het eerste gelezen anker; alleen als dat ontbreekt bij Van.
  first_raw=next((v for v in raws if v is not None),None)
  current=first_raw if first_raw is not None else ymin
  prev_month=None
  for i,r in enumerate(rows):
   month=months[i]; raw=raws[i]
   # Sterk chronologisch signaal: december -> januari.
   if prev_month==12 and month==1 and current<ymax:
    current+=1

   pi,pr=near_raw(i,-1); ni,nr=near_raw(i,1)
   chosen=current; origin='berekend'; reason='chronologie'
   if raw is not None:
    # Een geisoleerde ruwe uitschieter tussen twee dezelfde jaarankers corrigeren.
    if pr is not None and nr is not None and pr==nr and raw!=pr:
     chosen=pr; origin='berekend'; reason='lokale uitschieter'
    else:
     # Een ruwe lezing die door minstens een buuranker wordt gesteund is betrouwbaar.
     # Ook een januari-lezing van jaar+1 na december is expliciet chronologisch sterk.
     decjan=(prev_month==12 and month==1 and raw==min(ymax,current))
     neighbor_support=(raw==pr or raw==nr)
     # Als de huidige reekswaarde afwijkt maar er geen twee buurankers tegen spreken,
     # mag de letterlijke lezing de reeks herstellen (bv. 1655 dec -> 1656 jan).
     no_double_contra=not (pr is not None and nr is not None and pr==nr and pr!=raw)
     if neighbor_support or decjan or no_double_contra:
      chosen=raw; origin='gelezen'; reason='ruwe lezing'
     else:
      chosen=current; origin='berekend'; reason='chronologie corrigeert lezing'
   else:
    chosen=current; origin='berekend'; reason='ontbrekend jaar ingevuld'

   chosen=max(ymin,min(ymax,int(chosen)))
   if raw is not None and chosen==raw:
    origin='gelezen';read_kept+=1
   elif raw is not None:
    origin='berekend';corrected+=1
   else:
    origin='berekend';calculated+=1
   current=chosen
   c.execute("update deeds set source_year=?,source_year_origin=? where inventory_id=? and deed_no=?",
             (chosen,origin,inv,r['deed_no']))
   if month is not None:prev_month=month
  _ilog('JAAR-CHRONO',f"inventaris={inv} gelezen={sum(v is not None for v in raws)} reeks_eind={current}")
 if invs:_record_dashboard_run(c,'year')
 c.commit();c.close()
 return {'read_kept':read_kept,'calculated':calculated,'corrected':corrected,'blank':blank,
         'total':read_kept+calculated+corrected,'mode':'jaar chronologisch lokaal + ruwe ankers'}

def submit_rebuild_batch(invs, workers=3, ai_split=False):
 # v29.419: batchgewijze akteherberekening met instelbaar aantal parallelle inventarisnummers.
 # Een eigen executor per batch voorkomt dat de vaste import/losse-workerpool deze limiet verandert.
 workers=max(1,min(12,int(workers or 3)))
 invs=list(invs or [])
 if not invs:return workers
 ex=ThreadPoolExecutor(max_workers=workers,thread_name_prefix=f"Rebuild{workers}")
 for inv in invs:ex.submit(rebuild_job,inv,ai_split)
 ex.shutdown(wait=False)
 _ilog('QUEUE',f"REBUILD BATCH inventories={len(invs)} parallel={workers} ai_grens={'aan' if ai_split else 'uit'}")
 return workers

def rebuild_job(inv, ai_split=False, _lock_retry=0):
 worker_name=threading.current_thread().name
 worker_slot=(worker_name.rsplit('_',1)[-1] if '_' in worker_name else worker_name)
 started_clock=_clock(); started_mono=time.monotonic()
 c=None
 _ilog('WORKER',f'START slot={worker_slot} inventaris={inv} thread={worker_name}')
 job_update(inv,status='bezig',phase='pagina-analyse',current=0,total=0,percent=10,message=f'Worker {worker_slot} gestart · actief sinds {started_clock}',worker=worker_slot,worker_thread=worker_name,started_at=started_clock)
 try:
  c=con()
  with _PAGE_PROFILE_LOCK:_PAGE_PROFILE.pop(str(inv or ''),None)
  # v29.419: transcriptietekstcontrole op fysiek JPG/paginaniveau. Lege XML kan per scan voorkomen.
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
   elif phase=='cache-opslag':pct=85+2*cur/max(total,1)
   elif phase=='afsluiters/aktegrenzen':pct=87+3*cur/max(total,1)
   elif phase=='akten':pct=90+5*cur/max(total,1)
   elif phase=='tekst-opbouw':pct=93+3*cur/max(total,1)
   elif phase=='ai-grenskandidaten':pct=96+1.5*cur/max(total,1)
   elif phase=='ai-grenscontrole':pct=97.5+2.0*cur/max(total,1)
   else:pct=95
   elapsed=int(time.monotonic()-started_mono)
   msg=(f'pagina {cur}/{total}' if phase=='pagina-analyse' else (f'datumindex {cur}/{total}' if phase=='datumindex' else (f'cache-opslag {cur}/{total}' if phase=='cache-opslag' else (f'afsluiters/aktegrenzen {cur}/{total}' if phase=='afsluiters/aktegrenzen' else (f'akte {cur}/{total}' if phase=='akten' else (f'aktetekst {cur}/{total}' if phase=='tekst-opbouw' else (f'AI-grenskandidaten zoeken {cur}/{total}' if phase=='ai-grenskandidaten' else (f'AI-grenscontrole {cur}/{total}' if phase=='ai-grenscontrole' else f'{phase} {cur}/{total}'))))))))
   job_update(inv,status='bezig',phase=phase,current=cur,total=total,percent=round(pct,1),message=f'Worker {worker_slot} · {msg} · {elapsed}s actief',worker=worker_slot,worker_thread=worker_name,started_at=started_clock,elapsed_sec=elapsed)
  job_update(inv,status='bezig',phase='RAM-cache',current=0,total=_pt,percent=8,message=f'Worker {worker_slot} · pagina’s en regels één keer in RAM laden',worker=worker_slot,worker_thread=worker_name,started_at=started_clock)
  _ram_prepare_inventory(c,inv)
  try:
   deeds=build_deeds(c,inv,prog,force_analysis=True)
  finally:
   _ram_clear_inventory()
  elapsed=int(time.monotonic()-started_mono)
  job_update(inv,status='bezig',phase='opslaan',percent=98,message=f'Worker {worker_slot} · {len(deeds)} akten opslaan · {elapsed}s actief',worker=worker_slot,worker_thread=worker_name,started_at=started_clock,elapsed_sec=elapsed)
  def final_stage(phase,msg=''):
   elapsed=int(time.monotonic()-started_mono)
   labels={'opslaan-start':'akten opslaan','oude-akten-verwijderd':'oude akten verwijderd','akten-ingevoegd':'akten ingevoegd','global-id-start':'globale akte-ID’s bijwerken','global-id-gereed':'globale akte-ID’s gereed','commit-start':'database commit','commit-gereed':'database commit gereed','save-lock-wachten':'wacht op database-eindopslag','save-lock-verkregen':'database-eindopslag gestart','veiligheidsstop':'veiligheidsstop – bestaande akten niet gewijzigd'}
   label=labels.get(phase,phase)
   _ilog('FINALISE',f'slot={worker_slot} inventaris={inv} phase={phase} elapsed={elapsed}s'+((' · '+msg) if msg else ''))
   job_update(inv,status='bezig',phase=label,percent=96,message=f'Worker {worker_slot} · {label}'+(f' · {msg}' if msg else '')+f' · {elapsed}s actief',worker=worker_slot,worker_thread=worker_name,started_at=started_clock,elapsed_sec=elapsed)
  # v29.419: gebruik exact dezelfde bewezen rebuild/save-route als het menu, maar
  # serialiseer alleen de korte SQLite-eindopslag. De drie zware build_deeds-workers
  # blijven parallel; zo kunnen ze elkaar niet bij de laatste akte op een write-lock vasthouden.
  wait0=time.monotonic()
  final_stage('save-lock-wachten','wachten op exclusieve database-eindopslag')
  with DEED_SAVE_LOCK:
   waited=time.monotonic()-wait0
   final_stage('save-lock-verkregen',f'na {waited:.1f}s')
   # v29.524: alleen de korte eindopslag opnieuw proberen bij een SQLite-lock.
   # De kostbare pagina-/afsluiter-/aktegrensanalyse blijft in RAM en wordt NIET herhaald.
   save_delays=(0.75,1.5,3.0,5.0,8.0,12.0)
   for save_try in range(len(save_delays)+1):
    try:
     save_deeds(c,inv,deeds,stage=final_stage)
     break
    except sqlite3.OperationalError as e:
     locked=('locked' in str(e).lower() or 'busy' in str(e).lower())
     if not locked or save_try>=len(save_delays):raise
     try:c.rollback()
     except Exception:pass
     delay=save_delays[save_try]
     _ilog('FINALISE',f'DB-LOCK SAVE-RETRY slot={worker_slot} inventaris={inv} poging={save_try+1}/{len(save_delays)} wacht={delay}s error={e}')
     final_stage('save-lock-wachten',f'database bezet · alleen eindopslag retry {save_try+1}/{len(save_delays)} over {delay:g}s')
     time.sleep(delay)
  # v29.524: AI-grenscontrole is optioneel. De gewone geometrische/tekstuele
  # grensbepaling is altijd uitgevoerd in build_deeds(); alleen deze extra DeepSeek-pass
  # kan worden overgeslagen om herberekenen veel sneller te maken.
  split_stats={'candidates':0,'checked':0,'cached':0,'confirmed':0,'uncertain':0,'errors':0,'skipped':not ai_split}
  if ai_split:
   elapsed=int(time.monotonic()-started_mono)
   job_update(inv,status='bezig',phase='AI-grenskandidaten zoeken',current=0,total=max(1,len(deeds)),percent=96,message=f'Worker {worker_slot} · AI-grenskandidaten zoeken 0/{len(deeds)} · {elapsed}s actief',worker=worker_slot,worker_thread=worker_name,started_at=started_clock,elapsed_sec=elapsed)
   split_stats=run_ai_split_review(c,inv,deeds,prog)
   split_stats['skipped']=False
   _ilog('AI-SPLIT',f"inventaris={inv} kandidaten={split_stats['candidates']} nieuw={split_stats['checked']} cache={split_stats['cached']} bevestigd={split_stats['confirmed']} onzeker={split_stats['uncertain']} fouten={split_stats['errors']}")
  else:
   _ilog('AI-SPLIT',f'inventaris={inv} overgeslagen (optioneel uit)')
  c.close()
  elapsed=time.monotonic()-started_mono
  splitmsg=(f" · AI-grens: {split_stats['candidates']} kandidaat/kandidaten, {split_stats['confirmed']} bevestigd, {split_stats['cached']} uit cache" if ai_split else ' · AI-grenscontrole overgeslagen')
  job_update(inv,status='gereed',phase='gereed',current=1,total=1,percent=100,message=f'Worker {worker_slot} gereed · {len(deeds)} akten opgeslagen'+splitmsg+f' · {elapsed:.1f}s',deed_count=len(deeds),worker=worker_slot,worker_thread=worker_name,started_at=started_clock,elapsed_sec=round(elapsed,1),split_review=split_stats)
  _ilog('WORKER',f'DONE slot={worker_slot} inventaris={inv} elapsed={elapsed:.1f}s')
 except Exception as e:
  elapsed=time.monotonic()-started_mono
  # v29.524: nooit meer een volledig inventaris opnieuw analyseren wegens een DB-lock.
  # Locks tijdens de eindopslag worden hierboven lokaal afgehandeld met behoud van deeds in RAM.
  locked=isinstance(e,sqlite3.OperationalError) and ('locked' in str(e).lower() or 'busy' in str(e).lower())
  try:
   if c is not None:c.close()
  except Exception:pass
  _ilog('WORKER',f'ERROR slot={worker_slot} inventaris={inv} elapsed={elapsed:.1f}s error={e}')
  job_update(inv,status='fout',phase='fout',message=f'Worker {worker_slot} · {e}',worker=worker_slot,worker_thread=worker_name,started_at=started_clock,elapsed_sec=round(elapsed,1))

def inventory_ids_in_project(c):
 return [r[0] for r in c.execute("select distinct inventory_id from pages where coalesce(inventory_id,'')<>'' order by inventory_id")]

def ensure_page_line_geometry(c,p,lines):
 """Backfill exacte TextLine Coords/Baseline en zet diagnose op regels."""
 for x in lines:x['_geom_diag']='niet geprobeerd'
 if not lines:return
 if all((x.get('coords') or x.get('baseline')) for x in lines):
  for x in lines:x['_geom_diag']='opgeslagen'
  return
 xp=find(XML,p['xml'],p['scan'],{'.xml'})
 if not xp:
  for x in lines:x['_geom_diag']=f'XML niet gevonden: {p["xml"]}'
  return
 try:
  root=ET.parse(xp).getroot();uri=root.tag.split('}')[0].strip('{') if '}' in root.tag else '';ns={'p':uri}
  pg=root.find('.//p:Page',ns);iw=float(pg.get('imageWidth','0') or 0) if pg is not None else 0
  xmlrows=[]
  for ln in root.findall('.//p:TextLine',ns):
   lc=ln.find('p:Coords',ns);bl=ln.find('p:Baseline',ns);pts=lc.get('points','') if lc is not None else ''
   if not pts:continue
   xs=[];ys=[]
   for q in pts.split():
    try:a,b=q.split(',');xs.append(float(a));ys.append(float(b))
    except:pass
   if p['side'] in ('links','rechts') and xs and iw:
    cx=sum(xs)/len(xs)
    if (p['side']=='links' and cx>=iw/2) or (p['side']=='rechts' and cx<iw/2):continue
   xmlrows.append({'id':ln.get('id',''),'coords':pts,'baseline':bl.get('points','') if bl is not None else '',
                   'top':min(ys) if ys else 0,'left':min(xs) if xs else 0})
  # DB seq is the reliable order within this physical page; PAGE XML document order is preferable
  # to global y-sort when regions/columns are involved.
  byid={q['id']:q for q in xmlrows if q['id']}
  changed=0
  for n,x in enumerate(lines):
   g=byid.get(str(x.get('line_id') or ''))
   method='line_id'
   if g is None and n<len(xmlrows):g=xmlrows[n];method='volgorde'
   if not g:
    x['_geom_diag']=f'geen match; XML heeft {len(xmlrows)} TextLines';continue
   x['coords'],x['baseline']=g['coords'],g['baseline']
   x['_geom_diag']=f'PAGE Coords via {method}; XML={Path(xp).name}; XML-lines={len(xmlrows)}'
   c.execute("update lines set coords=?,baseline=? where id=?",(g['coords'],g['baseline'],x['id']));changed+=1
  if changed:c.commit()
 except Exception as e:
  for x in lines:x['_geom_diag']=f'XML fout: {e}'

def payload(pid):
 _pt0=time.perf_counter();_pt=[]
 def _mark(label):
  nonlocal _pt0
  _now=time.perf_counter();_pt.append((label,_now-_pt0));_pt0=_now
 c=viewer_con();p=c.execute('select * from pages where id=?',(pid,)).fetchone();_mark('DB page'); inv=(p['inventory_id'] or page_inventory(p['jpg'],p['xml']) or CASE.name).strip(); mr=c.execute("select * from inventory where upper(trim(identifier))=upper(trim(?))",(normalize_inventory_identifier(inv),)).fetchone(); meta=dict(mr or {});
 if not mr:
  # v29.419: inventory_register_rows is aanvullende metadata en ontbreekt
  # in sommige oudere projectdatabases, zoals project 85.
  has_regrows=c.execute("select 1 from sqlite_master where type='table' and name='inventory_register_rows'").fetchone()
  if has_regrows:
   rr=c.execute("select * from inventory_register_rows where upper(trim(identifier))=upper(trim(?)) order by case when trim(series_code)=trim(?) then 0 else 1 end,register_code limit 1",(normalize_inventory_identifier(inv),str(NOTARY_NO))).fetchone()
   meta=dict(rr or {})
  else:
   _ilog('PAGE',f'inventory_register_rows ontbreekt; registermetadata overgeslagen inventaris={inv}')
 meta['_requested_identifier']=inv;_mark('DB metadata'); lines=[dict(x) for x in c.execute('select * from lines where page_id=? order by seq',(pid,))];ensure_page_line_geometry(c,p,lines);_mark('DB regels');order,polys,iw,ih=xmlinfo(p);_mark('XML/geometrie')
 # Geometrische leesvolgorde binnen de fysieke pagina.
 # Bewaar seq als bronregelnummer, voeg read_seq toe voor scherm/aktevolgorde.
 lines.sort(key=lambda x:(order.get(x.get('region_id'),999999),x.get('y1',0),x.get('x1',0),x.get('seq',0)))
 for _n,_x in enumerate(lines,1):_x['read_seq']=_n
 kinds,stats=classify(lines,order);_mark('classify regions');lineclasses=classify_lines(lines,order,kinds);_mark('classify regels')
 # v29.419: gebruik de reeds tijdens akteberekening opgeslagen pagina-analyse.
 # Dit voorkomt bij ieder openen opnieuw de dure begin-, datum- en buurpagina-analyse.
 cached=page_snapshot_readonly(c,pid);_mark('opgeslagen analyse')
 # v29.634: projecten die vóór de onafhankelijke page_analysis_cache zijn opgebouwd
 # kunnen wel correcte region-types/deeds hebben, maar géén compatibele paginasnapshot.
 # Sinds v29.419 doet de snelle viewer dan bewust geen live begindetectie meer, waardoor
 # Beginbewijs/Bewijsmatrix volledig verdwijnt. Bouw zo'n ONTBREKENDE snapshot daarom
 # éénmalig op bij eerste openen; volgende keren blijft de snelle readonly-cache gelden.
 if not cached:
  try:
   _ilog('BEGIN-MATRIX',f'pagina={pid} geen opgeslagen paginasnapshot; eenmalig beginbewijs/bewijsmatrix opbouwen')
   repaired=page_snapshot_cache(c,pid,force=True)
   if repaired:
    cached=repaired
    _ilog('BEGIN-MATRIX',f'pagina={pid} paginasnapshot opgebouwd en opgeslagen; regions={len(cached)}')
   else:
    _ilog('BEGIN-MATRIX',f'pagina={pid} paginasnapshot opbouwen gaf geen regions')
   _mark('ontbrekende beginmatrix opbouwen')
  except Exception as _e:
   _ilog('BEGIN-MATRIX',f'pagina={pid} opbouwen mislukt: {_e}')
 # v29.620: de bewijsmatrix hoort bij IEDER inhoudelijk tekstblok, niet alleen
 # bij regions die uiteindelijk als 'begin' zijn geclassificeerd. Oudere/overgenomen
 # snapshots kunnen dus Type=Begin/Tekst correct bewaren maar het begin-object of de
 # feitelijke matrixlijst missen. Dat gaf in de viewer wel het juiste Type, maar geen
 # (gevulde) Beginbewijs/Bewijsmatrix-presentatie.
 # Controleer daarom zowel begin- als tekstregions op een werkelijk bruikbare matrix.
 def _viewer_matrix_ok(_r):
  _b=(_r.get('begin') or {}) if isinstance(_r,dict) else {}
  _m=_b.get('matrix')
  return isinstance(_m,list) and len(_m)>=8 and any(isinstance(_x,dict) and _x.get('key')=='pattern' for _x in _m)
 _missing_matrix=[r for r in (cached or []) if r.get('kind') in ('begin','text') and not _viewer_matrix_ok(r)]
 if cached and _missing_matrix:
  try:
   _kinds=','.join(str(r.get('kind') or '?') for r in _missing_matrix[:8])
   _ilog('BEGIN-MATRIX',f'pagina={pid} herstel nodig: {len(_missing_matrix)} inhoudelijke region(s) zonder gevulde matrix [{_kinds}]')
   repaired=page_snapshot_cache(c,pid,force=True)
   if repaired:
    cached=repaired
    _left=[r for r in cached if r.get('kind') in ('begin','text') and not _viewer_matrix_ok(r)]
    _ilog('BEGIN-MATRIX',f'pagina={pid} snapshot opnieuw opgebouwd en opgeslagen; ontbrekend na herstel={len(_left)}')
   _mark('beginmatrix snapshot herstellen')
  except Exception as _e:
   _ilog('BEGIN-MATRIX',f'pagina={pid} herstel mislukt: {_e}')
 if cached:
  # Reeds opgeslagen paginasnapshot: direct gebruiken.
  begins={r.get('rid'):r.get('begin',{}) for r in cached if r.get('rid')}
  for r in cached:
   if r.get('rid') and r.get('kind'): kinds[r['rid']]=r['kind']
 else:
  # v29.419 SNELLE VIEWER:
  # Tijdens gewoon bladeren NOOIT opnieuw de dure begin-/datum-/buurpagina-analyse
  # uitvoeren. Aktegrenzen en aktegegevens zijn al opgeslagen in deeds/deed_pages.
  # Een expliciete herberekening blijft page_snapshot_cache() gebruiken.
  begins={}

 for x in lines:
  lc=lineclasses.get(x.get('line_id',''),{'kind':'text','reason':[]});x['line_kind']=lc['kind'];x['line_reason']=lc['reason']
 # v29.419: groepeer regels EENMAAL per TextRegion.
 # Oud: voor iedere region opnieuw alle regels scannen (O(regions * lines));
 # op complexe pagina's liep dat op tot 15-30 seconden.
 by={}
 for x in lines:
  by.setdefault(x.get('region_id'),[]).append(x)
 # Laat het TextRegion-overzicht de definitieve regelclassificatie volgen.
 for rid in list(kinds):
  rr=by.get(rid,[])
  if not rr: continue
  lk=[x.get('line_kind','text') for x in rr]
  if all(k=='margin' for k in lk):
   kinds[rid]='margin'
  elif kinds.get(rid)=='signature':
   ns=sum(1 for k in lk if k=='signature')
   if ns < max(2, int(len(lk)*0.70)):
    st=stats.get(rid,{})
    if st.get('begin'):
     kinds[rid]='begin'
    elif st.get('long_ratio',0) >= .50:
     kinds[rid]='text'
    else:
     kinds[rid]='other'
 _mark('regionclassificatie verfijnen')
 # v29.419: als de pagina-analyse al in page_analysis_cache staat, is die leidend.
 # Lees tijdens gewoon bladeren NIET opnieuw corrections uit SQLite. Op sommige pagina's
 # kon juist die extra DB-read tientallen seconden wachten op een gelijktijdige writer.
 # De opgeslagen snapshot bevat de reeds toegepaste definitieve region-kind en beginanalyse.
 cached_by_rid={r.get('rid'):r for r in cached if r.get('rid')} if cached else {}
 if cached:
  corr={}
 else:
  corr={x['region_id']:x['kind'] for x in c.execute('select * from corrections where page_id=?',(pid,))}
  kinds.update(corr)
 _mark('correcties/snapshot toepassen')
 # v29.462: handmatige splitsingen kunnen midden in een TextRegion beginnen.
 # Leg die grens als expliciet beginbewijs over de opgeslagen automatische analyse heen.
 manual_bounds=[]
 try:
  manual_bounds=[dict(x) for x in c.execute('select deed_no,start_region_id,start_line_id,start_line_seq,start_text from deed_manual_boundaries where inventory_id=? and start_page_id=? order by deed_no',(inv,pid))]
 except sqlite3.Error: pass
 manual_by_region={str(x.get('start_region_id') or ''):x for x in manual_bounds if x.get('start_region_id')}
 for x in lines:
  hits=[m for m in manual_bounds if (m.get('start_line_id') and m.get('start_line_id')==x.get('line_id')) or (not m.get('start_line_id') and int(m.get('start_line_seq') or -1)==int(x.get('seq') or -2))]
  if hits:
   x['manual_deed_starts']=[deed_no_label(m['deed_no']) for m in hits]
 regs=[]
 for rid in sorted(by,key=lambda r:order.get(r,999999)):
  rs=by[rid];s=stats.get(rid,{})
  cr=cached_by_rid.get(rid,{})
  b=(cr.get('begin') if cr else None) or begins.get(rid,{})
  mb=manual_by_region.get(str(rid))
  if mb:
   b=dict(b or {})
   b.update({'candidate':True,'certainty':'HANDMATIG','score':99,'matrix_score':99,'matrix_level':'HANDMATIG','matrix_conclusion':'NIEUWE AKTE · HANDMATIGE SPLITSING','matrix_explanation':f"Akte {deed_no_label(mb['deed_no'])} begint handmatig bij regel {mb.get('start_line_seq') or '?'}: {str(mb.get('start_text') or '')[:100]}",'manual_split':True,'manual_deed_no':deed_no_label(mb['deed_no']),'manual_line_seq':mb.get('start_line_seq')})
  if cr:
   kind=('begin' if mb else (cr.get('kind') or kinds.get(rid,'other')))
   corrected=False
  else:
   kind=kinds.get(rid,'other');corrected=(rid in corr)
   # Alleen zonder opgeslagen snapshot is de live begindetectie nog nodig.
   if not corrected and b.get('candidate'): kind='begin'
  regs.append({'region_id':rid,'nr':order.get(rid,0),'kind':kind,'corrected':corrected,'count':len(rs),'long_pct':round(100*s.get('long',0)),'patterns':s.get('begin',[])+s.get('end',[]),'sample':' '.join((x.get('text') or '') for x in rs)[:240],'begin_evidence':b})
 # v29.621 DIAGNOSE: log exact wat regionoverzicht naar de browser stuurt.
 # Geen analyse/herstel: uitsluitend observatie van type en begin/matrix-structuur.
 for _dr in regs:
  _be=_dr.get('begin_evidence')
  if isinstance(_be,dict):
   _mx=_be.get('matrix')
   _mx_type=type(_mx).__name__
   _mx_len=len(_mx) if isinstance(_mx,(list,dict,tuple)) else 0
   if isinstance(_mx,dict):
    _mx_keys=','.join(str(k) for k in list(_mx.keys())[:20])
   elif isinstance(_mx,list):
    _mx_keys=','.join(str(x.get('key','?')) for x in _mx[:20] if isinstance(x,dict))
   else:
    _mx_keys=''
   _be_keys=','.join(str(k) for k in list(_be.keys())[:30])
  else:
   _mx_type='none';_mx_len=0;_mx_keys='';_be_keys=''
  _ilog('REGION-DIAG',f"pagina={pid} region={_dr.get('nr')} rid={_dr.get('region_id')} type={_dr.get('kind')} begin_evidence={'ja' if isinstance(_be,dict) and bool(_be) else 'nee'} be_keys=[{_be_keys}] matrix_type={_mx_type} matrix_len={_mx_len} matrix_keys=[{_mx_keys}]")
 _mark('regionoverzicht')
 # v29.487: Amsterdam IIIF gebruikt de bestands-/scannaam uitsluitend als sleutel
 # voor project_scan_links/amsterdam_scans.sqlite. Zoek dan NOOIT in de lokale JPG-map.
 _jpg_mode,_scan_db=_image_source_settings()
 if _jpg_mode=='local':
  j=find(JPG,p['jpg'],p['scan'],{'.jpg','.jpeg'})
  imgname=(j.name if j else Path(p['jpg'] or '').name)
  _mark('lokale JPG zoekactie')
 else:
  imgname=Path(p['jpg'] or '').name or str(p['scan'] or '')
  _mark('Amsterdam IIIF sleutel')
 # v29.497: lever de JPG/IIIF-bronmetadata meteen mee in dezelfde pagina-payload.
 # Gebruik hiervoor dezelfde reeds geopende project-DB-verbinding; geen tweede HTTP-request
 # en geen aparte SQLite-connectie tijdens het tekenen van de pagina.
 image_info={'source':'Lokale/NAS JPG' if _jpg_mode=='local' else 'Amsterdam IIIF','requested_width':800,'requested_name':imgname}
 if _jpg_mode=='local':
  _lp=JPG/imgname if imgname else None
  image_info.update({'local_path':str(_lp) if _lp else '', 'exists':bool(_lp and _lp.exists())})
 else:
  try:
   _meta_t0=time.perf_counter()
   _raw=Path(str(imgname or '')).name;_m=re.search(r'(\d+)(?!.*\d)',Path(_raw).stem);_pos=int(_m.group(1)) if _m else None
   _ilog('IIIF-META',f'START bestand={_raw} inventaris={inv} positie={_pos} mode={_jpg_mode}')
   _row=None
   _proj_t0=time.perf_counter()
   if _pos is not None and c.execute("select 1 from sqlite_master where type='table' and name='project_scan_links'").fetchone():
    _row=c.execute("""select asset_id,bestandsnaam,iiif_info from project_scan_links
                      where toegang=? and upper(trim(inventaris))=upper(trim(?)) and positie=? limit 1""",('5075',str(inv),_pos)).fetchone()
   _ilog('IIIF-META',f'project_scan_links resultaat={"GEVONDEN" if _row else "NIET GEVONDEN"} tijd={time.perf_counter()-_proj_t0:.3f}s')
   # v29.545: een projectkopie is handig maar niet verplicht. Als de link nog niet
   # in project_scan_links staat, lees dezelfde scan direct uit de ingestelde centrale
   # scandatabase. Zo bevat /api/page altijd het echte asset-ID wanneer dat beschikbaar is.
   if not _row and _pos is not None:
    try:
     _cent_t0=time.perf_counter();_ilog('IIIF-META',f'centrale scandatabase lookup START bestand={_raw}')
     _cr=_central_scan_row(imgname)
     _ilog('IIIF-META',f'centrale scandatabase lookup resultaat={"GEVONDEN" if _cr else "NIET GEVONDEN"} tijd={time.perf_counter()-_cent_t0:.3f}s')
     if _cr:_row=_cr
    except Exception as _ce:
     image_info['lookup_error']=str(_ce);_ilog('IIIF-META',f'centrale scandatabase lookup FOUT {type(_ce).__name__}: {_ce}')
   if _row:
    _get=(lambda k: _row.get(k)) if isinstance(_row,dict) else (lambda k: _row[k])
    _aid=str(_get('asset_id') or '').strip()
    _iiif_url=f'https://id.archief.amsterdam/resources/iiif/3/{quote(_aid,safe="")}/full/800,/0/default.jpg' if _aid else ''
    _info_url=f'https://id.archief.amsterdam/resources/iiif/3/{quote(_aid,safe="")}/info.json' if _aid else ''
    image_info.update({'access':'5075','inventory':str(inv),'position':_pos,'asset_id':_aid,
      'amsterdam_filename':str(_get('bestandsnaam') or ''),'iiif_info':str(_get('iiif_info') or ''),
      'image_url':_iiif_url})
    _ilog('IIIF-META',f'asset={_aid or "GEEN"}')
    _ilog('IIIF-META',f'info.json={_info_url or "GEEN"}')
    _ilog('IIIF-META',f'image-request={_iiif_url or "GEEN"}')
   else:
    image_info.update({'access':'5075','inventory':str(inv),'position':_pos,'error':'Geen IIIF-scanlink gevonden in project of centrale scandatabase'})
    _ilog('IIIF-META',f'GEEN assetkoppeling voor bestand={_raw} inventaris={inv} positie={_pos}')
   _ilog('IIIF-META',f'KLAAR totale bronmetadata={time.perf_counter()-_meta_t0:.3f}s')
  except Exception as _e:
   image_info['error']=str(_e);_ilog('IIIF-META',f'FOUT {type(_e).__name__}: {_e}')
 _mark('JPG bronmetadata')
 d=dict(p);d.update(lines=lines,regions_data=regs,polygons=polys,inventory=meta,image_w=iw,image_h=ih,image_url='/image?name='+quote(imgname) if imgname else '',image_source_info=image_info)
 c.close();_mark('JSON voorbereiden');_total=sum(x[1] for x in _pt);_ilog('PAGE-TIMING',f"id={pid} total={_total:.3f}s · "+' · '.join(f'{a}={b:.3f}s' for a,b in _pt));return d
HTML=Path(__file__).with_name('viewer.html').read_text(encoding='utf-8')
THUMB_DIR=Path(__file__).resolve().parent/'thumb_cache'
THUMB_DIR.mkdir(exist_ok=True)
_thumb_locks={}
_thumb_locks_guard=threading.Lock()

def _inventory_image_counts(c,invs):
 xmls={inv:{} for inv in invs}
 for row in c.execute("select distinct inventory_id,xml,scan from pages where trim(coalesce(xml,''))<>''"):
  inv=row['inventory_id']
  if inv not in xmls:continue
  name=PureWindowsPath(row['xml']).name.casefold()
  if not name:continue
  pos=str(row['scan'] or '').strip()
  xmls[inv].setdefault(name,set()).update([int(pos)] if pos.isdecimal() else [])
 by_key={str(inv).strip().upper():inv for inv in invs}
 positions={inv:set() for inv in invs}
 meta=json.loads(PROJECT_INFO.read_text(encoding='utf-8')) if PROJECT_INFO.is_file() else {}
 access=str(meta.get('accession') or '5075')
 def collect(connection,table):
  keys=sorted({str(inv).strip() for inv in invs}|set(by_key)|{key.lower() for key in by_key})
  for offset in range(0,len(keys),500):
   batch=keys[offset:offset+500]
   markers=','.join('?' for _ in batch)
   for inv,pos in connection.execute(f"""select inventaris,positie from {table}
       where toegang=? and inventaris in ({markers}) and trim(coalesce(asset_id,''))<>''""",(access,*batch)):
    target=by_key.get(str(inv or '').strip().upper())
    if target is not None and str(pos if pos is not None else '').isdigit():
     positions[target].add(int(pos))
 if c.execute("select 1 from sqlite_master where type='table' and name='project_scan_links'").fetchone():
  collect(c,'project_scan_links')
 central=str(meta.get('scan_db_path') or '').strip()
 central_read=False
 if central and Path(central).is_file():
  try:
   with closing(sqlite3.connect(Path(central).resolve().as_uri()+'?mode=ro',uri=True,timeout=3)) as db:
    collect(db,'scans');central_read=True
  except sqlite3.Error as err:_ilog('STATISTIEKEN-IIIF',f'Centrale scanlinks niet leesbaar: {err}')
 counts={}
 for inv,files in xmls.items():
  linked=sum(bool(scans & positions[inv]) for scans in files.values())
  counts[inv]={'xml_files':len(files),'iiif_links':len(positions[inv]),'xml_without_iiif':len(files)-linked}
 return counts,central_read

def _image_source_settings():
 """Actuele beeldbroninstellingen van het actieve project.
 v29.542: IIIF kan een lokale/NAS JPG-map als automatische offline fallback hebben.
 """
 try:
  d=json.loads(PROJECT_INFO.read_text(encoding='utf-8')) if PROJECT_INFO.exists() else {}
 except Exception:d={}
 return (str(d.get('jpg_source_mode') or 'iiif').lower(),str(d.get('scan_db_path') or '').strip())

def _local_image_path(name):
 """Vind dezelfde scan in de per-project ingestelde lokale JPG-map."""
 try:
  d=json.loads(PROJECT_INFO.read_text(encoding='utf-8')) if PROJECT_INFO.exists() else {}
 except Exception:d={}
 root=str(d.get('jpg_root') or '').strip()
 if not root:return None
 p=Path(root)/Path(unquote(str(name or ''))).name
 return p if p.is_file() else None

def sync_project_scan_links(scan_db_path=None):
 """Kopieer de Amsterdam-scanlinks van dit project naar project.db voor overdraagbaarheid."""
 mode,configured=_image_source_settings();dbpath=str(scan_db_path or configured or '').strip()
 if not dbpath or not Path(dbpath).is_file():return {'copied':0,'needed':0,'missing':0}
 pc=con()
 pc.execute("""CREATE TABLE IF NOT EXISTS project_scan_links(
  toegang TEXT NOT NULL,inventaris TEXT NOT NULL,positie INTEGER NOT NULL,
  asset_id TEXT,bestandsnaam TEXT,iiif_info TEXT,bijgewerkt TEXT,
  PRIMARY KEY(toegang,inventaris,positie))""")
 pages=pc.execute("select distinct inventory_id,jpg,scan from pages").fetchall();needed=set()
 for p in pages:
  inv=str(p['inventory_id'] or inventory_from_filename(p['jpg'] or '') or '').strip()
  raw=Path(str(p['jpg'] or p['scan'] or '')).name;m=re.search(r'(\d+)(?!.*\d)',Path(raw).stem)
  if inv and m:needed.add((inv,int(m.group(1))))
 cc=sqlite3.connect(f'file:{Path(dbpath).as_posix()}?mode=ro',uri=True,timeout=10);cc.row_factory=sqlite3.Row
 copied=missing=0;stamp=time.strftime('%Y-%m-%d %H:%M:%S')
 for inv,pos in sorted(needed):
  r=cc.execute("select asset_id,iiif_info,bestandsnaam from scans where toegang=? and upper(trim(inventaris))=upper(trim(?)) and positie=? limit 1",('5075',inv,pos)).fetchone()
  if not r:missing+=1;continue
  pc.execute("""insert into project_scan_links values(?,?,?,?,?,?,?)
   on conflict(toegang,inventaris,positie) do update set asset_id=excluded.asset_id,bestandsnaam=excluded.bestandsnaam,iiif_info=excluded.iiif_info,bijgewerkt=excluded.bijgewerkt""",
   ('5075',inv,pos,r['asset_id'],r['bestandsnaam'],r['iiif_info'],stamp));copied+=1
 pc.commit();cc.close();pc.close()
 _ilog('SCAN-LINKS',f'projectkopie: {copied}/{len(needed)} links, ontbrekend={missing}')
 return {'copied':copied,'needed':len(needed),'missing':missing}

def _ensure_central_scan_index(dbpath):
 """v29.575: maak/controleer index voor snelle centrale inventarislookup."""
 key=str(Path(dbpath).resolve()).lower()
 with _IIIF_CENTRAL_INDEX_LOCK:
  if key in _IIIF_CENTRAL_INDEX_CHECKED:return
  t0=time.perf_counter()
  try:
   c=sqlite3.connect(str(dbpath),timeout=120)
   usable=False
   for ix in c.execute("PRAGMA index_list('scans')").fetchall():
    try:
     cols=[r[2] for r in c.execute(f'PRAGMA index_info("{ix[1]}")').fetchall()]
     if cols[:2]==['toegang','inventaris']:usable=True;break
    except Exception:pass
   if not usable:
    _ilog('IIIF-INDEX',f'centrale index ontbreekt; aanmaken START pad={dbpath}')
    c.execute("CREATE INDEX IF NOT EXISTS idx_scans_toegang_inventaris_positie ON scans(toegang,inventaris,positie)");c.commit()
    _ilog('IIIF-INDEX',f'centrale index AANGEMAAKT tijd={time.perf_counter()-t0:.3f}s')
   else:_ilog('IIIF-INDEX',f'bruikbare centrale index aanwezig tijd={time.perf_counter()-t0:.3f}s')
   c.close()
  except Exception as e:_ilog('IIIF-INDEX',f'indexcontrole/aanmaak niet mogelijk: {e}')
  finally:_IIIF_CENTRAL_INDEX_CHECKED.add(key)

def _central_scan_row(name):
 """Amsterdam-scanmetadata: projectkopie eerst; centrale DB per inventaris in één keer cachen."""
 _csr0=time.perf_counter();mode,dbpath=_image_source_settings()
 _ilog('IIIF-LOOKUP',f'START name={Path(str(name)).name} scan_db={dbpath or "NIET INGESTELD"}')
 raw=Path(unquote(str(name or ''))).name
 inv=inventory_from_filename(raw)
 m=re.search(r'(\d+)(?!.*\d)',Path(raw).stem)
 if not inv or not m:return None
 pos=int(m.group(1));access='5075'; invs=str(inv).strip(); invu=invs.upper()
 cache_key=(access,invu,pos); inv_key=(access,invu)
 with _IIIF_SCAN_LOOKUP_CACHE_LOCK:
  if cache_key in _IIIF_SCAN_LOOKUP_CACHE:
   cached=_IIIF_SCAN_LOOKUP_CACHE[cache_key]
   _ilog('IIIF-LOOKUP',f'RAM-CACHE {"HIT" if cached else "MISS"} inventaris={inv} positie={pos}')
   return dict(cached) if cached else None
 try:
  # v29.575: project_scan_links is leidend. Alleen een kale read-only verbinding:
  # geen con(), schema-migraties of centrale Amsterdam-DB wanneer de projectlink bestaat.
  _pc0=time.perf_counter();pc=sqlite3.connect(f'file:{Path(DB).as_posix()}?mode=ro',uri=True,timeout=2);pc.row_factory=sqlite3.Row
  _ilog('IIIF-LOOKUP',f'project DB snelle read tijd={time.perf_counter()-_pc0:.3f}s')
  has_links=pc.execute("select 1 from sqlite_master where type='table' and name='project_scan_links'").fetchone()
  row=None
  if has_links:
   row=pc.execute("""select asset_id,iiif_info,bestandsnaam,NULL as jpg_local_path
                    from project_scan_links where toegang=? and inventaris=? and positie=? limit 1""",
                 (access,invs,pos)).fetchone()
   if not row:
    row=pc.execute("""select asset_id,iiif_info,bestandsnaam,NULL as jpg_local_path
                     from project_scan_links where toegang=? and upper(trim(inventaris))=? and positie=? limit 1""",
                  (access,invu,pos)).fetchone()
  pc.close()
  if row:
   result=dict(row)
   with _IIIF_SCAN_LOOKUP_CACHE_LOCK:_IIIF_SCAN_LOOKUP_CACHE[cache_key]=result
   _ilog('IIIF-LOOKUP',f'project_scan_links HIT totaal={time.perf_counter()-_csr0:.3f}s');return result
 except Exception as e:_ilog('IIIF',f'project-scanlink fout: {e}')
 if not dbpath or not Path(dbpath).exists():
  _ilog('IIIF-LOOKUP',f'centrale DB ontbreekt/niet ingesteld totaal={time.perf_counter()-_csr0:.3f}s');return None
 # Single-flight per proces: voorkom twee gelijktijdige dure queries voor hetzelfde inventarisnummer.
 with _IIIF_INVENTORY_LOAD_LOCK:
  with _IIIF_SCAN_LOOKUP_CACHE_LOCK:
   if cache_key in _IIIF_SCAN_LOOKUP_CACHE:
    cached=_IIIF_SCAN_LOOKUP_CACHE[cache_key];_ilog('IIIF-LOOKUP',f'RAM-CACHE HIT na wachten inventaris={inv} positie={pos}')
    return dict(cached) if cached else None
   already=inv_key in _IIIF_INVENTORY_CACHE_DONE
  if not already:
   try:
    _ensure_central_scan_index(dbpath)
    _cc0=time.perf_counter();cc=sqlite3.connect(f'file:{Path(dbpath).as_posix()}?mode=ro',uri=True,timeout=10);cc.row_factory=sqlite3.Row
    _ilog('IIIF-LOOKUP',f'centrale DB connect tijd={time.perf_counter()-_cc0:.3f}s pad={dbpath}')
    _q0=time.perf_counter()
    try:
     qp=cc.execute("EXPLAIN QUERY PLAN select positie,asset_id,iiif_info,bestandsnaam,jpg_local_path from scans where toegang=? and inventaris=? order by positie",(access,invs)).fetchall()
     _ilog('IIIF-LOOKUP','QUERY-PLAN '+ ' | '.join(str(tuple(x)) for x in qp))
    except Exception:pass
    rows=cc.execute("""select positie,asset_id,iiif_info,bestandsnaam,jpg_local_path from scans
                       where toegang=? and inventaris=? order by positie""",(access,invs)).fetchall()
    if not rows:
     rows=cc.execute("""select positie,asset_id,iiif_info,bestandsnaam,jpg_local_path from scans
                        where toegang=? and upper(trim(inventaris))=? order by positie""",(access,invu)).fetchall()
    cc.close()
    batch={}
    for r in rows:
     try: k=(access,invu,int(r['positie']))
     except Exception: continue
     batch[k]=dict(r)
    with _IIIF_SCAN_LOOKUP_CACHE_LOCK:
     _IIIF_SCAN_LOOKUP_CACHE.update(batch);_IIIF_INVENTORY_CACHE_DONE.add(inv_key)
    _ilog('IIIF-LOOKUP',f'INVENTARIS-CACHE inventaris={inv} scans={len(batch)} query={time.perf_counter()-_q0:.3f}s totaal={time.perf_counter()-_csr0:.3f}s')
    # Schrijf alle gevonden links in één transactie naar het project; volgende sessie is dan direct snel.
    if batch:
     try:
      stamp=time.strftime('%Y-%m-%d %H:%M:%S');pc=con()
      pc.executemany("""insert into project_scan_links(toegang,inventaris,positie,asset_id,bestandsnaam,iiif_info,bijgewerkt)
       values(?,?,?,?,?,?,?) on conflict(toegang,inventaris,positie) do update set
       asset_id=excluded.asset_id,bestandsnaam=excluded.bestandsnaam,iiif_info=excluded.iiif_info,bijgewerkt=excluded.bijgewerkt""",
       [(access,invs,k[2],v.get('asset_id'),v.get('bestandsnaam'),v.get('iiif_info'),stamp) for k,v in batch.items()])
      pc.commit();pc.close();_ilog('IIIF-LOOKUP',f'project_scan_links BATCH opgeslagen inventaris={inv} aantal={len(batch)}')
     except Exception as e:_ilog('IIIF-LOOKUP',f'project_scan_links batch opslaan mislukt: {e}')
   except Exception as e:
    _ilog('IIIF',f'centrale inventarislookup fout: {e}')
    with _IIIF_SCAN_LOOKUP_CACHE_LOCK:_IIIF_INVENTORY_CACHE_DONE.add(inv_key)
 with _IIIF_SCAN_LOOKUP_CACHE_LOCK:
  result=_IIIF_SCAN_LOOKUP_CACHE.get(cache_key)
 _ilog('IIIF-LOOKUP',f'centrale resultaat={"HIT" if result else "MISS"} totaal={time.perf_counter()-_csr0:.3f}s')
 return dict(result) if result else None

def _image_info(name, requested_width=2200):
 """Metadata voor hover-info; doet geen beeldaanvraag."""
 mode,dbpath=_image_source_settings()
 raw=Path(unquote(str(name or ''))).name
 info={'source':'Lokale/NAS JPG' if mode=='local' else 'Amsterdam IIIF (lokale JPG fallback)',
       'requested_width':int(requested_width or 2200),'requested_name':raw}
 if mode=='local':
  p=JPG/raw
  info.update({'local_path':str(p),'exists':p.exists()})
  return info
 row=_central_scan_row(raw)
 if not row:
  info['error']='Geen koppeling gevonden in centrale scandatabase'
  return info
 inv=inventory_from_filename(raw)
 m=re.search(r'(\d+)(?!.*\d)',Path(raw).stem)
 pos=int(m.group(1)) if m else None
 inst,access=_archive_identity(raw,raw);access=access or '5075'
 aid=str(row.get('asset_id') or '').strip()
 info.update({'access':access,'inventory':str(inv or ''),'position':pos,
              'asset_id':aid,'amsterdam_filename':str(row.get('bestandsnaam') or ''),
              'iiif_info':str(row.get('iiif_info') or ''),
              'image_url':f'https://id.archief.amsterdam/resources/iiif/3/{quote(aid,safe="")}/full/{int(requested_width or 2200)},/0/default.jpg' if aid else ''})
 return info

def _cached_image_actual_source(name,maxw=800):
 mode,_=_image_source_settings()
 if mode=='local':return 'local'
 raw=Path(unquote(str(name or ''))).name
 maxw=max(400,min(2200,int(maxw or 800)))
 key=re.sub(r'[^A-Za-z0-9_.-]+','_',Path(raw).stem)+f'_IIIF_{maxw}.jpg'
 tp=THUMB_DIR/key;sp=tp.with_suffix(tp.suffix+'.source')
 try:
  if sp.exists():return sp.read_text(encoding='ascii').strip()
 except Exception:pass
 return 'unknown'

def _iiif_bytes(name,maxw=1800):
 row=_central_scan_row(name)
 if not row:
  _ilog('IIIF-REQUEST',f'{Path(str(name)).name}: GEEN scanrecord/asset-koppeling; geen request uitgevoerd')
  return None
 aid=str(row.get('asset_id') or '').strip()
 if not aid:
  _ilog('IIIF-REQUEST',f'{Path(str(name)).name}: scanrecord zonder asset_id; geen request uitgevoerd')
  return None
 w=max(400,min(3000,int(maxw or 1800)))
 info_url=f'https://id.archief.amsterdam/resources/iiif/3/{quote(aid,safe="")}/info.json'
 url=f'https://id.archief.amsterdam/resources/iiif/3/{quote(aid,safe="")}/full/{w},/0/default.jpg'
 # v29.560: diagnostiek bewust volledig in de serverconsole zodat dezelfde URL
 # letterlijk in browser/Postman kan worden nagespeeld. info.json wordt hier niet
 # extra opgevraagd: alleen de echte image-request hieronder wordt uitgevoerd.
 _ilog('IIIF-REQUEST',f'bestand={Path(str(name)).name} asset={aid} width={w}')
 _ilog('IIIF-REQUEST',f'info.json (referentie, niet opgevraagd): {info_url}')
 _ilog('IIIF-REQUEST',f'GET {url}')
 try:
  req=urllib.request.Request(url,headers={'User-Agent':f'Akteherkenning/{APP_VERSION}','Accept':'image/jpeg,image/*;q=0.9'})
  with urllib.request.urlopen(req,timeout=45) as r:
   status=getattr(r,'status',None) or r.getcode()
   ctype=str(r.headers.get('Content-Type') or '')
   data=r.read()
   _ilog('IIIF-RESPONSE',f'HTTP {status} · {ctype or "geen content-type"} · {len(data)} bytes · {url}')
   return data
 except urllib.error.HTTPError as e:
  _ilog('IIIF-ERROR',f'HTTP {e.code} {getattr(e,"reason","")} · {url}')
  return None
 except urllib.error.URLError as e:
  _ilog('IIIF-ERROR',f'NETWERK/URL {e.reason!r} · {url}')
  return None
 except Exception as e:
  _ilog('IIIF-ERROR',f'{type(e).__name__}: {e} · {url}')
  return None

@lru_cache(maxsize=1024)
def iiif_scan_dimensions(asset_id):
 """Afmetingen van het volledige beeld, onafhankelijk van de thumbnail."""
 url=f'https://id.archief.amsterdam/resources/iiif/3/{quote(asset_id,safe="")}/info.json'
 request=urllib.request.Request(url,headers={'User-Agent':f'Akteherkenning/{APP_VERSION}'})
 with urllib.request.urlopen(request,timeout=6) as response:
  info=json.loads(response.read(1024*1024))
 width,height=int(info['width']),int(info['height'])
 if width<=0 or height<=0:raise ValueError('Ongeldige IIIF-afmetingen')
 return width,height

def scan_basename(value):
 return PureWindowsPath(str(value or '').strip()).name

def page_word_geometry(path):
 """Lees de afmetingen en woordpolygonen in de oorspronkelijke PAGE-schaal."""
 root=ET.parse(path).getroot()
 page=root if root.tag.rsplit('}',1)[-1]=='Page' else root.find('.//{*}Page')
 if page is None:return 0,0,[]
 width,height=int(page.get('imageWidth','0')),int(page.get('imageHeight','0'))
 words=[]
 def text_equiv(element):
  for tag in ('Unicode','PlainText'):
   for node in element.findall(f'{{*}}TextEquiv/{{*}}{tag}'):
    if value:=(node.text or '').strip():return value
  return ''
 for line_index,line in enumerate(page.findall('.//{*}TextLine')):
  tokens=[(word,text_equiv(word) or ''.join(text_equiv(glyph) for glyph in word.findall('{*}Glyph')))
          for word in line.findall('{*}Word')]
  text=text_equiv(line) or ' '.join(value for _,value in tokens if value)
  for word_index,(word,word_text) in enumerate(tokens):
   coords=word.find('{*}Coords')
   points=coords.get('points','') if coords is not None else ''
   if points and word_text:
    words.append({'text':word_text,'coords':points,'line_text':text,'line':line_index,'word':word_index})
 return width,height,words

@lru_cache(maxsize=24)
def _cached_page_word_geometry(path,modified,size):
 return page_word_geometry(path)

@lru_cache(maxsize=8)
def _scan_xml_directory(folder,modified):
 return {path.name.casefold():path for path in folder.iterdir()
         if path.suffix.casefold()=='.xml' and path.is_file()}

def _local_scan_word_geometry(name,xml):
 # Bestaande projecten bewaren soms een volledig pad buiten de huidige XML-map.
 saved=Path(xml) if xml else None
 stem=Path(name).stem
 names=([scan_basename(xml)] if xml else [])+[stem+suffix+'.xml' for suffix in ('','_page','-page','_xml','-xml')]
 names=list(dict.fromkeys(names))
 folders=list(dict.fromkeys((XML,CASE/'page',CASE/'xml')))
 def candidates():
  yield from (XML/n for n in names)
  if saved is not None:
   yield CASE/saved
  for folder in folders:
   try:
    if not folder.is_dir():continue
    files=_scan_xml_directory(folder,folder.stat().st_mtime_ns)
    yield from (files[n.casefold()] for n in names if n.casefold() in files)
   except OSError:
    continue
 seen=set();line_only=None
 for path in candidates():
  if path in seen:continue
  seen.add(path)
  try:
   stat=path.stat()
   width,height,words=_cached_page_word_geometry(path,stat.st_mtime_ns,stat.st_size)
   if width>0 and height>0:
    result=(path.name,width,height,words)
    if words:return result
    if line_only is None:line_only=result
  except (OSError,ET.ParseError,ValueError):
   continue
 return line_only

def _deed_scan_pages(conn,inventory,deed_no,deed):
 references=conn.execute("""select p.* from deed_pages dp join pages p on p.id=dp.page_id
                            where dp.inventory_id=? and dp.deed_no=? order by dp.seq""",(inventory,deed_no)).fetchall()
 names=dict.fromkeys(scan_basename(row['jpg']) for row in references if row['jpg'])
 manual=bool(names) and conn.execute(
  'select 1 from deed_manual_boundaries where inventory_id=? and deed_no=?',(inventory,deed_no)).fetchone()
 if not manual:
  legacy=dict.fromkeys(scan_basename(name) for name in re.split(r'[,;\n]+',str(deed['source_files'] or '')))
  legacy.update(names)
  legacy[scan_basename(deed['start_file'])]=None
  names=legacy
 for name in names:
  if Path(name).suffix.lower() not in {'.jpg','.jpeg','.jp2','.png'}:continue
  scan=sk(name)
  rows=[row for row in references if sk(row['scan'])==scan or scan_basename(row['jpg']).casefold()==name.casefold()]
  if not rows:
   rows=conn.execute('select * from pages where inventory_id=? and scan=? order by id',(inventory,scan)).fetchall()
  yield name,scan,rows,next((row['xml'] for row in rows if row['xml']),None)

def _line_belongs_to_deed(text,body):
 line=normalize_search_text(text).casefold()
 if line and f' {line} ' in body:return True
 stem=line.rstrip('-¬')
 return stem!=line and len(stem)>=8 and f' {stem}' in body

def _wordmark_text(text):
 text=unicodedata.normalize('NFD',str(text or '').lower())
 text=re.sub(r'[̀-ͯ]','',text)
 return re.sub(r'[^a-z0-9]+',' ',text).strip()

def _keyword_word_hits(words,terms,body):
 if not terms:return []
 prefixes={term[:m.start()] for term in terms for m in re.finditer(' ',term)}
 normalized=[_wordmark_text(word['text']) for word in words]
 matched=set()
 lines={}
 for i,word in enumerate(words):
  line=word['line_text']
  if line not in lines:lines[line]=_line_belongs_to_deed(line,body)
  if not lines[line] or not normalized[i]:continue
  candidate=normalized[i];j=i
  while True:
   if candidate in terms:matched.update(range(i,j+1))
   if candidate not in prefixes or j+1>=len(words):break
   following=words[j+1]
   if following['line']!=word['line'] or following['word']!=words[j]['word']+1 or not normalized[j+1]:break
   j+=1
   candidate+=' '+normalized[j]
 return [words[i] for i in sorted(matched)]

def _geometry_entity_terms(conn,inventory,deed_no,deed_uid):
 if _analysis_hash_status(conn,inventory,deed_no,'deed_ai_analysis')[0]=='stale':return []
 terms=[]
 for table,column in (('deed_ai_persons','naam'),('deed_ai_skippers','naam'),
                      ('deed_ai_ships','scheepsnaam'),('deed_ai_locations','naam'),('deed_ai_goods','naam')):
  rows=conn.execute(f"""select {column} from {table} where inventory_id=?
   and (deed_uid=? or (deed_uid is null and deed_no=?))""",(inventory,deed_uid,deed_no))
  terms.extend(row[0] for row in rows if row[0])
 return terms

def _page_pattern_hits(words,patterns,body):
 """Koppel het originele trefwoordpatroon aan de polygonen van de gelezen woordvorm."""
 if not patterns:return {}
 hits={}
 by_line={}
 for index,word in enumerate(words):
  by_line.setdefault(word['line'],[]).append((index,word))
 for tokens in by_line.values():
  line=tokens[0][1]['line_text']
  if not _line_belongs_to_deed(line,body):continue
  # Ontbrekende woorden/polygonen mogen delen van een regel niet aan elkaar plakken.
  text=''
  spans=[]
  last=None
  for index,word in tokens:
   if text:text+=(' ' if word['word']==last+1 else ' \x00 ')
   start=len(text)
   text+=word['text']
   spans.append((index,start,len(text)))
   last=word['word']
  for label,regex in patterns:
   for match in regex.finditer(text):
    if match.start()==match.end() or '\x00' in match.group():continue
    indices=tuple(i for i,start,end in spans if start<match.end() and end>match.start())
    if indices:hits.setdefault(indices,set()).add(label)
 return hits

def _read_word_payload(blob):
 try:return json.loads(zlib.decompress(blob))
 except (ValueError,TypeError,zlib.error):return []

def _word_geometry_tables(conn):
 return {row[0] for row in conn.execute("""select name from sqlite_master where type='table'
  and name in ('project_scan_dimensions','project_scan_words','deed_keyword_word_geometry')""")}

def _create_keyword_word_geometry(conn):
 conn.execute("""create table if not exists deed_keyword_word_geometry(
   inventory_id text not null,deed_no numeric not null,scan text not null,
   source_hash text not null,width integer not null,height integer not null,words blob not null,
   primary key(inventory_id,deed_no,scan))""")

def _stored_keyword_words(conn,inventory,deed_no,source_hash):
 return {row[0]:(row[1],row[2],_read_word_payload(row[3])) for row in conn.execute("""
  select scan,width,height,words from deed_keyword_word_geometry
  where inventory_id=? and deed_no=? and source_hash=?""",(inventory,deed_no,source_hash))}

def prepare_keyword_word_geometry(conn,inventory,deed_no,terms,deed,patterns=(),prefer_saved=False):
 if not deed:return []
 terms=list(terms)+_geometry_entity_terms(conn,inventory,deed_no,deed['deed_uid'])
 terms={value for term in terms if (value:=_wordmark_text(term))}
 patterns=[(label,_keyword_regex(label,whole)) for label,whole in patterns]
 if not terms and not patterns:return []
 tables=_word_geometry_tables(conn)
 source=str(deed['source_text'] or '')
 source_hash=hashlib.sha256(source.encode()).hexdigest()
 previous=_stored_keyword_words(conn,inventory,deed_no,source_hash) if 'deed_keyword_word_geometry' in tables else {}
 geometry=[]
 body=' '+normalize_search_text(_deed_body(source)).casefold()+' '
 for name,scan,_,xml in _deed_scan_pages(conn,inventory,deed_no,deed):
  local=None if prefer_saved and scan in previous else _local_scan_word_geometry(name,xml)
  from_xml=bool(local and local[1] and local[2] and local[3])
  if from_xml:
   _,width,height,words=local
  else:
   width,height,words=previous.get(scan,(0,0,[]))
   if not words and {'project_scan_words','project_scan_dimensions'}<=tables:
    legacy=conn.execute("""select d.width,d.height,w.words from project_scan_words w
      join project_scan_dimensions d using(inventory_id,scan) where w.inventory_id=? and w.scan=?""",(inventory,scan)).fetchone()
    if legacy:width,height,words=legacy[0],legacy[1],_read_word_payload(legacy[2])
  selected={id(word) for word in _keyword_word_hits(words,terms,body)}
  annotations={}
  for indices,labels in _page_pattern_hits(words,patterns,body).items():
   selected.update(id(words[i]) for i in indices)
   annotations.setdefault(indices[0],[]).extend({'term':label,'length':len(indices)} for label in sorted(labels))
  if not from_xml and scan in previous:
   # Een draagbaar project zonder XML behoudt de geverifieerde polygonen van deze akte.
   # De viewer filtert ze op de op dat moment getoonde termen.
   selected.update(id(word) for word in words)
  hits=[]
  for i,word in enumerate(words):
   if id(word) not in selected:continue
   item={**word,'keyword_hits':annotations.get(i,word.get('keyword_hits',[]))}
   hits.append(item)
  if hits and width>0 and height>0:
   payload=zlib.compress(json.dumps(hits,ensure_ascii=False,separators=(',',':')).encode(),level=3)
   geometry.append((inventory,deed_no,scan,source_hash,width,height,payload))
 return geometry

def write_keyword_word_geometry(conn,inventory,deed_no,geometry):
 _create_keyword_word_geometry(conn)
 conn.execute('delete from deed_keyword_word_geometry where inventory_id=? and deed_no=?',(inventory,deed_no))
 conn.executemany('insert or replace into deed_keyword_word_geometry values(?,?,?,?,?,?,?)',geometry)

def save_keyword_word_geometry(conn,inventory,deed_no,terms):
 deed=conn.execute('select source_files,start_file,source_text,deed_uid from deeds where inventory_id=? and deed_no=?',(inventory,deed_no)).fetchone()
 geometry=prepare_keyword_word_geometry(conn,inventory,deed_no,terms,deed,prefer_saved=True)
 write_keyword_word_geometry(conn,inventory,deed_no,geometry)

def make_portable_project(destination):
 """Maak een consistente SQLite-kopie met projectmetadata en Amsterdamse scanlinks."""
 with closing(sqlite3.connect(_context_db().resolve().as_uri()+'?mode=ro',uri=True)) as source, closing(sqlite3.connect(destination)) as target, target:
  source.backup(target)
  target.execute('pragma journal_mode=delete')
  target.execute('create table if not exists project_meta(key text primary key,value text)')
  target.execute("""create table if not exists project_scan_links(
    toegang text not null,inventaris text not null,positie integer not null,
    asset_id text,bestandsnaam text,iiif_info text,bijgewerkt text,primary key(toegang,inventaris,positie))""")
  target.execute("""create table if not exists project_scan_dimensions(
    inventory_id text not null,scan text not null,width integer not null,height integer not null,
    primary key(inventory_id,scan))""")
  target.execute("delete from project_scan_links where toegang='5075' and trim(coalesce(asset_id,''))=''")
  meta={key:ACTIVE[key] for key in ('notary_no','notary_name','archive_code','archive_name','accession','accession_name') if key in ACTIVE}
  meta['jpg_source_mode']='iiif'
  target.execute("insert or replace into project_meta values('deelbaar_project',?)",(json.dumps(meta,ensure_ascii=False),))
  needed={}
  unresolved=set()
  xml_files={path.name.casefold():path for path in XML.iterdir() if path.is_file() and path.suffix.lower()=='.xml'} if XML.is_dir() else {}
  for inv,jpg,xml in target.execute('select distinct inventory_id,jpg,xml from pages'):
   name=scan_basename(jpg)
   source_inv=inventory_from_filename(name)
   match=re.search(r'(\d+)(?!.*\d)',Path(name).stem)
   if not source_inv or not match or _archive_identity(name)[1]!='5075':
    unresolved.add(name or f'inventaris {inv} zonder scannaam')
    continue
   key=(source_inv.upper(),int(match.group(1)))
   needed[key]=name
   xp=xml_files.get(scan_basename(xml).casefold()) or xml_files.get(Path(name).with_suffix('.xml').name.casefold())
   if xp:
    try:
     with xp.open('rb') as stream:
      page=next((node for _,node in ET.iterparse(stream,events=('start',)) if node.tag.rsplit('}',1)[-1]=='Page'),None)
     if page is not None:
      width,height=int(page.get('imageWidth','0')),int(page.get('imageHeight','0'))
      if width>0 and height>0:
       target.execute('insert or replace into project_scan_dimensions values(?,?,?,?)',(inv,sk(name),width,height))
    except (OSError,ET.ParseError,ValueError):pass
  target.row_factory=sqlite3.Row
  available={row[1] for row in target.execute('pragma table_info(deed_keyword_analysis)')}
  fields=[f'gevonden_{category}_analyse' for category in KEYWORD_PATTERN_FILES if f'gevonden_{category}_analyse' in available]
  if fields:
   # Backfill bestaande analyses en converteer eventuele volledige woordbestanden uit v29.670.
   sql='select inventory_id,deed_no,'+','.join(fields)+' from deed_keyword_analysis order by inventory_id,deed_no'
   for row in target.execute(sql):
    save_keyword_word_geometry(target,row[0],row[1],(term for value in tuple(row)[2:] for term in (value or '').split(',')))
  legacy_words='project_scan_words' in _word_geometry_tables(target)
  if legacy_words:target.execute('drop table project_scan_words')
  present={(inv.strip().upper(),pos) for inv,pos in target.execute(
   "select inventaris,positie from project_scan_links where toegang='5075' and trim(coalesce(asset_id,''))<>''")}
  missing=set(needed)-present
  _,central_path=_image_source_settings()
  if missing and central_path and Path(central_path).is_file():
   stamp=time.strftime('%Y-%m-%d %H:%M:%S')
   with closing(sqlite3.connect(Path(central_path).resolve().as_uri()+'?mode=ro',uri=True)) as central:
    for inv in sorted({key[0] for key in missing}):
     rows=central.execute("""select positie,asset_id,bestandsnaam,iiif_info from scans
         where toegang=? and inventaris=? and trim(coalesce(asset_id,''))<>''""",('5075',inv)).fetchall()
     if not rows:
      rows=central.execute("""select positie,asset_id,bestandsnaam,iiif_info from scans
          where toegang=? and upper(trim(inventaris))=? and trim(coalesce(asset_id,''))<>''""",('5075',inv)).fetchall()
     for pos,asset,name,info in rows:
      if pos is None:continue
      key=(inv,int(pos))
      if key in missing:
       target.execute('insert or replace into project_scan_links values(?,?,?,?,?,?,?)',('5075',inv,key[1],asset,name,info,stamp))
       missing.remove(key)
  if missing or unresolved:
   examples=sorted({needed[key] for key in missing}|unresolved)[:5]
   raise ValueError(f'Voor {len(missing)+len(unresolved)} scans ontbreekt een overdraagbare IIIF-koppeling. '
                    f'Voorbeelden: {", ".join(examples)}. Controleer de centrale scandatabase via Bronnen.')
  if legacy_words:
   target.commit()
   target.execute('vacuum')

def deed_scan_geometry(conn,inventory,deed_no,deed):
 """Combineer precieze woordmarkeringen met de opgeslagen regelgeometrie."""
 source=str(deed['source_text'] or '')
 body=' '+normalize_search_text(_deed_body(source)).casefold()+' '
 tables=_word_geometry_tables(conn)
 source_hash=hashlib.sha256(source.encode()).hexdigest()
 cached=_stored_keyword_words(conn,inventory,deed_no,source_hash) if 'deed_keyword_word_geometry' in tables else {}
 pages=[]
 for name,scan,rows,xml in _deed_scan_pages(conn,inventory,deed_no,deed):
  words=[]
  lines=[]
  width=height=0
  if 'project_scan_dimensions' in tables:
   size=conn.execute('select width,height from project_scan_dimensions where inventory_id=? and scan=?',(inventory,scan)).fetchone()
   if size:width,height=size
  saved=cached.get(scan)
  local=None if saved and any('keyword_hits' in word for word in saved[2]) else _local_scan_word_geometry(name,xml)
  word_source=''
  xml_name=local[0] if local else ''
  if local and local[1] and local[2] and local[3]:
   _,width,height,words=local
   word_source='PAGE/XML'
  elif saved:
   width,height,words=saved
   word_source='project.db'
  elif local:
   _,xml_width,xml_height,_=local
   if xml_width and xml_height:width,height=xml_width,xml_height
  elif 'project_scan_words' in tables:
   stored=conn.execute('select words from project_scan_words where inventory_id=? and scan=?',(inventory,scan)).fetchone()
   if stored:words=_read_word_payload(stored[0]);word_source='project.db'
  matches={}
  for word in words:
   text=word['line_text']
   if text not in matches:matches[text]=_line_belongs_to_deed(text,body)
  words=[word for word in words if matches[word['line_text']]]
  seen=set()
  for row in rows:
   for line in conn.execute('select * from lines where page_id=? order by seq',(row['id'],)):
    text=line['text']
    if not _line_belongs_to_deed(text,body):continue
    coords=(line['coords'] or '') if 'coords' in line.keys() else ''
    if not coords:
     x1,y1,x2,y2=(line[k] for k in ('x1','y1','x2','y2'))
     if None in (x1,y1,x2,y2) or x2<=x1 or y2<=y1:continue
     coords=f'{x1},{y1} {x2},{y1} {x2},{y2} {x1},{y2}'
    key=(text,coords)
    if key not in seen:
     lines.append({'text':text,'coords':coords});seen.add(key)
  if lines and not (width and height) and _image_source_settings()[0]=='iiif':
   asset=(_central_scan_row(name) or {}).get('asset_id')
   if asset:
    try:width,height=iiif_scan_dimensions(asset)
    except (OSError,ValueError,KeyError,TypeError) as e:_ilog('IIIF-GEOMETRIE',f'{name}: {e}')
  if lines and not (width and height):
   local=_local_image_path(name)
   if local:
    try:
     with Image.open(local) as image:width,height=image.size
    except OSError:pass
  # Zonder betrouwbare schaal nooit de afmetingen van een verkleinde JPG gebruiken.
  pages.append({'jpg':name,'scan':scan,'xml':xml_name,
                'image_w':width,'image_h':height,'words':words,'lines':lines,
                'word_source':word_source,'xml_without_words':bool(local and not local[3] and not words)})
 return pages

def source_image_bytes(name,maxw=1800):
 mode,_=_image_source_settings()
 local=_local_image_path(name)
 if mode=='local':
  return local.read_bytes() if local else None
 # v29.542: IIIF primair; bij geen internet, timeout of ontbrekende IIIF-scan
 # automatisch terugvallen op de lokale/NAS JPG-map van dit project.
 data=_iiif_bytes(name,maxw)
 if data:return data
 if local:
  _ilog('JPG-FALLBACK',f'{Path(str(name)).name}: IIIF niet beschikbaar, lokale JPG gebruikt')
  return local.read_bytes()
 return None

def thumb_bytes(name,maxw=1400):
 mode,_=_image_source_settings()
 if mode=='iiif':
  # Cache Amsterdam-IIIF thumbnails lokaal. Hierdoor is terug-/vooruitbladeren
  # na de eerste aanvraag vrijwel direct en hoeft dezelfde scan niet opnieuw
  # van Amsterdam opgehaald te worden.
  maxw=max(400,min(2200,int(maxw or 800)))
  raw=Path(unquote(str(name or ''))).name
  key=re.sub(r'[^A-Za-z0-9_.-]+','_',Path(raw).stem)+f'_IIIF_{maxw}.jpg'
  tp=THUMB_DIR/key;sp=tp.with_suffix(tp.suffix+'.source')
  # v29.559: een oude lokale fallback mag de IIIF-cache niet blijvend vergiftigen.
  # Alleen een cachebestand dat aantoonbaar uit IIIF komt wordt direct hergebruikt.
  if tp.exists():
   try:
    if (not sp.exists()) or sp.read_text(encoding='ascii').strip()=='iiif':return tp.read_bytes()
    tp.unlink(missing_ok=True)
   except Exception:pass
  with _thumb_locks_guard:
   lock=_thumb_locks.setdefault(str(tp),threading.Lock())
  with lock:
   if tp.exists():
    try:
     if (not sp.exists()) or sp.read_text(encoding='ascii').strip()=='iiif':return tp.read_bytes()
     tp.unlink(missing_ok=True)
    except Exception:pass
   data=_iiif_bytes(raw,maxw)
   if data:
    try:
     tp.write_bytes(data);sp.write_text('iiif',encoding='ascii')
    except Exception as e:_ilog('IIIF',f'cache schrijven mislukt {tp.name}: {e}')
    return data
   local=_local_image_path(raw)
   if local:
    _ilog('JPG-FALLBACK',f'{raw}: IIIF thumbnail niet beschikbaar, lokale JPG gebruikt')
    # Marker wel bewaren voor correcte UI, lokale bytes niet onder de IIIF-cachenaam bewaren.
    try:sp.write_text('local',encoding='ascii')
    except Exception:pass
    try:
     from PIL import Image
     import io
     im=Image.open(local);im.thumbnail((maxw,maxw*3));buf=io.BytesIO();im.convert('RGB').save(buf,format='JPEG',quality=88);return buf.getvalue()
    except Exception:
     try:return local.read_bytes()
     except Exception:return None
   return None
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


CURRENT_LANGUAGE_RULES='regels v29.419'
AI_ANALYSIS_LOCK=threading.RLock()
AI_ANALYSIS_JOB={'running':False,'stop_requested':False,'done':0,'main_done':0,'wrak_done':0,'total':0,'errors':0,'current':'','message':'','workers':6,'last_errors':[],'scope':'all','maritime_only':True,'active':[],'timeout_seconds':180,'diag_version':'v29.615','phase':'idle','scan_done':0,'scan_total':0,'selected':0,'started_monotonic':0.0,'completion_times':[],'main_timing_count':0,'main_timing_sec':0.0,'wrak_timing_count':0,'wrak_timing_sec':0.0,'main_db_timing_count':0,'main_db_timing_sec':0.0,'wrak_db_timing_count':0,'wrak_db_timing_sec':0.0,'total_timing_count':0,'total_timing_sec':0.0,'main_http_count':0,'main_http_sec':0.0,'wrak_http_count':0,'wrak_http_sec':0.0,'main_db_connect_sec':0.0,'main_db_work_sec':0.0,'main_db_commit_sec':0.0,'wrak_db_connect_sec':0.0,'wrak_db_work_sec':0.0,'wrak_db_commit_sec':0.0,'phase_stats':{},'db_queue':0,'db_retries':0,'db_errors':0,'db_batches':0,'db_batch_items':0,'db_parts':{},'sqlite_diag':{}}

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
 data=_deepseek_post_json(payload,key,timeout)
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

def deepseek_analyze_deed(text,timeout_seconds=180,progress=None,selected_model=None,api_key=None):
 started_total=time.monotonic()
 deadline=started_total+max(30,int(timeout_seconds or 180))
 if progress: progress('hoofd_sleutel',attempt=0,model='',http_started=None)
 key=(api_key or '').strip() or deepseek_key()
 if not key:raise RuntimeError('Geen AI API-sleutel beschikbaar.')
 if progress: progress('hoofd_prompt',attempt=0,model='',http_started=None)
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
 requested_model=selected_model if selected_model in ('deepseek-flash','deepseek-v4-pro') else deepseek_selected_model()
 model=requested_model
 if progress: progress('hoofd_model_klaar',attempt=0,model=model,http_started=None)
 payload={'model':model,'messages':[{'role':'system','content':'Je bent een nauwkeurige archivaris voor vroegmoderne Nederlandse notariële bronnen. Antwoord uitsluitend in geldige JSON.'},{'role':'user','content':prompt}],'temperature':0.0,'max_tokens':5000,'stream':False,'thinking':{'type':'disabled'},'response_format':{'type':'json_object'}}
 if progress: progress('hoofd_payload_klaar',attempt=0,model=model,http_started=None)
 last=None
 for attempt in range(3):
  try:
   remaining=deadline-time.monotonic()
   if remaining<=0:raise TimeoutError('AI-analyse timeout')
   _http_t0=time.monotonic()
   if progress: progress('hoofdanalyse_http',attempt=attempt+1,model=model,http_started=_http_t0)
   data=_deepseek_post_json(payload,key,max(5,min(60,remaining)))
   _http_elapsed=time.monotonic()-_http_t0
   if progress: progress('hoofdanalyse_response',attempt=attempt+1,model=model,http_started=None,http_elapsed=_http_elapsed)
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
LM_ANALYSIS_JOB={'running':False,'stop_requested':False,'done':0,'total':0,'errors':0,'lm_errors':0,'db_errors':0,'db_retries':0,'saved':0,'repaired':0,'retried':0,'current':'','message':'','workers':1,'last_errors':[],'scope':'all','active':[],'timeout_seconds':300,'chunk_size':1500,'started_monotonic':0.0,'completion_times':[],'timing_count':0,'timing_prepare_sec':0.0,'timing_lm_sec':0.0,'timing_protect_sec':0.0,'timing_ui_sec':0.0,'timing_call_setup_sec':0.0,'timing_db_queue_sec':0.0,'timing_db_write_sec':0.0,'lm_requests':0,'lm_request_sec':0.0,'lm_full_deeds':0,'lm_fallback_deeds':0,'lm_fallback_requests':0,'lm_main_requests':0,'lm_json_repair_requests':0,'lm_extra_requests':0,'lm_model_fetches':0,'lm_model_fetch_sec':0.0,'lm_length_finishes':0,'timing_worker_wait_sec':0.0,'lm_prompt_sec':0.0,'lm_payload_sec':0.0,'lm_postprocess_sec':0.0,'lm_settings_sec':0.0,'lm_request_build_sec':0.0,'lm_response_decode_sec':0.0,'timing_active_snapshot_sec':0.0}

def lmstudio_base_url():
 c=con();r=c.execute("select value from project_meta where key='lmstudio_base_url'").fetchone();c.close();return (r[0] if r and r[0] else 'http://127.0.0.1:1234/v1').rstrip('/')
def lmstudio_model():
 c=con();r=c.execute("select value from project_meta where key='lmstudio_model'").fetchone();c.close();return (r[0] if r else '') or ''
def lmstudio_full_rewrite():
 c=con();r=c.execute("select value from project_meta where key='lmstudio_full_rewrite'").fetchone();c.close();return str((r[0] if r else '0') or '0').strip().lower() in ('1','true','yes','y','ja')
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
 # v29.419: bewaar ruwe modeluitvoer van mislukte JSON lokaal voor diagnose.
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

def _lm_chunked_analyze(text,model,timeout_seconds=300,chunk_size=None,base_url=None,full_rewrite=None):
 # v29.419: fallback is exact ingestelde tekengrootte; geen volledige akte/eerdere chunks meesturen.
 if chunk_size is None: chunk_size=lmstudio_chunk_size()
 chunk_size=max(500,min(12000,int(chunk_size)))
 if base_url is None: base_url=lmstudio_base_url()
 if full_rewrite is None: full_rewrite=lmstudio_full_rewrite()
 initial=[str(text or '')[i:i+chunk_size] for i in range(0,len(str(text or '')),chunk_size)] or ['']
 stats={'repaired':0,'retried':0,'requests':0,'request_sec':0.0,'main_requests':0,'json_repair_requests':0,'extra_requests':0,'prompt_sec':0.0,'payload_sec':0.0,'postprocess_sec':0.0,'settings_sec':0.0,'request_build_sec':0.0,'response_decode_sec':0.0}
 def post(body,kind='main'):
  _t=time.monotonic();stats['requests']+=1
  if kind=='repair':stats['json_repair_requests']+=1
  elif kind=='extra':stats['extra_requests']+=1
  else:stats['main_requests']+=1
  _p0=time.monotonic();encoded=json.dumps(body,ensure_ascii=False).encode();stats['payload_sec']+=time.monotonic()-_p0
  _rb0=time.monotonic();req=urllib.request.Request(base_url+'/chat/completions',data=encoded,headers={'Content-Type':'application/json','Accept':'application/json'},method='POST');stats['request_build_sec']+=time.monotonic()-_rb0
  try:
   _h0=time.monotonic()
   with urllib.request.urlopen(req,timeout=max(30,int(timeout_seconds or 300))) as r:raw_bytes=r.read()
   stats['request_sec']+=time.monotonic()-_h0
   _d0=time.monotonic();decoded=raw_bytes.decode();stats['response_decode_sec']+=time.monotonic()-_d0;_j0=time.monotonic();data=json.loads(decoded);stats['postprocess_sec']+=time.monotonic()-_j0;return data
  except urllib.error.HTTPError as e:
   stats['request_sec']+=time.monotonic()-_h0
   try:detail=e.read().decode('utf-8','replace').strip()
   except Exception:detail=''
   err=RuntimeError(f'LM Studio HTTP {e.code}: {detail or e.reason}');err.http_code=e.code;err.detail=detail;raise err
 _pr0=time.monotonic()
 instruction=('Analyseer ALLEEN dit tekstdeel. Compact JSON: '
  '{"Samenvatting":"1 korte zin","Datum":"indien duidelijk","Type Akte":"indien duidelijk",'
  '"Personen":[{"naam":"","rol":"","beroep":""}],"Locaties":[{"naam":"","moderne_naam":""}]'+(',"Moderne Nederlandse hertaling":"volledige hertaling van dit tekstdeel"' if full_rewrite else '')+'}. '
  'Verzin niets. Geen markdown. TEKSTDEEL:\n')
 stats['prompt_sec']+=time.monotonic()-_pr0
 def piece(ch):
  # Belangrijk: de request bevat uitsluitend compacte instructie + deze ene chunk.
  body={'model':model,'messages':[{'role':'user','content':instruction+ch}], 'temperature':0.0,'max_tokens':(2200 if full_rewrite else 300),'stream':False}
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
    _lm_log_bad_json(raw,f'v29.419-fallback chars={len(ch)}')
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
 rewrite='\n\n'.join(str(o.get('Moderne Nederlandse hertaling') or '').strip() for o in results if str(o.get('Moderne Nederlandse hertaling') or '').strip())
 merged={'Samenvatting':' '.join(summaries[:3]),'Datum':dates[0] if dates else '','Type Akte':types[0] if types else 'anders','Personen':people,'Locaties':locs,
  'Bedrijven en Organisaties':[],'Kunstvoorwerpen':[],'Boedel en Testament':[],'Goederen':[],'Schepen':[],'Schippers':[],'Reisroute':[],'Scheepsincident':[],'Type Schip':[],'Afmetingen':[],'Lasten':[],'Incident Locatie':[],'Scheepswerf of Scheepsbouw':[],
  'Moderne Nederlandse hertaling':rewrite,'Analyse Status':f"LM Studio analyse {'met volledige hertaling' if lmstudio_full_rewrite() else 'zonder hertaling'}; fallback in {len(results)} tekstdelen van maximaal {chunk_size} tekens.",'_lm_chunked':True,'_lm_chunks':len(results)}
 return merged,model,bool(stats['repaired']),bool(stats['retried']),{'fallback':True,'requests':stats['requests'],'request_sec':stats['request_sec'],'chunks':len(results),'main_requests':stats['main_requests'],'json_repair_requests':stats['json_repair_requests'],'extra_requests':stats['extra_requests'],'prompt_sec':stats['prompt_sec'],'payload_sec':stats['payload_sec'],'postprocess_sec':stats['postprocess_sec'],'settings_sec':stats['settings_sec'],'request_build_sec':stats['request_build_sec'],'response_decode_sec':stats['response_decode_sec']}

def lmstudio_analyze_deed(text,timeout_seconds=300,resolved_model='',base_url=None,full_rewrite=None,chunk_size=None):
 callstats={'requests':0,'request_sec':0.0,'main_requests':0,'json_repair_requests':0,'extra_requests':0,'length_finishes':0,'prompt_sec':0.0,'payload_sec':0.0,'postprocess_sec':0.0,'settings_sec':0.0,'request_build_sec':0.0,'response_decode_sec':0.0}
 model=str(resolved_model or lmstudio_model() or '').strip()
 if base_url is None: base_url=lmstudio_base_url()
 if full_rewrite is None: full_rewrite=lmstudio_full_rewrite()
 if chunk_size is None: chunk_size=lmstudio_chunk_size()
 if not model:
  models=lmstudio_models()
  if not models:raise RuntimeError('LM Studio is bereikbaar, maar er is geen geladen model gevonden.')
  model=models[0]
 _set0=time.monotonic();full_rewrite=bool(full_rewrite);callstats['settings_sec']+=time.monotonic()-_set0
 _pr0=time.monotonic()
 prompt=('Analyseer deze vroegmoderne notariële akte. Geef uitsluitend compact geldig JSON met: '
  '"Samenvatting", "Datum", "Type Akte", "Personen", "Locaties"'+(', "Moderne Nederlandse hertaling"' if full_rewrite else '')+'. '
  'Samenvatting maximaal 3 korte zinnen. Type Akte zo specifiek mogelijk. '
  'Personen=[{"naam":"historische naam","rol":"rol in akte","beroep":"alleen indien expliciet"}]. '
  'Locaties=[{"naam":"historische naam","moderne_naam":"voorzichtige normalisering"}]. '+
  ('Maak in "Moderne Nederlandse hertaling" een VOLLEDIGE, goed leesbare moderne Nederlandse hertaling van de HELE akte. Behoud alle feiten, namen, bedragen, data en onzekerheden; sla niets over en voeg niets toe. ' if full_rewrite else 'Geen hertaling. ')+
  'Geen uitleg buiten JSON, verzin niets.\nAKTE:\n'+str(text or ''))
 callstats['prompt_sec']+=time.monotonic()-_pr0
 payload={'model':model,'messages':[{'role':'system','content':'Alleen geldig JSON. Volg alle gevraagde velden volledig.'},{'role':'user','content':prompt}], 'temperature':0.0,'max_tokens':(5000 if full_rewrite else 900),'stream':False}
 def post(body,kind='main'):
  _t=time.monotonic();callstats['requests']+=1
  if kind=='repair':callstats['json_repair_requests']+=1
  elif kind=='extra':callstats['extra_requests']+=1
  else:callstats['main_requests']+=1
  _p0=time.monotonic();encoded=json.dumps(body,ensure_ascii=False).encode();callstats['payload_sec']+=time.monotonic()-_p0
  _rb0=time.monotonic();req=urllib.request.Request(base_url+'/chat/completions',data=encoded,headers={'Content-Type':'application/json','Accept':'application/json'},method='POST');callstats['request_build_sec']+=time.monotonic()-_rb0
  try:
   _h0=time.monotonic()
   with urllib.request.urlopen(req,timeout=max(30,int(timeout_seconds or 300))) as r:raw_bytes=r.read()
   callstats['request_sec']+=time.monotonic()-_h0
   _d0=time.monotonic();decoded=raw_bytes.decode();callstats['response_decode_sec']+=time.monotonic()-_d0;_j0=time.monotonic();data=json.loads(decoded);callstats['postprocess_sec']+=time.monotonic()-_j0;return data
  except urllib.error.HTTPError as e:
   callstats['request_sec']+=time.monotonic()-_h0
   try:detail=e.read().decode('utf-8','replace').strip()
   except Exception:detail=''
   err=RuntimeError(f'LM Studio HTTP {e.code}: {detail or e.reason}');err.http_code=e.code;err.detail=detail;raise err
 try:
  try:data=post(payload)
  except RuntimeError as e:
   if _lm_context_overflow(e):
    rr=list(_lm_chunked_analyze(text,model,timeout_seconds,chunk_size,base_url,full_rewrite));rr[4]['requests']+=callstats['requests'];rr[4]['request_sec']+=callstats['request_sec'];rr[4]['main_requests']+=callstats['main_requests'];rr[4]['json_repair_requests']+=callstats['json_repair_requests'];rr[4]['extra_requests']+=callstats['extra_requests'];rr[4]['prompt_sec']=rr[4].get('prompt_sec',0)+callstats['prompt_sec'];rr[4]['payload_sec']=rr[4].get('payload_sec',0)+callstats['payload_sec'];rr[4]['postprocess_sec']=rr[4].get('postprocess_sec',0)+callstats['postprocess_sec'];rr[4]['settings_sec']=rr[4].get('settings_sec',0)+callstats['settings_sec'];rr[4]['request_build_sec']=rr[4].get('request_build_sec',0)+callstats['request_build_sec'];rr[4]['response_decode_sec']=rr[4].get('response_decode_sec',0)+callstats['response_decode_sec'];return tuple(rr)
   raise
  _post0=time.monotonic()
  choice=(data.get('choices') or [{}])[0]
  if str(choice.get('finish_reason') or '').strip().lower()=='length':callstats['length_finishes']+=1
  raw=(choice.get('message') or {}).get('content','');out=_ai_json_content(raw)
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
  out['Analyse Status']=('LM Studio analyse met volledige moderne Nederlandse hertaling.' if full_rewrite else 'LM Studio snelle basisanalyse zonder hertaling.')
  callstats['postprocess_sec']+=time.monotonic()-_post0
  return out,str(data.get('model') or model),repaired,False,{'fallback':False,'requests':callstats['requests'],'request_sec':callstats['request_sec'],'chunks':0,'main_requests':callstats['main_requests'],'json_repair_requests':callstats['json_repair_requests'],'extra_requests':callstats['extra_requests'],'length_finishes':callstats.get('length_finishes',0),'prompt_sec':callstats['prompt_sec'],'payload_sec':callstats['payload_sec'],'postprocess_sec':callstats['postprocess_sec'],'settings_sec':callstats['settings_sec'],'request_build_sec':callstats['request_build_sec'],'response_decode_sec':callstats['response_decode_sec']}
 except RuntimeError as e:
  if _lm_context_overflow(e):
   rr=list(_lm_chunked_analyze(text,model,timeout_seconds,chunk_size,base_url,full_rewrite));rr[4]['requests']+=callstats['requests'];rr[4]['request_sec']+=callstats['request_sec'];rr[4]['main_requests']+=callstats['main_requests'];rr[4]['json_repair_requests']+=callstats['json_repair_requests'];rr[4]['extra_requests']+=callstats['extra_requests'];rr[4]['prompt_sec']=rr[4].get('prompt_sec',0)+callstats['prompt_sec'];rr[4]['payload_sec']=rr[4].get('payload_sec',0)+callstats['payload_sec'];rr[4]['postprocess_sec']=rr[4].get('postprocess_sec',0)+callstats['postprocess_sec'];rr[4]['settings_sec']=rr[4].get('settings_sec',0)+callstats['settings_sec'];rr[4]['request_build_sec']=rr[4].get('request_build_sec',0)+callstats['request_build_sec'];rr[4]['response_decode_sec']=rr[4].get('response_decode_sec',0)+callstats['response_decode_sec'];return tuple(rr)
  raise

_AI_SUCCESS_STATUSES=('ok','success','succes','successful','done','gereed')

def _lm_skip_analysis(status,provider,overwrite_local=False):
 return (str(status or '').strip().lower() in _AI_SUCCESS_STATUSES
         and not (overwrite_local and str(provider or '').strip().lower()=='lm studio'))

def _lm_analysis_rows(c,scope='all',inventory_id='',selected_items=None):
 where=[];args=[]
 if scope!='selected':
  where.append("""exists(select 1 from deed_keyword_analysis k where k.inventory_id=d.inventory_id
   and (k.deed_uid=d.deed_uid or (k.deed_uid is null and k.deed_no=d.deed_no))
   and upper(trim(coalesce(k.maritiem_analyse,'')))='N')""")
 if scope=='inventory':where.append('d.inventory_id=?');args.append(str(inventory_id))
 elif scope=='selected':
  pairs=[]
  for x in (selected_items or []):
   try:
    inv=str(x.get('inventory_id') or '')
    if inv:pairs.append((inv,deed_no_value(x.get('deed_no'))))
   except Exception:continue
  if not pairs:return []
  # Een expliciete selectie mag ook maritieme akten bevatten.
  where.append('(d.inventory_id,d.deed_no) in (values '+','.join('(?,?)' for _ in pairs)+')')
  for inv,no in pairs:args.extend([inv,no])
 rows=c.execute("""select d.inventory_id,d.deed_no,d.source_text,ai.status,ai.provider from deeds d
  left join deed_ai_analysis ai on ai.rowid=coalesce(
   (select a.rowid from deed_ai_analysis a where a.inventory_id=d.inventory_id and a.deed_no=d.deed_no
    and (a.deed_uid=d.deed_uid or a.deed_uid is null)),
   (select a.rowid from deed_ai_analysis a where a.inventory_id=d.inventory_id and a.deed_uid=d.deed_uid
    order by a.rowid desc limit 1))
  where """+' and '.join(where)+' order by d.inventory_id,d.deed_no',args)
 return [r for r in rows if str(r['source_text'] or '').strip()]

def lm_analysis_candidates(scope='all',inventory_id='',selected_items=None,skip_existing=True,overwrite_local=False):
 with closing(con()) as c:
  return [(r['inventory_id'],deed_no_value(r['deed_no']),_deed_body(r['source_text']))
          for r in _lm_analysis_rows(c,scope,inventory_id,selected_items)
          if not skip_existing or not _lm_skip_analysis(r['status'],r['provider'],overwrite_local)]

def _successful_ai_analysis_exists(inv,no,overwrite_local=False):
 with closing(con()) as c:
  r=c.execute("select status,provider from deed_ai_analysis where inventory_id=? and deed_no=?",(inv,no)).fetchone()
  return bool(r and _lm_skip_analysis(r['status'],r['provider'],overwrite_local))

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

def lm_analysis_job_run(jobs,workers,protect_existing=True,job_db=None,overwrite_local=False):
 active={};writeq=queue.Queue();producer_done=threading.Event()
 # v29.615: model één keer per lokale run bepalen.
 _mf0=time.monotonic()
 resolved_model=str(lmstudio_model() or '').strip()
 # v29.618: LM-instellingen één keer ophalen; workers openen hiervoor geen SQLite meer per akte/request.
 resolved_base_url=lmstudio_base_url()
 resolved_full_rewrite=lmstudio_full_rewrite()
 resolved_chunk_size=lmstudio_chunk_size()
 model_fetches=0
 if not resolved_model:
  models=lmstudio_models();model_fetches=1
  if not models:raise RuntimeError('LM Studio is bereikbaar, maar er is geen geladen model gevonden.')
  resolved_model=models[0]
 with LM_ANALYSIS_LOCK:
  LM_ANALYSIS_JOB['model']=resolved_model
  LM_ANALYSIS_JOB['lm_model_fetches']=model_fetches
  LM_ANALYSIS_JOB['lm_model_fetch_sec']=time.monotonic()-_mf0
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
 def one(job,submitted_at=None):
  _TASK_CONTEXT.db=str(job_db or DB)
  inv,no,text=job;_worker0=time.monotonic();worker_wait_sec=max(0.0,_worker0-float(submitted_at)) if submitted_at else 0.0
  # v29.615: bescherming is al tijdens de voorselectie toegepast.
  # Geen tweede SQLite-query meer vlak vóór iedere LM-aanroep.
  protect_sec=0.0
  started_at=time.monotonic()
  active[(inv,no)]=started_at
  # Bouw de snapshot buiten de globale status-lock.
  _as0=time.monotonic();active_now=active_snapshot();active_snapshot_sec=time.monotonic()-_as0
  current_text=f'{inv} akte {no}'
  message_text=f'Bezig met {inv} · akte {no} — LM Studio (hele akte; fallback {resolved_chunk_size} tekens; databasewrites via 1 writer)'
  _ui0=time.monotonic()
  with LM_ANALYSIS_LOCK:
   if LM_ANALYSIS_JOB['stop_requested']:
    active.pop((inv,no),None);return
   LM_ANALYSIS_JOB['active']=active_now
   LM_ANALYSIS_JOB['current']=current_text
   LM_ANALYSIS_JOB['message']=message_text
  ui_sec=time.monotonic()-_ui0
  try:
   # v29.615: voorbereiding uitgesplitst; LM-call zelf blijft ongewijzigd.
   _call0=time.monotonic()
   call_setup_sec=max(0.0,_call0-_worker0-protect_sec-ui_sec)
   prep_sec=protect_sec+ui_sec+call_setup_sec
   _lmt=time.monotonic()
   result,model,repaired,retried,lmstats=lmstudio_analyze_deed(text,300,resolved_model,resolved_base_url,resolved_full_rewrite,resolved_chunk_size);lm_sec=time.monotonic()-_lmt
   with LM_ANALYSIS_LOCK:
    LM_ANALYSIS_JOB['timing_count']+=1;LM_ANALYSIS_JOB['timing_prepare_sec']+=prep_sec;LM_ANALYSIS_JOB['timing_protect_sec']+=protect_sec;LM_ANALYSIS_JOB['timing_ui_sec']+=ui_sec;LM_ANALYSIS_JOB['timing_call_setup_sec']+=call_setup_sec;LM_ANALYSIS_JOB['timing_lm_sec']+=lm_sec;LM_ANALYSIS_JOB['lm_requests']+=int(lmstats.get('requests',0));LM_ANALYSIS_JOB['lm_request_sec']+=float(lmstats.get('request_sec',0));LM_ANALYSIS_JOB['lm_fallback_deeds']+=1 if lmstats.get('fallback') else 0;LM_ANALYSIS_JOB['lm_full_deeds']+=0 if lmstats.get('fallback') else 1;LM_ANALYSIS_JOB['lm_fallback_requests']+=int(lmstats.get('requests',0))-1 if lmstats.get('fallback') else 0;LM_ANALYSIS_JOB['lm_main_requests']+=int(lmstats.get('main_requests',0));LM_ANALYSIS_JOB['lm_json_repair_requests']+=int(lmstats.get('json_repair_requests',0));LM_ANALYSIS_JOB['lm_extra_requests']+=int(lmstats.get('extra_requests',0));LM_ANALYSIS_JOB['lm_length_finishes']+=int(lmstats.get('length_finishes',0));LM_ANALYSIS_JOB['timing_worker_wait_sec']+=worker_wait_sec;LM_ANALYSIS_JOB['lm_prompt_sec']+=float(lmstats.get('prompt_sec',0));LM_ANALYSIS_JOB['lm_payload_sec']+=float(lmstats.get('payload_sec',0));LM_ANALYSIS_JOB['lm_postprocess_sec']+=float(lmstats.get('postprocess_sec',0));LM_ANALYSIS_JOB['lm_settings_sec']+=float(lmstats.get('settings_sec',0));LM_ANALYSIS_JOB['lm_request_build_sec']+=float(lmstats.get('request_build_sec',0));LM_ANALYSIS_JOB['lm_response_decode_sec']+=float(lmstats.get('response_decode_sec',0));LM_ANALYSIS_JOB['timing_active_snapshot_sec']+=active_snapshot_sec
   writeq.put((inv,no,result,model,repaired,retried,time.monotonic()))
  except Exception as e:
   with LM_ANALYSIS_LOCK:
    LM_ANALYSIS_JOB['lm_errors']+=1;LM_ANALYSIS_JOB['errors']+=1;LM_ANALYSIS_JOB['last_errors']=(LM_ANALYSIS_JOB['last_errors']+[f'{inv} akte {no}: LM Studio-fout: {type(e).__name__}: {e}'])[-8:]
   mark_complete()
  finally:
   active.pop((inv,no),None)
   active_now=active_snapshot()
   with LM_ANALYSIS_LOCK:
    LM_ANALYSIS_JOB['active']=active_now
 try:
  if workers == 1:
   for j in jobs:
    with LM_ANALYSIS_LOCK:
     if LM_ANALYSIS_JOB['stop_requested']:break
    one(j)
  else:
   with ThreadPoolExecutor(max_workers=workers) as ex:
    futures=[ex.submit(one,j,time.monotonic()) for j in jobs]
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

def deepseek_assess_wrak(text,timeout_seconds=45,progress=None,selected_model=None,api_key=None):
 if progress: progress('wrak_sleutel',attempt=0,model='',http_started=None)
 key=(api_key or '').strip() or deepseek_key()
 if not key:raise RuntimeError('Geen AI API-sleutel beschikbaar.')
 model=selected_model if selected_model in ('deepseek-flash','deepseek-v4-pro') else deepseek_selected_model()
 if progress: progress('wrak_model_klaar',attempt=0,model=model,http_started=None)
 if progress: progress('wrak_prompt',attempt=0,model=model,http_started=None)
 prompt='''Beoordeel uitsluitend of deze historische akte over een DAADWERKELIJK GEBEURD scheepsongeval gaat.
Geef uitsluitend JSON met precies deze twee velden: {"ai_wrak":"Y|N|?","ai_wrak_toelichting":"korte feitelijke reden"}.
Y = uit de akte blijkt dat een concreet schip werkelijk is vergaan, gezonken, gestrand, schipbreuk heeft geleden, vermist/verloren is of daadwerkelijk averij door een ongeval heeft opgelopen.
N = geen daadwerkelijk gebeurd scheepsongeval wordt gemeld.
? = de tekst is onvoldoende duidelijk.
ZEER BELANGRIJK: bevrachtingscontracten, assurantiepolissen, bodemerijakten en andere overeenkomsten noemen vergaan, stranden, averij, verlies en zeegevaren vaak alleen als contractuele clausule, risico of hypothetische mogelijkheid. Dat is ALTIJD N, tenzij dezelfde akte ondubbelzinnig zegt dat het ongeval werkelijk heeft plaatsgevonden.
Gebruik uitsluitend de akte; voeg geen externe kennis toe.

AKTE:
'''+text[:12000]
 if progress: progress('wrak_payload',attempt=0,model=model,http_started=None)
 payload={'model':model,'messages':[{'role':'system','content':'Je beoordeelt één vraag over een historische akte en antwoordt uitsluitend met geldig JSON.'},{'role':'user','content':prompt}],'temperature':0.0,'max_tokens':350,'stream':False,'thinking':{'type':'disabled'},'response_format':{'type':'json_object'}}
 try:
  _http_t0=time.monotonic()
  if progress: progress('wrak_http',attempt=1,model=model,http_started=_http_t0)
  data=_deepseek_post_json(payload,key,max(10,int(timeout_seconds or 45)))
  _http_elapsed=time.monotonic()-_http_t0
  if progress: progress('wrak_response',attempt=1,model=model,http_started=None,http_elapsed=_http_elapsed)
 except (TimeoutError,OSError):
  if model!='deepseek-flash':raise
  model='deepseek-v4-pro';payload['model']=model
  _http_t0=time.monotonic()
  if progress: progress('wrak_http',attempt=2,model=model,http_started=_http_t0)
  data=_deepseek_post_json(payload,key,max(10,int(timeout_seconds or 45)))
  _http_elapsed=time.monotonic()-_http_t0
  if progress: progress('wrak_response',attempt=2,model=model,http_started=None,http_elapsed=_http_elapsed)
 out=_ai_json_content(_deepseek_content(data))
 if not out:raise RuntimeError('AI-wrakbeoordeling gaf geen geldige JSON terug.')
 raw=str(out.get('ai_wrak') or out.get('AI Wrak') or '').strip().casefold()
 if raw in ('y','ja','yes','true','1'): verdict='Y'
 elif raw in ('n','nee','no','false','0'): verdict='N'
 else: verdict='?'
 reason=str(out.get('ai_wrak_toelichting') or out.get('AI Wrak Toelichting') or '').strip()
 return verdict,reason

def save_ai_wrak(inv,no,verdict,reason,db=None,do_commit=True):
 _t0=time.monotonic();_own_db=(db is None);c=(viewer_con() if _own_db else db);_t1=time.monotonic()
 c.execute('update deed_ai_analysis set ai_wrak=?,ai_wrak_toelichting=? where inventory_id=? and deed_no=?',(verdict,reason,inv,no));_t2=time.monotonic()
 if do_commit:c.commit()
 _t3=time.monotonic()
 if _own_db:c.close()
 return {'connect':_t1-_t0,'work':_t2-_t1,'commit':_t3-_t2,'total':_t3-_t0}

def _ai_analysis_candidate_scan(scope='all',inventory_id='',deed_no=None,maritime_only=True,selected_items=None,skip_existing=False,progress_cb=None,on_candidate=None):
 """v29.462: AI-selectie op permanente (inventory_id,deed_uid) + actuele bronhash.
 deed_no is alleen nog een zichtbare/legacy verwijzing en mag een andere UID nooit blokkeren.
 Bestaande legacy AI zonder hash blijft conservatief geldig wanneer hij aantoonbaar aan dezelfde UID hangt.
 """
 c=viewer_con();where=[];args=[]
 if scope=='inventory':where.append('d.inventory_id=?');args.append(str(inventory_id))
 elif scope=='selected':
  pairs=[]
  for x in (selected_items or []):
   try:pairs.append((str(x.get('inventory_id') or ''),deed_no_value(x.get('deed_no'))))
   except Exception:continue
  pairs=[x for x in pairs if x[0]]
  if not pairs:c.close();return [],{'found':0,'current':0,'new':0,'stale':0,'to_process':0}
  where.append('('+' or '.join('(d.inventory_id=? and d.deed_no=?)' for _ in pairs)+')')
  for inv,no in pairs:args.extend([inv,no])
  maritime_only=False
 elif scope=='deed':where.extend(['d.inventory_id=?','d.deed_no=?']);args.extend([str(inventory_id),deed_no_value(deed_no)])
 ws=(' where '+' and '.join(where)) if where else ''
 deeds=c.execute('select d.inventory_id,d.deed_no,d.deed_uid,d.content_hash,d.source_text from deeds d'+ws+' order by d.inventory_id,d.deed_no',args).fetchall()
 jobs=[];stats={'found':0,'current':0,'new':0,'stale':0,'to_process':0}
 okstatuses={'ok','success','succes','successful','done','gereed'}
 for _scan_i,d in enumerate(deeds,1):
  if progress_cb:
   try: progress_cb(_scan_i,len(deeds),len(jobs),stats)
   except Exception: pass
  inv=str(d['inventory_id'] or ''); no=deed_no_value(d['deed_no']); uid=d['deed_uid']; ch=str(d['content_hash'] or '').strip()
  # v29.475: AI-selectie mag uitsluitend de ACTUELE steekwoordenanalyse gebruiken.
  # Bij hernummeringen kunnen meerdere historische rijen dezelfde deed_uid hebben. Een kale
  # `limit 1` kon daardoor willekeurig een oude Maritiem=N rij pakken terwijl de viewer de
  # actuele (deed_uid + content_hash) rij met Maritiem=Y toonde.
  k=None; keyword_state='missing'
  if uid is not None and ch:
   k=c.execute('''select maritiem_analyse,analysis_source_hash,deed_no from deed_keyword_analysis
    where lower(trim(inventory_id))=lower(trim(?))
      and CAST(deed_uid AS INTEGER)=CAST(? AS INTEGER)
      and trim(coalesce(analysis_source_hash,''))=?
    order by analyse_datum desc,rowid desc limit 1''',(inv,uid,ch)).fetchone()
   if k is not None: keyword_state='current'
  # Alleen echte legacy-projecten zonder hashes mogen nog op deed_no terugvallen. Zodra de
  # huidige deed een content_hash heeft, is een oude/andere hash nooit geldige AI-invoer.
  if k is None and not ch:
   if uid is not None:
    k=c.execute('''select maritiem_analyse,analysis_source_hash,deed_no from deed_keyword_analysis
     where lower(trim(inventory_id))=lower(trim(?)) and CAST(deed_uid AS INTEGER)=CAST(? AS INTEGER)
     order by analyse_datum desc,rowid desc limit 1''',(inv,uid)).fetchone()
   if k is None:
    k=c.execute('''select maritiem_analyse,analysis_source_hash,deed_no from deed_keyword_analysis
     where lower(trim(inventory_id))=lower(trim(?)) and deed_no=? and deed_uid is null
     order by analyse_datum desc,rowid desc limit 1''',(inv,no)).fetchone()
   if k is not None: keyword_state='legacy'
  maritime=bool(k and str(k['maritiem_analyse'] or '').strip().upper()=='Y')
  if maritime_only and not maritime:
   if keyword_state!='current':
    _ilog('AI-OVERSLAAN',f'inv={inv} akte={deed_no_label(no)} uid={uid} reden=geen actuele steekwoordenanalyse voor huidige bronhash')
   continue
  body=_deed_body(d['source_text'] or '')
  if not str(d['source_text'] or '').strip():continue
  stats['found']+=1
  ai=None
  if uid is not None:
   ai=c.execute('select deed_no,deed_uid,status,analysis_source_hash from deed_ai_analysis where lower(trim(inventory_id))=lower(trim(?)) and CAST(deed_uid AS INTEGER)=CAST(? AS INTEGER) limit 1',(inv,uid)).fetchone()
  if ai is None:
   ai=c.execute('select deed_no,deed_uid,status,analysis_source_hash from deed_ai_analysis where lower(trim(inventory_id))=lower(trim(?)) and deed_no=? and deed_uid is null limit 1',(inv,no)).fetchone()
  reason='nieuw'; current=False
  if ai is not None:
   status=str(ai['status'] or '').strip().casefold(); ah=str(ai['analysis_source_hash'] or '').strip()
   if status in okstatuses and (not ah or not ch or ah==ch):
    current=True;reason='actueel'
   else:
    reason='verouderd'
  if current:
   stats['current']+=1
   if skip_existing:continue
  elif reason=='verouderd':stats['stale']+=1
  else:stats['new']+=1
  job=(inv,no,body); jobs.append(job)
  if on_candidate:
   try: on_candidate(job)
   except Exception: pass
  # v29.615: geen console-regel per geselecteerde akte.
  # De live selectievoortgang wordt al via scan_progress in de UI getoond.
 stats['to_process']=len(jobs)
 c.close();return jobs,stats

def ai_analysis_candidates(scope='all',inventory_id='',deed_no=None,maritime_only=True,selected_items=None,skip_existing=False):
 return _ai_analysis_candidate_scan(scope,inventory_id,deed_no,maritime_only,selected_items,skip_existing)[0]

def _reisroute_ingevuld(value):
 if isinstance(value,dict):return any(_reisroute_ingevuld(part) for part in value.values())
 if isinstance(value,list):return any(_reisroute_ingevuld(part) for part in value)
 if not isinstance(value,str):return False
 value=value.strip()
 if value.casefold() in ('','-','–','—','null','onbekend','niet vermeld','geen reisroute','n.v.t.'):return False
 if value.startswith(('[','{','"')):
  try:decoded=json.loads(value)
  except ValueError:return True  # Oudere analyses kunnen vrije tekst bevatten.
  return _reisroute_ingevuld(decoded)
 return True

def save_ai_analysis(inv,no,result,model,provider='DeepSeek',db=None,do_commit=True):
 def val(*keys):
  for k in keys:
   if k in result and result[k] not in (None,''):return result[k]
  return ''
 def txt(v):return json.dumps(v,ensure_ascii=False) if isinstance(v,(list,dict)) else str(v or '')
 _db_t0=time.monotonic();_own_db=(db is None);c=(viewer_con() if _own_db else db);_db_t1=time.monotonic();_parts={};_pt=time.monotonic()
 def mark(name):
  nonlocal _pt
  _now=time.monotonic();_parts[name]=_parts.get(name,0.0)+(_now-_pt);_pt=_now
 fields={'modern_nederlands':val('Moderne Nederlandse hertaling','Modern Nederlands','modern_nederlands'),'samenvatting':val('Samenvatting'),'datum':val('Datum'),'type_akte':val('Type Akte'),'goederen':val('Goederen'),'locaties':val('Locaties'),'scheepsnamen':val('Schepen','Scheepsnamen'),'schippers':val('Schippers'),'reisroute':val('Reisroute'),'scheepsincident':val('Scheepsincident'),'type_schip':val('Type Schip'),'afmetingen':val('Afmetingen'),'lasten':val('Lasten'),'incident_locatie':val('Incident Locatie'),'scheepswerf_of_scheepsbouw':val('Scheepswerf of Scheepsbouw'),'analyse_status':val('Analyse Status'),'ai_wrak':val('AI Wrak','ai_wrak'),'ai_wrak_toelichting':val('AI Wrak Toelichting','ai_wrak_toelichting')}
 # Normaliseer het AI-wrakoordeel zodat filters altijd Y/N/? kunnen gebruiken.
 raw_wrak=str(fields.get('ai_wrak') or '').strip().casefold()
 if raw_wrak in ('y','ja','yes','true','1'):fields['ai_wrak']='Y'
 elif raw_wrak in ('n','nee','no','false','0'):fields['ai_wrak']='N'
 elif raw_wrak in ('?','onzeker','unknown','twijfel','uncertain'):fields['ai_wrak']='?'
 else:fields['ai_wrak']='?' if raw_wrak else ''
 cols=','.join(fields);qs=','.join('?' for _ in fields)
 update=','.join(x+'=excluded.'+x for x in fields)
 sql=f"insert into deed_ai_analysis(inventory_id,deed_no,status,analyzed_at,provider,model,prompt_version,raw_json,{cols}) values(?,?,'ok',CURRENT_TIMESTAMP,?,?,'akten-ai-v5-wrakbeoordeling',?,{qs}) on conflict(inventory_id,deed_no) do update set status='ok',analyzed_at=CURRENT_TIMESTAMP,provider=excluded.provider,model=excluded.model,prompt_version=excluded.prompt_version,raw_json=excluded.raw_json,{update}"
 c.execute(sql,[inv,no,provider,model,json.dumps(result,ensure_ascii=False)]+[txt(v) for v in fields.values()]);dr=c.execute('select deed_uid,content_hash from deeds where inventory_id=? and deed_no=?',(inv,no)).fetchone();
 deed_uid=(dr['deed_uid'] if dr else None)
 if dr:c.execute('update deed_ai_analysis set deed_uid=?,analysis_source_hash=? where inventory_id=? and deed_no=?',(deed_uid,dr['content_hash'],inv,no))
 mark('hoofdrij')
 _x=time.monotonic();c.execute('delete from deed_ai_persons where inventory_id=? and deed_no=?',(inv,no));_parts['personen_delete']=time.monotonic()-_x
 _x=time.monotonic()
 persons=val('Personen') or []
 if isinstance(persons,dict):persons=[persons]
 if isinstance(persons,str):persons=[{'naam':x.strip()} for x in re.split(r'[,;\n]+',persons) if x.strip()]
 if not isinstance(persons,list):persons=[]
 person_rows=[]
 for i,pp in enumerate(persons,1):
  if isinstance(pp,dict):naam=str(pp.get('naam') or pp.get('name') or '').strip();ini=str(pp.get('initialen') or pp.get('initials') or '').strip();rol=str(pp.get('rol') or pp.get('role') or '').strip();modern=str(pp.get('moderne_naam') or pp.get('modern_name') or naam).strip();mini=str(pp.get('moderne_initialen') or pp.get('modern_initials') or ini).strip();mrol=str(pp.get('moderne_rol') or pp.get('modern_role') or rol).strip();beroep=str(pp.get('beroep') or pp.get('occupation') or '').strip();mberoep=str(pp.get('moderne_beroep') or pp.get('modern_occupation') or beroep).strip();plaats=str(pp.get('plaats') or pp.get('place') or '').strip();bron=str(pp.get('bronvermelding') or pp.get('source') or '').strip()
  else:naam=str(pp or '').strip();ini=rol=modern=mini=mrol=beroep=mberoep=plaats=bron=''
  person_rows.append((inv,no,i,naam,ini,rol,modern,mini,mrol,beroep,mberoep,plaats,bron,deed_uid))
 _parts['personen_voorbereiden']=time.monotonic()-_x
 _x=time.monotonic()
 if person_rows:c.executemany('insert into deed_ai_persons(inventory_id,deed_no,person_no,naam,initialen,rol,moderne_naam,moderne_initialen,moderne_rol,beroep,moderne_beroep,plaats,bronvermelding,deed_uid) values(?,?,?,?,?,?,?,?,?,?,?,?,?,?)',person_rows)
 _parts['personen_insert']=time.monotonic()-_x
 _parts['personen_insert_per_rij']=(_parts['personen_insert']/len(person_rows)) if person_rows else 0.0
 mark('personen')
 c.execute('delete from deed_ai_ships where inventory_id=? and deed_no=?',(inv,no))
 ships=val('Schepen','Scheepsnamen') or []
 if isinstance(ships,dict):ships=[ships]
 if isinstance(ships,str):ships=[{'scheepsnaam':x.strip()} for x in re.split(r'[,;\n]+',ships) if x.strip()]
 ship_index={}
 ship_rows=[]
 for i,ss in enumerate(ships,1):
  if isinstance(ss,dict):
   naam=str(ss.get('scheepsnaam') or ss.get('naam') or ss.get('name') or '').strip();modern=str(ss.get('moderne_scheepsnaam') or ss.get('modern_ship_name') or naam).strip()
  else:
   naam=str(ss or '').strip();modern=naam
  if not naam:continue
  ship_rows.append((inv,no,i,naam,modern));ship_index[naam.casefold()]=i
 if ship_rows:c.executemany('insert into deed_ai_ships(inventory_id,deed_no,ship_no,scheepsnaam,moderne_scheepsnaam) values(?,?,?,?,?)',ship_rows)
 mark('schepen')
 c.execute('delete from deed_ai_skippers where inventory_id=? and deed_no=?',(inv,no))
 skippers=val('Schippers') or []
 if isinstance(skippers,dict):skippers=[skippers]
 if isinstance(skippers,str):skippers=[{'naam':x.strip()} for x in re.split(r'[,;\n]+',skippers) if x.strip()]
 skipper_rows=[]
 for i,pp in enumerate(skippers,1):
  if not isinstance(pp,dict):continue
  naam=str(pp.get('naam') or pp.get('name') or '').strip();ini=str(pp.get('initialen') or pp.get('initials') or '').strip() or _ai_initials(naam);modern=str(pp.get('moderne_naam') or pp.get('modern_name') or naam).strip();mini=str(pp.get('moderne_initialen') or pp.get('modern_initials') or '').strip() or _ai_initials(modern);ship=str(pp.get('scheepsnaam') or pp.get('ship_name') or '').strip();ship_no=ship_index.get(ship.casefold()) if ship else None
  skipper_rows.append((inv,no,i,naam,ini,modern,mini,ship_no,ship))
 if skipper_rows:c.executemany('insert into deed_ai_skippers(inventory_id,deed_no,skipper_no,naam,initialen,moderne_naam,moderne_initialen,ship_no,scheepsnaam) values(?,?,?,?,?,?,?,?,?)',skipper_rows)
 mark('schippers')
 _x=time.monotonic();c.execute('delete from deed_ai_locations where inventory_id=? and deed_no=?',(inv,no));_parts['locaties_delete']=time.monotonic()-_x
 _x=time.monotonic()
 locations=val('Locaties') or []
 if not isinstance(locations,list):locations=[]
 location_rows=[]
 for i,ll in enumerate(locations,1):
  if isinstance(ll,dict):naam=str(ll.get('naam') or ll.get('locatie') or ll.get('name') or '').strip();modern=str(ll.get('moderne_naam') or ll.get('modern_name') or ll.get('moderne_locatie') or naam).strip()
  else:naam=str(ll or '').strip();modern=naam
  if naam:location_rows.append((inv,no,i,naam,modern or naam,deed_uid))
 _parts['locaties_voorbereiden']=time.monotonic()-_x
 _x=time.monotonic()
 if location_rows:c.executemany('insert into deed_ai_locations(inventory_id,deed_no,location_no,naam,moderne_naam,deed_uid) values(?,?,?,?,?,?)',location_rows)
 _parts['locaties_insert']=time.monotonic()-_x
 mark('locaties')
 _x=time.monotonic();c.execute('delete from deed_ai_goods where inventory_id=? and deed_no=?',(inv,no));_parts['goederen_delete']=time.monotonic()-_x
 _x=time.monotonic()
 goods=val('Goederen') or []
 if not isinstance(goods,list):goods=[]
 goods_rows=[]
 for i,gg in enumerate(goods,1):
  if isinstance(gg,dict):naam=str(gg.get('naam') or gg.get('goed') or gg.get('omschrijving') or gg.get('name') or '').strip();modern=str(gg.get('moderne_naam') or gg.get('modern_name') or gg.get('moderne_omschrijving') or naam).strip()
  else:naam=str(gg or '').strip();modern=naam
  if naam:goods_rows.append((inv,no,i,naam,modern or naam,deed_uid))
 _parts['goederen_voorbereiden']=time.monotonic()-_x
 _x=time.monotonic()
 if goods_rows:c.executemany('insert into deed_ai_goods(inventory_id,deed_no,goods_no,naam,moderne_naam,deed_uid) values(?,?,?,?,?,?)',goods_rows)
 _parts['goederen_insert']=time.monotonic()-_x
 mark('goederen')
 c.execute('delete from deed_ai_organizations where inventory_id=? and deed_no=?',(inv,no))
 orgs=val('Bedrijven en Organisaties','Bedrijven','Organisaties') or []
 if isinstance(orgs,dict):orgs=[orgs]
 if not isinstance(orgs,list):orgs=[]
 for i,oo in enumerate(orgs,1):
  if not isinstance(oo,dict):continue
  c.execute('insert into deed_ai_organizations(inventory_id,deed_no,organization_no,naam,moderne_naam,type,vestigingsplaats,betrokken_personen,bronvermelding) values(?,?,?,?,?,?,?,?,?)',(inv,no,i,str(oo.get('naam') or '').strip(),str(oo.get('moderne_naam') or oo.get('naam') or '').strip(),str(oo.get('type') or '').strip(),str(oo.get('vestigingsplaats') or '').strip(),txt(oo.get('betrokken_personen') or []),str(oo.get('bronvermelding') or '').strip()))
 mark('organisaties')
 c.execute('delete from deed_ai_artworks where inventory_id=? and deed_no=?',(inv,no))
 arts=val('Kunstvoorwerpen') or []
 if isinstance(arts,dict):arts=[arts]
 if not isinstance(arts,list):arts=[]
 for i,aa in enumerate(arts,1):
  if not isinstance(aa,dict):continue
  c.execute('insert into deed_ai_artworks(inventory_id,deed_no,artwork_no,historische_omschrijving,moderne_omschrijving,soort,maker,onderwerp,materiaal_drager,aantal,waarde,valuta,eigenaar,koper,verkoper,bronvermelding) values(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)',(inv,no,i,str(aa.get('historische_omschrijving') or aa.get('omschrijving') or '').strip(),str(aa.get('moderne_omschrijving') or '').strip(),str(aa.get('soort') or '').strip(),str(aa.get('maker') or '').strip(),str(aa.get('onderwerp') or '').strip(),str(aa.get('materiaal_drager') or '').strip(),str(aa.get('aantal') or '').strip(),str(aa.get('waarde') or '').strip(),str(aa.get('valuta') or '').strip(),str(aa.get('eigenaar') or '').strip(),str(aa.get('koper') or '').strip(),str(aa.get('verkoper') or '').strip(),str(aa.get('bronvermelding') or '').strip()))
 mark('kunst')
 c.execute('delete from deed_ai_estate_items where inventory_id=? and deed_no=?',(inv,no))
 items=val('Boedel en Testament','Boedelitems','Testament en Boedel') or []
 if isinstance(items,dict):items=[items]
 if not isinstance(items,list):items=[]
 for i,bb in enumerate(items,1):
  if not isinstance(bb,dict):continue
  c.execute('insert into deed_ai_estate_items(inventory_id,deed_no,item_no,categorie,historische_omschrijving,moderne_omschrijving,aantal,waarde,valuta,toegewezen_aan,relatie,bronvermelding) values(?,?,?,?,?,?,?,?,?,?,?,?)',(inv,no,i,str(bb.get('categorie') or '').strip(),str(bb.get('historische_omschrijving') or bb.get('omschrijving') or '').strip(),str(bb.get('moderne_omschrijving') or '').strip(),str(bb.get('aantal') or '').strip(),str(bb.get('waarde') or '').strip(),str(bb.get('valuta') or '').strip(),str(bb.get('toegewezen_aan') or '').strip(),str(bb.get('relatie') or '').strip(),str(bb.get('bronvermelding') or '').strip()))
 mark('boedel')
 _db_t2=time.monotonic();
 if do_commit:c.commit()
 _db_t3=time.monotonic();
 if _own_db:c.close()
 return {'connect':_db_t1-_db_t0,'work':_db_t2-_db_t1,'commit':_db_t3-_db_t2,'total':_db_t3-_db_t0,'parts':_parts,
 'row_counts':{'personen':len(person_rows),'locaties':len(location_rows),'goederen':len(goods_rows)}}

def ai_analysis_job_run(jobs,workers,bulk_model=None,bulk_key=None):
 bulk_model=bulk_model or deepseek_selected_model(); bulk_key=bulk_key or deepseek_key()
 active={}
 def sync_active():
  now=time.monotonic(); rows=[]
  for (inv,no),st in active.items():
   hs=st.get('http_started')
   rows.append({'inventory_id':inv,'deed_no':no,'seconds':int(max(0,now-st['started'])),'phase':st.get('phase',''),'attempt':st.get('attempt',0),'model':st.get('model',''),'http_seconds':(int(max(0,now-hs)) if hs else None),'last_http_seconds':round(float(st.get('last_http_elapsed') or 0),1) if st.get('last_http_elapsed') is not None else None,'retry_wait':round(float(st.get('retry_wait') or 0),1) if st.get('retry_wait') is not None else None})
  AI_ANALYSIS_JOB['active']=rows
  AI_ANALYSIS_JOB['current']='; '.join(f'{x[0]} · akte {x[1]}' for x in list(active)[:workers])
 def one(job):
  inv,no,text=job
  with AI_ANALYSIS_LOCK:
   if AI_ANALYSIS_JOB['stop_requested']:return False
   active[(inv,no)]={'started':time.monotonic(),'phase':'start','attempt':0,'model':'','http_started':None};sync_active()
  def progress(phase,attempt=0,model='',http_started=None,http_elapsed=None,retry_wait=None):
   with AI_ANALYSIS_LOCK:
    st=active.get((inv,no))
    if st is None:return
    st.update(phase=phase,attempt=attempt,model=model,http_started=http_started)
    if http_elapsed is not None:st['last_http_elapsed']=http_elapsed
    if retry_wait is not None:st['retry_wait']=retry_wait
    sync_active()
   _ilog('DEEPSEEK-DIAG',f'inv={inv} akte={deed_no_label(no)} fase={phase} poging={attempt} model={model or "-"}'+(f' http={http_elapsed:.2f}s' if http_elapsed is not None else '')+(f' retry_wait={retry_wait:.1f}s' if retry_wait is not None else ''))
  try:
   result,model=deepseek_analyze_deed(text,180,progress,bulk_model,bulk_key);progress('database_opslaan',model=model);save_ai_analysis(inv,no,result,model)
   try:
    progress('wrakbeoordeling',model=model); verdict,reason=deepseek_assess_wrak(text,45);progress('wrak_opslaan',model=model);save_ai_wrak(inv,no,verdict,reason)
   except Exception as e:
    _ilog('DEEPSEEK-DIAG',f'inv={inv} akte={deed_no_label(no)} wrakbeoordeling overgeslagen/fout={type(e).__name__}: {e}')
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

def ai_analysis_stream_job(scope,inventory_id,deed_no,maritime_only,selected_items,skip_existing,workers):
 """v29.615: streaming AI zonder synchrone per-akte consolelogging; prestaties via UI."""
 # Geen DEEPSEEK-DIAG per fase: console-I/O mag de 25 workers niet blokkeren.
 # Cruciaal: deepseek_selected_model() gebruikt de project-DB. Doe dit één keer
 # vóór de workers starten, niet twee keer per akte.
 bulk_model=deepseek_selected_model()
 bulk_key=deepseek_key()
 if not bulk_key: raise RuntimeError('Geen AI API-sleutel beschikbaar.')
 active={}; active_lock=threading.Lock(); futures={}; futures_lock=threading.Lock()
 dbq=queue.Queue()
 writer_stop=object()
 def db_write_single_isolated(item):
  kind,payload=item;c=None
  try:
   c=viewer_con()
   if kind=='main':
    inv,no,result,model=payload;st=save_ai_analysis(inv,no,result,model,db=c,do_commit=False) or {}
   else:
    inv,no,verdict,reason=payload;st=save_ai_wrak(inv,no,verdict,reason,db=c,do_commit=False) or {}
   c.commit();c.close();return True,st
  except Exception as e:
   if c is not None:
    try:c.rollback();c.close()
    except Exception:pass
   with AI_ANALYSIS_LOCK:
    AI_ANALYSIS_JOB['db_errors']+=1;AI_ANALYSIS_JOB['errors']+=1
    AI_ANALYSIS_JOB['last_errors']=(AI_ANALYSIS_JOB['last_errors']+[f'DB {kind}: {e}'])[-8:]
   return False,{}
 def db_writer():
  # v29.615: continue writer. Maximaal 20 reeds beschikbare queue-items per
  # transactie; geen verzamelpauze. Na commit meteen door met de volgende batch.
  batch_size=20
  c=None
  while True:
   first=dbq.get()
   if first is writer_stop:
    dbq.task_done()
    if c is not None:
     try:c.close()
     except Exception:pass
    return
   batch=[first];stop_after_batch=False
   while len(batch)<batch_size:
    try:nxt=dbq.get_nowait()
    except queue.Empty:break
    if nxt is writer_stop:
     dbq.task_done();stop_after_batch=True;break
    batch.append(nxt)
   # qsize telt alleen nog niet opgehaalde items. Toon daarnaast de huidige batch,
   # zodat de UI tijdens het wegwerken niet pas na een commit lijkt te bewegen.
   with AI_ANALYSIS_LOCK:AI_ANALYSIS_JOB['db_queue']=dbq.qsize()+len(batch)
   last=None
   for attempt in range(1,9):
    try:
     connect_t0=time.monotonic()
     if c is None:
      c=viewer_con()
      try:
       _diag={}
       _diag['journal_mode']=c.execute('pragma journal_mode').fetchone()[0]
       _diag['synchronous']=c.execute('pragma synchronous').fetchone()[0]
       _diag['foreign_keys']=c.execute('pragma foreign_keys').fetchone()[0]
       for _label,_table in [('persons','deed_ai_persons'),('locations','deed_ai_locations'),('goods','deed_ai_goods')]:
        _diag[_label+'_indexes']=[dict(x) for x in c.execute("pragma index_list('"+_table+"')").fetchall()]
        _diag[_label+'_fks']=[dict(x) for x in c.execute("pragma foreign_key_list('"+_table+"')").fetchall()]
        _diag[_label+'_triggers']=[dict(x) for x in c.execute("select name,sql from sqlite_master where type='trigger' and tbl_name=?",(_table,)).fetchall()]
       with AI_ANALYSIS_LOCK:AI_ANALYSIS_JOB['sqlite_diag']=_diag
      except Exception as _e:
       with AI_ANALYSIS_LOCK:AI_ANALYSIS_JOB['sqlite_diag']={'error':str(_e)}
     connect_elapsed=time.monotonic()-connect_t0
     main_stats=[]; wrak_stats=[]; completed_wraks=0
     for _batch_i,(kind,payload) in enumerate(batch):
      with AI_ANALYSIS_LOCK:AI_ANALYSIS_JOB['db_queue']=dbq.qsize()+max(0,len(batch)-_batch_i)
      if kind=='main':
       inv,no,result,model=payload
       st=save_ai_analysis(inv,no,result,model,db=c,do_commit=False) or {}
       main_stats.append(st)
      else:
       inv,no,verdict,reason=payload
       st=save_ai_wrak(inv,no,verdict,reason,db=c,do_commit=False) or {}
       wrak_stats.append(st); completed_wraks+=1
     commit_t0=time.monotonic(); c.commit(); commit_elapsed=time.monotonic()-commit_t0
     now=time.monotonic()
     with AI_ANALYSIS_LOCK:
      if main_stats:
       n=len(main_stats); AI_ANALYSIS_JOB['main_done']+=n; AI_ANALYSIS_JOB['main_db_timing_count']+=n
       AI_ANALYSIS_JOB['main_db_connect_sec']+=connect_elapsed
       AI_ANALYSIS_JOB['main_db_work_sec']+=sum(float(x.get('work',0)) for x in main_stats)
       _dp=AI_ANALYSIS_JOB.setdefault('db_parts',{})
       for _st in main_stats:
        for _name,_sec in (_st.get('parts') or {}).items():
         _x=_dp.setdefault(_name,{'count':0,'sec':0.0});_x['count']+=1;_x['sec']+=float(_sec)
        for _name,_n in (_st.get('row_counts') or {}).items():
         _x=_dp.setdefault(_name+'_rows',{'count':0,'sec':0.0});_x['count']+=1;_x['sec']+=float(_n)
       AI_ANALYSIS_JOB['main_db_commit_sec']+=commit_elapsed
       AI_ANALYSIS_JOB['main_db_timing_sec']+=connect_elapsed+sum(float(x.get('work',0)) for x in main_stats)+commit_elapsed
      if wrak_stats:
       n=len(wrak_stats); AI_ANALYSIS_JOB['wrak_done']+=n; AI_ANALYSIS_JOB['done']+=completed_wraks; AI_ANALYSIS_JOB['wrak_db_timing_count']+=n
       AI_ANALYSIS_JOB['wrak_db_work_sec']+=sum(float(x.get('work',0)) for x in wrak_stats)
       AI_ANALYSIS_JOB['wrak_db_timing_sec']+=sum(float(x.get('work',0)) for x in wrak_stats)
       for _ in range(completed_wraks): AI_ANALYSIS_JOB['completion_times'].append(now)
       AI_ANALYSIS_JOB['completion_times']=[t for t in AI_ANALYSIS_JOB['completion_times'] if now-t<=300]
      AI_ANALYSIS_JOB['db_batches']=AI_ANALYSIS_JOB.get('db_batches',0)+1
      AI_ANALYSIS_JOB['db_batch_items']=AI_ANALYSIS_JOB.get('db_batch_items',0)+len(batch)
     last=None; break
    except Exception as e:
     last=e
     if c is not None:
      try:c.rollback();c.close()
      except Exception:pass
     if 'locked' not in str(e).lower() and 'busy' not in str(e).lower(): break
     with AI_ANALYSIS_LOCK:AI_ANALYSIS_JOB['db_retries']+=1
     time.sleep(min(0.05*(2**(attempt-1)),1.0))
   if last is not None:
    # Isoleer een fout resultaat; geldige buren uit dezelfde batch blijven behouden.
    for _item in batch:
     _ok,_st=db_write_single_isolated(_item)
     if _ok:
      _kind,_payload=_item;_now=time.monotonic()
      with AI_ANALYSIS_LOCK:
       if _kind=='main':
        AI_ANALYSIS_JOB['main_done']+=1;AI_ANALYSIS_JOB['main_db_timing_count']+=1
        AI_ANALYSIS_JOB['main_db_work_sec']+=float(_st.get('work',0));AI_ANALYSIS_JOB['main_db_timing_sec']+=float(_st.get('total',0))
        _dp=AI_ANALYSIS_JOB.setdefault('db_parts',{})
        for _name,_sec in (_st.get('parts') or {}).items():
         _x=_dp.setdefault(_name,{'count':0,'sec':0.0});_x['count']+=1;_x['sec']+=float(_sec)
        for _name,_n in (_st.get('row_counts') or {}).items():
         _x=_dp.setdefault(_name+'_rows',{'count':0,'sec':0.0});_x['count']+=1;_x['sec']+=float(_n)
       else:
        AI_ANALYSIS_JOB['wrak_done']+=1;AI_ANALYSIS_JOB['done']+=1;AI_ANALYSIS_JOB['wrak_db_timing_count']+=1
        AI_ANALYSIS_JOB['wrak_db_work_sec']+=float(_st.get('work',0));AI_ANALYSIS_JOB['wrak_db_timing_sec']+=float(_st.get('total',0))
        AI_ANALYSIS_JOB['completion_times'].append(_now);AI_ANALYSIS_JOB['completion_times']=[t for t in AI_ANALYSIS_JOB['completion_times'] if _now-t<=300]
   for _ in batch:dbq.task_done()
   with AI_ANALYSIS_LOCK:AI_ANALYSIS_JOB['db_queue']=dbq.qsize()
   if stop_after_batch:
    if c is not None:
     try:c.close()
     except Exception:pass
    return
 writer_thread=threading.Thread(target=db_writer,daemon=True,name='AI-DB-batchwriter')
 writer_thread.start()
 def enqueue_db(kind,payload):
  dbq.put((kind,payload))
  with AI_ANALYSIS_LOCK:AI_ANALYSIS_JOB['db_queue']=dbq.qsize()
 def sync_active():
  now=time.monotonic(); rows=[]
  with active_lock:
   items=list(active.items())
  for (inv,no),st in items:
   hs=st.get('http_started'); ps=st.get('phase_started') or st.get('started')
   rows.append({'inventory_id':inv,'deed_no':no,'seconds':int(max(0,now-st['started'])),'phase':st.get('phase',''),'phase_seconds':int(max(0,now-ps)) if ps else 0,'attempt':st.get('attempt',0),'model':st.get('model',''),'http_seconds':(int(max(0,now-hs)) if hs else None),'last_http_seconds':round(float(st.get('last_http_elapsed') or 0),1) if st.get('last_http_elapsed') is not None else None,'retry_wait':round(float(st.get('retry_wait') or 0),1) if st.get('retry_wait') is not None else None})
  AI_ANALYSIS_JOB['active']=rows
  AI_ANALYSIS_JOB['current']='; '.join(f'{x[0]} · akte {x[1]}' for x in [(k[0],k[1]) for k,_ in items[:workers]])
 def one(job):
  inv,no,text=job
  now=time.monotonic()
  with AI_ANALYSIS_LOCK:
   if AI_ANALYSIS_JOB['stop_requested']:return False
  with active_lock:
   active[(inv,no)]={'started':now,'phase_started':now,'phase':'start','attempt':0,'model':'','http_started':None}
  sync_active()
  def progress(phase,attempt=0,model='',http_started=None,http_elapsed=None,retry_wait=None):
   phase_stat=None
   with active_lock:
    st=active.get((inv,no))
    if st is None:return
    if st.get('phase')!=phase:
     _pn=st.get('phase'); _pt=st.get('phase_started'); _now=time.monotonic()
     if _pn and _pt: phase_stat=(_pn,max(0.0,_now-_pt))
     st['phase_started']=_now
    st.update(phase=phase,attempt=attempt,model=model,http_started=http_started)
    if http_elapsed is not None: st['last_http_elapsed']=http_elapsed
    if retry_wait is not None: st['retry_wait']=retry_wait
   # Alleen kleine cumulatieve tellers delen de globale lock; UI-fasen nooit.
   if phase_stat is not None or http_elapsed is not None:
    with AI_ANALYSIS_LOCK:
     if phase_stat is not None:
      _pn,_elapsed=phase_stat
      _ps=AI_ANALYSIS_JOB.setdefault('phase_stats',{}).setdefault(_pn,{'count':0,'sec':0.0})
      _ps['count']+=1; _ps['sec']+=_elapsed
     if http_elapsed is not None:
      if phase=='hoofdanalyse_response': AI_ANALYSIS_JOB['main_http_count']+=1; AI_ANALYSIS_JOB['main_http_sec']+=float(http_elapsed)
      elif phase=='wrak_response': AI_ANALYSIS_JOB['wrak_http_count']+=1; AI_ANALYSIS_JOB['wrak_http_sec']+=float(http_elapsed)
   sync_active()
  try:
   main_t0=time.monotonic()
   result,model=deepseek_analyze_deed(text,180,progress,bulk_model,bulk_key)
   main_elapsed=time.monotonic()-main_t0
   progress('database_wachtrij',model=model); enqueue_db('main',(inv,no,result,model))
   with AI_ANALYSIS_LOCK:
    AI_ANALYSIS_JOB['main_timing_count']+=1; AI_ANALYSIS_JOB['main_timing_sec']+=main_elapsed
   sync_active()
   try:
    progress('wrakbeoordeling',model=model); wrak_t0=time.monotonic(); verdict,reason=deepseek_assess_wrak(text,45,progress,bulk_model,bulk_key); wrak_elapsed=time.monotonic()-wrak_t0
    progress('wrak_database_wachtrij',model=model); enqueue_db('wrak',(inv,no,verdict,reason))
    with AI_ANALYSIS_LOCK:
     AI_ANALYSIS_JOB['wrak_timing_count']+=1; AI_ANALYSIS_JOB['wrak_timing_sec']+=wrak_elapsed
    sync_active()
   except Exception as e:
    with AI_ANALYSIS_LOCK:
     AI_ANALYSIS_JOB['errors']+=1
     AI_ANALYSIS_JOB['last_errors']=(AI_ANALYSIS_JOB['last_errors']+[f'{inv} · akte {no} wrak: {e}'])[-8:]
   total_elapsed=time.monotonic()-now
   with AI_ANALYSIS_LOCK:
    AI_ANALYSIS_JOB['total_timing_count']+=1; AI_ANALYSIS_JOB['total_timing_sec']+=total_elapsed
   progress('klaar',model=model)
   return True
  finally:
   with active_lock: active.pop((inv,no),None)
   sync_active()
 def completed(f):
  with futures_lock: job=futures.get(f)
  if not job:return
  inv,no,_=job
  err=None
  try:f.result()
  except Exception as e:err=e
  with AI_ANALYSIS_LOCK:
   if err is not None:
    AI_ANALYSIS_JOB['errors']+=1;AI_ANALYSIS_JOB['last_errors']=(AI_ANALYSIS_JOB['last_errors']+[f'{inv} · akte {no}: {err}'])[-8:]
  sync_active()
 def scan_progress(done,total,selected,stats):
  with AI_ANALYSIS_LOCK:
   AI_ANALYSIS_JOB['phase']='scanning';AI_ANALYSIS_JOB['scan_done']=done;AI_ANALYSIS_JOB['scan_total']=total;AI_ANALYSIS_JOB['selected']=selected
   AI_ANALYSIS_JOB['message']=f'Akten controleren: {done}/{total} · {selected} geselecteerd'
 with ThreadPoolExecutor(max_workers=workers) as ex:
  def submit(job):
   if AI_ANALYSIS_JOB.get('stop_requested'):return
   f=ex.submit(one,job)
   with futures_lock:futures[f]=job
   f.add_done_callback(completed)
   with AI_ANALYSIS_LOCK:
    AI_ANALYSIS_JOB['selected']=len(futures);AI_ANALYSIS_JOB['total']=len(futures)
  try:
   jobs,stats=_ai_analysis_candidate_scan(scope,inventory_id,deed_no,maritime_only,selected_items,skip_existing,scan_progress,submit)
   with AI_ANALYSIS_LOCK:
    AI_ANALYSIS_JOB['phase']='ai';AI_ANALYSIS_JOB['scan_done']=AI_ANALYSIS_JOB['scan_total'];AI_ANALYSIS_JOB['selected']=len(jobs);AI_ANALYSIS_JOB['total']=len(jobs);AI_ANALYSIS_JOB['message']=f'{len(jobs)} akten geselecteerd · AI-analyse actief'
  except Exception as e:
   with AI_ANALYSIS_LOCK:AI_ANALYSIS_JOB['errors']+=1;AI_ANALYSIS_JOB['last_errors']=(AI_ANALYSIS_JOB['last_errors']+[f'Voorselectie: {e}'])[-8:]
  # Bij verlaten van de executor wordt gewacht op alle reeds ingediende futures.
  # De callbacks hierboven werken de AI-tellers intussen onmiddellijk bij.
 # Daarna alle databasewrites gegarandeerd afmaken vóór de job 'klaar' wordt.
 dbq.join()
 dbq.put(writer_stop); dbq.join(); writer_thread.join(timeout=5)
 with AI_ANALYSIS_LOCK:
  AI_ANALYSIS_JOB['running']=False;AI_ANALYSIS_JOB['phase']='done';AI_ANALYSIS_JOB['current']='';AI_ANALYSIS_JOB['active']=[];AI_ANALYSIS_JOB['message']='AI-analyse voltooid' if not AI_ANALYSIS_JOB['stop_requested'] else 'AI-analyse gestopt'
# v29.615: gedeelde keep-alive connection pool voor DeepSeek bulk.
# urllib.request opent per call opnieuw een HTTPS-verbinding. De oude Excel-pipeline
# hergebruikte één HTTP-client; deze pool doet hetzelfde voor de huidige thread-workers.
try:
 import urllib3
 _DEEPSEEK_POOL=urllib3.PoolManager(
  num_pools=4,
  maxsize=100,
  block=False,
  timeout=urllib3.Timeout(connect=15.0, read=60.0),
  retries=False
 )
except Exception:
 _DEEPSEEK_POOL=None

def _deepseek_post_json(payload,key,timeout_seconds):
 data=json.dumps(payload,ensure_ascii=False).encode('utf-8')
 headers={'Content-Type':'application/json','Accept':'application/json','Authorization':'Bearer '+key}
 if _DEEPSEEK_POOL is not None:
  r=_DEEPSEEK_POOL.request('POST','https://api.deepseek.com/chat/completions',body=data,headers=headers,timeout=urllib3.Timeout(connect=min(15.0,float(timeout_seconds)),read=float(timeout_seconds)),retries=False)
  if int(r.status)>=400: raise RuntimeError(f'DeepSeek HTTP {r.status}: '+bytes(r.data or b'')[:500].decode('utf-8','replace'))
  return json.loads(bytes(r.data).decode('utf-8'))
 req=urllib.request.Request('https://api.deepseek.com/chat/completions',data=data,headers=headers,method='POST')
 with urllib.request.urlopen(req,timeout=timeout_seconds) as r:return json.loads(r.read().decode('utf-8'))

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

DEEPSEEK_GLOBAL_KEY_FILE=APP_DIR/'apikeydeepseek.txt'

def _read_deepseek_key_file(p):
 try:
  p=Path(p)
  if not p.is_file(): return ''
  txt=p.read_text(encoding='utf-8-sig').strip()
  # Accepteer kale sleutel of DEEPSEEK_API_KEY=...
  if '=' in txt and txt.split('=',1)[0].strip().upper()=='DEEPSEEK_API_KEY':
   txt=txt.split('=',1)[1].strip().strip('"').strip("'")
  return txt.splitlines()[0].strip() if txt else ''
 except Exception:
  return ''

def deepseek_key():
 env=(os.environ.get('DEEPSEEK_API_KEY') or '').strip()
 if env:return env
 # v29.419: centrale sleutel voor alle projecten, naast app.py.
 key=_read_deepseek_key_file(DEEPSEEK_GLOBAL_KEY_FILE)
 if key:return key
 # Alleen als terugwaartse compatibiliteit: oud projectspecifiek pad.
 try:
  c=con();r=c.execute("select value from project_meta where key='deepseek_key_file'").fetchone();c.close()
  p=(r[0] if r else '').strip()
  return _read_deepseek_key_file(p) if p else ''
 except Exception:return ''

def deepseek_key_file():
 # Toon altijd de centrale locatie; deze hoeft niet per project ingesteld te worden.
 return str(DEEPSEEK_GLOBAL_KEY_FILE)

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
 # v29.419: categorie op woorden beoordelen, niet op substrings.
 # Anders bevat "relationship" per ongeluk "ship" en werd verwantschap als scheepsnaam behandeld.
 words=set(re.findall(r"[a-z]+",c))
 if words & {'person','persoon','place','plaats','territory','territorium','ship','schip','institution','instelling','proper','eigennaam'}:
  return 'identity'
 if words & {'date','datum','year','jaar','amount','bedrag','number','getal','currency','munt','measure','maat'}:
  return 'structured'
 return 'semantic'

def _audit_fact_reconstructions(translation, facts):
 """v29.419: category-aware first-pass audit; do not punish normal translation for low spelling similarity."""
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
  # v29.419: translator-report registreert verdachte reconstructies, maar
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
 """v29.419: audit the FINAL Dutch text itself; every factual candidate needs explicit HTR evidence."""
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
 """v29.419: Python beslist; de tweede AI-call levert categorie/bronfragment, niet het eindoordeel."""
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
 # v29.419 hybride semantische controle. Voor titel, ambt en verwantschap is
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
 """v29.419: hybrid category audit; AI-supported is verplicht voor title/office/relationship."""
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
  # v29.419: first apply reported source->reading checks, then independently audit the FINAL Dutch text.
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
 # v29.419: accepteer zowel ISO-codes als labels uit oudere taalanalyses.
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


def _normalized_span(haystack, needle):
 # v29.462: zoek hetzelfde bronfragment ook wanneer PAGE/HTR-regelafbrekingen of witruimte verschillen.
 # Retourneert indices in de ORIGINELE aktekst zodat de vertaling het volledige bronblok kan vervangen.
 def norm_with_map(text):
  out=[];mp=[];in_ws=False
  for i,ch in enumerate(str(text or '')):
   if ch.isspace():
    if out and not in_ws:
     out.append(' ');mp.append(i)
    in_ws=True
   else:
    out.append(ch);mp.append(i);in_ws=False
  # randspaties verwijderen, inclusief indexmap
  while out and out[0]==' ':out.pop(0);mp.pop(0)
  while out and out[-1]==' ':out.pop();mp.pop()
  return ''.join(out),mp
 h,hm=norm_with_map(haystack);n,_=norm_with_map(needle)
 if not n:return None
 pos=h.find(n)
 if pos<0:return None
 start=hm[pos];end=hm[pos+len(n)-1]+1
 return start,end

def build_dutch_reading_text(source_text, translations, language_segments=None):
 """v29.462: bouw de Nederlandse leesversie structureel op segmentpositie.

 De taalanalyse bewaart char_start/char_end ten opzichte van _deed_body().
 Een geldige vertaling wordt daarom op segment_no en die vaste positie ingevoegd;
 er wordt NIET meer geprobeerd het bronfragment tekstueel terug te zoeken.
 Daardoor zijn HTR-spaties, regeleinden en kleine bronvarianten niet meer relevant.
 """
 source_text=str(source_text or '')
 body=_deed_body(source_text)
 trs=[dict(x) for x in (translations or []) if str(x.get('translation_nl') or '').strip()]
 whole=next((x for x in trs if int(x.get('segment_no') or 0)==0),None)
 if whole:
  return str(whole.get('translation_nl') or body)
 by_seg={int(x.get('segment_no') or 0):str(x.get('translation_nl') or '').strip() for x in trs if int(x.get('segment_no') or 0)>0}
 segs=sorted((dict(x) for x in (language_segments or [])),key=lambda x:(int(x.get('char_start') or 0),int(x.get('segment_no') or 0)))
 if not segs:
  # Alleen voor oude projecten zonder opgeslagen segmentposities: behoud de veilige v29.462-fallback.
  replacements=[]
  for x in trs:
   src=str(x.get('source_text') or '');tr=str(x.get('translation_nl') or '').strip()
   if not src.strip() or not tr:continue
   span=_normalized_span(body,src)
   if span:replacements.append((span[0],span[1],tr))
  dutch=body
  for st,en,tr in sorted(replacements,key=lambda z:z[0],reverse=True):dutch=dutch[:st]+tr+dutch[en:]
  return dutch
 out=[];pos=0
 for seg in segs:
  try:st=max(0,int(seg.get('char_start')));en=min(len(body),int(seg.get('char_end')))
  except:continue
  if en<=st or st<pos:continue
  # Eventuele tekst tussen taalblokken blijft letterlijk behouden.
  out.append(body[pos:st])
  no=int(seg.get('segment_no') or 0)
  tr=by_seg.get(no,'')
  out.append(tr if tr else body[st:en])
  pos=en
 out.append(body[pos:])
 return ''.join(out)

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



# v29.462 - lokale kwaliteitscontrole op bestaande AI-vertalingen.
# Doel: een blok dat als "Latijn -> Nederlands" is opgeslagen maar feitelijk nog
# overwegend Latijn bevat lokaal herkennen, zonder API-kosten. Alleen verdachte
# blokken worden opnieuw naar DeepSeek gestuurd.
_DUTCH_QA_WORDS=set("de het een en van in op te dat die dit voor met zijn is was wordt worden heeft hebben als aan bij naar uit om ook niet maar door deze deze welke zich haar hem hun zij wij er dan nog tot over onder tussen na of".split())
_LATIN_QA_WORDS=set("et in ad de cum non est sunt esse qui quae quod eius eorum earum sive seu item per pro ex ab atque aut vel omnium omnia praesentis praedicta praedictus constituens procurator procuratorem judicium testibus actum".split())

def translation_quality_check(source_language, translation):
 txt=str(translation or '').strip()
 lang=_translation_lang_code(source_language)
 words=[w.lower() for w in re.findall(r"(?ui)\b[^\W\d_]{2,}\b",txt)]
 if not txt or len(words)<8:
  return {'ok':False,'status':'te_kort','reason':'Vertaling ontbreekt of is te kort voor betrouwbare controle.','dutch_hits':0,'source_hits':0}
 dutch=sum(w in _DUTCH_QA_WORDS for w in words)
 # Deze fout is vooral zichtbaar bij Latijn. Voor andere brontalen markeren we niet
 # agressief: zo voorkomen we dat correcte namen/plaatsnamen onnodige API-calls veroorzaken.
 if lang=='lat':
  src=sum(w in _LATIN_QA_WORDS for w in words)
  # Minimaal 3 duidelijke Latijnse functiewoorden en duidelijk meer Latijn dan Nederlands.
  bad=(src>=3 and src>=max(3,dutch*2))
  return {'ok':not bad,'status':('brontaal_teruggegeven' if bad else 'ok'),
          'reason':('Uitvoer is nog overwegend Latijn en geen Nederlandse vertaling.' if bad else 'Nederlandse uitvoercontrole akkoord.'),
          'dutch_hits':dutch,'source_hits':src}
 return {'ok':True,'status':'ok','reason':'Geen duidelijke terugval naar de brontaal gevonden.','dutch_hits':dutch,'source_hits':0}

def translation_quality_scan(inventory_id=''):
 c=con()
 try:
  sql="select inventory_id,deed_no,segment_no,source_language,source_text,translation_nl,provider,model,translated_at,status from deed_translations"
  args=[]
  if inventory_id:
   sql+=' where inventory_id=?';args=[str(inventory_id)]
  sql+=' order by inventory_id,deed_no,segment_no'
  rows=c.execute(sql,args).fetchall(); bad=[]; checked=0
  for r in rows:
   checked+=1;q=translation_quality_check(r['source_language'],r['translation_nl'])
   if not q['ok']:
    d=dict(r);d['quality_status']=q['status'];d['quality_reason']=q['reason'];d['dutch_hits']=q['dutch_hits'];d['source_hits']=q['source_hits'];bad.append(d)
  return checked,bad
 finally:c.close()

def _archive_translation_row(c,r,prompt_version='pre-quality-retry-v29.462'):
 # Bewaar de foutieve/oude vertaling voordat een retry hem vervangt.
 try:
  c.execute("""insert into deed_translation_versions(inventory_id,deed_no,segment_no,source_language,source_text,interpreted_source,translation_nl,provider,model,translated_at,prompt_version,status,audit_json)
   values(?,?,?,?,?,?,?,?,?,?,?,?,?)""",(r['inventory_id'],r['deed_no'],r['segment_no'],r['source_language'],r['source_text'],None,r['translation_nl'],r['provider'],r['model'],r['translated_at'],prompt_version,r['status'] or 'quality_failed',None))
 except Exception:
  # Oudere databases kunnen een beperktere versietabel hebben; de retry zelf mag dan niet stranden.
  pass

def deepseek_translate_retry_quality(text,source_language):
 key=deepseek_key()
 if not key:raise RuntimeError('Geen DeepSeek API-sleutel beschikbaar.')
 prompt=("Vertaal onderstaande historische brontekst VOLLEDIG naar modern Nederlands. Geef UITSLUITEND de Nederlandse vertaling. "
         "Reproduceer, corrigeer of reconstrueer de Latijnse/brontalige tekst niet als eindantwoord. Ook wanneer de HTR corrupt is, vertaal je de waarschijnlijke betekenis naar Nederlands. "
         "Behoud persoonsnamen, plaatsnamen, scheepsnamen, data, bedragen en juridische betekenis. Alleen werkelijk onbegrijpelijke passages markeer je als [onleesbaar].\n\nBRONTEKST:\n"+str(text or '')[:12000])
 messages=[{'role':'system','content':'Je bent een nauwkeurige vertaler van vroegmoderne historische documenten. Je antwoord is altijd uitsluitend modern Nederlands.'},{'role':'user','content':prompt}]
 model=deepseek_selected_model();url='https://api.deepseek.com/chat/completions';last=None
 for variant in ({'thinking':{'type':'disabled'}},{'reasoning_effort':'none'}):
  payload={'model':model,'messages':messages,'max_tokens':16384,'stream':False};payload.update(variant)
  req=urllib.request.Request(url,data=json.dumps(payload,ensure_ascii=False).encode(),headers={'Content-Type':'application/json','Accept':'application/json','Authorization':'Bearer '+key},method='POST')
  for attempt in range(1,4):
   try:
    with urllib.request.urlopen(req,timeout=180) as rr:data=json.loads(rr.read().decode())
    tr=_deepseek_content(data)
    if tr:
     q=translation_quality_check(source_language,tr)
     if q['ok']:return tr,('gevraagd '+model+' → ontvangen '+str(data.get('model','?')))
     last=RuntimeError('DeepSeek gaf opnieuw voornamelijk de brontaal terug.')
    else:last=RuntimeError('DeepSeek gaf geen zichtbare Nederlandse vertaling terug.')
   except Exception as e:last=e
   if attempt<3:time.sleep(min(2**attempt+random.random(),10))
 raise RuntimeError(str(last) if last else 'DeepSeek gaf geen bruikbare Nederlandse vertaling terug.')

TRANSLATION_QUALITY_JOB={'running':False,'done':0,'total':0,'errors':0,'repaired':0,'current':'','message':'','last_errors':[]}
TRANSLATION_QUALITY_LOCK=threading.Lock()
def translation_quality_repair_job(items,workers=4):
 global TRANSLATION_QUALITY_JOB
 with TRANSLATION_QUALITY_LOCK:TRANSLATION_QUALITY_JOB.update(running=True,done=0,total=len(items),errors=0,repaired=0,current='',message=f'{len(items)} verdachte vertaalblokken gevonden',last_errors=[])
 def one(item):
  c=con()
  try:
   r=c.execute('select * from deed_translations where inventory_id=? and deed_no=? and segment_no=?',(item['inventory_id'],item['deed_no'],item['segment_no'])).fetchone()
   if not r:return False,'Vertaalblok bestaat niet meer.'
   q=translation_quality_check(r['source_language'],r['translation_nl'])
   if q['ok']:return False,None
   tr,model=deepseek_translate_retry_quality(r['source_text'],r['source_language'])
   _archive_translation_row(c,r)
   c.execute("""update deed_translations set translation_nl=?,provider='DeepSeek',model=?,translated_at=CURRENT_TIMESTAMP,status='ok'
                where inventory_id=? and deed_no=? and segment_no=?""",(tr,model,r['inventory_id'],r['deed_no'],r['segment_no']))
   c.commit();return True,None
  except Exception as e:return False,str(e)
  finally:c.close()
 try:
  from concurrent.futures import as_completed
  with ThreadPoolExecutor(max_workers=max(1,min(8,int(workers or 4)))) as pool:
   fm={pool.submit(one,x):x for x in items}
   for f in as_completed(fm):
    x=fm[f]
    with TRANSLATION_QUALITY_LOCK:TRANSLATION_QUALITY_JOB['current']=f"{x['inventory_id']} · akte {x['deed_no']} · blok {x['segment_no']}"
    try:repaired,err=f.result()
    except Exception as e:repaired,err=False,str(e)
    with TRANSLATION_QUALITY_LOCK:
     TRANSLATION_QUALITY_JOB['done']+=1
     if repaired:TRANSLATION_QUALITY_JOB['repaired']+=1
     if err:
      TRANSLATION_QUALITY_JOB['errors']+=1;TRANSLATION_QUALITY_JOB['last_errors']=(TRANSLATION_QUALITY_JOB['last_errors']+[TRANSLATION_QUALITY_JOB['current']+': '+err])[-8:]
     TRANSLATION_QUALITY_JOB['message']=f"{TRANSLATION_QUALITY_JOB['done']} / {TRANSLATION_QUALITY_JOB['total']} gecontroleerd · {TRANSLATION_QUALITY_JOB['repaired']} hersteld · {TRANSLATION_QUALITY_JOB['errors']} fouten"
 finally:
  with TRANSLATION_QUALITY_LOCK:TRANSLATION_QUALITY_JOB['running']=False;TRANSLATION_QUALITY_JOB['current']=''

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
 """v29.419: stabiele parallelle bulkvertaling via dezelfde urllib-route als losse vertalingen.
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

# v29.659 - bron: laatste tabblad Omzetting van Aktetypen_genormaliseerd.xlsx.
def _ship_identity(value):
 value=str(value or '').strip().casefold()
 return re.sub(r'\s+',' ',value).strip(' .,:;')

def _patch_akte_schepen(only=None):
 c=con()
 try:
  # Lees bronnen en schrijf de afgeleide resultaten in één transactie.
  c.execute('BEGIN IMMEDIATE')
  # Per akte en per soort apart tellen; meerdere observaties van dezelfde naam tellen eenmaal.
  ships={};skippers={}
  for inv,no,name,modern in c.execute('select inventory_id,deed_no,scheepsnaam,moderne_scheepsnaam from deed_ai_ships'):
   key=_report_key(inv,no);identity=_ship_identity(modern or name)
   if identity:ships.setdefault(key,set()).add(identity)
  for inv,no,name,modern in c.execute('select inventory_id,deed_no,naam,moderne_naam from deed_ai_skippers'):
   key=_report_key(inv,no);identity=_ship_identity(modern or name)
   if identity:skippers.setdefault(key,set()).add(identity)
  count=multi_ship_count=multi_skipper_count=0;cats={'A':0,'B':0,'C':0,'D':0}
  for inv,no in (only if only is not None else c.execute('select inventory_id,deed_no from deeds').fetchall()):
   key=_report_key(inv,no);ns=len(ships.get(key,()));nk=len(skippers.get(key,()))
   cat='A' if ns and nk else ('B' if nk else ('C' if ns else 'D'))
   c.execute('''update deeds set scheepscategorie=?,aantal_unieke_scheepsnamen=?,aantal_unieke_schippers=?,
                multiple_ship_names=?,multiple_skippers=? where inventory_id=? and deed_no=?''',
             (cat,ns,nk,'Y' if ns>1 else 'N','Y' if nk>1 else 'N',inv,no))
   cats[cat]+=1;count+=1;multi_ship_count+=ns>1;multi_skipper_count+=nk>1
  if count and only is None:_record_dashboard_run(c,'ships')
  c.commit();return {'ok':True,'akten':count,'categorieen':cats,'unieke_scheepsnamen':sum(len(v) for v in ships.values()),'unieke_schippers':sum(len(v) for v in skippers.values()),'akten_met_multiple_ship_names':multi_ship_count,'akten_met_multiple_skippers':multi_skipper_count}
 finally:c.close()

def _central_akte_type_kennis():
 """Gedeelde kennis voor alle projecten; oorspronkelijke Excel blijft ongewijzigd."""
 db=APP_DIR/'aktetype_kennis.sqlite'
 cc=sqlite3.connect(db,timeout=30)
 cc.execute('PRAGMA busy_timeout=30000')
 cc.execute('CREATE TABLE IF NOT EXISTS omzetting(bronlabel TEXT PRIMARY KEY,hoofdgroep TEXT NOT NULL,genormaliseerd TEXT NOT NULL,herkomst TEXT DEFAULT "LM Studio",updated_at TEXT DEFAULT CURRENT_TIMESTAMP)')
 cc.commit();return cc

def _ai_akte_type_onbekend(limit=20):
 """Eén expliciet gevraagde LM Studio-call voor maximaal 20 onbekende bronlabels.
 De AI mag uitsluitend een al bestaande (hoofdgroep, genormaliseerd type)-combinatie kiezen.
 """
 limit=max(1,min(20,int(limit)))
 c=con()
 try:
  pending=[str(r[0]) for r in c.execute("select bronlabel from akte_type_onbekend where status in ('nieuw','ai_fout') order by aantal desc limit ?",(limit,)).fetchall()]
  options=[(str(r[0]),str(r[1])) for r in c.execute('select distinct hoofdgroep,genormaliseerd from akte_type_omzetting order by hoofdgroep,genormaliseerd').fetchall()]
 finally:c.close()
 if not pending:return {'ok':True,'toegevoegd':0,'resterend':0,'message':'Geen onbekende typen in wachtrij.'}
 model=lmstudio_model() or (lmstudio_models() or [''])[0]
 if not model:raise RuntimeError('LM Studio heeft geen beschikbaar model. Kies eerst een model via AI API.')
 option_ids={i+1:pair for i,pair in enumerate(options)}
 prompt=('Classificeer de volgende historische notariële aktetype-omschrijvingen. Kies UITSLUITEND een ID uit de bestaande categorieën. Geef uitsluitend JSON {"resultaten":[{"label":"exact invoerlabel","id":123}]} terug. Onzeker? id 0. Geen uitleg.\nCATEGORIEEN:\n'+ '\n'.join(f'{i}: {g} | {t}' for i,(g,t) in option_ids.items())+'\nBRONLABELS:\n'+json.dumps(pending,ensure_ascii=False))
 payload={'model':model,'messages':[{'role':'system','content':'Je bent een conservatieve archivistische classificator. Gebruik alleen bestaande categorie-ID’s. Geef uitsluitend geldige JSON terug.'},{'role':'user','content':prompt}],'temperature':0,'max_tokens':2200,'stream':False}
 req=urllib.request.Request(lmstudio_base_url()+'/chat/completions',data=json.dumps(payload,ensure_ascii=False).encode('utf-8'),headers={'Content-Type':'application/json','Accept':'application/json'},method='POST')
 with urllib.request.urlopen(req,timeout=180) as r:response=json.loads(r.read().decode('utf-8'))
 raw=((response.get('choices') or [{}])[0].get('message') or {}).get('content','')
 raw=re.sub(r'^\s*```(?:json)?|```\s*$','',str(raw),flags=re.I).strip()
 result=json.loads(raw);items=result.get('resultaten',[])
 by_label={str(x.get('label','')).strip().casefold():x for x in items if isinstance(x,dict)}
 c=con();added=0;uncertain=0
 try:
  for label in pending:
   item=by_label.get(label.casefold(),{})
   try:idx=int(item.get('id',0))
   except:idx=0
   if idx not in option_ids:
    uncertain+=1;c.execute("update akte_type_onbekend set status='te_controleren',ai_model=? where bronlabel=?",(model,label));continue
   group,typ=option_ids[idx]
   c.execute("insert into akte_type_omzetting(bronlabel,hoofdgroep,genormaliseerd,beoordeling,herkomst) values(?,?,?,'AI-voorstel','LM Studio') on conflict(bronlabel) do nothing",(label,group,typ))
   c.execute("update akte_type_onbekend set status='ai_ingedeeld',suggestie_hoofdgroep=?,suggestie_type=?,ai_model=? where bronlabel=?",(group,typ,model,label));added+=1
  c.commit()
 finally:c.close()
 # Bewaar AI-leerregels ook projectoverstijgend voor toekomstige projecten.
 central=_central_akte_type_kennis()
 try:
  for label in pending:
   item=by_label.get(label.casefold(),{})
   try:idx=int(item.get('id',0))
   except:idx=0
   if idx in option_ids:
    group,typ=option_ids[idx]
    central.execute('insert into omzetting(bronlabel,hoofdgroep,genormaliseerd) values(?,?,?) on conflict(bronlabel) do nothing',(label,group,typ))
  central.commit()
 finally:central.close()
 return {'ok':True,'toegevoegd':added,'te_controleren':uncertain,'verwerkt':len(pending),'model':model,'message':'Draai daarna de patch Aktetypen normaliseren om de nieuwe omzettingen toe te passen.'}

def _patch_akte_typen(only=None):
 mapping_path=Path(__file__).resolve().parent/'aktetype_mapping.json'
 mapping=json.loads(mapping_path.read_text(encoding='utf-8'))
 c=con()
 try:
  for key,v in mapping.items():
   c.execute("insert into akte_type_omzetting(bronlabel,hoofdgroep,genormaliseerd,nevenlabels,beoordeling,herkomst) values(?,?,?,?,?,'Excel') on conflict(bronlabel) do nothing",(key,v['hoofdgroep'],v['genormaliseerd'],v.get('nevenlabels',''),v.get('beoordeling','')))
  # Gedeelde AI-omzettingen zijn ook beschikbaar in ieder nieuw project.
  central=_central_akte_type_kennis()
  try:
   for label,group,typ in central.execute('select bronlabel,hoofdgroep,genormaliseerd from omzetting'):
    c.execute("insert into akte_type_omzetting(bronlabel,hoofdgroep,genormaliseerd,herkomst) values(?,?,?,'LM Studio centraal') on conflict(bronlabel) do nothing",(label,group,typ))
  finally:central.close()
  known={r[0]:(r[1],r[2]) for r in c.execute('select bronlabel,hoofdgroep,genormaliseerd from akte_type_omzetting')}
  types={}
  for inv,no,typ,raw in c.execute('select inventory_id,deed_no,type_akte,raw_json from deed_ai_analysis'):
   if not typ:typ=_ai_json_value(raw,'Type Akte','type_akte','type akte')
   if typ:types[_report_key(inv,no)]=str(typ).strip()
  done=unknown=empty=0;unknown_labels={}
  for inv,no in (only if only is not None else c.execute('select inventory_id,deed_no from deeds').fetchall()):
   typ=types.get(_report_key(inv,no),'');key=re.sub(r'\s+',' ',typ.casefold()).strip()
   if key and key in known:
    group,normalized=known[key];done+=1;origin='Excel/kennisbank'
   elif key:
    group=normalized=None;origin='niet gevonden';unknown+=1;unknown_labels[key]=unknown_labels.get(key,0)+1
   else:group=normalized=None;origin='geen AI-aktetype';empty+=1
   c.execute('update deeds set akte_hoofdgroep=?,akte_type_genormaliseerd=?,akte_type_bron=? where inventory_id=? and deed_no=?',(group,normalized,origin,inv,no))
  for key,num in (unknown_labels.items() if only is None else ()):
   c.execute("insert into akte_type_onbekend(bronlabel,aantal) values(?,?) on conflict(bronlabel) do update set aantal=excluded.aantal,laatst_gezien=CURRENT_TIMESTAMP",(key,num))
  if done+unknown+empty and only is None:_record_dashboard_run(c,'types')
  c.commit();return {'ok':True,'akten_genormaliseerd':done,'onbekende_akten':unknown,'onbekende_labels':len(unknown_labels),'zonder_type':empty,'omzettingen':len(known)}
 finally:c.close()

REPORT_DEFS={
 'akten':('Aktenoverzicht',"select d.inventory_id as Inventarisnummer,d.deed_no as Aktenummer,d.work_date as Datum,d.date_status as Datumstatus,d.start_file as Beginbestand,d.page_count as Paginas,d.line_count as Regels,d.first_text as Tekst_begin,d.repertoire as Repertoire,d.multiple_ship_names as Multiple_ship_names,d.multiple_skippers as Multiple_skippers from deeds d"),
 'ai':('AI-analyse',"select d.inventory_id as Inventarisnummer,d.deed_no as Aktenummer,a.status as Status,a.analyzed_at as Analyse_datum,a.model as Model,a.samenvatting as Samenvatting,a.datum as Datum,a.type_akte as Type_akte,a.scheepsnamen as Scheepsnamen,a.schippers as Schippers,a.locaties as Locaties,a.goederen as Goederen,a.reisroute as Reisroute,a.scheepsincident as Scheepsincident,a.ai_wrak as AI_wrak,a.ai_wrak_toelichting as AI_wrak_toelichting from deeds d left join deed_ai_analysis a on lower(trim(a.inventory_id))=lower(trim(d.inventory_id)) and ((a.deed_uid=d.deed_uid) or (a.deed_uid is null and a.deed_no=d.deed_no))"),
 'personen':('Personen',naamkoppeling_patch.PERSON_REPORT),
 'naamkoppeling':('Naamkoppeling per vermelding',naamkoppeling_patch.MENTION_REPORT),
 'rollabels':('Rollen per canonieke naam (projectbreed)',naamkoppeling_patch.ROLE_REPORT),
 'schepen':('Schepen en schippers',naamkoppeling_patch.SKIPPER_REPORT),
 'locaties':('Locaties',"select inventory_id as Inventarisnummer,deed_no as Aktenummer,naam as Historische_naam,moderne_naam as Moderne_naam from deed_ai_locations"),
 'goederen':('Goederen',"select inventory_id as Inventarisnummer,deed_no as Aktenummer,naam as Historische_naam,moderne_naam as Moderne_naam from deed_ai_goods"),
 'steekwoorden':('Steekwoordenanalyse',"select inventory_id as Inventarisnummer,deed_no as Aktenummer,maritiem_analyse as Maritiem,akte_soort_analyse as Akte_soort,gevonden_wrakken_analyse as Wrakken,gevonden_schip_analyse as Schip,gevonden_plaats_analyse as Plaats,gevonden_maritiem_analyse as Maritiem_woorden,gevonden_contract_analyse as Contract,gevonden_afmetingen_analyse as Afmetingen,gevonden_goederen_analyse as Goederen,analyse_datum as Analyse_datum from deed_keyword_analysis"),
 'wrakken':('Wrakbeoordelingen',"select d.inventory_id as Inventarisnummer,d.deed_no as Aktenummer,r.scheepswrak_beoordeling as Handmatige_beoordeling,r.scheepswrak_beoordeeld_at as Handmatig_beoordeeld_op,a.ai_wrak as AI_beoordeling,a.ai_wrak_toelichting as AI_toelichting from deeds d left join deed_manual_review r on lower(trim(r.inventory_id))=lower(trim(d.inventory_id)) and ((r.deed_uid=d.deed_uid) or (r.deed_uid is null and r.deed_no=d.deed_no)) left join deed_ai_analysis a on lower(trim(a.inventory_id))=lower(trim(d.inventory_id)) and ((a.deed_uid=d.deed_uid) or (a.deed_uid is null and a.deed_no=d.deed_no))")}
# Bestaande projectvelden die aan ieder rapport met Inventarisnummer + Aktenummer kunnen worden toegevoegd.
# De veldnamen zijn stabiele rapportnamen; de waarden komen rechtstreeks uit bestaande projecttabellen.
REPORT_PROJECT_FIELDS={
 'Datum':"d.work_date",'Datumstatus':"d.date_status",'Datumbasis':"d.date_basis",'Beginbestand':"d.start_file",'Beginscan':"d.start_scan",'Eindscan':"d.end_scan",'Paginas':"d.page_count",'Regels':"d.line_count",'Tekst_begin':"d.first_text",'Repertoire':"d.repertoire",
 'AI_status':"a.status",'AI_analyse_datum':"a.analyzed_at",'AI_provider':"a.provider",'AI_model':"a.model",'AI_promptversie':"a.prompt_version",'Moderne_Nederlandse_tekst':"a.modern_nederlands",'Samenvatting':"a.samenvatting",'AI_datum':"a.datum",'Type_akte':"a.type_akte",'AI_goederen':"a.goederen",'AI_locaties':"a.locaties",'AI_scheepsnamen':"a.scheepsnamen",'AI_schippers':"a.schippers",'Reisroute':"a.reisroute",'Scheepsincident':"a.scheepsincident",'Type_schip':"a.type_schip",'Afmetingen':"a.afmetingen",'Lasten':"a.lasten",'Incident_locatie':"a.incident_locatie",'Scheepswerf_of_scheepsbouw':"a.scheepswerf_of_scheepsbouw",'AI_analyse_status':"a.analyse_status",'AI_wrak':"a.ai_wrak",'AI_wrak_toelichting':"a.ai_wrak_toelichting",
 'Maritiem_analyse':"k.maritiem_analyse",'Akte_soort_analyse':"k.akte_soort_analyse",'Wrakken_woorden':"k.gevonden_wrakken_analyse",'Schip_woorden':"k.gevonden_schip_analyse",'Plaats_woorden':"k.gevonden_plaats_analyse",'Maritiem_woorden':"k.gevonden_maritiem_analyse",'Contract_woorden':"k.gevonden_contract_analyse",'Afmetingen_woorden':"k.gevonden_afmetingen_analyse",'Goederen_woorden':"k.gevonden_goederen_analyse",'Steekwoorden_analyse_datum':"k.analyse_datum",'Steekwoorden_analyse_versie':"k.analyse_versie",
 'Scheepscategorie':'d.scheepscategorie','Aantal_unieke_scheepsnamen':'d.aantal_unieke_scheepsnamen','Aantal_unieke_schippers':'d.aantal_unieke_schippers','Multiple_ship_names':'d.multiple_ship_names','Multiple_skippers':'d.multiple_skippers','Akte_hoofdgroep':'d.akte_hoofdgroep','Akte_type_genormaliseerd':'d.akte_type_genormaliseerd','Akte_type_bron':'d.akte_type_bron',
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
def _report_preview_person_names(persons, raw):
 if not persons:
  legacy=_ai_json_value(raw,'Personen')
  try: persons=json.loads(legacy)
  except (TypeError,ValueError): persons=legacy
  if not isinstance(persons,list): persons=[persons]
 excluded={'notaris','getuige','ondertekenaar'}
 names=[]
 for person in persons:
  if isinstance(person,dict):
   roles=(person.get('rol') or person.get('role'),person.get('moderne_rol') or person.get('modern_role'))
   if any(excluded.intersection(normalize_role_labels(str(role or ''))) for role in roles):
    continue
   name=(person.get('canonieke_naam') or person.get('moderne_naam') or person.get('modern_name')
         or person.get('naam') or person.get('name'))
  else:
   name=person if isinstance(person,str) else ''
  if name: names.append(name)
 return names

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
 # v29.419: bouw eerst de aktebasis op en koppel analyse-tabellen daarna expliciet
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
 # v29.659: nieuwe aktevelden zijn rechtstreeks selecteerbaar in alle rapporten.
 for r in c.execute('select inventory_id,deed_no,scheepscategorie,aantal_unieke_scheepsnamen,aantal_unieke_schippers,akte_hoofdgroep,akte_type_genormaliseerd,akte_type_bron,multiple_ship_names,multiple_skippers from deeds'+(' where lower(trim(inventory_id))=lower(trim(?))' if inventory else ''),([inventory] if inventory else [])):
  vals=out.setdefault(_report_key(r[0],r[1]),{})
  for i,name in enumerate(('Scheepscategorie','Aantal_unieke_scheepsnamen','Aantal_unieke_schippers','Akte_hoofdgroep','Akte_type_genormaliseerd','Akte_type_bron','Multiple_ship_names','Multiple_skippers'),2):vals[name]=r[i]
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

def _person_location_hits(name, modern, lines, begin, close):
 """HTR-vindplaatsen: hele naam, over regelgrens, of voornaamafkorting + achternaam.
 Afkortingen tellen alleen als kandidaat; nooit stilzwijgend als zekere identificatie.
 """
 def norm(v):
  v=str(v or '').casefold().replace('ſ','s')
  return re.sub(r'[^\w]+',' ',v,flags=re.UNICODE).strip()
 names=list(dict.fromkeys(x for x in (name,modern) if x and str(x).strip()))
 patterns=[]
 for n in names:
  parts=norm(n).split()
  if not parts:continue
  patterns.append((re.compile(r'(?<!\w)'+r'\s+'.join(map(re.escape,parts))+r'(?!\w)',re.I),'Letterlijke naam'))
  # Vinct: Swanenburg ↔ Vincent Swanenburg: afgekorte voornaam (minimaal 3 tekens).
  if len(parts)>1 and len(parts[0])>=4:
   for cut in range(3,len(parts[0])):
    pat=r'(?<!\w)'+re.escape(parts[0][:cut])+r'\s+'+r'\s+'.join(map(re.escape,parts[1:]))+r'(?!\w)'
    patterns.append((re.compile(pat,re.I),'Afgekorte naam (kandidaat)'))
 hits=[];seen=set();n=len(lines)
 for i in range(n):
  # 1, 2 of 3 opeenvolgende HTR-regels, zonder regelnummer te verliezen.
  for width in (1,2,3):
   if i+width>n:continue
   joined=norm(' '.join(lines[i:i+width]))
   for rx,matchtype in patterns:
    if not rx.search(joined):continue
    # Alleen het kortste fragment vanaf de eerste getroffen regel opnemen.
    if i>0 and rx.search(norm(lines[i-1]+' '+lines[i])) and not rx.search(norm(lines[i])):continue
    if width>1 and rx.search(norm(' '.join(lines[i:i+width-1]))):continue
    key=(i,width)
    if key in seen:continue
    seen.add(key)
    part='Afsluiter' if close and i>=n-close else ('Begin' if i<begin else 'Tekst')
    offset= n-close if part=='Afsluiter' else (0 if part=='Begin' else begin)
    snippet=' / '.join(lines[i:i+width])
    near_end=(part=='Afsluiter' or i>=max(0,n-12))
    isolated=(width==1 and len(norm(lines[i]).split())<=4)
    signature=near_end and width==1 and (isolated or bool(re.search(r'\b(nots?\.?|publ\.?|get\.?|getuijge|ondertekend)\b',norm(' '.join(lines[max(0,i-2):min(n,i+3)])))))
    hits.append({'part':part,'line':i-offset+1,'absolute':i+1,'text':snippet,'match':matchtype,'signature':'Mogelijke handtekening' if signature else ('Controleer naamvariant' if matchtype!='Letterlijke naam' else 'Naamsvermelding')})
 # Conservatieve handtekeningvariant: eerste naamtoken mag 1 letter verschillen
 # of een afkorting zijn, maar achternaam moet letterlijk overeenkomen.
 for nname in names:
  tokens=norm(nname).split()
  if len(tokens)<2:continue
  first,last=tokens[0],tokens[-1]
  for i,line in enumerate(lines):
   tokens_line=norm(line).split()
   if len(tokens_line)<2 or last not in tokens_line:continue
   for j in range(len(tokens_line)-1):
    a,b=tokens_line[j:j+2]
    if b!=last or len(a)<3 or a==first:continue
    # 1 teken vervangen/weggevallen, of afkorting met gedeelde prefix
    dist=abs(len(a)-len(first))
    if dist<=1:
     if len(a)==len(first):dist=sum(x!=y for x,y in zip(a,first))
     else:
      short,long=sorted((a,first),key=len)
      dist=min(sum(x!=y for x,y in zip(short,long[:len(short)]))+1,1+sum(x!=y for x,y in zip(short,long[1:])))
    if dist>1 and not (len(a)>=3 and (first.startswith(a) or a.startswith(first[:3])) and len(a)<len(first)):continue
    if any(h['absolute']==i+1 for h in hits):continue
    part='Afsluiter' if close and i>=len(lines)-close else ('Begin' if i<begin else 'Tekst')
    offset=len(lines)-close if part=='Afsluiter' else (0 if part=='Begin' else begin)
    hits.append({'part':part,'line':i-offset+1,'absolute':i+1,'text':line,'match':'Naamvariant (kandidaat)','signature':'Mogelijke handtekening' if part=='Afsluiter' else 'Controleer naamvariant'})
 return sorted(hits,key=lambda h:(h['absolute'],h['match']!='Letterlijke naam'))

PERSON_LOCATION_COLUMNS=('Tekstdeel','Regelnummer','Tekstregel','Vermeldingstype','Matchtype','HTR_regel')

def _report_person_locations(data,cols,inventory=''):
 """Reconstructie zonder DeepSeek of databasewijzigingen; lege vindplaats is toegestaan."""
 ix={name:cols.index(name) for name in ('Inventarisnummer','Aktenummer','Historische_naam')}
 modern_ix=cols.index('Moderne_naam') if 'Moderne_naam' in cols else None
 wanted={_report_key(r[ix['Inventarisnummer']],r[ix['Aktenummer']]) for r in data}
 if not wanted:return data
 lookup={}
 sql='select inventory_id,deed_no,source_text,first_text,closing_lines from deeds'
 inventory_where=' where lower(trim(inventory_id))=lower(trim(?))' if inventory else ''
 args=[inventory] if inventory else []
 with closing(viewer_con()) as c:
  if len(wanted)<=500:
   # Gebruik alleen het kleine sleutelbestand om de benodigde bronteksten op te halen.
   ids=[r[0] for r in c.execute('select id,inventory_id,deed_no from deeds'+inventory_where,args)
        if _report_key(r[1],r[2]) in wanted]
   deed_rows=[]
   for start in range(0,len(ids),500):
    chunk=ids[start:start+500]
    marks=','.join('?' for _ in chunk)
    deed_rows.extend(c.execute(sql+f' where id in ({marks}) order by id',chunk))
  else:
   deed_rows=c.execute(sql+inventory_where,args)
  for r in deed_rows:
   key=_report_key(r['inventory_id'],r['deed_no'])
   if key not in wanted:continue
   body=_deed_body(r['source_text']) or ''
   lines=[line.strip() for line in body.splitlines() if line.strip()]
   close=max(0,min(len(lines),int(r['closing_lines'] or 0)))
   first=re.sub(r'\s+',' ',str(r['first_text'] or '')).strip().casefold()
   begin=0
   if first and lines:
    combined=''
    for line in lines[:min(12,len(lines))]:
     combined=(combined+' '+line).strip()
     if combined.casefold() in first or first[:min(35,len(first))] in combined.casefold():
      begin+=1
      if len(combined)>=len(first):break
     else:break
   if not begin and lines:begin=1
   lookup[key]=(lines,begin,close)
 found={}
 for row in data:
  key=_report_key(row[ix['Inventarisnummer']],row[ix['Aktenummer']])
  name,modern=row[ix['Historische_naam']],row[modern_ix] if modern_ix is not None else ''
  mention=(key,name,modern)
  if mention not in found:
   lines,begin,close=lookup.get(key,([],0,0))
   hits=_person_location_hits(name,modern,lines,begin,close)
   found[mention]=('; '.join(h['part'] for h in hits),'; '.join(str(h['line']) for h in hits),
                   ' | '.join(h['text'] for h in hits),'; '.join(h['signature'] for h in hits),
                   '; '.join(h['match'] for h in hits),'; '.join(str(h['absolute']) for h in hits))
  row.extend(found[mention])
 return data

def report_rows(kind,inventory='',opts=None,*,include_name_refs=False,defer_person_locations=False):
 kind=_report_kind(kind)
 if kind not in REPORT_DEFS: raise ValueError('onbekend rapport')
 title,sql=REPORT_DEFS[kind]; args=[]
 if kind in ('naamkoppeling','rollabels'):
  c=viewer_con()
  try:
   naamkoppeling_patch.ensure_schema(c)
   if inventory and kind=='naamkoppeling':
    sql+=' WHERE m.Inventarisnummer=?';args.append(inventory)
   sql+=' ORDER BY d.inventory_id,d.deed_no,m.Persoonsnummer' if kind=='naamkoppeling' else ' ORDER BY r.Vermeldingen DESC,r.Canonieke_naam'
   cursor=c.execute(sql,args)
   columns=[x[0] for x in cursor.description]
   data=[list(row) for row in cursor]
   if kind=='naamkoppeling' and include_name_refs:
    person_index=columns.index('Persoonsnummer')
    columns.append('_Naamdetailnummer')
    for row in data:row.append(row[person_index])
  finally:c.close()
  # Naamkoppeling is een apart rapport, maar projectvelden zijn net als bij
  # Personen beschikbaar per akte. De verrijking wordt op dezelfde sleutel gedaan.
  if kind=='naamkoppeling':
   extras=[x for x in ((opts or {}).get('extra_fields') or []) if x in REPORT_PROJECT_FIELDS and x not in columns]
   if extras and 'Inventarisnummer' in columns and 'Aktenummer' in columns:
    em=_report_extra_map(extras,inventory)
    ii=columns.index('Inventarisnummer');di=columns.index('Aktenummer')
    for row in data:
     values=em.get(_report_key(row[ii],row[di]),{})
     row.extend(values.get(field,'') for field in extras)
    columns.extend(extras)
  return title,columns,data
 if inventory and kind in ('schepen','personen'):
  sql+=' WHERE '+('s' if kind=='schepen' else 'p')+'.inventory_id=?';args.append(inventory)
 elif inventory:
  sql += (' where ' if ' where ' not in sql.lower() else ' and ') + (('d.inventory_id=?') if ' from deeds d' in sql else ('p.inventory_id=?' if ' deed_ai_persons p' in sql else ('s.inventory_id=?' if ' deed_ai_ships s' in sql else 'inventory_id=?')));args.append(inventory)
 sql+=' order by 1,2'
 c=viewer_con() if kind=='personen' else con()
 try:
  if kind=='personen' and c.execute("""select count(*) from sqlite_master where type='table'
       and name in ('deed_ai_persons','deed_ai_skippers')""").fetchone()[0]!=2:
   c.close()
   c=con()
  if kind in ('schepen','personen'):naamkoppeling_patch.ensure_schema(c)
  cur=c.execute(sql,args);rows=cur.fetchall();cols=[x[0] for x in cur.description]
 finally:c.close()
 data=[list(r) for r in rows]
 if not include_name_refs and '_Naamdetailnummer' in cols:
  index=cols.index('_Naamdetailnummer');cols.pop(index)
  for row in data:row.pop(index)
 if kind=='personen':
  if defer_person_locations:
   for row in data:row.extend((None,)*len(PERSON_LOCATION_COLUMNS))
  else:
   _report_person_locations(data,cols,inventory)
  cols=cols+list(PERSON_LOCATION_COLUMNS)
 extras=[x for x in ((opts or {}).get('extra_fields') or []) if x in REPORT_PROJECT_FIELDS and x not in cols]
 if extras and 'Inventarisnummer' in cols and 'Aktenummer' in cols:
  em=_report_extra_map(extras,inventory);ii=cols.index('Inventarisnummer');di=cols.index('Aktenummer')
  # v29.419: verrijk elke uiteindelijke rapportregel op zijn eigen bewezen sleutel.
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
def _report_filters(cols,opts):
 # Een ingevuld kolomfilter heeft voorrang op het opgeslagen filter.
 filters=dict(opts.get('filters') or {})
 filters.update({k:v for k,v in (opts.get('quick_filters') or {}).items() if str(v or '').strip()})
 return {col:str(val).strip().casefold() for col,val in filters.items()
         if col in cols and str(val or '').strip()}

def _report_filter_match(value, parts):
 # Alle fragmenten moeten in volgorde voorkomen. Alleen * heeft een speciale betekenis.
 value=str(value if value is not None else '').casefold()
 start=0
 for part in parts:
  found=value.find(part,start)
  if found<0:return False
  start=found+len(part)
 return True

def _report_options(cols,rows,opts=None,*,name_refs=None,deed_refs=None,limit=None,person_location_inventory=None):
 opts=opts or {}; data=[dict(zip(cols,r)) for r in rows]
 cols=[column for column in cols if column!='_Naamdetailnummer']
 for col,pattern in _report_filters(cols,opts).items():
  parts=tuple(part for part in pattern.split('*') if part)
  data=[r for r in data if _report_filter_match(r.get(col),parts)]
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
 total=len(data)
 if limit is not None:data=data[:limit]
 if person_location_inventory is not None and set(cols2).intersection(PERSON_LOCATION_COLUMNS):
  lookup_columns=('Inventarisnummer','Aktenummer','Historische_naam','Moderne_naam')
  lookup_data=[[row.get(c) for c in lookup_columns] for row in data]
  _report_person_locations(lookup_data,lookup_columns,person_location_inventory)
  for row,values in zip(data,lookup_data):
   row.update(zip(PERSON_LOCATION_COLUMNS,values[len(lookup_columns):]))
 if deed_refs is not None and (not group or {'Inventarisnummer','Aktenummer'}<=set(group)):
  for row in data:
   inv=row.get('Inventarisnummer')
   no=deed_no_value(row.get('Aktenummer'))
   deed_refs.append({'inv':inv,'no':no} if inv and no else None)
 if name_refs is not None and not group:
  for row in data[:500]:
   number=row.get('_Naamdetailnummer')
   name_refs.append({'inv':row['Inventarisnummer'],'no':row['Aktenummer'],'number':number} if number is not None else None)
 return cols2,[[r.get(c,'') for c in cols2] for r in data],total

def _report_uses_person_locations(opts):
 fields=set(opts.get('group') or ())
 fields.update(spec.get('column') for spec in (opts.get('sort') or ()))
 for key in ('filters','quick_filters'):
  fields.update(column for column,value in (opts.get(key) or {}).items() if str(value or '').strip())
 return bool(fields.intersection(PERSON_LOCATION_COLUMNS))
def _report_opts_from_query(q):
 try:return json.loads(q.get('opts',['{}'])[0] or '{}')
 except:return {}

def _upgrade_report_columns(base,settings):
 """Vul oudere, onverdichte rapportselecties aan met nieuwe standaardkolommen."""
 opts=settings.get('opts') or {}
 columns=list(opts.get('columns') or [])
 if not columns or opts.get('group'):return settings
 def add(fields,anchors):
  index=max((i+1 for i,column in enumerate(columns) if column in anchors),default=len(columns))
  columns[index:index]=[field for field in fields if field not in columns]
 if base in ('naamkoppeling','akten') and not settings.get('multiple_scheepsvelden_bekend'):
  original=naamkoppeling_patch.MENTION_DEED_FIELDS
  extra=naamkoppeling_patch.MENTION_EXTRA_DEED_FIELDS
  multiple=naamkoppeling_patch.MULTIPLE_SHIP_FIELDS
  fields=multiple
  if base=='naamkoppeling' and not settings.get('naamkoppeling_aktekolommen_v2'):
   fields=(extra if settings.get('naamkoppeling_aktekolommen_bekend') else original+extra)+multiple
  add(fields,('Observaties_per_naamvorm',*original,*extra,*multiple))
 if base in naamkoppeling_patch.REPORT_NAME_COLUMNS and not settings.get('naamkolommen_v29_700_bekend'):
  fields=naamkoppeling_patch.REPORT_NAME_COLUMNS[base]
  add(fields,(fields[0],'Historische_naam','Historische_naam_origineel','Schipper'))
 return {**settings,'opts':{**opts,'columns':columns}}

def _report_name_patch_notice(base):
 if base not in naamkoppeling_patch.REPORT_NAME_COLUMNS:return ''
 with closing(viewer_con()) as db:
  row=db.execute('SELECT source_revision,result_revision FROM person_name_patch_state WHERE id=1').fetchone()
 if not row or row[1] is None:
  return 'Naamkoppeling nog niet berekend. Kies Patch → Canonieke namen en rollabels berekenen.'
 if row[0]!=row[1]:
  return 'Naamkoppeling bijwerken. Kies Patch → Canonieke namen en rollabels berekenen.'
 return ''

def report_xlsx(kind,inventory='',opts=None):
 opts=opts or {}
 deferred=_report_kind(kind)=='personen' and not _report_uses_person_locations(opts)
 title,cols,rows=report_rows(kind,inventory,opts,defer_person_locations=deferred)
 cols,rows,_=_report_options(cols,rows,opts,person_location_inventory=inventory if deferred else None)
 wb=Workbook(write_only=True)
 try:
  ws=wb.create_sheet(title[:31])
  ws.freeze_panes='A2'
  ws.auto_filter.ref=f'A1:{get_column_letter(len(cols))}{len(rows)+1}'
  # Kies de breedte uit de kop en de eerste 199 gegevensrijen.
  sample=rows[:199]
  header=[]
  for i,name in enumerate(cols):
   width=max(len(str(name or '')),max((len(str(row[i] or '')) for row in sample),default=0))
   ws.column_dimensions[get_column_letter(i+1)].width=min(max(width+2,10),55)
   cell=WriteOnlyCell(ws,value=name)
   cell.font=Font(bold=True);cell.alignment=Alignment(vertical='top')
   header.append(cell)
  ws.append(header)
  prevent_formulas=title in ('Personen','Schepen en schippers','Naamkoppeling per vermelding','Rollen per canonieke naam (projectbreed)')
  for row in rows:
   if prevent_formulas:
    for i,value in enumerate(row):
     if isinstance(value,str) and len(value)>1 and value.startswith('='):
      cell=WriteOnlyCell(ws,value=value)
      cell.data_type='s'
      row[i]=cell
   ws.append(row)
  bio=io.BytesIO()
  wb.save(bio)
  return title,bio.getvalue()
 finally:
  wb.close()



def _summary_split_candidates(c,inv='',no=None,review_scope='open'):
 columns={row[1] for row in c.execute('pragma table_info(deed_multiple_acts_review)')}
 review_hash='mr.split_source_hash' if 'split_source_hash' in columns else 'NULL'
 identity=('(r.deed_uid=d.deed_uid OR (r.deed_uid IS NULL AND r.deed_no=d.deed_no))'
           if 'deed_uid' in columns else 'r.deed_no=d.deed_no')
 review_join=f'''LEFT JOIN deed_multiple_acts_review mr ON mr.rowid=(
  SELECT r.rowid FROM deed_multiple_acts_review r
   WHERE r.inventory_id=d.inventory_id AND {identity}
   ORDER BY r.reviewed_at DESC,r.rowid DESC LIMIT 1
 )''' if columns else ''
 review_fields=f'mr.status AS review_status,{review_hash} AS review_hash' if columns else 'NULL AS review_status,NULL AS review_hash'
 sql=f"""
 SELECT d.inventory_id,d.deed_no,d.deed_uid,d.content_hash,d.source_text,d.start_file,a.samenvatting,{review_fields}
 FROM deeds d JOIN deed_ai_analysis a ON a.rowid=(
  SELECT aa.rowid FROM deed_ai_analysis aa
  WHERE aa.inventory_id=d.inventory_id AND aa.deed_no=d.deed_no
    AND (aa.deed_uid=d.deed_uid OR (aa.deed_uid IS NULL AND d.deed_uid IS NULL))
    AND coalesce(aa.analysis_source_hash,'')=coalesce(d.content_hash,'')
    AND lower(trim(aa.status)) IN ('ok','success','succes','successful','done','gereed')
  ORDER BY aa.analyzed_at DESC,aa.rowid DESC LIMIT 1
 )
 {review_join}
 WHERE d.deed_no>0 AND d.deed_no=CAST(d.deed_no AS INTEGER)
   AND trim(coalesce(a.samenvatting,''))<>''
 """
 args=[]
 if inv:
  sql+=' AND d.inventory_id=?';args.append(inv)
 if no is not None:
  sql+=' AND d.deed_no=?';args.append(no)
 for row in c.execute(sql+' ORDER BY d.inventory_id,d.deed_no',args):
  ignored=row['review_status']=='niet_relevant' and (
   row['review_hash'] is None or row['review_hash']==(row['content_hash'] or _content_hash_text(row['source_text'])))
  if review_scope!='all' and ignored!=(review_scope=='ignored'):continue
  signal,expected=summary_signal(row['samenvatting'])
  if signal or ignored:
   yield row,signal or 'Gecontroleerd',expected

def _suggest_summary_split(inv,no,token):
 with closing(viewer_con()) as c:
  found=next(_summary_split_candidates(c,inv,no),None)
  db_lines=_deed_split_scan_lines(c,inv,no) if found else []
 if not found:raise ValueError('Geen actuele AI-samenvatting voor deze akte. Open de proef opnieuw.')
 row,_,expected=found
 source=row['source_text'] or ''
 if not isinstance(token,str) or token!=source_token(source):
  raise ValueError('De brontekst is gewijzigd. Open de proef opnieuw.')
 lines=_deed_body(source).splitlines()
 if sum(bool(line.strip()) for line in lines)<10:
  return {'options':[],'toelichting':'Te weinig HTR-regels om twee afzonderlijke delen voor te stellen.'}
 key=deepseek_key()
 if not key:raise ValueError('Stel eerst een DeepSeek-sleutel in.')
 model=deepseek_selected_model()
 payload={'model':model,'messages':[
  {'role':'system','content':'Je beoordeelt fysieke aktegrenzen in vroegmoderne notariële HTR. Antwoord uitsluitend met JSON.'},
  {'role':'user','content':boundary_prompt(row['samenvatting'],lines,expected,_split_line_scans(lines,db_lines))},
 ],'temperature':0.0,'max_tokens':1800,'stream':False,'thinking':{'type':'disabled'},'response_format':{'type':'json_object'}}
 result=_deepseek_post_json(payload,key,120)
 options,explanation=validate_boundary_reply(_ai_json_content(_deepseek_content(result)),lines,expected)
 with closing(viewer_con()) as c:
  latest=next(_summary_split_candidates(c,inv,no),None)
  _split_candidates_with_prefix(c,lines,_deed_split_scan_lines(c,inv,no),options)
 if not latest or (latest[0]['deed_uid'],latest[0]['source_text'],latest[0]['samenvatting'])!=(
     row['deed_uid'],source,row['samenvatting']):
  raise ValueError('Akte of samenvatting is intussen gewijzigd. Open de proef opnieuw.')
 return {'options':options,'toelichting':explanation,'model':str(result.get('model') or model)}

def _summary_split_date(text):
 lines=[line.strip() for line in text.splitlines() if line.strip()][:2]
 if not lines or not DATE_START.match(MARKER.sub('',lines[0])):
  return None, {}
 found=detect_dates(' '.join(lines))
 if not found:return None, {}
 date=found[0]
 if date.get('complete'):
  try:return datetime.fromisoformat(date['iso']).date().isoformat(),date
  except ValueError:pass
 return None,date

def _start_summary_split_reanalysis(inv,deeds,target,inline=False,progress=None):
 key='__split__:'+str(inv)+':'+str(time.monotonic_ns())
 job_update(key,status='bezig',phase='proef na akte-splitsing',total=len(deeds),project=str(target))
 def run():
  _TASK_CONTEXT.db=target
  issues=[]
  try:
   for i,(no,uid,source_hash) in enumerate(deeds):
    with closing(viewer_con()) as c:
     current=c.execute('SELECT deed_uid,content_hash,source_text FROM deeds WHERE inventory_id=? AND deed_no=?',(inv,no)).fetchone()
    if not current or (str(current[0]),current[1])!=(uid,source_hash):
     issues.append(f'Akte {no}: bron intussen gewijzigd.')
     continue
    def step(label, action):
     job_update(key,current=i,message=f'Akte {deed_no_label(no)} · {label}',issues=list(issues))
     if progress:progress(i,deed_no_label(no),label)
     try: action()
     except Exception as error:issues.append(f'Akte {deed_no_label(no)} · {label}: {error}')
    step('Taalanalyse',lambda:analyze_language_inventory(inv,no,skip_existing=False))
    def translate():
     with closing(viewer_con()) as c:
      needed=translation_targets(c,inv,no)
     if needed:
      if not deepseek_key():raise RuntimeError('Geen DeepSeek-sleutel.')
      _,error=translate_one_deed(inv,no)
      if error:raise RuntimeError(error)
    step('Vertaling waar nodig',translate)
    def keywords():
     with closing(con()) as c,c:
      analyze_keywords_deed(c,inv,no)
    step('Steekwoorden',keywords)
    def analyze():
     if not deepseek_key():raise RuntimeError('Geen DeepSeek-sleutel.')
     body=_deed_body(current['source_text'] or '')
     result,model=deepseek_analyze_deed(body,180)
     with closing(con()) as c,c:
      c.execute('BEGIN IMMEDIATE')
      identity=c.execute('SELECT deed_uid,content_hash FROM deeds WHERE inventory_id=? AND deed_no=?',(inv,no)).fetchone()
      if not identity or (str(identity[0]),identity[1])!=(uid,source_hash):raise RuntimeError('Bron intussen gewijzigd.')
      save_ai_analysis(inv,no,result,model,db=c,do_commit=False)
     with closing(viewer_con()) as c:
      maritime=c.execute("SELECT maritiem_analyse FROM deed_keyword_analysis WHERE inventory_id=? AND deed_no=?",(inv,no)).fetchone()
     if maritime and maritime[0]=='Y':
      verdict,reason=deepseek_assess_wrak(body,45)
      with closing(con()) as c,c:
       c.execute('BEGIN IMMEDIATE')
       identity=c.execute('SELECT deed_uid,content_hash FROM deeds WHERE inventory_id=? AND deed_no=?',(inv,no)).fetchone()
       if identity and (str(identity[0]),identity[1])==(uid,source_hash):save_ai_wrak(inv,no,verdict,reason,db=c,do_commit=False)
    step('AI-samenvatting en entiteiten',analyze)
    step('Scheepscategorie',lambda:_patch_akte_schepen(only=[(inv,no)]))
    step('Aktetype',lambda:_patch_akte_typen(only=[(inv,no)]))
    job_update(key,current=i+1,issues=list(issues))
  except Exception as error:
   issues.append(str(error))
  finally:
   job_update(key,status='fout' if issues else 'gereed',issues=issues,
              message='Heranalyse afgerond. Werk de projectbrede naamkoppeling bij als je die gebruikt.')
 if inline:run()
 else:
  try:threading.Thread(target=run,daemon=True).start()
  except Exception as error:job_update(key,status='fout',issues=[str(error)],message='Splitsing opgeslagen. Heranalyse kon niet starten.')
 return key

def _save_deed_split(inv,base,cuts,trial_token=None,batch_job=None):
 c=None
 try:
  if not inv or not base:raise ValueError('Inventarisnummer of aktenummer ontbreekt')
  if isinstance(base,float) and not base.is_integer():raise ValueError('Splits een hoofdakte (bijv. 220), niet een bestaande subakte.')
  c=con();c.execute('BEGIN IMMEDIATE');ensure_deed_identity_schema(c)
  row=c.execute('select * from deeds where inventory_id=? and deed_no=?',(inv,base)).fetchone()
  if not row:raise ValueError('Akte niet gevonden')
  if trial_token is not None:
   if not SESSION_PROJECT_OPEN:raise ValueError('Open eerst een project.')
   if project_background_busy(batch_job) or TRANSLATE_JOB.get('running') or TRANSLATION_QUALITY_JOB.get('running') or naamkoppeling_patch.PATCH_LOCK.locked():
    raise ValueError('Wacht tot de lopende achtergrondverwerking klaar is.')
   if source_token(row['source_text'] or '')!=trial_token:
    raise ValueError('De brontekst is gewijzigd. Open de proef opnieuw.')
   if not deepseek_key():raise ValueError('Stel eerst een DeepSeek-sleutel in voor de heranalyse.')
   if not next(_summary_split_candidates(c,inv,base),None):
    raise ValueError('Voor deze akte is geen actuele samenvatting meer beschikbaar voor de proef.')
  # v29.462: maak eerst een herstelbare snapshot van hoofdakte en alle bestaande subakten.
  backup_id=_backup_manual_split(c,inv,base)
  body=_deed_body(row['source_text'] or '');lines=body.splitlines()
  cuts=[x for x in cuts if 0<x<len(lines)]
  if not cuts:raise ValueError('Plaats minimaal één knippunt.')
  bounds=[0]+cuts+[len(lines)];parts=['\n'.join(lines[bounds[i]:bounds[i+1]]).strip() for i in range(len(bounds)-1)]
  if any(not x for x in parts):raise ValueError('Een knippunt levert een lege akte op.')
  # v29.462 VEILIG SPLITSEN: bestaande subakten (10.1, 10.2, ...) zijn zelfstandige
  # akten en mogen NOOIT worden verwijderd of overschreven wanneer hoofdakte 10
  # opnieuw wordt gesplitst. Reserveer voor nieuwe delen alleen vrije decimalen.
  lo=float(base);hi=lo+1
  oldkids=[float(r['deed_no']) for r in c.execute('select deed_no from deeds where inventory_id=? and deed_no>? and deed_no<? order by deed_no',(inv,lo,hi))]
  used_labels={deed_no_label(x) for x in oldkids}
  new_child_nos=[]
  suffix=1
  for _ in range(max(0,len(parts)-1)):
   while deed_no_label(float(f'{int(base)}.{suffix}')) in used_labels:
    suffix+=1
   nn=float(f'{int(base)}.{suffix}')
   # Extra harde bescherming: zelfs bij afwijkende float/labelrepresentatie nooit overschrijven.
   if c.execute('select 1 from deeds where inventory_id=? and deed_no=?',(inv,nn)).fetchone():
    raise ValueError(f'Veiligheidsstop: akte {deed_no_label(nn)} bestaat al; niets is opgeslagen.')
   new_child_nos.append(nn);used_labels.add(deed_no_label(nn));suffix+=1
  if oldkids:
   _ilog('SPLIT-VEILIG',f"inventaris={inv} hoofdakte={deed_no_label(base)} bestaande_subakten={','.join(deed_no_label(x) for x in oldkids)} blijven onaangeroerd; nieuwe_delen={','.join(deed_no_label(x) for x in new_child_nos) or '-'}")
  # Afgeleide analyse van de hoofdakte ongeldig maken; brondata/pages blijven behouden.
  for t in ('deed_language','deed_language_segments','deed_translations','deed_keyword_analysis','deed_ai_analysis','deed_ai_persons','deed_ai_ships','deed_ai_skippers','deed_ai_locations','deed_ai_goods','deed_ai_organizations','deed_ai_artworks','deed_ai_estate_items'):
   try:c.execute(f'delete from {t} where inventory_id=? and deed_no=?',(inv,base))
   except sqlite3.Error:pass
  pageids=[x['page_id'] for x in c.execute('select page_id from deed_pages where inventory_id=? and deed_no=? order by seq',(inv,base))]
  if not pageids: raise ValueError('Geen bronpagina’s voor deze akte gevonden.')
  # Koppel ieder handmatig deel aan de echte HTR-regel waarop het begint.
  db_lines=_split_scan_lines(c,pageids)
  date_parts=parts
  adjusted=_shift_split_prefixes(c,lines,db_lines,cuts)
  moved=[]
  if adjusted:
   new_cuts=[adjusted.get(cut,cut) for cut in cuts]
   if sorted(set(new_cuts))!=new_cuts:raise ValueError('De kantlijncorrectie geeft overlappende knippen.')
   bounds=[0]+new_cuts+[len(lines)]
   parts=['\n'.join(lines[a:b]).strip() for a,b in zip(bounds,bounds[1:])]
   if any(not x for x in parts):raise ValueError('De kantlijncorrectie levert een leeg aktedeel op.')
   moved=[{'van':cut+1,'naar':adjusted[cut]+1} for cut in cuts if cut in adjusted]
   cuts=new_cuts
  def _snorm(v): return re.sub(r'[^0-9a-z]+',' ',str(v or '').lower()).strip()
  def _locate_start(src_index, fallback_index=0):
   probes=[]
   for z in lines[src_index:src_index+12]:
    nz=_snorm(z)
    if nz: probes.append(nz)
    if len(probes)>=4: break
   best=None; best_count=0
   for j,lr in enumerate(db_lines):
    if probes and _snorm(lr['text'])!=probes[0]: continue
    score=0; k=j
    for pr in probes:
     while k<len(db_lines) and not _snorm(db_lines[k]['text']): k+=1
     if k<len(db_lines) and _snorm(db_lines[k]['text'])==pr: score+=1;k+=1
     else: break
    if best is None or score>best[0]:best=(score,j);best_count=1
    elif score==best[0]:best_count+=1
   if trial_token is not None and src_index and (not best or not best[0] or best_count!=1 or best[1]<=fallback_index):
    raise ValueError(f'Knip vóór HTR-regel {src_index+1} is niet eenduidig op de bronpagina gevonden.')
   if best and best[0]>=1:return db_lines[best[1]]
   return db_lines[min(max(0,fallback_index),len(db_lines)-1)] if db_lines else {'page_index':0,'page_id':pageids[0],'seq':1,'region_id':'','line_id':'','text':''}
  starts=[]
  prevj=0
  for bi in bounds[:-1]:
   m=_locate_start(bi,prevj); starts.append(m); prevj=db_lines.index(m) if m in db_lines else prevj
  if trial_token is not None:
   trial_dates={}
   for no,txt,st in zip([base]+new_child_nos,date_parts,starts):
    date_lines=[line for line in txt.splitlines() if line.strip()]
    for offset in range(6,0,-1):
     if len(date_lines)<=offset or not DATE_START.match(MARKER.sub('',date_lines[offset].strip())):continue
     if st not in db_lines:break
     j=db_lines.index(st)
     tail=[k for k in range(j+1,len(db_lines)) if db_lines[k]['page_id']==st['page_id'] and db_lines[k]['text'].strip()]
     if len(tail)<offset:continue
     prefix=_split_page_prefix(c,db_lines,tail[offset-1])
     if [normalize_search_text(line['text']) for line in prefix]==[normalize_search_text(line) for line in date_lines[:offset]]:
      date_lines=date_lines[offset:]
      break
    trial_dates[no]=_summary_split_date('\n'.join(date_lines))
  else:trial_dates={}
  split_nos=[base]+new_child_nos
  split_uids=[row['deed_uid']]+[_next_deed_uid(c,inv) for _ in new_child_nos]
  targets=[]
  for i,(no,txt,st,uid) in enumerate(zip(split_nos,parts,starts,split_uids)):
   spi=st['page_index']
   epi=max(spi,starts[i+1]['page_index']) if i+1<len(starts) else len(pageids)-1
   own_pages,_=_split_pages_for_text(db_lines,txt,pageids,spi,epi)
   fields=_split_scan_fields(c,own_pages)
   date=trial_dates[no][0] if no in trial_dates else row['work_date']
   source=f"Akte {deed_no_label(no)}\nDatum: {date or 'onbekend'}\nBestand: {fields['source_files']}\n\n{txt}"
   content_hash=_content_hash_text(source)
   fields.update(source_text=source,content_hash=content_hash,deed_uid=uid,
                 search_text=normalize_search_text(txt),first_text=txt[:500],line_count=len(txt.splitlines()))
   if i==0:
    c.execute('update deeds set '+','.join(key+'=?' for key in fields)+' where inventory_id=? and deed_no=?',
              (*fields.values(),inv,base))
   else:
    values={key:row[key] for key in row.keys() if key not in ('id','global_akte_id')}
    values.update(fields,deed_no=no)
    c.execute('insert into deeds('+','.join(values)+') values('+','.join('?' for _ in values)+')',tuple(values.values()))
   _write_split_page_links(c,inv,no,uid,own_pages)
   targets.append((no,str(uid),content_hash))
   c.execute('insert or replace into deed_manual_boundaries(inventory_id,deed_no,start_page_id,start_region_id,start_line_id,start_line_seq,start_text,created_at) values(?,?,?,?,?,?,?,datetime(\'now\'))',(inv,no,st.get('page_id'),st.get('region_id'),st.get('line_id'),st.get('seq'),st.get('text')))
   _ilog('SPLIT-GRENS',f"inventaris={inv} akte={deed_no_label(no)} uid={uid} pagina_id={st.get('page_id')} regel={st.get('seq')} regio={st.get('region_id')} paginas={len(own_pages)}")
  c.execute("insert into project_meta(key,value) values(?,?) on conflict(key) do update set value=excluded.value",('manual_split:'+inv+':'+deed_no_label(base),json.dumps({'cuts':cuts,'parts':len(parts),'at':datetime.now().isoformat(timespec='seconds')})))
  if trial_dates:
   available=set(row.keys())
   for no,(date,components) in trial_dates.items():
    fields=dict(work_date=date,date_status='gelezen' if date else 'onbekend',date_basis=components.get('raw'))
    for component in ('year','month','day'):
     value=components.get(component)
     fields[f'source_{component}']=value
     fields[f'text_{component}']=value
     fields[f'source_{component}_raw']=value
     fields[f'text_{component}_raw']=None
     fields[f'source_{component}_origin']='gelezen' if value else None
    for field in ('akte_hoofdgroep','akte_type_genormaliseerd','akte_type_bron','scheepscategorie',
                  'aantal_unieke_scheepsnamen','aantal_unieke_schippers','multiple_ship_names','multiple_skippers'):
     fields[field]=None
    field_names=[field for field in fields if field in available]
    c.execute('update deeds set '+','.join(field+'=?' for field in field_names)+' where inventory_id=? and deed_no=?',
              (*[fields[field] for field in field_names],inv,no))
  refresh_global_deed_ids(c,inv)
  c.commit();c.close()
  split_deeds=list(split_nos)
  _ilog('SPLIT',f"inventaris={inv} akte={deed_no_label(base)} opgeslagen als "+','.join(deed_no_label(x) for x in split_deeds))
  return ({'ok':True,'inventory_id':inv,'base':base,'deeds':split_deeds,'backup_id':backup_id,
           'kantlijn_knippen':moved},targets)
 except Exception:
  if c is not None:
   try:c.rollback();c.close()
   except sqlite3.Error:pass
  raise

_SPLIT_BATCH_LOCK=threading.Lock()

def _split_batch_status(target,key=None):
 with JOB_LOCK:
  if key is None:
   key=next((k for k in reversed(JOBS) if k.startswith('__split_batch__:') and JOBS[k].get('project')==str(target)),None)
  job=JOBS.get(key,{})
  if not key or not key.startswith('__split_batch__:') or job.get('project')!=str(target):return {}
  return {**job,'key':key}

def _start_split_batch(inv):
 if not SESSION_PROJECT_OPEN:raise ValueError('Open eerst een project.')
 if not deepseek_key():raise ValueError('Stel eerst een DeepSeek-sleutel in.')
 target=_context_db().resolve()
 with _SPLIT_BATCH_LOCK:
  if project_background_busy() or TRANSLATE_JOB.get('running') or TRANSLATION_QUALITY_JOB.get('running') or naamkoppeling_patch.PATCH_LOCK.locked():
   raise ValueError('Wacht tot de lopende achtergrondverwerking klaar is.')
  with closing(viewer_con()) as db:
   candidates=[(row['inventory_id'],row['deed_no'],source_token(row['source_text'] or ''))
               for row,_,_ in _summary_split_candidates(db,inv)]
  if not candidates:raise ValueError('Geen kandidaten gevonden voor deze selectie.')
  key='__split_batch__:'+str(time.monotonic_ns())
  job_update(key,status='bezig',phase='Kandidaten laden',total=len(candidates),project=str(target),
             selectie=inv,resultaten=[],gesplitst=0,geanalyseerd=0,controle=0,fouten=0)
 def run():
  _TASK_CONTEXT.db=target
  counts=dict(gesplitst=0,geanalyseerd=0,controle=0,fouten=0)
  results=[]
  try:
   for candidate_inv,no,token in candidates:
    if _split_batch_status(target,key).get('stop'):break
    label=f'Inventaris {candidate_inv} · akte {deed_no_label(no)}'
    entry=dict(inv=candidate_inv,akte=no)
    job_update(key,actieve_akte=label,phase='AI zoekt knippunten',analyse_akte='',analyse_stap='')
    try:
     proposal=_suggest_summary_split(candidate_inv,no,token)
     cuts=sorted(option['cut'] for option in proposal['options'])
     if not cuts or len(cuts)!=len(set(cuts)):
      counts['controle']+=1
      entry.update(status='Controleren',melding=proposal['toelichting'] or 'Geen eenduidige knip.')
     else:
      job_update(key,phase='Splitsing opslaan')
      result,targets=_save_deed_split(candidate_inv,no,cuts,token,batch_job=key)
      counts['gesplitst']+=1
      job_update(key,phase='Nieuwe aktedelen heranalyseren',**counts)
      entry.update(delen=result['deeds'],knippen=[cut+1 for cut in cuts])
      def progress(current,part,step):
       job_update(key,analyse_gereed=current,analyse_totaal=len(targets),
                  analyse_akte=str(part),analyse_stap=step)
      child=_start_summary_split_reanalysis(candidate_inv,targets,target,inline=True,progress=progress)
      with JOB_LOCK:
       outcome=JOBS.pop(child,{})
      issues=outcome.get('issues',[])
      if outcome.get('status')=='gereed':
       counts['geanalyseerd']+=1
       entry.update(status='Klaar',melding='')
      else:
       counts['fouten']+=1
       entry.update(status='Gesplitst · analyse controleren',melding=' · '.join(issues) or 'Heranalyse onvolledig.')
    except Exception as error:
     counts['fouten']+=1
     entry.update(status='Fout',melding=str(error))
    results.append(entry)
    job_update(key,current=len(results),resultaten=list(results),**counts)
   stopped=len(results)<len(candidates)
   job_update(key,status='gestopt' if stopped else 'gereed',phase='Gestopt' if stopped else 'Afgerond',
              actieve_akte='',analyse_akte='',analyse_stap='',analyse_totaal=0)
  except Exception as error:job_update(key,status='fout',phase=str(error))
 try:threading.Thread(target=run,daemon=True).start()
 except Exception as error:job_update(key,status='fout',phase=str(error));raise
 return {'job':key,'total':len(candidates)}

def _split_pages_for_text(db_lines,text,pageids,first,last):
 """Verklein alleen bij een eenduidige overeenkomst met de fysieke HTR."""
 logical=[]
 for line in db_lines:
  raw=unicodedata.normalize('NFKC',line['text']).strip()
  if not raw:continue
  page=line['page_index']
  if logical and logical[-1][0].endswith('¬') and re.match(r'^[A-Za-zÀ-ÖØ-öø-ÿ]',raw):
   previous,begin,_=logical[-1]
   logical[-1]=(previous[:-1]+raw,begin,page)
  else:logical.append((raw,page,page))
 wanted=[normalize_search_text(line) for line in text.splitlines() if line.strip()]
 actual=[normalize_search_text(line[0]) for line in logical]
 hits=[]
 if wanted:
  for pos,value in enumerate(actual):
   end=pos+len(wanted)
   if value!=wanted[0] or end>len(actual):continue
   begin_page,end_page=logical[pos][1],logical[end-1][2]
   if first<=begin_page<=end_page<=last and actual[pos:end]==wanted:
    hits.append((begin_page,end_page))
 if len(hits)==1:
  begin_page,end_page=hits[0]
 elif not hits and len(wanted)>=2:
  # Een akte kan tussen genummerde HTR-regels door marginaaldruk of
  # paginanummers overslaan. Vergelijk alle tekstregels, in beide richtingen.
  # Alleen dezelfde begin- en eindpagina geven voldoende bewijs.
  allowed=[i for i,(_,a,b) in enumerate(logical) if first<=a<=b<=last]
  def match(indices,lines):
   indices=iter(indices)
   found=[]
   for line in lines:
    pos=next((i for i in indices if actual[i]==line),None)
    if pos is None:return []
    found.append(pos)
   return found
  earliest=match(allowed,wanted)
  latest=match(reversed(allowed),reversed(wanted))[::-1]
  def extent(positions):
   return (logical[positions[0]][1],logical[positions[-1]][2]) if positions else None
  span=extent(earliest)
  if span is None or span!=extent(latest):return pageids[first:last+1],False
  begin_page,end_page=span
 else:return pageids[first:last+1],False
 return pageids[begin_page:end_page+1],True

def _split_scan_lines(c,pageids):
 return [dict(row,page_index=i)
         for i,pid in enumerate(pageids)
         for row in c.execute('''select l.page_id,l.seq,l.region_id,l.line_id,coalesce(l.text,'') as text,p.scan,p.jpg
                                 from lines l join pages p on p.id=l.page_id where l.page_id=? order by l.seq''',(pid,))]

def _deed_split_scan_lines(c,inv,no):
 pageids=[row[0] for row in c.execute('select page_id from deed_pages where inventory_id=? and deed_no=? order by seq',(inv,no))]
 return _split_scan_lines(c,pageids)

def _split_line_scans(lines,db_lines):
 def key(text):return normalize_search_text(text).casefold()
 logical=[]
 for line in db_lines:
  raw=line['text'].strip()
  if not raw:continue
  name=scan_basename(line['jpg'])
  scan=str(line['scan'] or '').strip()
  label=scan.zfill(4) if scan.isdigit() else scan or name
  if logical and logical[-1][0].endswith('¬') and re.match(r'^[A-Za-zÀ-ÖØ-öø-ÿ]',raw):
   previous,scans=logical[-1]
   logical[-1]=(previous[:-1]+raw,tuple(dict.fromkeys((*scans,label))))
  else:logical.append((raw,(label,)))
 text=[(i,key(line)) for i,line in enumerate(lines) if line.strip()]
 actual=[key(raw) for raw,_ in logical]
 def match(indexes,wanted):
  indexes=iter(indexes);found={}
  for i,value in wanted:
   pos=next((j for j in indexes if actual[j]==value),None)
   if pos is None:return {}
   found[i]=pos
  return found
 left=match(range(len(logical)),text)
 right=match(range(len(logical)-1,-1,-1),reversed(text))
 by_value={}
 if not left:
  for i,value in enumerate(actual):by_value.setdefault(value,[]).append(i)
 result=['']*len(lines)
 for i,value in text:
  if left and logical[left[i]][1]==logical[right[i]][1]:
   result[i]=' / '.join(filter(None,logical[left[i]][1]))
  elif not left and len(by_value[value])==1:
   result[i]=' / '.join(filter(None,logical[by_value[value][0]][1]))
 return result

_SPLIT_FOLIO = re.compile(r"(?:n[.°ºo]?|no\.?|fo(?:l)?[.:]?)\s*(?:\d+|[ivxlcdm]+)(?:\s+[a-z])?[. ]*",re.I)
_SPLIT_FRAGMENT = re.compile(r"[^\W\d_]{1,4}[. ]*",re.I|re.UNICODE)
_SPLIT_SHORT_WORDS = {'ja','nee','neen','ick','ik','wy','wij','nots','mr','item'}
_SPLIT_DAMAGED_PREFIX = {'nden','huyd','uyde','uden','od','oij'}

def _split_page_prefix(c,db_lines,index):
 """Alleen de marge vóór de eerste inhoudelijke regel op dezelfde pagina."""
 start=db_lines[index]
 pid=start['page_id']
 prefix=[line for line in db_lines[:index] if line['page_id']==pid and line['text'].strip()]
 if not prefix or len(prefix)>6:return []
 first=db_lines.index(prefix[0])
 previous=next((line for line in reversed(db_lines[:first]) if line['text'].strip()),None)
 new_scan=previous is not None and (start.get('jpg') or start.get('scan'))!=(
     previous.get('jpg') or previous.get('scan'))
 # Bij herstel kan de scanlijst alleen uit de nieuwe scan bestaan.
 # Een expliciet folionummer blijft dan voldoende om de korte ruis te herkennen.
 page=[dict(row) for row in c.execute('select * from lines where page_id=? order by seq',(pid,))]
 regions={rid:pos for pos,rid in enumerate(dict.fromkeys(row['region_id'] for row in page))}
 cached={row['rid']:row.get('kind') for row in page_snapshot_readonly(c,pid) if row.get('rid')}
 if not cached and page and all(row[k] is not None for row in page for k in ('x1','x2')):
  for row in page:row['text']=row['text'] or ''
  cached,_=classify(page,regions)
 corrections={row[0]:row[1] for row in c.execute('select region_id,kind from corrections where page_id=?',(pid,))}
 cached.update(corrections)
 has_marker=False
 fragments=[]
 for line in prefix:
  rid=line['region_id'];txt=line['text'].strip()
  if rid is None or len(txt.split())>3:return []
  kind=cached.get(rid)
  if rid!=start['region_id'] and (kind in ('margin','pagenumber') or _SPLIT_FOLIO.fullmatch(txt) and rid not in corrections):
   if kind not in ('margin','pagenumber') and sum(row['region_id']==rid and bool((row['text'] or '').strip()) for row in page)!=1:return []
   has_marker=True
   continue
  if rid in corrections or kind in ('signature','closing') or not _SPLIT_FRAGMENT.fullmatch(txt) or txt.rstrip('. ').casefold() in _SPLIT_SHORT_WORDS:
   return []
  if rid==start['region_id'] and not (new_scan or previous is None):return []
  fragments.append(txt.casefold())
 if fragments and not has_marker:
  opening=MARKER.sub('',start['text'].strip())
  if not (new_scan and (DATE_START.match(opening) or NOTARY_START.match(opening))
          and any(fragment in _SPLIT_DAMAGED_PREFIX for fragment in fragments)
          and all(fragment in _SPLIT_DAMAGED_PREFIX or len(fragment)==1 for fragment in fragments)):
   return []
 return prefix

def _shift_split_prefixes(c,lines,db_lines,cuts):
 """Schuif een knip terug over bewezen margeregels op de nieuwe pagina."""
 def key(text):return normalize_search_text(text).casefold()
 numbered=[(i,key(line['text'])) for i,line in enumerate(db_lines) if line['text'].strip()]
 text=[key(line) for line in lines]
 indexes={value:[] for value in (text[cut] for cut in cuts)}
 for pos,(_,value) in enumerate(numbered):
  if value in indexes:indexes[value].append(pos)
 adjusted={}
 for cut in cuts:
  probe=[value for value in text[cut:cut+10] if value][:4]
  if not probe or not text[cut]:continue
  matches=[numbered[pos][0] for pos in indexes[text[cut]]
           if [value for _,value in numbered[pos:pos+len(probe)]]==probe]
  if len(matches)!=1:continue
  prefix=_split_page_prefix(c,db_lines,matches[0])
  if not prefix:continue
  wanted=[key(line['text']) for line in prefix]
  before=[i for i in range(max(0,cut-10),cut) if text[i]]
  if len(before)<len(wanted) or [text[i] for i in before[-len(wanted):]]!=wanted:continue
  shifted=before[-len(wanted)]
  if shifted>0:adjusted[cut]=shifted
 return adjusted

def _split_candidates_with_prefix(c,lines,db_lines,options):
 if not options:return {}
 adjusted=_shift_split_prefixes(c,lines,db_lines,[option['cut'] for option in options])
 for option in options:
  target=adjusted.get(option['cut'])
  if target is not None:
   option.update(cut=target,line=target+1,after=lines[target],
                 before=lines[target-1],
                 reason=option['reason']+' · kantlijn op de nieuwe scan meegenomen')
 return adjusted

def _split_scan_fields(c,pageids):
 pages=[c.execute('select scan,side,jpg from pages where id=?',(pid,)).fetchone() for pid in pageids]
 if not pages or not all(pages):raise ValueError('Bronpagina van de akte ontbreekt.')
 first,last=pages[0],pages[-1]
 files=', '.join(dict.fromkeys(scan_basename(row['jpg']) for row in pages if row['jpg']))
 return dict(page_count=len(pageids),start_page_id=pageids[0],end_page_id=pageids[-1],
             start_scan=first['scan'],start_side=first['side'],end_scan=last['scan'],end_side=last['side'],
             start_file=scan_basename(first['jpg']),source_files=files,
             boundary_hash=_boundary_hash_values(pageids[0],pageids[-1],files))

def _write_split_page_links(c,inv,no,uid,pageids):
 c.execute('delete from deed_pages where inventory_id=? and deed_no=?',(inv,no))
 c.executemany('insert into deed_pages(inventory_id,deed_no,page_id,seq,deed_uid) values(?,?,?,?,?)',
               ((inv,no,pid,i,uid) for i,pid in enumerate(pageids,1)))

def _split_text_scan_header(source,files):
 head,sep,body=source.partition('\n\n')
 if not sep or not head.startswith('Akte ') or not re.search(r'(?m)^Bestand:.*$',head):
  return source
 return re.sub(r'(?m)^Bestand:.*$',lambda _: 'Bestand: '+files,head)+sep+body

def _restore_split_margin_text(c,inv,base,rows):
 """Verplaats bij een al opgeslagen knip alleen een bewezen kantlijn."""
 by_no={row['deed_no']:row for row in rows}
 changed=set()
 for boundary in c.execute('select * from deed_manual_boundaries where inventory_id=? and deed_no>? and deed_no<? order by deed_no',(inv,base,base+1)):
  child=boundary['deed_no'];pid=boundary['start_page_id']
  if child not in by_no or child in changed:continue
  starts=_split_scan_lines(c,[pid])
  pos=next((i for i,line in enumerate(starts) if line['line_id']==boundary['start_line_id']
            and line['seq']==boundary['start_line_seq']),None)
  if pos is None:continue
  prefix=_split_page_prefix(c,starts,pos)
  if not prefix:continue
  needle=[normalize_search_text(line['text']) for line in prefix]
  matches=[]
  for no,row in by_no.items():
   if no==child or no in changed:continue
   ids=[r[0] for r in c.execute('select page_id from deed_pages where inventory_id=? and deed_no=? order by seq',(inv,no))]
   if len(ids)<2 or ids[-1]!=pid:continue
   body=_deed_body(row['source_text'] or '').strip().splitlines()
   nonempty=[i for i,line in enumerate(body) if line.strip()]
   if len(nonempty)<=len(needle) or [normalize_search_text(body[i]) for i in nonempty[-len(needle):]]!=needle:continue
   cut=nonempty[-len(needle)]
   previous='\n'.join(body[:cut]).rstrip()
   _,verified=_split_pages_for_text(_split_scan_lines(c,ids[:-1]),previous,ids[:-1],0,len(ids)-2)
   if verified:matches.append((no,previous,body[cut:]))
  if len(matches)!=1:continue
  prev,previous,margin=matches[0]
  child_body=_deed_body(by_no[child]['source_text'] or '').lstrip()
  if not child_body or normalize_search_text(child_body.splitlines()[0])!=normalize_search_text(starts[pos]['text']):continue
  if not changed:_backup_manual_split(c,inv,base)
  for no,body in ((prev,previous),(child,'\n'.join(margin)+'\n'+child_body)):
   head,sep,_=(by_no[no]['source_text'] or '').partition('\n\n')
   source=head+sep+body if sep else body
   c.execute('update deeds set source_text=?,content_hash=?,search_text=?,first_text=?,line_count=? where inventory_id=? and deed_no=?',
             (source,_content_hash_text(source),normalize_search_text(body),body[:500],len(body.splitlines()),inv,no))
  line=prefix[0]
  c.execute('update deed_manual_boundaries set start_line_id=?,start_line_seq=?,start_region_id=?,start_text=? where inventory_id=? and deed_no=?',
            (line['line_id'],line['seq'],line['region_id'],line['text'],inv,child))
  changed.update((prev,child))
 return changed

def _repair_split_scans(c,inv,base,exclude=None):
 rows=c.execute("""
  SELECT d.* FROM deeds d JOIN deed_manual_boundaries b
  ON (b.inventory_id,b.deed_no)=(d.inventory_id,d.deed_no)
  WHERE d.inventory_id=? AND d.deed_no>=? AND d.deed_no<? ORDER BY d.deed_no
 """,(inv,base,base+1)).fetchall()
 if not rows:raise ValueError('Geen eerder met de schaar gesplitste akte gevonden.')
 moved=set() if exclude is not None else _restore_split_margin_text(c,inv,base,rows)
 if moved:
  rows=[c.execute('select * from deeds where id=?',(row['id'],)).fetchone() for row in rows]
 if exclude is not None:
  rows=[row for row in rows if row['deed_no']==exclude[0]]
  if not rows:raise ValueError('Deze akte hoort niet bij de gekozen splitsing.')
 boundaries={(item['start_page_id'],item['start_line_seq'],item['start_line_id']):item['deed_no']
             for item in c.execute('select * from deed_manual_boundaries where inventory_id=? and deed_no>=? and deed_no<?',
                                   (inv,base,base+1))}
 result=[]
 for row in rows:
  no=row['deed_no']
  current=[r[0] for r in c.execute('select page_id from deed_pages where inventory_id=? and deed_no=? order by seq',(inv,no))]
  if exclude is not None and (len(current)<2 or current[-1]!=exclude[1]):
   raise ValueError('Deze laatste pagina kan niet meer worden losgekoppeld. Controleer de actuele lijst.')
  if not current:
   result.append({'akte':deed_no_label(no),'bestanden':'','zeker':False,'gewijzigd':False})
   continue
  source=row['source_text'] or ''
  if exclude is not None:
   _backup_manual_split(c,inv,base)
   pageids,verified=current[:-1],True
  else:
   lines=_split_scan_lines(c,current)
   starts=[(i,boundaries[key]) for i,line in enumerate(lines)
           if (key:=(line['page_id'],line['seq'],line['line_id'])) in boundaries]
   own_start=next((i for i,part in starts if part==no),None)
   if own_start is not None:
    next_start=next((i for i,part in starts if i>own_start and part!=no),len(lines))
    # Geef voorrang aan HTR-bewijs binnen de opgeslagen knip. Zo telt
    # dezelfde slotformule in een volgend aktedeel niet als tweede treffer.
    pageids,verified=_split_pages_for_text(lines[own_start:next_start],_deed_body(source),current,0,len(current)-1)
   else:
    pageids,verified=current,False
   if not verified:
    pageids,verified=_split_pages_for_text(lines,_deed_body(source),current,0,len(current)-1)
  fields=_split_scan_fields(c,pageids)
  # Alleen de kop aanpassen. De brontekst en de inhoudshash van alle analyses blijven gelijk.
  fields['source_text']=_split_text_scan_header(source,fields['source_files'])
  updated_source=fields.get('source_text',source)
  changed=pageids!=current or any(row[key]!=value for key,value in fields.items())
  if changed:
   if pageids!=current:_write_split_page_links(c,inv,no,row['deed_uid'],pageids)
   c.execute('update deeds set '+','.join(key+'=?' for key in fields)+' where inventory_id=? and deed_no=?',
             (*fields.values(),inv,no))
   if updated_source!=source and 'deed_keyword_word_geometry' in _word_geometry_tables(c):
    # De woordgeometrie hangt aan de volledige bron inclusief kop. Koppel bestaande
    # geometrie voor de behouden scans aan de nieuwe kop.
    scans={sk(name) for name in fields['source_files'].split(', ') if name}
    for scan in scans:
     c.execute('update deed_keyword_word_geometry set source_hash=? where inventory_id=? and deed_no=? and scan=? and source_hash=?',
      (hashlib.sha256(updated_source.encode()).hexdigest(),inv,no,scan,hashlib.sha256(source.encode()).hexdigest()))
  result.append({'akte':deed_no_label(no),'bestanden':fields['source_files'],'zeker':verified,
                 'gewijzigd':changed or no in moved,'kantlijn_verplaatst':no in moved,'laatste_pagina':pageids[-1] if len(pageids)>1 else None,
                 'laatste_jpg':scan_basename(c.execute('select jpg from pages where id=?',(pageids[-1],)).fetchone()[0])})
 return result

def _backup_manual_split(c,inv,base):
 """v29.462: snapshot hoofdakte + bestaande subakten vóór enige mutatie."""
 lo=float(base); hi=lo+1
 deednos=[float(r[0]) for r in c.execute('select deed_no from deeds where inventory_id=? and deed_no>=? and deed_no<? order by deed_no',(inv,lo,hi))]
 tables=('deeds','deed_pages','deed_manual_boundaries','deed_language','deed_language_segments','deed_translations','deed_keyword_analysis','deed_ai_analysis','deed_ai_persons','deed_ai_ships','deed_ai_skippers','deed_ai_locations','deed_ai_goods','deed_ai_organizations','deed_ai_artworks','deed_ai_estate_items','deed_manual_review')
 snap={'inventory_id':inv,'base_deed_no':base,'deed_nos':deednos,'tables':{}}
 for t in tables:
  try:
   cols=[r[1] for r in c.execute(f'pragma table_info({t})')]
   if 'inventory_id' not in cols or 'deed_no' not in cols: continue
   rows=[]
   for no in deednos:
    for r in c.execute(f'select * from {t} where inventory_id=? and deed_no=?',(inv,no)):
     rows.append({k:r[k] for k in r.keys()})
   if rows:snap['tables'][t]=rows
  except sqlite3.Error:pass
 payload=json.dumps(snap,ensure_ascii=False,default=str)
 c.execute('insert into deed_split_backups(inventory_id,base_deed_no,reason,snapshot_json) values(?,?,?,?)',(inv,base,'voor handmatige splitsing',payload))
 bid=c.execute('select last_insert_rowid()').fetchone()[0]
 _ilog('SPLIT-BACKUP',f'inventaris={inv} akte={deed_no_label(base)} backup_id={bid} akten='+','.join(deed_no_label(x) for x in deednos))
 return bid

def _start_split_reanalysis(inv,deed_nos):
 key='__split__:'+str(inv)+':'+str(time.monotonic_ns())
 job_update(key,status='bezig',phase='analyse na akte-splitsing')
 def run():
  try:_post_manual_split_reanalyse(inv,deed_nos)
  finally:
   with JOB_LOCK:JOBS.pop(key,None)
 try:threading.Thread(target=run,daemon=True).start()
 except Exception:
  with JOB_LOCK:JOBS.pop(key,None)
  raise

def _post_manual_split_reanalyse(inv, deed_nos):
 """v29.462: gewijzigde splitdelen opnieuw door steekwoorden; maritieme delen opnieuw naar DeepSeek."""
 try:
  c=con(); version=keyword_pattern_version(); maritime=[]
  for no in deed_nos:
   analyze_keywords_deed(c,inv,no,version)
   r=c.execute("select maritiem_analyse from deed_keyword_analysis where inventory_id=? and deed_no=?",(inv,no)).fetchone()
   is_mar=bool(r and str(r['maritiem_analyse'] or '').strip().upper()=='Y')
   _ilog('SPLIT-STEEKWOORDEN',f"inventaris={inv} akte={deed_no_label(no)} maritiem={'Y' if is_mar else 'N'}")
   if is_mar: maritime.append(no)
  c.commit();c.close()
  if not maritime:
   _ilog('SPLIT-AI',f'inventaris={inv} geen maritieme gesplitste delen; geen DeepSeek nodig');return
  if not deepseek_key():
   _ilog('SPLIT-AI',f'inventaris={inv} DeepSeek overgeslagen: geen API-sleutel; kandidaten='+','.join(deed_no_label(x) for x in maritime));return
  for no in maritime:
   try:
    cc=con();rr=cc.execute('select source_text from deeds where inventory_id=? and deed_no=?',(inv,no)).fetchone();cc.close()
    text=_deed_body((rr['source_text'] if rr else '') or '')
    if not text.strip():_ilog('SPLIT-AI',f'inventaris={inv} akte={deed_no_label(no)} overgeslagen: lege tekst');continue
    _ilog('SPLIT-AI',f'inventaris={inv} akte={deed_no_label(no)} DeepSeek START')
    result,model=deepseek_analyze_deed(text,180);save_ai_analysis(inv,no,result,model)
    try:
     verdict,reason=deepseek_assess_wrak(text,45);save_ai_wrak(inv,no,verdict,reason)
    except Exception as e:_ilog('SPLIT-AI',f'inventaris={inv} akte={deed_no_label(no)} wrakcontrole waarschuwing={e}')
    _ilog('SPLIT-AI',f'inventaris={inv} akte={deed_no_label(no)} DeepSeek GEREED model={model}')
   except Exception as e:_ilog('SPLIT-AI-FOUT',f'inventaris={inv} akte={deed_no_label(no)} fout={type(e).__name__}: {e}')
 except Exception as e:_ilog('SPLIT-NAWERKING-FOUT',f'inventaris={inv} fout={type(e).__name__}: {e}')

def _translation_boundary_start_positions(text):
 t=str(text or '');low=' '.join(t.lower().split())
 if len(low)<240:return []
 pats=[r'\bvoor mij\b.{0,180}\bnotaris\b',r'\bten overstaan van mij\b',r'\b(op heden|op huijden|heden den|huyden den)\b',r'\bis verschenen\b',r'\bcompareerde\b',r'\bverscheen voor mij\b',r'\bin aanwezigheid van\b.{0,120}\bgetuig',r'\bnotaris (?:en|te|tot|binnen|in)\b']
 hits=[]
 for pat in pats:
  for m in re.finditer(pat,low,re.I|re.S):hits.append(m.start())
 hits.sort();out=[]
 for pos in hits:
  if pos<max(180,int(len(low)*.12)):continue
  win=low[max(0,pos-120):min(len(low),pos+520)];score=sum(1 for pat in pats if re.search(pat,win,re.I|re.S))
  if score>=3 and not any(abs(pos-x['pos'])<300 for x in out):out.append({'pos':pos,'score':score,'preview':low[pos:pos+300]})
 return out

def _translation_boundary_map_line(source_text,translation_text,pos):
 body=_deed_body(source_text or '');lines=body.splitlines()
 if len(lines)<8:return None
 tr=' '.join(str(translation_text or '').split());ratio=max(.05,min(.95,float(pos)/max(1,len(tr))))
 lengths=[max(1,len(x.strip()))+1 for x in lines];target=ratio*sum(lengths);acc=0;idx=0
 for i,n in enumerate(lengths):
  acc+=n
  if acc>=target:idx=i;break
 for dist in range(0,9):
  for j in (idx+dist,idx-dist):
   if 1<=j<len(lines)-2 and len(re.sub(r'\W+','',lines[j] or ''))>=8:return j
 return idx if 1<=idx<len(lines)-2 else None

def run_translation_boundary_detection(scope_inv=''):
 c=con();ensure_deed_identity_schema(c)
 sql="select t.inventory_id,t.deed_no,t.translation_nl,d.source_text,d.work_date,d.source_files,d.start_file,d.deed_uid from deed_translations t join deeds d on d.inventory_id=t.inventory_id and d.deed_no=t.deed_no where t.status='ok' and t.segment_no=0"
 args=[]
 if scope_inv:sql+=' and t.inventory_id=?';args.append(scope_inv)
 sql+=' order by t.inventory_id,t.deed_no';rows=c.execute(sql,args).fetchall()
 checked=found=applied=skipped=0;created=[]
 for r in rows:
  checked+=1;inv=str(r['inventory_id']);base=deed_no_value(r['deed_no']);tr=r['translation_nl'] or '';src=r['source_text'] or ''
  if isinstance(base,float) and not base.is_integer():skipped+=1;continue
  candidates=_translation_boundary_start_positions(tr)
  if not candidates:continue
  cand=candidates[0];cut=_translation_boundary_map_line(src,tr,cand['pos']);body=_deed_body(src);lines=body.splitlines()
  if cut is None or cut<3 or len(lines)-cut<5:skipped+=1;continue
  found+=1;suffix=1
  while suffix<=99:
   newno=float(f'{int(float(base))}.{suffix}')
   if not c.execute('select 1 from deeds where inventory_id=? and deed_no=?',(inv,newno)).fetchone():break
   suffix+=1
  if suffix>99:skipped+=1;continue
  reason=f"ZEER STERK begin in NL-vertaling ({cand['score']} signalen); HTR-knip geprojecteerd op regel {cut+1}"
  c.execute("insert or replace into deed_translation_boundaries(inventory_id,base_deed_no,new_deed_no,source_line,source_preview,translation_preview,score,status,reason,created_at) values(?,?,?,?,?,?,?,?,?,CURRENT_TIMESTAMP)",(inv,base,newno,cut+1,lines[cut][:300],cand['preview'],cand['score'],'candidate',reason))
  backup_id=_backup_manual_split(c,inv,base);first='\n'.join(lines[:cut]).strip();second='\n'.join(lines[cut:]).strip()
  if not first or not second:skipped+=1;continue
  row=c.execute('select * from deeds where inventory_id=? and deed_no=?',(inv,base)).fetchone();pageids=[x['page_id'] for x in c.execute('select page_id from deed_pages where inventory_id=? and deed_no=? order by seq',(inv,base))]
  target_norm=re.sub(r'[^0-9a-z]+',' ',lines[cut].lower()).strip();st=None;pi=0
  for pidx,pid in enumerate(pageids):
   for lr in c.execute('select page_id,seq,region_id,line_id,text from lines where page_id=? order by seq',(pid,)):
    if re.sub(r'[^0-9a-z]+',' ',str(lr['text'] or '').lower()).strip()==target_norm:st=dict(lr);pi=pidx;break
   if st:break
  if not st or not pageids:skipped+=1;continue
  child_pages=pageids[pi:];sp=c.execute('select scan,side,jpg from pages where id=?',(child_pages[0],)).fetchone();ep=c.execute('select scan,side,jpg from pages where id=?',(child_pages[-1],)).fetchone();uid=_next_deed_uid(c,inv)
  def mk(no,txt):return f"Akte {deed_no_label(no)}\nDatum: {row['work_date'] or 'onbekend'}\nBestand: {row['source_files'] or row['start_file'] or ''}\n\n{txt}"
  psrc=mk(base,first);c.execute('update deeds set source_text=?,search_text=?,first_text=?,line_count=?,content_hash=? where inventory_id=? and deed_no=?',(psrc,normalize_search_text(first),first[:500],len(first.splitlines()),_content_hash_text(psrc),inv,base))
  cols=[x[1] for x in c.execute('pragma table_info(deeds)') if x[1] not in ('id','inventory_id','deed_no','source_text','search_text','first_text','line_count','page_count','start_page_id','end_page_id','start_scan','start_side','end_scan','end_side','start_file','global_akte_id','deed_uid','content_hash','boundary_hash')]
  names=['inventory_id','deed_no']+cols+['deed_uid','content_hash','boundary_hash','source_text','search_text','first_text','line_count','page_count','start_page_id','end_page_id','start_scan','start_side','end_scan','end_side','start_file'];csrc=mk(newno,second)
  vals=[inv,newno]+[row[x] for x in cols]+[uid,_content_hash_text(csrc),_boundary_hash_values(child_pages[0],child_pages[-1],row['source_files'] or ''),csrc,normalize_search_text(second),second[:500],len(second.splitlines()),len(child_pages),child_pages[0],child_pages[-1],sp['scan'],sp['side'],ep['scan'],ep['side'],Path(sp['jpg'] or '').name]
  c.execute('insert into deeds('+','.join(names)+') values('+','.join('?' for _ in names)+')',vals)
  for seq,pid in enumerate(child_pages,1):c.execute('insert or replace into deed_pages(inventory_id,deed_no,page_id,seq,deed_uid) values(?,?,?,?,?)',(inv,newno,pid,seq,uid))
  c.execute("insert or replace into deed_manual_boundaries(inventory_id,deed_no,start_page_id,start_region_id,start_line_id,start_line_seq,start_text,created_at) values(?,?,?,?,?,?,?,datetime('now'))",(inv,newno,st.get('page_id'),st.get('region_id'),st.get('line_id'),st.get('seq'),st.get('text')))
  c.execute("update deed_translation_boundaries set status='applied',applied_at=CURRENT_TIMESTAMP where inventory_id=? and base_deed_no=? and source_line=?",(inv,base,cut+1));refresh_global_deed_ids(c,inv);applied+=1;created.append((inv,base,newno));_ilog('VERTAALGRENS',f'inv={inv} akte={deed_no_label(base)} -> {deed_no_label(newno)} score={cand["score"]} HTR-regel={cut+1} backup={backup_id}')
 if checked:_record_dashboard_run(c,'translation_boundaries')
 c.commit();c.close()
 for inv,base,newno in created:_start_split_reanalysis(inv,[base,newno])
 return {'checked':checked,'found':found,'applied':applied,'skipped':skipped,'created':[{'inventory_id':a,'base':deed_no_label(b),'new':deed_no_label(n)} for a,b,n in created]}

def integrity_check_project(selected=None):
 """Alleen-lezen controle van permanente identiteit, hashes, koppelingen en afgeknotte akten."""
 c=con(); selected={str(x).strip().casefold() for x in (selected or []) if str(x).strip()}
 deeds=[dict(r) for r in c.execute("select * from deeds order by inventory_id,deed_no") if not selected or str(r['inventory_id'] or '').strip().casefold() in selected]
 issues=[]; counts={'deeds':len(deeds),'duplicate_uid':0,'missing_uid':0,'deed_pages':0,'stale_keyword':0,'stale_ai':0,'orphan_keyword':0,'orphan_ai':0,'truncated':0,'unassigned_pages':0,'unassigned_lines':0,'begin_as_closing':0}
 seen={}; deedkeys={(str(d.get('inventory_id') or '').strip(),d.get('deed_uid')) for d in deeds if d.get('deed_uid') is not None}
 for d in deeds:
  inv=str(d.get('inventory_id') or '').strip(); uid=d.get('deed_uid'); no=d.get('deed_no')
  if uid is None:
   counts['missing_uid']+=1;issues.append({'type':'UID ontbreekt','inventory_id':inv,'deed_no':no,'deed_uid':None,'severity':'fout'})
  else:
   k=(inv,int(uid));seen[k]=seen.get(k,0)+1
  dp=[dict(r) for r in c.execute('select page_id,seq,deed_uid from deed_pages where inventory_id=? and deed_no=? order by seq',(inv,no))]
  # v29.462: alleen ECHTE deed_pages-fouten melden. v29.448 behandelde in sommige
  # gemigreerde databases een numeriek/typeverschil in deed_uid ten onrechte als fout.
  # De gezaghebbende controle gebeurt daarom via de actuele deed + bestaande pages.
  bad_dp=False; dp_reason=[]
  if not dp:
   bad_dp=True; dp_reason.append('geen gekoppelde fysieke pagina')
  else:
   try:
    exp_uid=int(uid) if uid is not None else None
    for x in dp:
     xu=x.get('deed_uid')
     if xu is not None and exp_uid is not None:
      try: same_uid=(int(xu)==exp_uid)
      except Exception: same_uid=(str(xu).strip()==str(uid).strip())
      if not same_uid:
       bad_dp=True; dp_reason.append(f"UID mismatch page {x.get('page_id')}: {xu} != {uid}")
     if not c.execute('select 1 from pages where id=? and inventory_id=?',(x.get('page_id'),inv)).fetchone():
      bad_dp=True; dp_reason.append(f"pagina {x.get('page_id')} bestaat niet in inventaris")
    seqs=[int(x.get('seq') or 0) for x in dp]
    if seqs!=list(range(1,len(dp)+1)):
     bad_dp=True; dp_reason.append('seq niet aaneengesloten vanaf 1')
   except Exception as e:
    bad_dp=True; dp_reason.append('controlefout: '+str(e))
  if bad_dp:
   counts['deed_pages']+=1;issues.append({'type':'deed_pages koppeling','inventory_id':inv,'deed_no':no,'deed_uid':uid,'severity':'fout','detail':'; '.join(dp_reason)})
  # v29.462 harde invariant: een kort geaccepteerd aktebegin mag niet volledig
  # uit afsluitingsregels bestaan. Dit is het bewezen foutpatroon van o.a.
  # 1407/akte 35 en 1412/akte 34. Herberekenen met v29.462 bouwt de akte door
  # tot de volgende echte grens; de brondekkingscontrole verifieert daarna het resultaat.
  try:
   lc=int(d.get('line_count') or 0); cl=int(d.get('closing_lines') or 0)
   if lc>0 and lc<=8 and cl>=lc and dp:
    pid0=int(dp[0]['page_id'])
    snap0=page_snapshot_readonly(c,pid0)
    starts_here=[r for r in snap0 if (r.get('kind')=='begin' or (r.get('begin') or {}).get('candidate'))]
    if starts_here:
     counts.setdefault('begin_as_closing',0); counts['begin_as_closing']+=1
     issues.append({'type':'Beginregels tevens afsluiting','inventory_id':inv,'deed_no':no,'deed_uid':uid,'severity':'fout','page_id':pid0,'detail':f'{lc} beginregel(s), waarvan {cl} ten onrechte als afsluiting opgeslagen; herberekenen met actuele grensregels'})
  except Exception as e:_ilog('INTEGRITEIT',f'inventaris={inv} akte={deed_no_label(no)} begin/afsluiting controle waarschuwing={e}')

  # Structureel: een zeer korte eenpagina-akte die onderaan een pagina begint terwijl
  # de direct volgende fysieke pagina tekst heeft en daar GEEN zelfstandige harde beginformule staat.
  try:
   if len(dp)==1 and int(d.get('line_count') or 0)<=8 and dp:
    pid=int(dp[0]['page_id']); pr=c.execute('select * from pages where id=?',(pid,)).fetchone()
    nxt=c.execute('select * from pages where inventory_id=? and id>? order by id limit 1',(inv,pid)).fetchone()
    if pr and nxt:
     nlines=[dict(x) for x in c.execute('select * from lines where page_id=? order by seq',(nxt['id'],))]
     if sum(1 for x in nlines if str(x.get('text') or '').strip())>=3:
      order,_,_,_=xmlinfo(nxt); kinds,_=classify(nlines,order)
      nb=detect_beginnings(nlines,order,kinds,Path(__file__).parent/'patronen'/'beginpatronen.txt');nb=enrich_begin_matrix_context(c,nxt['id'],nb)
      first=sorted({x.get('region_id','') for x in nlines},key=lambda r:order.get(r,999999))[0] if nlines else None
      independent=bool(first and (nb.get(first) or {}).get('candidate'))
      # alleen melden als de huidige akte werkelijk in de laatste inhoudelijke region start
      pl=[dict(x) for x in c.execute('select * from lines where page_id=? order by seq',(pid,))];po,_,_,_=xmlinfo(pr);pk,_=classify(pl,po)
      pby={}
      for x in pl:pby.setdefault(x.get('region_id',''),[]).append(x)
      content=[r for r in sorted(pby,key=lambda r:po.get(r,999999)) if pk.get(r) not in ('noise','margin','pagenumber') and ' '.join(str(x.get('text') or '') for x in pby[r]).strip()]
      start_rid=(pl[0].get('region_id') if pl else None)
      # bepaal startregion via eerste deedregeltekst indien mogelijk
      body=str(d.get('source_text') or '').strip(); firsttxt=(body.splitlines()[0].strip() if body else '')
      for r in content:
       if firsttxt and firsttxt[:30] in ' '.join(str(x.get('text') or '') for x in pby[r]): start_rid=r;break
      if content and start_rid==content[-1] and not independent:
       counts['truncated']+=1;issues.append({'type':'Mogelijk afgeknotte akte','inventory_id':inv,'deed_no':no,'deed_uid':uid,'severity':'verdacht','page_id':pid,'next_page_id':nxt['id'],'scan':pr['scan'],'side':pr['side'],'detail':'kort begin in laatste TextRegion; volgende fysieke pagina bevat HTR-tekst maar begint niet zelfstandig'})
  except Exception as e:_ilog('INTEGRITEIT',f'inventaris={inv} akte={deed_no_label(no)} structurele controle waarschuwing={e}')
 # v29.462: brondekking. Iedere betekenisvolle HTR-regel uit lines/PAGE XML moet
 # terugkomen in de originele brontekst van ten minste één actuele akte. Dit vindt
 # objectief tekst die door een fout in de aktegrenzen buiten alle akten is gevallen.
 # Lege/zeer korte ruisregels slaan we over om vals alarm door losse tekens te voorkomen.
 try:
  def _covnorm(v):
   return ' '.join(re.findall(r'\w+',str(v or '').casefold(),flags=re.UNICODE))
  invs=sorted({str(d.get('inventory_id') or '').strip() for d in deeds})
  for cinv in invs:
   deedtexts=[]
   for rr in c.execute('select deed_no,deed_uid,source_text from deeds where inventory_id=?',(cinv,)):
    nt=_covnorm(rr['source_text'])
    if nt: deedtexts.append((rr['deed_no'],rr['deed_uid'],nt))
   for pr in c.execute('select id,scan,side,jpg from pages where inventory_id=? order by id',(cinv,)):
    missing=[]; meaningful=0
    for lr in c.execute('select id,seq,region_id,text from lines where page_id=? order by seq',(pr['id'],)):
     raw=str(lr['text'] or '').strip(); nt=_covnorm(raw); toks=nt.split()
     if not nt or (len(toks)<2 and len(nt)<8): continue
     meaningful+=1
     if not any(nt in dt for _,_,dt in deedtexts):
      missing.append({'seq':lr['seq'],'region_id':lr['region_id'],'text':raw})
    if missing:
     counts['unassigned_pages']+=1;counts['unassigned_lines']+=len(missing)
     sample=' | '.join(str(x['text'])[:90] for x in missing[:3])
     # v29.462: bepaal de dichtstbijzijnde actuele akte via de fysieke page_id's.
     # Dit is alleen navigatiehulp; de integriteitscontrole koppelt de ontbrekende tekst niet automatisch.
     near=c.execute("""select d.deed_no,d.deed_uid,dp.page_id,abs(dp.page_id-?) as afstand
                       from deed_pages dp join deeds d
                         on d.inventory_id=dp.inventory_id and d.deed_no=dp.deed_no
                       where dp.inventory_id=?
                       order by afstand, case when dp.page_id<=? then 0 else 1 end, d.deed_no limit 1""",
                    (pr['id'],cinv,pr['id'])).fetchone()
     near_no=near['deed_no'] if near else None; near_uid=near['deed_uid'] if near else None
     issues.append({'type':'Niet-toegekende HTR-tekst','inventory_id':cinv,'deed_no':near_no,'deed_uid':near_uid,'nearest_deed_no':near_no,'severity':'fout','page_id':pr['id'],'scan':pr['scan'],'side':pr['side'],'detail':f"{len(missing)} van {meaningful} betekenisvolle HTR-regels niet in een akte; scan {pr['scan'] or ''} {pr['side'] or ''}; voorbeeld: {sample}"})
 except Exception as e:_ilog('INTEGRITEIT',f'brondekking controle overgeslagen: {e}')
 for k,n in seen.items():
  if n>1:
   counts['duplicate_uid']+=1;issues.append({'type':'Dubbele UID','inventory_id':k[0],'deed_uid':k[1],'severity':'fout','detail':f'{n} actuele akten'})
 for table,label,key in [('deed_keyword_analysis','steekwoorden','stale_keyword'),('deed_ai_analysis','AI','stale_ai')]:
  try:
   for r in c.execute(f'select inventory_id,deed_no,deed_uid,analysis_source_hash from {table}'):
    inv=str(r['inventory_id'] or '').strip()
    if selected and inv.casefold() not in selected:continue
    # v29.462: SQL is hier gezaghebbend; geen Python tuple/typevergelijking voor UID.
    d=None
    if r['deed_uid'] is not None:
     d=c.execute('select content_hash from deeds where inventory_id=? and CAST(deed_uid AS INTEGER)=CAST(? AS INTEGER)',(inv,r['deed_uid'])).fetchone()
    if r['deed_uid'] is None or not d:
     ok='orphan_keyword' if table=='deed_keyword_analysis' else 'orphan_ai';counts[ok]+=1;issues.append({'type':f'Verweesde {label}','inventory_id':inv,'deed_no':r['deed_no'],'deed_uid':r['deed_uid'],'severity':'fout'});continue
    ah=str(r['analysis_source_hash'] or '').strip();ch=str(d['content_hash'] or '').strip() if d else ''
    if ah and ch and ah!=ch:
     counts[key]+=1;issues.append({'type':f'Verouderde {label}','inventory_id':inv,'deed_no':r['deed_no'],'deed_uid':r['deed_uid'],'severity':'waarschuwing'})
  except Exception as e:_ilog('INTEGRITEIT',f'{table} controle overgeslagen: {e}')
 c.close(); return {'summary':counts,'issues':issues,'ok':not any(x['severity']=='fout' for x in issues)}

def _rebuild_protection_state():
 c=con()
 try:
  ai=0
  try: ai=int(c.execute("select count(*) from deed_ai_analysis").fetchone()[0] or 0)
  except Exception: pass
  elastic=False
  try:
   rows=c.execute("select key,value from project_meta where lower(key) like '%elastic%'").fetchall()
   elastic=any(str(r['value'] or '').strip().lower() not in ('','0','false','nee','no','none') for r in rows)
  except Exception: pass
  return {'ai_count':ai,'ai_done':ai>0,'elastic_exported':elastic,'double_warning':bool(ai>0 or elastic)}
 finally:c.close()

# v29.493: herberekenen maakt maximaal één volledige veiligheidskopie per
# projectsessie. Die kopie vertegenwoordigt de toestand vóór de eerste herberekening
# in deze sessie en kan dus veilig voor alle inventarissen van dezelfde batch worden
# hergebruikt. De destination-DB gebruikt tijdens het maken geen journaling/fsync;
# SQLite's online-backup API blijft de consistente bron-snapshot leveren.
_REBUILD_BACKUP_LOCK=threading.Lock()
_REBUILD_SESSION_BACKUPS={}

def _backup_before_rebuild(label):
 project_db=Path(_context_db()).resolve()
 key=str(project_db).casefold()
 with _REBUILD_BACKUP_LOCK:
  old=_REBUILD_SESSION_BACKUPS.get(key)
  if old and Path(old).exists():
   _ilog('HERBEREKEN-BACKUP',f'label={label} hergebruik={old}')
   return Path(old)
  src=None;dst=None
  t0=time.monotonic(); backup_dir=project_db.parent/'backups_integriteit';backup_dir.mkdir(parents=True,exist_ok=True)
  stamp=datetime.now().strftime('%Y%m%d_%H%M%S'); safe=re.sub(r'[^0-9A-Za-z_-]+','_',str(label))
  backup_path=backup_dir/f'{project_db.stem}_VOOR_HERBEREKENING_SESSIE_{safe}_{stamp}.db'
  # v29.499 FAST SNAPSHOT: eerst WAL volledig naar project.db terugschrijven, daarna
  # gedurende een korte write-lock de database als bestand kopieren. Dit is op lokale
  # schijven veel sneller dan Python/SQLite page-for-page backup. Bij iedere fout valt
  # de code automatisch terug op SQLite online-backup.
  try:
   with DEED_SAVE_LOCK:
    src=con()
    try:
     src.execute('PRAGMA wal_checkpoint(TRUNCATE)')
    except Exception:pass
    src.execute('BEGIN IMMEDIATE')
    try:
     shutil.copyfile(project_db,backup_path)
    finally:
     try:src.rollback()
     except Exception:pass
     src.close();src=None
   # snelle integriteitscheck van de kopie voordat hij als herstelpunt geldt
   chk=sqlite3.connect(backup_path); ok=chk.execute('PRAGMA quick_check').fetchone()[0];chk.close()
   if str(ok).lower()!='ok':raise RuntimeError('quick_check backup: '+str(ok))
   mode='fast-copy'
  except Exception as fast_err:
   try:
    if src:
     try:src.rollback()
     except Exception:pass
     src.close();src=None
   except Exception:pass
   try:
    if backup_path.exists():backup_path.unlink()
   except Exception:pass
   src=con();dst=sqlite3.connect(backup_path)
   dst.execute('PRAGMA journal_mode=OFF');dst.execute('PRAGMA synchronous=OFF');dst.execute('PRAGMA locking_mode=EXCLUSIVE')
   src.backup(dst,pages=-1);dst.close();dst=None;src.close();src=None
   mode='sqlite-fallback'
   _ilog('HERBEREKEN-BACKUP',f'label={label} fast-copy fallback: {fast_err}')
  _REBUILD_SESSION_BACKUPS[key]=str(backup_path)
  _ilog('HERBEREKEN-BACKUP',f'label={label} nieuw={backup_path} mode={mode} tijd={time.monotonic()-t0:.3f}s; volgende herberekeningen in deze projectsessie hergebruiken deze backup')
  return backup_path

def _approval_ok(q):
 need=2 if _rebuild_protection_state()['double_warning'] else 1
 try: got=int(q.get('approval',['0'])[0] or 0)
 except Exception: got=0
 return got>=need,need

# v29.476: veilige quarantaine voor oude/verouderde analyseresultaten.
# De archive_* tabellen worden nergens door de gewone viewer/analyse gebruikt.
def _archive_table_ensure(c, table):
 cols=[r[1] for r in c.execute('PRAGMA table_info('+table+')')]
 if not cols:return None
 at='archive_'+table
 if not c.execute("select 1 from sqlite_master where type='table' and name=?",(at,)).fetchone():
  c.execute(f'CREATE TABLE {at} AS SELECT * FROM {table} WHERE 0')
  c.execute(f'ALTER TABLE {at} ADD COLUMN archived_at TEXT')
  c.execute(f'ALTER TABLE {at} ADD COLUMN archive_reason TEXT')
  c.execute(f'ALTER TABLE {at} ADD COLUMN archive_batch TEXT')
 return at

def _analysis_archive_candidates(c):
 """Alleen aantoonbaar oude rijen: orphan UID of bronhash != huidige content_hash."""
 out=[]
 for table in ('deed_keyword_analysis','deed_ai_analysis','deed_language','deed_language_segments'):
  cols={r[1] for r in c.execute('PRAGMA table_info('+table+')')}
  if not cols:continue
  has_uid='deed_uid' in cols; has_hash='analysis_source_hash' in cols
  select=['rowid as _rowid','inventory_id','deed_no']+(['deed_uid'] if has_uid else [])+(['analysis_source_hash'] if has_hash else [])
  for r in c.execute('select '+','.join(select)+' from '+table):
   inv=str(r['inventory_id'] or '').strip(); uid=r['deed_uid'] if has_uid else None
   d=None
   if uid is not None:
    d=c.execute('select deed_no,content_hash from deeds where lower(trim(inventory_id))=lower(trim(?)) and CAST(deed_uid AS INTEGER)=CAST(? AS INTEGER)',(inv,uid)).fetchone()
   elif r['deed_no'] is not None:
    # Legacy zonder UID: alleen bewaren als hetzelfde zichtbare nummer nog bestaat; niet automatisch archiveren.
    d=c.execute('select deed_no,content_hash from deeds where lower(trim(inventory_id))=lower(trim(?)) and deed_no=?',(inv,r['deed_no'])).fetchone()
   reason=''
   if uid is not None and d is None: reason='orphan_uid'
   elif d is not None and has_hash:
    ah=str(r['analysis_source_hash'] or '').strip(); ch=str(d['content_hash'] or '').strip()
    if ah and ch and ah!=ch: reason='content_hash_changed'
   if reason:out.append({'table':table,'rowid':r['_rowid'],'inventory_id':inv,'deed_no':r['deed_no'],'deed_uid':uid,'reason':reason})
 return out

def analysis_archive_preview():
 c=con()
 try:
  rows=_analysis_archive_candidates(c); by={}
  for x in rows:
   k=x['table'];by[k]=by.get(k,0)+1
  return {'count':len(rows),'by_table':by,'rows':rows[:250]}
 finally:c.close()

def analysis_archive_execute():
 # Eerst volledige databasebackup; daarna verplaatsen binnen één transactie.
 backup=_backup_before_rebuild('analyse_archief')
 c=con(); batch=datetime.now().strftime('%Y%m%d_%H%M%S')
 try:
  rows=_analysis_archive_candidates(c); by={}
  c.execute('BEGIN IMMEDIATE')
  for x in rows:
   table=x['table']; at=_archive_table_ensure(c,table)
   cols=[r[1] for r in c.execute('PRAGMA table_info('+table+')')]
   names=','.join('"'+q.replace('"','""')+'"' for q in cols)
   qs=','.join('?' for _ in cols)
   rr=c.execute('select '+names+' from '+table+' where rowid=?',(x['rowid'],)).fetchone()
   if rr is None:continue
   c.execute(f'insert into {at} ({names},archived_at,archive_reason,archive_batch) values ({qs},CURRENT_TIMESTAMP,?,?)',tuple(rr)+ (x['reason'],batch))
   c.execute('delete from '+table+' where rowid=?',(x['rowid'],))
   by[table]=by.get(table,0)+1
  c.commit();_ilog('ANALYSE-ARCHIEF',f'batch={batch} verplaatst={sum(by.values())} backup={backup} tabellen={by}')
  return {'ok':True,'count':sum(by.values()),'by_table':by,'batch':batch,'backup':str(backup)}
 except Exception:
  c.rollback();raise
 finally:c.close()

def _keyword_current_status():
 if not SESSION_PROJECT_OPEN:return {'done':0,'total':0,'missing':0,'stale':0,'project_open':False,'version':{}}
 # Status uitsluitend over ACTUELE deeds; historische analyserijen tellen nooit mee.
 c=con()
 try:
  v=keyword_pattern_version(); current_version=str(v.get('hash') or ''); pm=str(v.get('pattern_modified_at') or '')
  counts={'actueel':0,'verouderd':0,'nieuw':0}
  deeds=c.execute('select inventory_id,deed_no,deed_uid,content_hash from deeds').fetchall()
  for d in deeds:
   inv=str(d['inventory_id'] or '');uid=d['deed_uid'];ch=str(d['content_hash'] or '').strip();a=None;anyrow=None
   if uid is not None:
    if ch:
     a=c.execute("select analyse_versie,analyse_datum,analysis_source_hash from deed_keyword_analysis where lower(trim(inventory_id))=lower(trim(?)) and CAST(deed_uid AS INTEGER)=CAST(? AS INTEGER) and trim(coalesce(analysis_source_hash,''))=? order by analyse_datum desc,rowid desc limit 1",(inv,uid,ch)).fetchone()
    anyrow=c.execute("select 1 from deed_keyword_analysis where lower(trim(inventory_id))=lower(trim(?)) and CAST(deed_uid AS INTEGER)=CAST(? AS INTEGER) limit 1",(inv,uid)).fetchone()
   else:
    a=c.execute("select analyse_versie,analyse_datum,analysis_source_hash from deed_keyword_analysis where lower(trim(inventory_id))=lower(trim(?)) and deed_no=? and deed_uid is null order by analyse_datum desc,rowid desc limit 1",(inv,d['deed_no'])).fetchone()
    anyrow=a
   if a is None:
    counts['verouderd' if anyrow else 'nieuw']+=1;continue
   av=str(a['analyse_versie'] or '');ad=str(a['analyse_datum'] or '')
   if current_version and av!=current_version and pm and (not ad or pm>ad):counts['verouderd']+=1
   else:counts['actueel']+=1
  return {'version':v,'total':len(deeds),'done':counts['actueel'],'stale':counts['verouderd'],'missing':counts['nieuw']}
 finally:c.close()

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
 # Same choice as the knowledge graph build (projects.discover_projects): when a notary has more than
 # one folder (e.g. 119_vincent_swanenburgh and 119_vincent_swanenburghsplit), use the newest project.db.
 cands=[]
 if PROJECTS_DIR.is_dir():
  for d in sorted(PROJECTS_DIR.iterdir()):
   if not d.is_dir():continue
   m={};hit=False
   jf=d/'project.json'
   if jf.exists():
    try:
     m=json.loads(jf.read_text(encoding='utf-8'))
     hit=str(m.get('notary_no') or '').strip()==target_no
    except Exception:m={}
   if not hit and not m and d.name.startswith(target_no+'_'):hit=True
   if hit:
    db=d/'project.db'
    cands.append((db.exists(),db.stat().st_mtime if db.exists() else 0,d,m))
 if cands:
  _,_,best_folder,meta=max(cands,key=lambda c:(c[0],c[1]))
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

def _kg_name_stems(text):
 """Words of a name as stems, so spelling variants still match: 'Cornelis Jacobszn' -> ['corne','jacob'].
 Every stem must occur in the name. Short words (de, van) are left out; a word of 3-5 letters is used whole."""
 import unicodedata as _ud
 t=_ud.normalize('NFKD',str(text or '').lower())
 t=''.join(ch for ch in t if not _ud.combining(ch))
 words=[w for w in re.split(r"[^a-z]+",t) if w]
 stop={'de','het','t','den','der','van','von','la','le','en','the'}
 return [w if len(w)<=5 else w[:5] for w in words if w not in stop and len(w)>=3] or [w for w in words if w][:1]

def _kg_stem_where(field_exprs,prefix,stems,params):
 """Cypher condition: each stem occurs in at least one of the given name fields."""
 parts=[]
 for i,st in enumerate(stems):
  params[f'{prefix}{i}']=st
  parts.append('('+' OR '.join(f"lower({f}) CONTAINS ${prefix}{i}" for f in field_exprs)+')')
 return ' AND '.join(parts) if parts else 'true'

def kg_api_search_ship_skipper(ship_q, skipper_q, notary_filter='all', wrecks_only=False, year_from=0, year_to=0, limit=60):
 """Deeds that mention a ship AND a skipper (or a person) matching the two texts, e.g. Venetia + Cornelis Jacobsz."""
 gb=_GraphBuilder()
 d_where=_deed_filter_clauses('d',notary_filter,wrecks_only,year_from,year_to)
 d_and=(' AND '+d_where) if d_where else ''
 params={}
 ship_w=_kg_stem_where(['s.name','rs.raw_name'],'s',_kg_name_stems(ship_q),params)
 cols="d.id, d.notary_no, d.inventory_id, d.deed_no, d.work_date, d.year, d.summary, d.is_wreck, d.first_text"
 deed_ids=[];pairs=set()
 sk_w=_kg_stem_where(['k.name','rk.raw_name'],'k',_kg_name_stems(skipper_q),params)
 for r in _kuzu_exec(f"MATCH (d:Deed)-[rs:MENTIONS_SHIP]->(s:Ship), (d)-[rk:MENTIONS_SKIPPER]->(k:Skipper) WHERE {ship_w} AND {sk_w}{d_and} RETURN {cols}, s.name, rs.raw_name, k.name, rk.raw_name LIMIT {int(limit)}",params):
  gb.add_deed(*r[:9]);deed_ids.append(r[0])
  gb.add_edge(f'Deed:{r[0]}','MENTIONS_SHIP',gb.add_ship(r[9]),r[10] or '')
  gb.add_edge(f'Deed:{r[0]}','MENTIONS_SKIPPER',gb.add_skipper(r[11]),r[12] or '')
  pairs.add((r[11],r[9]))
 # a skipper can also be recorded as a person in the deed (role schipper, or not marked)
 pp=dict((k,v) for k,v in params.items() if k.startswith('s'))
 per_w=_kg_stem_where(['p.name','rp.raw_name'],'k',_kg_name_stems(skipper_q),pp)
 try:
  prow=_kuzu_exec(f"MATCH (d:Deed)-[rs:MENTIONS_SHIP]->(s:Ship), (d)-[rp:MENTIONS_PERSON]->(p:Person) WHERE {ship_w} AND {per_w}{d_and} RETURN {cols}, s.name, rs.raw_name, p.name, rp.role LIMIT {int(limit)}",pp)
 except Exception:
  per_w=_kg_stem_where(['p.name'],'k',_kg_name_stems(skipper_q),pp)
  prow=_kuzu_exec(f"MATCH (d:Deed)-[rs:MENTIONS_SHIP]->(s:Ship), (d)-[rp:MENTIONS_PERSON]->(p:Person) WHERE {ship_w} AND {per_w}{d_and} RETURN {cols}, s.name, rs.raw_name, p.name, rp.role LIMIT {int(limit)}",pp)
 for r in prow:
  gb.add_deed(*r[:9]);deed_ids.append(r[0])
  gb.add_edge(f'Deed:{r[0]}','MENTIONS_SHIP',gb.add_ship(r[9]),r[10] or '')
  gb.add_edge(f'Deed:{r[0]}','MENTIONS_PERSON',gb.add_person(r[11],r[12]),r[12] or '')
 for sk,sh in pairs:
  if _kuzu_exec("MATCH (k:Skipper {name:$k})-[:COMMANDED]->(s:Ship {name:$s}) RETURN count(*)",{'k':sk,'s':sh})[0][0]:
   gb.add_edge(f'Skipper:{sk}','COMMANDED',f'Ship:{sh}')
 unique=list(dict.fromkeys(deed_ids))
 # Only the ship, the skipper and the deeds they share: the other ships and people of those deeds would bury the
 # answer (230 nodes for Venetia + Cornelis Jacobsz). Double-click a deed in the graph to unfold the rest.
 return gb.payload({'query':ship_q,'skipper':skipper_q,'type':'Ship','combined':True,'deeds_found':len(unique),
                    'notary':notary_filter,'wrecks_only':bool(wrecks_only)})

def kg_api_search(q_str='', entity_type='all', notary_filter='all', wrecks_only=False, year_from=0, year_to=0, limit=45, skipper_q=''):
 if str(q_str or '').strip() and str(skipper_q or '').strip():
  return kg_api_search_ship_skipper(q_str,skipper_q,notary_filter,wrecks_only,year_from,year_to,max(limit,60))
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
  # Graphs built since Appie's canonical names keep the original spelling on the edge (rel.raw_name),
  # so an old spelling still finds the merged person. Older graphs lack that property.
  _pq=f" RETURN d.id, d.notary_no, d.inventory_id, d.deed_no, d.work_date, d.year, d.summary, d.is_wreck, d.first_text, p.name, rel.role LIMIT {limit}"
  try:_prows=_kuzu_exec(f"MATCH (d:Deed)-[rel:MENTIONS_PERSON]->(p:Person) WHERE (lower(p.name) CONTAINS $q OR lower(rel.raw_name) CONTAINS $q){d_and}"+_pq,params)
  except Exception:_prows=_kuzu_exec(f"MATCH (d:Deed)-[rel:MENTIONS_PERSON]->(p:Person) WHERE lower(p.name) CONTAINS $q{d_and}"+_pq,params)
  for r in _prows:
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

def _load_ai_review():
 """ai_review.py staat naast entity_resolution.py in de hoofdmap."""
 import importlib,sys
 _load_er_module()
 if 'ai_review' in sys.modules:return sys.modules['ai_review']
 return importlib.import_module('ai_review')

def er_ai_review_status():
 ai=_load_ai_review()
 out=ai.JOB.snapshot()
 try:out['summary']=ai.summary()
 except Exception as e:out['summary']={'error':str(e)}
 out['has_key']=bool(deepseek_key())
 return out

def er_ai_review_start(d):
 ai=_load_ai_review()
 if ai.JOB.running:return {'ok':False,'error':'AI-controle loopt al.'}
 key=deepseek_key()
 if not key:return {'ok':False,'error':'Geen DeepSeek-sleutel. Stel hem in via AI API.'}
 limit=int(d.get('limit') or 0) or None
 etype=str(d.get('type') or '').strip() or None
 if etype not in (None,'Ship','Skipper','Location','Person'):etype=None
 def work():
  try:ai.run(limit=limit,etype=etype,key=key,apply_lock=_ER_LOCK,log=lambda m:_ilog('AI-NAAMCONTROLE',m))
  except Exception as e:
   with ai.JOB.lock:ai.JOB.message=f'Fout: {e}'
   _ilog('AI-NAAMCONTROLE',f'fout: {e}')
 threading.Thread(target=work,daemon=True,name='ai-naamcontrole').start()
 return {'ok':True}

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

# ===================== Visual Journey =====================
# Ship voyages from the open project's AI deed analysis, drawn on a 3D sea chart (journeys/journey.html).
JOURNEY_DIR=APP_DIR/'journeys'
_JOURNEY_CACHE={}
_JOURNEY_LOCK=threading.Lock()
def journey_api():
 if not SESSION_PROJECT_OPEN:raise ValueError('Open a project first.')
 db=Path(_context_db())
 if not db.is_file():raise ValueError('Project database not found.')
 wal=db.with_name(db.name+'-wal')
 stamp=(db.stat().st_mtime_ns,wal.stat().st_mtime_ns if wal.exists() else 0)
 key=str(db.resolve())
 with _JOURNEY_LOCK:
  hit=_JOURNEY_CACHE.get(key)
  if hit and hit[0]==stamp:return hit[1]
 import journeys
 data=journeys.build(str(db),str(NOTARY_NO),str(NOTARY_DISPLAY or NOTARY_NAME))
 body=json.dumps(data,ensure_ascii=False,separators=(',',':')).encode()
 with _JOURNEY_LOCK:_JOURNEY_CACHE[key]=(stamp,body)
 return body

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
  _u0=urlparse(self.path);_exclusive=(_u0.path in ('/api/project-open','/api/project-prepare','/api/project-new','/api/project-close','/api/select-source-root','/api/project-relink','/api/project-reimport','/api/select-project-path','/api/project-paths-save','/api/inventory-reload'))
  _project_request_enter(_exclusive)
  try:return self._do_GET_impl()
  finally:_project_request_exit(_exclusive)
 def _do_GET_impl(self):
  u=urlparse(self.path);q=parse_qs(u.query)
  if u.path=='/':
   try:return self.out(Path(__file__).with_name('viewer.html').read_bytes())
   except Exception:return self.out(HTML.encode())
  if u.path=='/journey':
   return self.out((JOURNEY_DIR/'journey.html').read_bytes())
  if u.path.startswith('/journey/static/'):
   name=u.path.rsplit('/',1)[-1];f=JOURNEY_DIR/'static'/name
   if not re.fullmatch(r'[A-Za-z0-9_.-]+',name) or not f.is_file():return self.out(b'not found','text/plain',404)
   return self.out(f.read_bytes(),{'.js':'application/javascript; charset=utf-8','.json':'application/json'}.get(f.suffix,'application/octet-stream'),cache=True)
  if u.path=='/api/journeys':
   try:return self.out(journey_api(),'application/json')
   except ValueError as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',409)
   except Exception as e:return self.out(json.dumps({'error':'Could not build voyages: '+str(e)},ensure_ascii=False).encode(),'application/json',500)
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
    skq=q.get('skipper',[''])[0]
    return self.out(json.dumps(kg_api_search(term,etype,notary,wo,yfrom,yto,lim,skq),ensure_ascii=False).encode(),'application/json')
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
  if u.path=='/api/er/ai-review':
   try:return self.out(json.dumps(er_ai_review_status(),ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',500)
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
  if u.path=='/api/app-version':return self.out(json.dumps({'version':APP_VERSION,'port':self.server.server_address[1],'session_id':SESSION_ID,'pid':os.getpid()}).encode(),'application/json')
  if u.path=='/api/patch-naamkoppeling-status':
   status=naamkoppeling_patch.get_progress(Path(_context_db()).resolve()) if SESSION_PROJECT_OPEN else {'state':'idle'}
   return self.out(json.dumps(status,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/rebuild-protection':return self.out(json.dumps(_rebuild_protection_state(),ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/integrity-check':
   try:
    selected=[x.strip() for x in q.get('inv',[]) if x.strip()]
    if len(selected)==1 and ',' in selected[0]:selected=[x.strip() for x in selected[0].split(',') if x.strip()]
    z=integrity_check_project(selected);_ilog('INTEGRITEIT',f"akten={z['summary']['deeds']} fouten={sum(1 for x in z['issues'] if x['severity']=='fout')} verdacht={z['summary']['truncated']}")
    return self.out(json.dumps(z,ensure_ascii=False,default=str).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/integrity-rebuild':
   inv=q.get('inv',[''])[0].strip()
   if not inv:return self.out(json.dumps({'error':'inventaris ontbreekt'}).encode(),'application/json',400)
   ok,need=_approval_ok(q)
   if not ok:return self.out(json.dumps({'error':'bevestiging ontbreekt','required':need},ensure_ascii=False).encode(),'application/json',400)
   try: backup_path=_backup_before_rebuild(inv)
   except Exception as e:
    return self.out(json.dumps({'error':'Herberekening niet gestart: backup mislukt: '+str(e)},ensure_ascii=False).encode(),'application/json',500)
   job_update(inv,status='wachten',current=0,total=0,percent=0,message='integriteitsherstel: backup gemaakt; volledige akteherberekening in wachtrij');EXECUTOR.submit(rebuild_job,inv)
   _ilog('INTEGRITEIT-HERSTEL',f'inventaris={inv} goedgekeurd; backup={backup_path}; volledige veilige herberekening gestart')
   return self.out(json.dumps({'queued':True,'inventory_id':inv,'backup':str(backup_path),'mode':'backup gemaakt; volledige herberekening; UID/hash-beveiliging actief'},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/htr-quality':
   try:
    c=con();desc={};period={}
    try:
     for r in c.execute("select identifier,coalesce(series_title,''),coalesce(rubriek,''),coalesce(aktetype,''),coalesce(van,''),coalesce(tot,'') from inventory"):
      ident=str(r[0] or '').strip();label=' · '.join(x for x in (str(r[1] or '').strip(),str(r[2] or '').strip(),str(r[3] or '').strip()) if x)
      if ident:
       if label:desc[ident]=label
       period[ident]={'van':str(r[4] or '').strip(),'tot':str(r[5] or '').strip()}
    except:pass
    try:
     for r in c.execute("select identifier,coalesce(series_title,''),coalesce(rubriek,''),coalesce(aktetype,''),coalesce(van,''),coalesce(tot,'') from inventory_register_rows"):
      ident=str(r[0] or '').strip()
      if ident not in desc:
       label=' · '.join(x for x in (str(r[1] or '').strip(),str(r[2] or '').strip(),str(r[3] or '').strip()) if x)
       if label:desc[ident]=label
      if ident not in period or not (period[ident].get('van') or period[ident].get('tot')):
       period[ident]={'van':str(r[4] or '').strip(),'tot':str(r[5] or '').strip()}
    except:pass
    invs=[str(r[0] or '').strip() for r in c.execute("select distinct inventory_id from pages where coalesce(trim(inventory_id),'')<>'' order by inventory_id collate nocase")]
    meta=[{'inventory_id':x,'description':desc.get(x,''),'van':period.get(x,{}).get('van',''),'tot':period.get(x,{}).get('tot','')} for x in invs]
    selected=[x.strip() for x in q.get('inv',[]) if x.strip()]
    chosen=selected or invs;chosen_norm={x.casefold() for x in chosen};rows=[]
    sql="""select p.id,p.inventory_id,p.scan,p.side,p.jpg,p.xml,count(l.id),
      sum(case when length(trim(coalesce(l.text,'')))>0 then 1 else 0 end),
      count(distinct case when coalesce(trim(l.region_id),'')<>'' then l.region_id end),
      min(l.x1),min(l.y1),max(l.x2),max(l.y2)
      from pages p left join lines l on l.page_id=p.id group by p.id,p.inventory_id,p.scan,p.side,p.jpg,p.xml"""
    for r in c.execute(sql):
     inv=str(r[1] or '').strip()
     if inv.casefold() not in chosen_norm:continue
     tl=int(r[6] or 0);tf=int(r[7] or 0);regs=int(r[8] or 0)
     # v29.419: HTR-volledigheid alleen beoordelen op echte tekstregels.
     text_total=tl;text_filled=tf;text_empty=max(0,tl-tf)
     try:
      pr0=c.execute('select * from pages where id=?',(r[0],)).fetchone()
      plines=[dict(x) for x in c.execute('select * from lines where page_id=? order by seq',(r[0],))]
      if plines:
       order0,_,_,_=xmlinfo(pr0);kinds0,_=classify(plines,order0);lc0=classify_lines(plines,order0,kinds0)
       text_rows=[x for x in plines if lc0.get(x.get('line_id',''),{'kind':'text'}).get('kind','text')=='text']
       text_total=len(text_rows);text_filled=sum(1 for x in text_rows if str(x.get('text') or '').strip());text_empty=max(0,text_total-text_filled)
     except Exception as _e:_ilog('HTR',f'line-classificatie fallback page={r[0]}: {_e}')
     # v29.419: layoutdekking benadert hoe groot het door Loghi gevonden tekstblok is.
     # PAGE-afmetingen worden alleen gelezen voor de afmeting, nooit voor transcriptietekst.
     coverage=0.0
     try:
      if tl and None not in (r[9],r[10],r[11],r[12]):
       pr=c.execute('select * from pages where id=?',(r[0],)).fetchone();_,_,iw,ih=xmlinfo(pr)
       if iw and ih:
        pw=iw/2.0 if str(r[3] or '') in ('links','rechts') else iw
        ph=ih
        coverage=round(100*max(0,float(r[11])-float(r[9]))*max(0,float(r[12])-float(r[10]))/max(1,pw*ph),1)
     except:coverage=0.0
     if tl==0:status='geen_textlines'
     elif text_total==0:status='blanco' if tl<=5 and coverage<25 else 'controle'
     elif text_filled==0:
      if text_total<=5 and coverage<25:status='blanco'
      elif regs>0 and (text_total>=10 or coverage>=15):status='htr_fout'
      else:status='controle'
     elif text_empty<=2:status='htr_ok'
     else:status='htr_gedeeltelijk'
     rows.append({'page_id':r[0],'inventory_id':inv,'description':desc.get(inv,''),'van':period.get(inv,{}).get('van',''),'tot':period.get(inv,{}).get('tot',''),'scan':r[2] or '','side':r[3] or '','jpg':r[4] or '','xml':r[5] or '','regions':regs,'textlines':tl,'textfilled':tf,'filled_percent':round(100*tf/tl,1) if tl else 0,'text_lines':text_total,'text_lines_filled':text_filled,'text_lines_empty':text_empty,'layout_coverage':coverage,'status':status})
    counts={'htr_ok':0,'htr_fout':0,'htr_gedeeltelijk':0,'blanco':0,'controle':0,'geen_textlines':0}
    for x in rows:counts[x['status']]+=1
    status=q.get('status',[''])[0].strip();details=[x for x in rows if not status or x['status']==status]
    c.close()
    return self.out(json.dumps({'summary':{'pages':len(rows),**counts,'inventories':len(chosen_norm)},'details':details},ensure_ascii=False,default=str).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/deed-quality-pages':
   try:
    c=con();desc={};period={}
    try:
     for r in c.execute("select identifier,coalesce(series_title,''),coalesce(rubriek,''),coalesce(aktetype,''),coalesce(van,''),coalesce(tot,'') from inventory"):
      ident=str(r[0] or '').strip();label=' · '.join(x for x in (str(r[1] or '').strip(),str(r[2] or '').strip(),str(r[3] or '').strip()) if x)
      if ident:
       if label:desc[ident]=label
       period[ident]={'van':str(r[4] or '').strip() if len(r)>4 else '','tot':str(r[5] or '').strip() if len(r)>5 else ''}
    except:pass
    try:
     for r in c.execute("select identifier,coalesce(series_title,''),coalesce(rubriek,''),coalesce(aktetype,''),coalesce(van,''),coalesce(tot,'') from inventory_register_rows"):
      ident=str(r[0] or '').strip()
      if ident not in desc:
       label=' · '.join(x for x in (str(r[1] or '').strip(),str(r[2] or '').strip(),str(r[3] or '').strip()) if x)
       if label:desc[ident]=label
      if ident not in period or not (period[ident].get('van') or period[ident].get('tot')):
       period[ident]={'van':str(r[4] or '').strip(),'tot':str(r[5] or '').strip()}
    except:pass
    invs=[str(r[0] or '').strip() for r in c.execute("select distinct inventory_id from deeds where coalesce(trim(inventory_id),'')<>'' order by inventory_id collate nocase")]
    inventory_meta=[{'inventory_id':x,'description':desc.get(x,''),'van':period.get(x,{}).get('van',''),'tot':period.get(x,{}).get('tot','')} for x in invs]
    if q.get('meta',[''])[0]=='1':
     c.close();return self.out(json.dumps({'inventories':inventory_meta},ensure_ascii=False).encode(),'application/json')
    selected=[x.strip() for x in q.get('inv',[]) if x.strip()]
    if len(selected)==1 and ',' in selected[0]:selected=[x.strip() for x in selected[0].split(',') if x.strip()]
    chosen=selected or invs;chosen_norm={x.casefold() for x in chosen};rows=[]
    sql="select d.inventory_id,d.deed_no,d.work_date,d.date_status,d.start_file,coalesce(nullif(d.page_count,0),count(dp.page_id),0) as pages,coalesce(d.line_count,0) as lines from deeds d left join deed_pages dp on lower(trim(dp.inventory_id))=lower(trim(d.inventory_id)) and ((dp.deed_uid=d.deed_uid) or (dp.deed_uid is null and dp.deed_no=d.deed_no)) group by d.inventory_id,d.deed_no"
    for r in c.execute(sql):
     inv=str(r[0] or '').strip()
     if inv.casefold() in chosen_norm:rows.append({'inventory_id':inv,'description':desc.get(inv,''),'deed_no':r[1],'date':r[2] or '','date_status':r[3] or '','begin_jpg':r[4] or '','pages':int(r[5] or 0),'lines':int(r[6] or 0)})
    dist={};perinv={};inv_totals={}
    for x in rows:
     dist[x['pages']]=dist.get(x['pages'],0)+1
     key=(x['inventory_id'],x['pages']);perinv[key]=perinv.get(key,0)+1
     inv_totals[x['inventory_id']]=inv_totals.get(x['inventory_id'],0)+1
    total=len(rows);distribution=[{'pages':k,'deeds':n,'percent':round(100*n/total,2) if total else 0} for k,n in sorted(dist.items())]
    inventory_distribution=[]
    for (iid,pages),n in sorted(perinv.items(),key=lambda kv:(str(kv[0][0]).casefold(),kv[0][1])):
     meta=period.get(iid,{})
     inventory_distribution.append({'inventory_id':iid,'description':desc.get(iid,''),'van':meta.get('van',''),'tot':meta.get('tot',''),'pages':pages,'deeds':n,'percent':round(100*n/inv_totals.get(iid,1),2)})
    avg=round(sum(x['pages'] for x in rows)/total,2) if total else 0;mx=max((x['pages'] for x in rows),default=0)
    detail_pages=q.get('pages',[''])[0].strip();details=rows
    if detail_pages:
     try:details=[x for x in rows if x['pages']==int(detail_pages)]
     except:details=[]
    c.close()
    return self.out(json.dumps({'inventories':inventory_meta,'selected':chosen,'summary':{'deeds':total,'average_pages':avg,'max_pages':mx,'inventories':len(chosen_norm)},'distribution':distribution,'inventory_distribution':inventory_distribution,'details':details},ensure_ascii=False,default=str).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/multiple-deeds-check':
   try:
    c=con();selected=[x.strip() for x in q.get('inv',[]) if x.strip()]
    if len(selected)==1 and ',' in selected[0]:selected=[x.strip() for x in selected[0].split(',') if x.strip()]
    sql="""select d.inventory_id,d.deed_no,d.work_date,d.start_file,coalesce(nullif(d.page_count,0),count(distinct dp.page_id),0) as pages,a.samenvatting,a.model,a.analyzed_at,coalesce(mr.status,'te_controleren') as review_status,mr.reviewed_at
             from deeds d join deed_ai_analysis a on lower(trim(a.inventory_id))=lower(trim(d.inventory_id)) and ((a.deed_uid=d.deed_uid) or (a.deed_uid is null and a.deed_no=d.deed_no))
             left join deed_pages dp on lower(trim(dp.inventory_id))=lower(trim(d.inventory_id)) and ((dp.deed_uid=d.deed_uid) or (dp.deed_uid is null and dp.deed_no=d.deed_no))
             left join deed_multiple_acts_review mr on lower(trim(mr.inventory_id))=lower(trim(d.inventory_id)) and ((mr.deed_uid=d.deed_uid) or (mr.deed_uid is null and mr.deed_no=d.deed_no))
               and (mr.split_source_hash is null or mr.split_source_hash=d.content_hash)
             where lower(coalesce(a.samenvatting,'')) like '%akten%'"""
    args=[]
    if selected:
     sql+=' and lower(trim(d.inventory_id)) in ('+','.join('?' for _ in selected)+')';args.extend(x.casefold() for x in selected)
    sql+=' group by d.inventory_id,d.deed_no order by d.inventory_id,d.deed_no'
    rows=[]
    for r in c.execute(sql,args):
     summ=str(r[5] or '');low=summ.casefold();kind='onbekend'
     if re.search(r'\b(?:twee|2)\s+akten\b',low):kind='2'
     elif re.search(r'\b(?:drie|3)\s+akten\b',low):kind='3'
     elif re.search(r'\bmeerdere\s+akten\b',low):kind='meerdere'
     m=re.search(r'(.{0,110}\bakten\b.{0,180})',summ,re.I|re.S);context=(m.group(1).strip() if m else summ[:290].strip())
     rows.append({'inventory_id':r[0],'deed_no':r[1],'date':r[2] or '','begin_jpg':r[3] or '','pages':int(r[4] or 0),'samenvatting':summ,'gevonden_passage':context,'aantal_genoemd':kind,'model':r[6] or '','analyzed_at':r[7] or '','review_status':r[8] or 'te_controleren','reviewed_at':r[9] or ''})
    c.close();return self.out(json.dumps({'trigger':'akten','count':len(rows),'details':rows},ensure_ascii=False,default=str).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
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
    if vr:
     data=_upgrade_report_columns(vr[1],json.loads(vr[2] or '{}'))
     return self.out(json.dumps({'saved':True,'settings':data,'updated_at':vr[3],'custom':True,'title':vr[0],'base':vr[1]},ensure_ascii=False).encode(),'application/json')
    data=_upgrade_report_columns(kind,json.loads(row[0])) if row and row[0] else {}
    data['saved']=bool(row);data['updated_at']=(row[1] if row else None);return self.out(json.dumps(data,ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/report-pipeline-diagnose':
   try:
    kind=q.get('report',['akten'])[0];inv=q.get('inv',[''])[0];opts=_report_opts_from_query(q)
    title,cols,rows=report_rows(kind,inv,opts);before=len(rows);d0=[dict(zip(cols,r)) for r in rows]
    f=_report_filters(cols,opts)
    clauses={col:tuple(part for part in pattern.split('*') if part) for col,pattern in f.items()}
    kept=[r for r in d0 if all(_report_filter_match(r.get(col),parts) for col,parts in clauses.items())]
    sample=[]
    for r in d0[:500]:
     reasons=[col+' past niet bij '+f[col] for col,parts in clauses.items() if not _report_filter_match(r.get(col),parts)]
     ok=not reasons
     sample.append({'Inventarisnummer':r.get('Inventarisnummer'),'Aktenummer':r.get('Aktenummer'),'Samenvatting_gevuld':bool(str(r.get('Samenvatting','') or '').strip()),'Type_akte':r.get('Type_akte',''),'Maritiem_analyse':r.get('Maritiem_analyse',''),'blijft_na_filters':ok,'reden_uitval':'; '.join(reasons)})
    return self.out(json.dumps({'filters':f,'sort':opts.get('sort') or [],'group':opts.get('group') or [],'columns':opts.get('columns') or [],'extra_fields':opts.get('extra_fields') or [],'before':before,'after':len(kept),'sample':sample[:200]},ensure_ascii=False,default=str).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/report-preview':
   try:
    kind=q.get('report',['akten'])[0];inv=q.get('inv',[''])[0];opts=_report_opts_from_query(q);base=_report_kind(kind)
    ref_type={'schepen':'skipper','personen':'person','naamkoppeling':'person'}.get(base)
    refs=[];deed_refs=[]
    deferred=base=='personen' and not _report_uses_person_locations(opts)
    title,cols,rows=report_rows(base,inv,opts,include_name_refs=bool(ref_type),defer_person_locations=deferred)
    base_columns=[column for column in cols if column!='_Naamdetailnummer']
    cols,rows,total=_report_options(cols,rows,opts,name_refs=refs if ref_type else None,deed_refs=deed_refs,limit=500,
                                     person_location_inventory=inv if deferred else None)
    return self.out(json.dumps({'title':title,'columns':cols,'base_columns':base_columns,'name_columns':naamkoppeling_patch.REPORT_NAME_COLUMNS.get(base,()),'name_patch_notice':_report_name_patch_notice(base),'available_fields':[] if base=='rollabels' else report_available_fields(),'rows':rows,'total':total,'limited':total>500,'name_ref_type':ref_type,'name_refs':refs,'deed_refs':deed_refs},ensure_ascii=False,default=str).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/report-export.xlsx':
   try:
    kind=q.get('report',['akten'])[0];inv=q.get('inv',[''])[0];title,data=report_xlsx(kind,inv,_report_opts_from_query(q));self.send_response(200);self.send_header('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');self.send_header('Content-Disposition','attachment; filename=rapport_'+kind+('_'+re.sub(r'[^A-Za-z0-9_-]','_',inv) if inv else '')+'.xlsx');self.send_header('Content-Length',str(len(data)));self.end_headers();self.wfile.write(data);return
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/dashboard':
   c=None
   try:
    # v29.535: een dashboard mag vanaf het projecthoofdscherm worden bekeken
    # zonder het project in deze sessie te openen. Zo'n projectdatabase wordt
    # uitsluitend read-only geopend; de actieve projectsessie verandert niet.
    dash_folder=q.get('folder',[''])[0].strip()
    if dash_folder:
     pd=(PROJECTS_DIR/dash_folder).resolve(); root=PROJECTS_DIR.resolve()
     if pd.parent!=root:raise RuntimeError('Ongeldig project')
     infofile=pd/'project.json'
     if not infofile.exists():raise RuntimeError('Project niet gevonden')
     dash_meta=json.loads(infofile.read_text(encoding='utf-8')); st=_project_db_info(dash_folder,dash_meta)
     if not st.get('loaded'):raise RuntimeError('Dit project is nog niet ingeladen.')
     dbp=Path(st.get('database') or pd/'project.db').resolve()
     c=sqlite3.connect(dbp.as_uri()+'?mode=ro',uri=True,timeout=5,check_same_thread=False);c.row_factory=sqlite3.Row
     dash_project={'notary_no':str(dash_meta.get('notary_no') or ''),'notary_name':str(dash_meta.get('notary_name') or ''),'folder':dash_folder}
    else:
     if not SESSION_PROJECT_OPEN:return self.out(json.dumps({'error':'Open eerst een project of kies Dashboard bij een project.'},ensure_ascii=False).encode(),'application/json',400)
     dbp=_context_db();c=con();dash_project={'notary_no':NOTARY_NO,'notary_name':NOTARY_DISPLAY,'folder':NOTARY_NAME}
    c.execute('begin')
    def one(sql,args=()):return int(c.execute(sql,args).fetchone()[0] or 0)
    total_deeds=one('select count(*) from deeds')
    text_deeds=one("select count(*) from deeds where length(trim(coalesce(source_text,'')))>0")
    scans=one('select count(*) from pages')
    inventories=one("select count(distinct inventory_id) from pages where coalesce(inventory_id,'')<>''")
    # Dashboard moet ook oudere project.db's direct kunnen lezen. Datumkolommen zijn
    # in de loop van de versies uitgebreid; verwijs daarom nooit naar een kolom die
    # in dit specifieke project nog niet bestaat.
    deed_cols={r[1] for r in c.execute('pragma table_info(deeds)').fetchall()}
    _dash_tables={str(r[0]) for r in c.execute("select name from sqlite_master where type='table'")}
    filters,dates,foreign,maritime_filter,wreck_yes_filter=_dashboard_deed_filters(c,_dash_tables,deed_cols)
    def deed_count(condition):return one('select count(*) from deeds d where '+condition)
    step=q.get('step',[''])[0].strip()
    if step:
     limit=100;page=max(1,int(q.get('page',['1'])[0]));offset=(page-1)*limit
     if step=='lm':
      pending=[r for r in _lm_analysis_rows(c) if not _lm_skip_analysis(r['status'],r['provider'])]
      total=len(pending);rows=pending[offset:offset+limit]
     elif step in filters:
      condition=filters[step]
      if step=='names' and _dashboard_name_patch(c,_dash_tables,dbp)['status']=='current':condition='0'
      total=deed_count(condition)
      rows=c.execute('select d.inventory_id,d.deed_no from deeds d where ('+condition+
                     ') order by d.inventory_id,d.deed_no limit ? offset ?',(limit,offset)).fetchall()
     else:raise ValueError('Onbekend dashboardonderdeel.')
     out={'total':total,'page':page,'page_size':limit,
          'can_open':SESSION_PROJECT_OPEN and dash_project['folder']==NOTARY_NAME,
          'deeds':[{'inventory_id':r['inventory_id'],'deed_no':deed_no_label(r['deed_no'])} for r in rows]}
     return self.out(json.dumps(out,ensure_ascii=False).encode(),'application/json')
    ship_counts={k:0 for k in ('A','B','C','D')};unknown_type_count=0
    if 'scheepscategorie' in deed_cols:
     for cat,n in c.execute('select scheepscategorie,count(*) from deeds group by scheepscategorie'):
      if cat in ship_counts:ship_counts[cat]=n
    if 'akte_type_bron' in deed_cols:
     unknown_type_count=one("select count(*) from deeds where akte_type_bron='niet gevonden'")
    normalized_count=total_deeds-deed_count(filters['types'])
    year,month,day=(total_deeds-deed_count(filters[k]) for k in ('year','month','day'))
    year_expr,month_expr,day_expr=(dates[k].replace('d.','') for k in ('year','month','day'))
    closing_ok=total_deeds-deed_count(filters['closing'])
    language_valid=text_deeds-deed_count(filters['language'])
    translation_needed=deed_count(foreign)
    translation_ok=translation_needed-deed_count(filters['translation'])
    translation_boundary_applied=one("select count(*) from deed_translation_boundaries where status='applied'") if 'deed_translation_boundaries' in _dash_tables else 0
    translation_boundary_candidates=deed_count(filters['translation_boundaries'])
    keyword=total_deeds-deed_count(filters['keywords'])
    maritime=deed_count(maritime_filter)
    deepseek_maritime=maritime-deed_count(filters['deepseek'])
    last_runs=_dashboard_run_dates(c,_dash_tables)
    name_patch=_dashboard_name_patch(c,_dash_tables,dbp)
    last_runs['names']=name_patch['finished_at']
    ai_cols={r[1] for r in c.execute('pragma table_info(deed_ai_analysis)')}
    if 'analyzed_at' in ai_cols:
     success=','.join('?' for _ in _AI_SUCCESS_STATUSES)
     for key,provider in (('deepseek','%deepseek%'),('lm','%lm%')):
      last_runs[key]=c.execute(f"""select max(datetime(analyzed_at)) from deed_ai_analysis
       where lower(trim(coalesce(status,''))) in ({success})
       and lower(trim(coalesce(provider,''))) like ?""",(*_AI_SUCCESS_STATUSES,provider)).fetchone()[0]
    lm_rows=_lm_analysis_rows(c)
    nonmaritime=len(lm_rows)
    lm_nonmaritime=sum(_lm_skip_analysis(r['status'],r['provider']) for r in lm_rows)
    lm_other_provider=sum(_lm_skip_analysis(r['status'],r['provider'],True) for r in lm_rows)
    manual_review=total_deeds-deed_count(filters['wreck_review'])
    manual_wreck_yes=deed_count(wreck_yes_filter)
    invrows=[]
    ids=[r[0] for r in c.execute("select distinct inventory_id from deeds where coalesce(inventory_id,'')<>'' order by inventory_id")]
    for iv in ids:
     td=one('select count(*) from deeds where inventory_id=?',(iv,)); tt=one("select count(*) from deeds where inventory_id=? and length(trim(coalesce(source_text,'')))>0",(iv,))
     invrows.append({'inventory_id':iv,'scans':one('select count(*) from pages where inventory_id=?',(iv,)),'deeds':td,'text_deeds':tt,
      'closing_ok':one('select count(*) from deeds where inventory_id=? and coalesce(has_closing,0)<>0',(iv,)),
      'year':one(f'select count(*) from deeds where inventory_id=? and {year_expr} is not null',(iv,)),
      'month':one(f'select count(*) from deeds where inventory_id=? and {month_expr} is not null',(iv,)),
      'day':one(f'select count(*) from deeds where inventory_id=? and {day_expr} is not null',(iv,)),
      'language_valid':one("""select count(*) from deeds d join deed_language l on l.inventory_id=d.inventory_id and l.deed_uid=d.deed_uid where d.inventory_id=? and length(trim(coalesce(d.source_text,'')))>0 and coalesce(l.analysis_source_hash,'')=coalesce(d.content_hash,'') and lower(trim(coalesce(l.main_language,''))) not in ('','und') and coalesce(l.needs_review,1)=0 and coalesce(l.method,'')<>'too-short-for-language-id'""",(iv,)),
      'keyword':one('select count(*) from deed_keyword_analysis where inventory_id=?',(iv,)),
      'ai_ok':one("select count(*) from deed_ai_analysis where inventory_id=? and lower(trim(coalesce(status,''))) in ('ok','success','succes','successful','done','gereed')",(iv,)),
      'ships_abc':one("select count(*) from deeds where inventory_id=? and scheepscategorie in ('A','B','C','D')",(iv,)) if 'scheepscategorie' in deed_cols else 0,
      'types_normalized':one("select count(*) from deeds where inventory_id=? and coalesce(trim(akte_type_genormaliseerd),'')<>''",(iv,)) if 'akte_type_genormaliseerd' in deed_cols else 0})
    steps=[(closing_ok,total_deeds),(year,total_deeds),(month,total_deeds),(day,total_deeds),(language_valid,text_deeds),(keyword,total_deeds)]
    valid_steps=[(a,b) for a,b in steps if b>0];overall=round(sum(min(1,a/b) for a,b in valid_steps)*100/len(valid_steps)) if valid_steps else 0
    candidates=[('Aktegrenzen controleren',total_deeds-closing_ok),('Jaar bepalen',total_deeds-year),('Maand bepalen',total_deeds-month),('Dag bepalen',total_deeds-day),('Taalanalyse afronden',max(0,text_deeds-language_valid)),('Steekwoordenanalyse uitvoeren',max(0,total_deeds-keyword)),('Maritieme AI-analyse uitvoeren',max(0,maritime-deepseek_maritime)),('Niet-maritieme LM Studio-analyse uitvoeren',max(0,nonmaritime-lm_nonmaritime))]
    nxt=next(({'label':lab,'remaining':rem} for lab,rem in candidates if rem>0),None)
    out={'project':dash_project,'last_runs':last_runs,'total':{'inventories':inventories,'scans':scans,'deeds':total_deeds,'text_deeds':text_deeds},'date':{'year':year,'month':month,'day':day},'analysis':{'closing_ok':closing_ok,'closing_missing':max(0,total_deeds-closing_ok),'language_valid':language_valid,'language_invalid':max(0,text_deeds-language_valid),'translation_needed':translation_needed,'translation_ok':min(translation_ok,translation_needed),'translation_boundary_applied':translation_boundary_applied,'translation_boundary_candidates':translation_boundary_candidates,'keyword':keyword,'maritime':maritime,'nonmaritime':nonmaritime,'deepseek_maritime':deepseek_maritime,'lm_nonmaritime':lm_nonmaritime,'lm_other_provider':lm_other_provider,'manual_review':manual_review,'manual_wreck_yes':manual_wreck_yes},'patches':{'ships':ship_counts,'normalized_types':normalized_count,'unknown_types':unknown_type_count,'names':name_patch},'overall_percent':overall,'next_step':nxt,'inventories':invrows}
    return self.out(json.dumps(out,ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
   finally:
    if c is not None:c.close()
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
   archive_code=q.get('archive_code',[''])[0].strip() or 'SAA'
   archive_name=q.get('archive_name',[''])[0].strip() or ('Stadsarchief Amsterdam' if archive_code.upper()=='SAA' else archive_code)
   accession=q.get('accession',[''])[0].strip() or '5075'
   accession_name=q.get('accession_name',[''])[0].strip() or ('Notariële archieven' if accession=='5075' else '')
   if not no or not name:return self.out(json.dumps({'error':'project/notarisnummer en naam verplicht'}).encode(),'application/json',400)
   base=f"{no}_{re.sub(r'[^a-z0-9]+','_',name.lower()).strip('_')}"
   folder=base;pd=PROJECTS_DIR/folder
   # v29.481: hetzelfde notarisnummer mag bewust meerdere projecten hebben.
   # Bestaande projectmappen worden nooit overschreven; maak zo nodig _nieuw, _nieuw_2, ...
   if pd.exists():
    folder=base+'_nieuw';pd=PROJECTS_DIR/folder;i=2
    while pd.exists():
     folder=f"{base}_nieuw_{i}";pd=PROJECTS_DIR/folder;i+=1
   pd.mkdir(parents=True,exist_ok=False)
   source_root=q.get('root',[''])[0].strip(); jpg_root=q.get('jpg',[''])[0].strip(); xml_root=q.get('xml',[''])[0].strip(); scan_db_path=q.get('scan_db',[''])[0].strip(); jpg_source_mode=q.get('jpg_mode',['iiif'])[0].strip().lower()
   info={'archive_code':archive_code,'archive_name':archive_name,'accession':accession,'accession_name':accession_name,'notary_no':no,'notary_name':name,'folder':folder,'status':'nog niet ingeladen','database':str(pd/'project.db'),'source_root':source_root,'jpg_root':jpg_root,'xml_root':xml_root,'scan_db_path':scan_db_path,'jpg_source_mode':('local' if jpg_source_mode=='local' else 'iiif'),'created_at':time.strftime('%Y-%m-%d %H:%M:%S')}
   (pd/'project.json').write_text(json.dumps(info,ensure_ascii=False,indent=2),encoding='utf-8')
   # v29.508: maak direct een geldige lege projectdatabase. Zo kan de viewer een nieuw schoon project veilig tonen vóór de eerste inlading.
   _nc=sqlite3.connect(str(pd/'project.db')); _nc.executescript('CREATE TABLE IF NOT EXISTS pages(id INTEGER PRIMARY KEY,scan TEXT,side TEXT,jpg TEXT,xml TEXT,textlines INT,inventory_id TEXT);CREATE TABLE IF NOT EXISTS lines(id INTEGER PRIMARY KEY,page_id INT,seq INT,region_id TEXT,line_id TEXT,x1 REAL,y1 REAL,x2 REAL,y2 REAL,gap REAL,text TEXT);CREATE TABLE IF NOT EXISTS corrections(page_id INT,region_id TEXT,kind TEXT,PRIMARY KEY(page_id,region_id));CREATE TABLE IF NOT EXISTS inventory(identifier TEXT PRIMARY KEY,series_code TEXT,series_title TEXT,link TEXT,source_id TEXT,van TEXT,tot TEXT,rubriek TEXT,aktetype TEXT,register_code TEXT);CREATE TABLE IF NOT EXISTS deeds(id INTEGER PRIMARY KEY AUTOINCREMENT,inventory_id TEXT,deed_no INT,start_page_id INT,end_page_id INT,start_scan TEXT,start_side TEXT,end_scan TEXT,end_side TEXT,start_file TEXT,work_date TEXT,date_status TEXT,date_basis TEXT,line_count INT,page_count INT,closing_lines INT,has_closing INT,first_text TEXT,UNIQUE(inventory_id,deed_no));CREATE TABLE IF NOT EXISTS deed_pages(inventory_id TEXT,deed_no INT,page_id INT,seq INT,PRIMARY KEY(inventory_id,deed_no,page_id));CREATE TABLE IF NOT EXISTS deed_cache(inventory_id TEXT PRIMARY KEY,built_at TEXT,dirty INT DEFAULT 1,deed_count INT DEFAULT 0);CREATE TABLE IF NOT EXISTS project_meta(key TEXT PRIMARY KEY,value TEXT);'); _nc.commit(); _nc.close()
   try:
    data=prepare_project(folder)
    return self.out(json.dumps({'ok':True,'restart':False,'project':data,'needs_initial_load':True},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',409)
  if u.path=='/api/project-rename':
   folder=q.get('folder',[''])[0].strip();name=q.get('name',[''])[0].strip()
   if not folder or not name:return self.out(json.dumps({'error':'project en naam verplicht'},ensure_ascii=False).encode(),'application/json',400)
   try:
    infofile=PROJECTS_DIR/folder/'project.json'
    if not infofile.exists():raise RuntimeError('Project niet gevonden')
    data=json.loads(infofile.read_text(encoding='utf-8'))
    old=str(data.get('notary_name') or '')
    data['notary_name']=name;data['updated_at']=time.strftime('%Y-%m-%d %H:%M:%S')
    infofile.write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding='utf-8')
    # Alleen wanneer dit project in deze sessie actief of voorbereid is, ook de
    # runtime-naam direct aanpassen. Nummer, mapnaam en databasepad blijven vast.
    if folder==NOTARY_NAME and (SESSION_PROJECT_OPEN or SESSION_PROJECT_PREPARED):
     globals()['NOTARY_DISPLAY']=name
     if isinstance(ACTIVE,dict):ACTIVE['notary_name']=name
    return self.out(json.dumps({'ok':True,'folder':folder,'notary_no':str(data.get('notary_no') or ''),'old_name':old,'notary_name':name},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/project-delete':
   folder=q.get('folder',[''])[0].strip()
   if not folder:return self.out(json.dumps({'error':'project verplicht'},ensure_ascii=False).encode(),'application/json',400)
   try:
    # Alleen directe submappen van PROJECTS_DIR mogen worden verwijderd.
    # Bronmappen/scandatabase staan buiten deze projectmap en worden nooit gevolgd of verwijderd.
    root=PROJECTS_DIR.resolve();pd=(PROJECTS_DIR/folder).resolve()
    if pd.parent!=root:raise RuntimeError('Ongeldige projectmap')
    if not pd.exists() or not pd.is_dir():raise RuntimeError('Project niet gevonden')
    infofile=pd/'project.json'
    if not infofile.exists():raise RuntimeError('Geen geldig Akteherkenning-project (project.json ontbreekt)')
    if folder==NOTARY_NAME and (SESSION_PROJECT_OPEN or SESSION_PROJECT_PREPARED):
     raise RuntimeError('Dit project is in deze sessie geopend. Sluit het project eerst en verwijder het daarna.')
    # Extra veiligheid: lees metadata, maar verwijder uitsluitend pd zelf.
    meta=json.loads(infofile.read_text(encoding='utf-8'))
    label=str(meta.get('notary_no') or '')+' · '+str(meta.get('notary_name') or '')
    shutil.rmtree(pd)
    return self.out(json.dumps({'ok':True,'folder':folder,'label':label},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/project-open':
   folder=q.get('folder',[''])[0].strip()
   _po0=time.perf_counter()
   try:
    meta=project_folder_metadata(folder)
    _po1=time.perf_counter();st=_project_db_info(folder,meta);_po2=time.perf_counter()
    if not st['loaded']:
     return self.out(json.dumps({'error':'Project is nog niet ingeladen. Gebruik "Voor eerste keer inladen".','needs_initial_load':True},ensure_ascii=False).encode(),'application/json',409)
    data=activate_project(folder);_po3=time.perf_counter()
    _ilog('PROJECT-OPEN-TIMING',f'folder={folder} metadata={_po1-_po0:.3f}s dbinfo={_po2-_po1:.3f}s activate={_po3-_po2:.3f}s total={_po3-_po0:.3f}s')
    return self.out(json.dumps({'ok':True,'restart':False,'project':data,'pages':st['pages'],'open_seconds':round(_po3-_po0,3)},ensure_ascii=False).encode(),'application/json')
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
    print(f'[v29.419][picker-api] RESULT session={SESSION_ID} port={SESSION_PORT} path={path!r}', flush=True)
    if not path:
     print(f'[v29.419][picker-api] CANCELLED session={SESSION_ID} port={SESSION_PORT}', flush=True)
     return self.out(json.dumps({'cancelled':True,'diagnostic':'askdirectory returned empty','session_id':SESSION_ID,'port':SESSION_PORT},ensure_ascii=False).encode(),'application/json')
    # v29.419: leg de keuze EERST vast in precies deze serverprocessessie en
    # stuur het pad altijd terug naar de frontend. Validatie komt daarna.
    chosen=str(Path(path).resolve())
    globals()['SESSION_SELECTED_SOURCE_ROOT']=chosen
    globals()['NOTARY_SOURCE']=Path(chosen);globals()['CASE']=Path(chosen)
    _,_jpg,_xml=source_dirs(Path(chosen));globals()['JPG']=_jpg or Path(chosen)/'jpg';globals()['XML']=_xml or Path(chosen)/'page';globals()['ANA']=Path(chosen)/'pagina_analyse'
    if PROJECT_INFO and Path(PROJECT_INFO).exists():
     meta=json.loads(Path(PROJECT_INFO).read_text(encoding='utf-8'));meta['source_root']=chosen;meta['updated_at']=time.strftime('%Y-%m-%d %H:%M:%S');Path(PROJECT_INFO).write_text(json.dumps(meta,ensure_ascii=False,indent=2),encoding='utf-8')
    # v29.419: NIET meer de volledige bronmap synchronisch scannen voordat
    # de picker-response naar de browser gaat. Bij grote notarismappen hield
    # preview_source_folder() de HTTP-call minutenlang vast, waardoor de
    # frontend op 'Mapkiezer openen...' bleef staan. Alleen een zeer lichte
    # structuurcontrole; de echte telling/import gebeurt pas na expliciete start.
    _,picked_jpg,picked_xml,picked_mode=_project_import_sources(chosen)
    try:_validate_import_sources(picked_jpg,picked_xml,picked_mode);valid=True;validation_error=''
    except RuntimeError as err:valid=False;validation_error=str(err)
    info={'source_root':chosen,'valid':valid,'validation_error':validation_error,
          'jpg_files':None,'xml_files':None,'inventories':None,'inventory_ids':[],
          'preview_deferred':True}
    picker_response={'cancelled':False,'session_id':SESSION_ID,'port':SESSION_PORT,'diagnostic':'picker path stored; deep preview deferred',**info}
    print(f'[v29.419][picker-api] RESPONSE session={SESSION_ID} port={SESSION_PORT} source_root={picker_response.get("source_root")!r} valid={picker_response.get("valid")!r}', flush=True)
    return self.out(json.dumps(picker_response,ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/select-project-path':
   try:
    kind=q.get('kind',['root'])[0];folder=q.get('folder',[''])[0].strip()
    meta={}
    if folder:
     f=PROJECTS_DIR/folder/'project.json'
     if f.exists():meta=json.loads(f.read_text(encoding='utf-8'))
    initial=meta.get({'root':'source_root','jpg':'jpg_root','xml':'xml_root','scan_db':'scan_db_path'}.get(kind,'source_root'),'') or meta.get('source_root','') or str(ROOT)
    title={'root':'Kies bronmap','jpg':'Kies lokale/NAS JPG-map (offline fallback)','xml':'Kies map met PAGE/XML-bestanden'}.get(kind,'Kies map')
    path=choose_scan_database(initial) if kind=='scan_db' else choose_any_folder(title,initial)
    return self.out(json.dumps({'cancelled':not bool(path),'path':path,'kind':kind},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/project-paths-save':
   try:
    z=update_project_paths(q.get('folder',[''])[0],q.get('root',[''])[0],q.get('jpg',[''])[0],q.get('xml',[''])[0],q.get('scan_db',[''])[0],q.get('jpg_mode',['iiif'])[0])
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
   inv=normalize_inventory_identifier(q.get('inv',[''])[0]).upper()
   source_root=q.get('root',[''])[0].strip() or None
   try:
    if not SESSION_PROJECT_OPEN:raise RuntimeError('Open eerst een project.')
    if not inv:raise RuntimeError('Vul een inventarisnummer in.')
    if project_background_busy() or TRANSLATE_JOB.get('running') or TRANSLATION_QUALITY_JOB.get('running'):
     raise RuntimeError('Wacht tot de lopende achtergrondverwerking klaar is.')
    _,jpgdir,xmldir,mode=_project_import_sources(source_root)
    _validate_import_sources(jpgdir,xmldir,mode)
    if not any(x.is_file() and x.suffix.lower()=='.xml' and inventory_from_filename(x.name).casefold()==inv.casefold() for x in xmldir.iterdir()):
     raise RuntimeError(f'Geen PAGE XML gevonden voor inventaris {inv} in {xmldir}')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
   key='__inv__'+inv
   with JOB_LOCK:
    if JOBS.get(key,{}).get('status') in ('bezig','wachten'):return self.out(json.dumps({'queued':False,'already_running':True}).encode(),'application/json')
    JOBS[key]={'inventory_id':key,'status':'wachten','current':0,'total':0,'percent':0,'message':'in wachtrij'}
   EXECUTOR.submit(reload_inventory_job,inv,source_root)
   return self.out(json.dumps({'queued':True,'inventory_id':inv},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/initial-load-audit':
   try:
    custom=q.get('count_db',[''])[0].strip()
    z=initial_load_archive_audit(custom)
    return self.out(json.dumps(z,ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/project-reimport':
   source_root=q.get('root',[''])[0].strip()
   requested_folder=q.get('folder',[''])[0].strip()
   try:
    # v29.419: een eerste import mag NOOIT afgeleid worden uit de tekst
    # "Geen project geopend". Hij moet expliciet horen bij het project dat
    # in deze serverprocessessie met Voor eerste keer inladen is voorbereid.
    if not SESSION_PROJECT_PREPARED or SESSION_PROJECT_OPEN:
     raise RuntimeError('Geen project voor eerste inlading voorbereid in deze sessie.')
    if requested_folder and requested_folder!=NOTARY_NAME:
     raise RuntimeError(f'Projectcontext komt niet overeen: sessie bereidt {NOTARY_NAME} voor, aanvraag noemt {requested_folder}.')
    # v29.484: eerste inlading gebruikt rechtstreeks de opgeslagen projectbronnen.
    # Een aparte hoofdmap-keuze is niet nodig wanneer XML/PAGE en Amsterdam IIIF
    # al via Bronnen... zijn ingesteld.
    try:
     _meta=json.loads(PROJECT_INFO.read_text(encoding='utf-8')) if PROJECT_INFO.exists() else {}
    except Exception:
     _meta={}
    chosen=str(Path(source_root or _meta.get('source_root') or ROOT).resolve())
    _xml=Path(str(_meta.get('xml_root') or ''))
    _mode=str(_meta.get('jpg_source_mode') or 'iiif').lower()
    _jpg=Path(str(_meta.get('jpg_root') or ''))
    _scan=Path(str(_meta.get('scan_db_path') or ''))
    if not _xml.is_dir():
     raise RuntimeError('PAGE/XML-bron is niet ingesteld of niet bereikbaar. Open Bronnen... en kies de PAGE/XML-map.')
    if _mode=='local' and not _jpg.is_dir():
     raise RuntimeError('Lokale JPG-bron is niet ingesteld of niet bereikbaar.')
    if _mode=='iiif' and not _scan.is_file():
     raise RuntimeError('Amsterdam IIIF is gekozen maar de centrale scandatabase is niet ingesteld of niet bereikbaar.')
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
  if u.path=='/api/amsterdam-inventory-metadata':
   try:
    inv=q.get('inv',[''])[0].strip()
    custom=q.get('db_path',[''])[0].strip()
    z=amsterdam_inventory_metadata(inv,custom)
    return self.out(json.dumps(z,ensure_ascii=False).encode(),'application/json')
   except Exception as e:
    return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/header-stats':
   # v29.577: headerstats zijn read-only; geen WAL/schema werk per paginawissel.
   c=viewer_con()
   try:
    inv=q.get('inv',[''])[0].strip()
    total_scans=int(c.execute("select count(distinct lower(jpg)) from pages where coalesce(jpg,'')<>''").fetchone()[0] or 0) if c.execute("select 1 from sqlite_master where type='table' and name='pages'").fetchone() else 0
    total_deeds=int(c.execute('select count(*) from deeds').fetchone()[0] or 0)
    inventory_scans=int(c.execute("select count(distinct lower(jpg)) from pages where inventory_id=? and coalesce(jpg,'')<>''",(inv,)).fetchone()[0] or 0) if inv else 0
    inventory_deeds=int(c.execute('select count(*) from deeds where inventory_id=?',(inv,)).fetchone()[0] or 0) if inv else 0
    return self.out(json.dumps({'total_scans':total_scans,'inventory_scans':inventory_scans,'total_deeds':total_deeds,'inventory_deeds':inventory_deeds,'inventory_id':inv},ensure_ascii=False).encode(),'application/json')
   finally:c.close()
  if u.path=='/api/inventory-stats':
   c=con()
   try:
    deedcols={x[1] for x in c.execute('pragma table_info(deeds)')}
    has=lambda x:x in deedcols
    year_read_sql=("sum(case when source_year is not null and source_year_origin='gelezen' then 1 else 0 end)" if has('source_year_origin') else ("sum(case when source_year is not null then 1 else 0 end)" if has('source_year') else "0"))
    year_calc_sql=("sum(case when source_year is not null and source_year_origin='berekend' then 1 else 0 end)" if has('source_year_origin') else "0")
    year_blank_sql=("sum(case when source_year is null then 1 else 0 end)" if has('source_year') else "count(*)")
    month_read_sql=("sum(case when source_month is not null and source_month_origin='gelezen' then 1 else 0 end)" if has('source_month_origin') else ("sum(case when source_month is not null then 1 else 0 end)" if has('source_month') else "0"))
    month_calc_sql=("sum(case when source_month is not null and source_month_origin='berekend' then 1 else 0 end)" if has('source_month_origin') else "0")
    month_blank_sql=("sum(case when source_month is null then 1 else 0 end)" if has('source_month') else "count(*)")
    day_read_sql=("sum(case when source_day is not null then 1 else 0 end)" if has('source_day') else "0")
    day_blank_sql=("sum(case when source_day is null then 1 else 0 end)" if has('source_day') else "count(*)")
    estimated_sql=("sum(case when date_status in ('inschatting','gecorrigeerde inschatting','afgeleid') then 1 else 0 end)" if has('date_status') else "0")
    noclose_sql=("sum(case when coalesce(has_closing,0)=0 then 1 else 0 end)" if has('has_closing') else "0")
    rows=[]
    invs=inventory_ids_in_project(c)
    image_counts,central_read=_inventory_image_counts(c,invs)
    for inv in invs:
     m=c.execute("select identifier,van,tot,rubriek,aktetype from inventory where lower(trim(coalesce(identifier,'')))=lower(trim(?))",(inv,)).fetchone()
     scans=c.execute("select count(distinct jpg) n from pages where inventory_id=? and coalesce(jpg,'')<>''",(inv,)).fetchone()['n']
     pages=c.execute('select count(*) n from pages where inventory_id=?',(inv,)).fetchone()['n']
     a=c.execute(f"select count(*) akten, {estimated_sql} estimated, {noclose_sql} noclose, {year_read_sql} year_read, {year_calc_sql} year_calc, {year_blank_sql} year_blank, {month_read_sql} month_read, {month_calc_sql} month_calc, {month_blank_sql} month_blank, {day_read_sql} day_read, {day_blank_sql} day_blank from deeds where inventory_id=?",(inv,)).fetchone()
     rows.append({**image_counts[inv],'inventory_id':inv,'van':m['van'] if m else '','tot':m['tot'] if m else '',
      'omschrijving':((m['rubriek'] if m and m['rubriek'] else '') or (m['aktetype'] if m and m['aktetype'] else '')),
      'scans':int(scans or 0),'pages':int(pages or 0),'deeds':int(a['akten'] or 0),'estimated':int(a['estimated'] or 0),'no_closing':int(a['noclose'] or 0),
      'year_read':int(a['year_read'] or 0),'year_calc':int(a['year_calc'] or 0),'year_blank':int(a['year_blank'] or 0),
      'month_read':int(a['month_read'] or 0),'month_calc':int(a['month_calc'] or 0),'month_blank':int(a['month_blank'] or 0),
      'day_read':int(a['day_read'] or 0),'day_calc':0,'day_blank':int(a['day_blank'] or 0),
      'year_actual':(' · '.join(f"{r['v']} ({r['n']})" for r in c.execute("select source_year v,count(*) n from deeds where inventory_id=? and source_year is not null group by source_year order by source_year",(inv,))) if has('source_year') else ''),
      'month_actual':(' · '.join(f"{r['v']} ({r['n']})" for r in c.execute("select source_month v,count(*) n from deeds where inventory_id=? and source_month is not null group by source_month order by source_month",(inv,))) if has('source_month') else ''),
      'day_actual':(' · '.join(f"{r['v']} ({r['n']})" for r in c.execute("select source_day v,count(*) n from deeds where inventory_id=? and source_day is not null group by source_day order by source_day",(inv,))) if has('source_day') else '')})
    totals={k:sum(int(r[k]) for r in rows) for k in ('xml_files','iiif_links','xml_without_iiif','scans','pages','deeds','estimated','no_closing','year_read','year_calc','year_blank','month_read','month_calc','month_blank','day_read','day_calc','day_blank')}
    return self.out(json.dumps({'rows':rows,'totals':totals,'central_iiif_read':central_read},ensure_ascii=False).encode(),'application/json')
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
   force=q.get('force',['0'])[0]=='1';mode=q.get('mode',['all' if force else 'missing'])[0];workers=max(1,min(int(q.get('workers',['6'])[0] or 6),12));threading.Thread(target=language_all_job,args=(force,workers,mode),daemon=True).start()
   return self.out(json.dumps({'ok':True,'started':True},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/language-inventory-job-status':
   inv=q.get('inventory_id',[''])[0].strip();key=LANG_INV_JOB_PREFIX+inv
   with JOB_LOCK:z=dict(JOBS.get(key,{'status':'niet gestart','percent':0,'inventory':inv}))
   return self.out(json.dumps(z,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/language-job-status':
   with JOB_LOCK:z=dict(JOBS.get(LANG_JOB_KEY,{'status':'niet gestart','percent':0}))
   return self.out(json.dumps(z,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/keyword-analysis-job-status':
   return self.out(json.dumps(_keyword_job_snapshot(),ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/jobs':
   with JOB_LOCK:data=list(JOBS.values())
   return self.out(json.dumps(data,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/rebuild-pending':
   # v29.419: bereken alleen inventarisnummers die nog niet met succes zijn afgerond.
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
   ai_split=q.get('ai_split',['0'])[0]=='1'
   submit_rebuild_batch(queued,workers,ai_split)
   _ilog('QUEUE',f'ALLEEN NOG NIET BEREKEND queued={len(queued)} skipped={len(skipped)} parallel={workers}')
   return self.out(json.dumps({'queued':queued,'skipped':skipped,'queued_count':len(queued),'skipped_count':len(skipped),'parallel':workers},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/rebuild-all':
   ok,need=_approval_ok(q)
   if not ok:return self.out(json.dumps({'error':'bevestiging ontbreekt','required':need},ensure_ascii=False).encode(),'application/json',400)
   try: backup_path=_backup_before_rebuild('ALLE_INVENTARISSEN')
   except Exception as e:return self.out(json.dumps({'error':'Herberekening niet gestart: backup mislukt: '+str(e)},ensure_ascii=False).encode(),'application/json',500)
   workers=max(1,min(12,int(q.get('workers',['3'])[0] or 3)))
   c=con();invs=inventory_ids_in_project(c);c.close()
   for inv in invs:
    job_update(inv,status='wachten',current=0,total=0,percent=0,message=f'in wachtrij · max {workers} parallel')
   ai_split=q.get('ai_split',['0'])[0]=='1'
   submit_rebuild_batch(invs,workers,ai_split)
   return self.out(json.dumps({'queued':invs,'parallel':workers,'backup':str(backup_path),'ai_split':ai_split},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/deed-detail':
   c=con();inv=q.get('inv',[''])[0].strip();no=deed_no_value(q.get('no',['0'])[0] or 0)
   deed=c.execute("select * from deeds where "+_inv_read_clause('inventory_id')+" and deed_no=?",(inv,no)).fetchone()
   if not deed:
    c.close();return self.out(json.dumps({'error':'akte niet gevonden'}).encode(),'application/json',404)
   # Handmatig gesplitste subakten (bijv. 220.1) delen de bronpagina's met de moederakte.
   # De brontekst zelf staat veilig als afgeleide tekst in deeds.source_text.
   if isinstance(no,float) and not no.is_integer():
    pids=[x['page_id'] for x in c.execute("select page_id from deed_pages where "+_inv_read_clause('inventory_id')+" and deed_no=? order by seq",(inv,no))]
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
  if u.path=='/api/splitproef':
   try:
    if not SESSION_PROJECT_OPEN:raise ValueError('Open eerst een project.')
    inv=q.get('inv',[''])[0].strip();no=deed_no_value(q.get('no',[''])[0])
    rows=[]
    ignored=q.get('afgevinkt',['0'])[0]=='1'
    with closing(viewer_con()) as c:
     for row,signal,expected in _summary_split_candidates(c,inv,no or None,'ignored' if ignored else 'open'):
      item={key:row[key] for key in ('inventory_id','deed_no','start_file','samenvatting')}
      item.update(signal=signal,expected=expected,afgevinkt=ignored,token=source_token(row['source_text'] or ''))
      if no:
       source=row['source_text'] or ''
       lines=_deed_body(source).splitlines()
       options,cuts=propose_cuts(lines,expected)
       db_lines=_deed_split_scan_lines(c,row['inventory_id'],row['deed_no'])
       shifted=_split_candidates_with_prefix(c,lines,db_lines,options)
       cuts=sorted(set(shifted.get(cut,cut) for cut in cuts))
       item.update(options=options,cuts=cuts,token=source_token(source),lines=lines,scans=_split_line_scans(lines,db_lines))
      rows.append(item)
      if len(rows)>=501:break
    return self.out(json.dumps({'rows':rows[:500],'limited':len(rows)>500},ensure_ascii=False).encode(),'application/json')
   except Exception as error:return self.out(json.dumps({'error':str(error)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/deed-split-lines':
   inv=q.get('inv',[''])[0].strip();no=deed_no_value(q.get('no',[''])[0])
   with closing(viewer_con()) as c:
    row=c.execute('select source_text from deeds where inventory_id=? and deed_no=?',(inv,no)).fetchone()
    if not row:return self.out(b'{"error":"Akte niet gevonden."}','application/json',404)
    lines=_deed_body(row['source_text'] or '').splitlines()
    scans=_split_line_scans(lines,_deed_split_scan_lines(c,inv,no))
   return self.out(json.dumps({'lines':lines,'scans':scans},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/splitproef-batch-status':
   job=_split_batch_status(_context_db().resolve(),q.get('job',[None])[0]) if SESSION_PROJECT_OPEN else {}
   return self.out(json.dumps(job,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/splitproef-status':
   with JOB_LOCK:
    job=JOBS.get(q.get('job',[''])[0],{})
    job=dict(job) if job.get('project')==str(_context_db().resolve()) else {}
   return self.out(json.dumps(job,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/deed-text':
   c=con();inv=q.get('inv',[''])[0].strip()
   try:no=deed_no_value(q.get('no',['0'])[0])
   except:no=0
   rr=c.execute('select deed_no,deed_uid,content_hash,work_date,start_file,source_files,source_text,search_text,multiple_ship_names,multiple_skippers from deeds where inventory_id=? and deed_no=?',(inv,no)).fetchone()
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
   # v29.462: segmentposities uit de taalanalyse zijn leidend; geen tekstuele fuzzy/exacte matching meer.
   langsegs=[dict(x) for x in c.execute("""select segment_no,char_start,char_end,text,language,score
                    from deed_language_segments where inventory_id=? and deed_no=? order by segment_no""",(inv,no)).fetchall()]
   out['dutch_reading_text']=build_dutch_reading_text(body,trs,langsegs)
   if c.execute('select 1 from deed_manual_boundaries where inventory_id=? and deed_no=?',(inv,no)).fetchone():
    files=', '.join(name for name,*_ in _deed_scan_pages(c,inv,no,rr))
    if files:
     out['source_files']=files
     out['source_text']=_split_text_scan_header(body,files)
   uid=rr['deed_uid']
   if uid is not None:
    ar=c.execute('select * from deed_keyword_analysis where lower(trim(inventory_id))=lower(trim(?)) and deed_uid=? order by analyse_datum desc limit 1',(inv,uid)).fetchone()
   else:
    ar=c.execute('select * from deed_keyword_analysis where lower(trim(inventory_id))=lower(trim(?)) and deed_no=? and deed_uid is null order by analyse_datum desc limit 1',(inv,no)).fetchone()
   _ilog('VIEWER-STEEKWOORDEN',f'inv={inv} akte={deed_no_label(no)} uid={uid if uid is not None else "-"} gevonden={"JA" if ar else "NEE"}')
   out['keyword_analysis']=dict(ar) if ar else None
   out['keyword_analysis_current_version']=keyword_pattern_version().get('hash','')
   c.close()
   return self.out(json.dumps(out,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/keyword-analysis-stats':
   c=con();v=keyword_pattern_version();cats=['wrakken','schip','plaats','maritiem','contract','afmetingen','goederen','schilderij']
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
   if not SESSION_PROJECT_OPEN:
    return self.out(json.dumps({'done':0,'total':0,'missing':0,'stale':0,'project_open':False,'version':{}},ensure_ascii=False).encode(),'application/json')
   return self.out(json.dumps(_keyword_current_status(),ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/analysis-archive-preview':
   try:return self.out(json.dumps(analysis_archive_preview(),ensure_ascii=False,default=str).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/begin-patterns':
   fp=PATTERN_DIR/'beginpatronen.txt'
   content=fp.read_text(encoding='utf-8-sig') if fp.exists() else ''
   modified=''
   try:modified=datetime.fromtimestamp(fp.stat().st_mtime).strftime('%Y-%m-%d %H:%M:%S') if fp.exists() else ''
   except:pass
   return self.out(json.dumps({'file':'beginpatronen.txt','content':content,'modified_at':modified},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/keyword-patterns':
   v=keyword_pattern_version();files={}
   for fp in _keyword_pattern_files():files[fp.name]=fp.read_text(encoding='utf-8-sig') if fp.exists() else ''
   return self.out(json.dumps({'version':v,'files':files},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/keyword-analysis-detail':
   # v29.472: bepaal de hashstatus op EXACT hetzelfde UID-record dat de viewer toont.
   # De oude helper deed een tweede, niet-geordende lookup en kon bij historische
   # records voor dezelfde UID ten onrechte een oud/stale record beoordelen.
   c=con();inv=q.get('inv',[''])[0];no=deed_no_value(q.get('no',['0'])[0] or 0)
   d=c.execute('select deed_uid,content_hash from deeds where inventory_id=? and deed_no=?',(inv,no)).fetchone();uid=(d['deed_uid'] if d else None)
   r=(c.execute('select * from deed_keyword_analysis where lower(trim(inventory_id))=lower(trim(?)) and deed_uid=? order by analyse_datum desc, rowid desc limit 1',(inv,uid)).fetchone() if uid is not None else c.execute('select * from deed_keyword_analysis where lower(trim(inventory_id))=lower(trim(?)) and deed_no=? and deed_uid is null order by analyse_datum desc, rowid desc limit 1',(inv,no)).fetchone())
   ah=str((r['analysis_source_hash'] if r else '') or '').strip(); ch=str((d['content_hash'] if d else '') or '').strip()
   if not r: hs=('missing',None,ch or None)
   elif ah and ch and ah!=ch: hs=('stale',ah,ch)
   elif ah and ch and ah==ch: hs=('current',ah,ch)
   else: hs=('legacy-unverified',ah or None,ch or None)
   blocked=(hs[0]=='stale');v=keyword_pattern_version()
   _ilog('VIEWER-STEEKWOORDEN',f'inv={inv} akte={deed_no_label(no)} uid={uid if uid is not None else "-"} gevonden={"JA" if r else "NEE"} analyse_hash={ah[:12] or "-"} akte_hash={ch[:12] or "-"} hashstatus={hs[0]} getoond={"NEE" if blocked or not r else "JA"}')
   c.close()
   return self.out(json.dumps({'analysis':None if blocked else (dict(r) if r else None),'current_version':v,'source_hash_status':hs[0],'blocked_stale':blocked},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/analysis-workbench':
   c=con();v=keyword_pattern_version();limit=max(20,min(50000,int(q.get('limit',['100'])[0] or 100)));offset=max(0,int(q.get('offset',['0'])[0] or 0))
   references_only=q.get('view',[''])[0]=='references'
   where=[];args=[]
   inv=(q.get('inv') or [''])[0].strip(); marakte=(q.get('maritiem_akte') or [''])[0].strip().upper(); wrakreview=(q.get('scheepswrak') or [''])[0].strip().upper(); aiwrak=(q.get('ai_wrak') or [''])[0].strip().upper(); repertoire=(q.get('repertoire') or [''])[0].strip().upper(); status=(q.get('status') or [''])[0].strip(); word=(q.get('found_word') or [''])[0].strip(); textq=(q.get('text') or [''])[0].strip()
   if inv:where.append('d.inventory_id=?');args.append(inv)
   requested={v.strip().upper() for v in q.get('scheepscategorie',())}
   categories=[value for value in 'ABCD' if value in requested]
   if categories:
    where.append("d.scheepscategorie IN ("+','.join('?' for _ in categories)+")")
    args.extend(categories)
   for field,count_field in (('multiple_ship_names','aantal_unieke_scheepsnamen'),('multiple_skippers','aantal_unieke_schippers')):
    value=(q.get(field) or [''])[0].strip().upper()
    if value=='Y':
     where.append(f'd.{count_field}>1')
    elif value=='N':
     where.append(f'd.{count_field}<=1 AND d.{count_field} IS NOT NULL')
    elif value=='1':
     where.append(f'd.{count_field}=1')
   for cat in ('wrakken','schip','plaats','maritiem','contract','afmetingen','goederen','schilderij'):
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
   route=(q.get('reisroute_ingevuld') or [''])[0].strip().upper()
   if route in ('Y','N'):
    c.create_function('reisroute_ingevuld',1,_reisroute_ingevuld,deterministic=True)
    # Een route uit een verouderde analyse wordt ook in de akteanalyse verborgen.
    where.append("""reisroute_ingevuld(case
      when trim(coalesce(ai.analysis_source_hash,'')) in ('',trim(coalesce(d.content_hash,'')))
        or trim(coalesce(d.content_hash,''))=''
      then ai.reisroute end)=?""")
    args.append(int(route=='Y'))
   if word:
    where.append("("+' or '.join([f"lower(coalesce(a.gevonden_{x}_analyse,'')) like ?" for x in ('wrakken','schip','plaats','maritiem','contract','afmetingen','goederen','schilderij')])+")");args.extend(['%'+word.lower()+'%']*8)
   ws=(' where '+' and '.join(where)) if where else ''
   # De werkbank heeft de details nodig. De navigatie in Analyse van akte
   # heeft alleen de identiteit en de joins voor de gekozen filters nodig.
   identity='d.inventory_id as inventory_id,d.deed_no as deed_no,d.deed_uid as deed_uid'
   fields=identity if references_only else identity+',d.start_file,d.work_date,d.multiple_ship_names,d.multiple_skippers,a.*,r.scheepswrak_beoordeling,r.scheepswrak_beoordeeld_at,ai.ai_wrak,ai.ai_wrak_toelichting'
   joins=[];inventories=[]
   for alias,table in (('a','deed_keyword_analysis'),('r','deed_manual_review'),('ai','deed_ai_analysis')):
    if references_only and not any(re.search(rf'\b{alias}\.',clause) for clause in where):continue
    if references_only:
     # Zoek op de indexen voor akte-UID en aktenummer. De kleine lijst met
     # inventarisvarianten houdt ook oude spellingen van inventarisnummers werkend.
     inventory_keys=f'(select k.inventory_id from {table}_inventories k where lower(trim(k.inventory_id))=lower(trim(d.inventory_id)))'
     inventories.append(f'{table}_inventories as materialized (select distinct inventory_id from {table})')
     joins.append(f"""left join {table} {alias} on {alias}.rowid in (
      select x.rowid from {table} x where x.inventory_id in {inventory_keys} and x.deed_uid=d.deed_uid
      union all
      select x.rowid from {table} x where x.inventory_id in {inventory_keys} and x.deed_no=d.deed_no
       and x.deed_uid is null and not exists
        (select 1 from {table} y where y.inventory_id in {inventory_keys} and y.deed_uid=d.deed_uid)
     )""")
    else:
     joins.append(f"""left join {table} {alias} on lower(trim({alias}.inventory_id))=lower(trim(d.inventory_id)) and (
      (d.deed_uid is not null and {alias}.deed_uid=d.deed_uid) or
      ({alias}.deed_uid is null and {alias}.deed_no=d.deed_no and (d.deed_uid is null or not exists
       (select 1 from {table} x where lower(trim(x.inventory_id))=lower(trim(d.inventory_id)) and x.deed_uid=d.deed_uid))))""")
   ctes='with '+','.join(inventories)+' ' if inventories else ''
   rows=c.execute(ctes+'select '+fields+' from deeds d '+' '.join(joins)+ws+' order by d.inventory_id,d.deed_no',args).fetchall()
   # v29.472: JOINs met historische/afgeleide analyses mogen de actuele deed-lijst
   # nooit vermenigvuldigen en a.* mag deed_no/deed_uid uit deeds niet overschrijven.
   # De navigatie-identiteit komt uitsluitend uit de eerste drie expliciete d.* kolommen.
   unique_rows=[]; seen_current=set()
   for r in rows:
    current_inv=r[0]; current_no=r[1]; current_uid=r[2]
    key=(str(current_inv), str(current_uid) if current_uid is not None else 'NO:'+str(current_no))
    if key in seen_current: continue
    seen_current.add(key)
    rr0=dict(r)
    rr0['inventory_id']=current_inv; rr0['deed_no']=current_no; rr0['deed_uid']=current_uid
    unique_rows.append(rr0)
   if references_only:
    if textq:
     query=textq.lower()
     unique_rows=[rr for rr in unique_rows if query in dutch_deed_text(c,rr['inventory_id'],rr['deed_no'])[0].lower()]
    total=len(unique_rows)
    c.close()
    return self.out(json.dumps({'rows':unique_rows[offset:offset+limit],'total':total,'offset':offset,'limit':limit},ensure_ascii=False).encode(),'application/json')
   out=[]
   for rr in unique_rows:
    txt,bron=dutch_deed_text(c,rr['inventory_id'],rr['deed_no'])
    if textq and textq.lower() not in txt.lower():continue
    rr['dutch_text']=txt;rr['analyse_bron']=rr.get('analyse_bron') or bron;rr['analyse_status']='niet_geanalyseerd' if rr.get('analyse_datum') is None else ('actueel' if rr.get('analyse_versie')==v.get('hash','') else 'verouderd')
    # v29.419: de werkbank toont bij ieder steekwoord in welke bron het werkelijk is gevonden.
    # Dit wordt opnieuw bepaald met exact dezelfde cumulatieve volgorde als de steekwoordenanalyse.
    srcs=keyword_deed_texts(c,rr['inventory_id'],rr['deed_no'])
    rr['keyword_source_texts']={name:text for name,text in srcs}
    kw_sources={}
    for cat,fn in KEYWORD_PATTERN_FILES.items():
     stored=[x.strip() for x in str(rr.get('gevonden_'+cat+'_analyse') or '').split(',') if x.strip()]
     if not stored:continue
     found={}
     for source_name,source_text in srcs:
      remaining=[x for x in stored if x not in found]
      if not remaining:break
      low=source_text.lower()
      for kw in remaining:
       if kw.lower() in low:found[kw]=source_name
     kw_sources[cat]=found
    rr['keyword_sources']=kw_sources
    out.append(rr)
   total=len(out);out=out[offset:offset+limit];c.close()
   return self.out(json.dumps({'rows':out,'total':total,'offset':offset,'limit':limit,'version':v},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/deed-jpg-geometry':
   # v29.419: JPG/PAGE-geometrie voor de steekwoordenkaart van één akte.
   # PAGE Word-coordinaten hebben voorrang; TextLine-coordinaten zijn fallback.
   c=viewer_con();inv=(q.get('inv') or [''])[0].strip();no=deed_no_value((q.get('no') or ['0'])[0] or 0)
   deed=c.execute('select source_files,start_file,source_text from deeds where inventory_id=? and deed_no=?',(inv,no)).fetchone()
   if not deed:
    c.close();return self.out(json.dumps({'error':'akte niet gevonden'},ensure_ascii=False).encode(),'application/json',404)
   try:pages=deed_scan_geometry(c,inv,no,deed)
   finally:c.close()
   return self.out(json.dumps({'inventory_id':inv,'deed_no':no,'pages':pages},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/deelbare-projectdb':
   if not SESSION_PROJECT_OPEN:
    return self.out(b'Open eerst een project.','text/plain; charset=utf-8',409)
   with TemporaryDirectory() as directory:
    export=Path(directory)/'project.db'
    try:make_portable_project(export)
    except (ValueError,OSError,sqlite3.Error) as e:
     return self.out(str(e).encode(),'text/plain; charset=utf-8',409)
    self.send_response(200)
    self.send_header('Content-Type','application/octet-stream')
    self.send_header('Content-Disposition','attachment; filename="project.db"')
    self.send_header('Content-Length',str(export.stat().st_size))
    self.send_header('Cache-Control','no-store')
    self.end_headers()
    try:
     with export.open('rb') as stream:shutil.copyfileobj(stream,self.wfile)
    except (BrokenPipeError,ConnectionResetError):pass
    return
  if u.path=='/api/inventory-ids':
   c=con();ids=[x['inventory_id'] for x in c.execute("select distinct inventory_id from deeds where inventory_id is not null and trim(inventory_id)<>'' order by inventory_id")];c.close()
   return self.out(json.dumps({'inventory_ids':ids},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/inventory-year-range':
   q=parse_qs(u.query);inv=(q.get('inv') or [''])[0]
   cc=con()
   mr=cc.execute("select * from inventory where upper(trim(identifier))=upper(trim(?))",(str(inv).strip(),)).fetchone()
   y1,y2=inventory_year_range(cc,inv);cc.close()
   return self.out(json.dumps({'inventory_id':inv,'van':y1,'tot':y2,'van_raw':(mr['van'] if mr else ''),'tot_raw':(mr['tot'] if mr else ''),'ok':bool(y1 is not None and y2 is not None)},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/patch-akte-schepen':
   try:return self.out(json.dumps(_patch_akte_schepen(),ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',500)
  if u.path=='/api/patch-akte-typen-ai':
   try:return self.out(json.dumps(_ai_akte_type_onbekend(int(q.get('limit',['20'])[0])),ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',500)
  if u.path=='/api/patch-akte-typen':
   try:return self.out(json.dumps(_patch_akte_typen(),ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',500)
  if u.path=='/api/akte-type-omzetting':
   c=con();rows=[dict(r) for r in c.execute('select * from akte_type_omzetting order by hoofdgroep,genormaliseerd,bronlabel')];unknown=[dict(r) for r in c.execute('select * from akte_type_onbekend order by aantal desc limit 500')];c.close()
   return self.out(json.dumps({'omzetting':rows,'onbekend':unknown},ensure_ascii=False).encode(),'application/json')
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
   _add_inventory_periods(c,out)
   ninv=len(set(x['inventory_id'] for x in out));c.close()
   return self.out(json.dumps({'query':term,'terms':terms,'count':len(out),'inventory_count':ninv,'results':out},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/closing-text-knowledge':
   kc=closing_knowledge_con();rows=[dict(x) for x in kc.execute("select * from closing_text_knowledge order by active desc,pattern collate nocase")];kc.close()
   return self.out(json.dumps({'rows':rows,'path':str(CLOSING_KNOWLEDGE_DB)},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/date-knowledge':
   kc=knowledge_con();rows=[dict(x) for x in kc.execute("select * from date_knowledge order by component,value,pattern")];kc.close()
   return self.out(json.dumps({'rows':rows},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/date-unknown':
   _du_t0=time.perf_counter()
   component=(q.get('component') or ['month'])[0]
   if component not in ('year','month','day'):component='month'
   # v29.642: deze werkbankroute is bewust READ-ONLY.
   # Geen automatische maand-inhaalslag/herberekening tijdens openen of verversen.
   # Maandherkenning gebeurt uitsluitend via de expliciete actie 'Maand uit tekst bepalen'.
   # v29.642: pure read-only viewerverbinding; GEEN con() en GEEN schema/migratiecontrole.
   # Het projectschema is al bij project-open gecontroleerd.
   c=viewer_con();rows=[]
   _du_t_open=time.perf_counter()
   # v29.634: 'Niet herkend' is uitsluitend werkelijk NIET herkend.
   # Een tekstwaarde die wel is gelezen maar later chronologisch is afgekeurd
   # (bv. OCR/HTR 1677 in een inventaris uit 1636) hoort niet in de leerwerkbank.
   valcol={'year':'source_year','month':'source_month','day':'source_day'}[component]
   textcol={'year':'text_year','month':'text_month','day':'text_day'}[component]
   rawcol={'year':'source_year_raw','month':'source_month_raw','day':'source_day_raw'}[component]
   # v29.634: source_*_raw bewaart ook een gelezen kandidaat die later is afgekeurd.
   # Zo blijft OCR/HTR 1677 bij inventaris 1636 buiten de kennisbankwerkbank.
   unknown_where=f"{valcol} is null and {textcol} is null and ({rawcol} is null or trim(cast({rawcol} as text))='' )"
   total=c.execute(f"select count(*) from deeds where {unknown_where}").fetchone()[0]
   _du_t_count=time.perf_counter()
   # v29.634: haal voor de werkbank alleen het begin van de akte op. De datumcontext
   # gebruikt maximaal de eerste zes regels; complete source_text van 2500 akten laden
   # kostte onnodig veel SQLite/Python-tijd en maakte het venster merkbaar traag.
   sql=(f"select inventory_id,deed_no,start_file,substr(source_text,1,6000) as source_text,source_year,source_month,source_day,"
        f"text_year,text_month,text_day,{valcol} as current_value from deeds where {unknown_where} "
        f"order by inventory_id,deed_no limit 2500")
   # Inventarisperioden één keer in RAM laden i.p.v. per nieuw inventarisnummer een query.
   _inv_period_cache={}
   try:
    for _ir in c.execute("select identifier,van,tot from inventory"):
     def _yy628(v):
      _m=re.search(r'(1[0-9]{3}|20[0-9]{2})',str(v or ''))
      return int(_m.group(1)) if _m else None
     _inv_period_cache[str(_ir['identifier'] or '').strip().upper()]=(_yy628(_ir['van']),_yy628(_ir['tot']))
   except Exception: pass
   _du_t_inv=time.perf_counter()
   _du_rows=list(c.execute(sql))
   _du_t_select=time.perf_counter()
   for r in _du_rows:
    _ik=str(r['inventory_id'] or '').strip()
    _yfrom,_yto=_inv_period_cache.get(_ik.upper(),(None,None))
    body=_deed_body(r['source_text']) or ''
    # date_context_text beperkt zelf tot de eerste zes niet-lege regels / 1800 tekens.
    shown=(date_context_text(body) or body[:1800])[:1400]
    rows.append({'inventory_id':r['inventory_id'],'deed_no':r['deed_no'],'start_file':r['start_file'],'text':shown,
                 'inventory_year_from':_yfrom,'inventory_year_to':_yto,
                 'year':r['source_year'],'month':r['source_month'],'day':r['source_day'],
                 'text_year':r['text_year'],'text_month':r['text_month'],'text_day':r['text_day'],'current_value':r['current_value']})
   _du_t_rows=time.perf_counter()
   c.close()
   _du_payload={'component':component,'count':total,'shown':len(rows),'rows':rows}
   _du_json=json.dumps(_du_payload,ensure_ascii=False).encode()
   _du_t_json=time.perf_counter()
   print(f"[{time.strftime('%H:%M:%S')}][v29.643][DATE-UNKNOWN-TIMING] component={component} total={_du_t_json-_du_t0:.3f}s open/schema={_du_t_open-_du_t0:.3f}s count={_du_t_count-_du_t_open:.3f}s inventory={_du_t_inv-_du_t_count:.3f}s select={_du_t_select-_du_t_inv:.3f}s rows={_du_t_rows-_du_t_select:.3f}s json={_du_t_json-_du_t_rows:.3f}s records={len(rows)} bytes={len(_du_json)}",flush=True)
   return self.out(_du_json,'application/json')
  if u.path=='/api/date-knowledge-batches':
   kc=knowledge_con();rr=kc.execute("select id,knowledge_id,component,pattern,value,scope,notary_no,created_at,changed_count,rolled_back_at from date_knowledge_batch order by id desc limit 500").fetchall();kc.close()
   return self.out(json.dumps({'rows':[dict(x) for x in rr]},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/date-knowledge-impact':
   batch_id=int((q.get('batch_id') or ['0'])[0] or 0)
   if not batch_id:return self.out(json.dumps({'count':0,'rows':[]}).encode(),'application/json')
   kc=knowledge_con();b=kc.execute("select * from date_knowledge_batch where id=?",(batch_id,)).fetchone();rr=kc.execute("select * from date_knowledge_batch_item where batch_id=? order by inventory_id,deed_no limit 10000",(batch_id,)).fetchall();kc.close()
   rows=[{'inventory_id':x['inventory_id'],'deed_no':x['deed_no'],'start_file':x['start_file'],'text':x['context_text'],'old_value':x['old_source_value'],'new_value':x['new_value'],'rolled_back':x['rolled_back']} for x in rr]
   return self.out(json.dumps({'batch_id':batch_id,'count':int(b['changed_count'] if b else len(rows)),'shown':len(rows),'rolled_back_at':(b['rolled_back_at'] if b else None),'rows':rows},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/date-knowledge.xlsx':
   kc=knowledge_con();kr=[dict(x) for x in kc.execute("select * from date_knowledge order by component,value,pattern")];kc.close()
   c=con();obs=[dict(x) for x in c.execute("select inventory_id,deed_no,source_year,source_year_raw,source_month,source_month_raw,source_day,substr(source_text,1,800) text from deeds order by inventory_id,deed_no")];c.close()
   hh=['id','component','pattern','value','pattern_type','scope','notary_no','note','created_at','last_seen','use_count']
   # v29.634: exporteer daarnaast exact dezelfde definitie van 'niet herkend' als de werkbank.
   c=con();ensure_text_read_columns(c)
   unk=[dict(x) for x in c.execute("select inventory_id,deed_no,start_file,source_year,source_month,source_day,text_year,text_month,text_day,source_year_raw,source_month_raw,source_day_raw,substr(source_text,1,1200) text from deeds where (source_year is null and text_year is null and (source_year_raw is null or trim(cast(source_year_raw as text))='')) or (source_month is null and text_month is null and (source_month_raw is null or trim(cast(source_month_raw as text))='')) or (source_day is null and text_day is null and (source_day_raw is null or trim(cast(source_day_raw as text))='')) order by inventory_id,deed_no")];c.close()
   sheets=[('Kennisbank',[hh]+[[r.get(h,'') for h in hh] for r in kr]),('Niet herkend',[['inventaris','akte','bestand','jaar_actueel','maand_actueel','dag_actueel','jaar_tekst','maand_tekst','dag_tekst','tekst']]+[[r.get('inventory_id',''),r.get('deed_no',''),r.get('start_file',''),r.get('source_year',''),r.get('source_month',''),r.get('source_day',''),r.get('text_year',''),r.get('text_month',''),r.get('text_day',''),r.get('text','')] for r in unk]),('Waarnemingen',[['inventaris','akte','jaar','jaar_raw','maand','maand_raw','dag','tekst']]+[[r.get('inventory_id',''),r.get('deed_no',''),r.get('source_year',''),r.get('source_year_raw',''),r.get('source_month',''),r.get('source_month_raw',''),r.get('source_day',''),r.get('text','')] for r in obs])]
   data=simple_xlsx_bytes(sheets);self.send_response(200);self.send_header('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');self.send_header('Content-Disposition','attachment; filename="datum_kennisbank.xlsx"');self.send_header('Content-Length',str(len(data)));self.end_headers();self.wfile.write(data);return
  if u.path=='/api/language-settings':
   if not SESSION_PROJECT_OPEN:
    return self.out(json.dumps({'min_words':8,'min_letters':40,'min_confidence':90,'project_open':False},ensure_ascii=False).encode(),'application/json')
   c=con()
   if 'min_words' in q or 'min_letters' in q or 'min_confidence' in q:
    cfg=language_settings(c)
    for key in ('min_words','min_letters','min_confidence'):
     if key in q:
      val=max(0,min(100,int(q[key][0]))) if key=='min_confidence' else max(0,int(q[key][0]));c.execute('insert into project_meta(key,value) values(?,?) on conflict(key) do update set value=excluded.value',('language_'+key,str(val)));cfg[key]=val
    c.commit()
    # v29.419: een gewijzigde controledrempel herbeoordeelt bestaande resultaten direct;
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
  if u.path=='/api/trigger-sql-live':
   c=None
   try:
    c=viewer_con()
    rows=c.execute("SELECT name,tbl_name,sql FROM sqlite_master WHERE type='trigger' AND tbl_name IN ('deed_ai_persons','deed_ai_locations','deed_ai_goods') ORDER BY tbl_name,name").fetchall()
    items=[{'name':r['name'],'table':r['tbl_name'],'sql':r['sql'] or ''} for r in rows]
    return self.out(json.dumps({'ok':True,'db':str(_context_db()),'count':len(items),'triggers':items},ensure_ascii=False).encode(),'application/json')
   except Exception as e:
    return self.out(json.dumps({'ok':False,'db':str(_context_db()),'error':str(e),'count':0,'triggers':[]},ensure_ascii=False).encode(),'application/json',500)
   finally:
    if c is not None:c.close()
  if u.path=='/api/ai-analysis-job-status':
   with AI_ANALYSIS_LOCK:
    z=dict(AI_ANALYSIS_JOB); now=time.monotonic(); ct=[t for t in z.get('completion_times',[]) if now-t<=300]; z['completion_times']=ct
    started=float(z.get('started_monotonic') or 0); window=min(300,max(1,now-started)) if started else 300
    z['performance']={'deeds_per_min_5m':round(len(ct)*60.0/window,1),'main_avg_sec':round(float(z.get('main_timing_sec') or 0)/max(1,int(z.get('main_timing_count') or 0)),1) if z.get('main_timing_count') else None,'main_db_avg_sec':round(float(z.get('main_db_timing_sec') or 0)/max(1,int(z.get('main_db_timing_count') or 0)),1) if z.get('main_db_timing_count') else None,'wrak_avg_sec':round(float(z.get('wrak_timing_sec') or 0)/max(1,int(z.get('wrak_timing_count') or 0)),1) if z.get('wrak_timing_count') else None,'wrak_db_avg_sec':round(float(z.get('wrak_db_timing_sec') or 0)/max(1,int(z.get('wrak_db_timing_count') or 0)),1) if z.get('wrak_db_timing_count') else None,'total_avg_sec':round(float(z.get('total_timing_sec') or 0)/max(1,int(z.get('total_timing_count') or 0)),1) if z.get('total_timing_count') else None,'active_workers':len(z.get('active') or []),'worker_capacity':int(z.get('workers') or 0)}
    mc=max(1,int(z.get('main_timing_count') or 0)); wc=max(1,int(z.get('wrak_timing_count') or 0)); mhc=max(1,int(z.get('main_http_count') or 0)); whc=max(1,int(z.get('wrak_http_count') or 0)); mdc=max(1,int(z.get('main_db_timing_count') or 0)); wdc=max(1,int(z.get('wrak_db_timing_count') or 0))
    z['performance'].update({'main_http_avg_sec':round(float(z.get('main_http_sec') or 0)/mhc,1) if z.get('main_http_count') else None,'main_outside_http_avg_sec':round(max(0,float(z.get('main_timing_sec') or 0)-float(z.get('main_http_sec') or 0))/mc,1) if z.get('main_timing_count') else None,'wrak_http_avg_sec':round(float(z.get('wrak_http_sec') or 0)/whc,1) if z.get('wrak_http_count') else None,'wrak_outside_http_avg_sec':round(max(0,float(z.get('wrak_timing_sec') or 0)-float(z.get('wrak_http_sec') or 0))/wc,1) if z.get('wrak_timing_count') else None,'main_db_connect_avg_sec':round(float(z.get('main_db_connect_sec') or 0)/mdc,3) if z.get('main_db_timing_count') else None,'main_db_work_avg_sec':round(float(z.get('main_db_work_sec') or 0)/mdc,3) if z.get('main_db_timing_count') else None,'main_db_commit_avg_sec':round(float(z.get('main_db_commit_sec') or 0)/mdc,3) if z.get('main_db_timing_count') else None,'wrak_db_connect_avg_sec':round(float(z.get('wrak_db_connect_sec') or 0)/wdc,3) if z.get('wrak_db_timing_count') else None,'wrak_db_work_avg_sec':round(float(z.get('wrak_db_work_sec') or 0)/wdc,3) if z.get('wrak_db_timing_count') else None,'wrak_db_commit_avg_sec':round(float(z.get('wrak_db_commit_sec') or 0)/wdc,3) if z.get('wrak_db_timing_count') else None})
    _phase_stats=z.get('phase_stats') or {}; z['performance']['phase_avg_sec']={k:round(float(v.get('sec') or 0)/max(1,int(v.get('count') or 0)),2) for k,v in _phase_stats.items() if int(v.get('count') or 0)>0}
    rate=z['performance']['deeds_per_min_5m']; remaining=max(0,int(z.get('selected') or z.get('total') or 0)-int(z.get('done') or 0)); z['performance']['eta_minutes']=round(remaining/rate,1) if rate>0 and z.get('phase')!='scanning' else None
   return self.out(json.dumps(z,ensure_ascii=False).encode(),'application/json')
  if u.path in ('/api/skipper-name-evidence','/api/person-name-evidence'):
   kind='skipper' if u.path=='/api/skipper-name-evidence' else 'person'
   try:
    inv=q['inv'][0].strip();no=deed_no_value(q['no'][0]);number=int(q[kind][0])
   except (KeyError,ValueError,TypeError,IndexError):
    return self.out(b'{}','application/json',400)
   c=viewer_con()
   try:
    result=None
    if _analysis_hash_status(c,inv,no,'deed_ai_analysis')[0]!='stale':
     lookup=naamkoppeling_patch.skipper_name_evidence if kind=='skipper' else naamkoppeling_patch.person_name_evidence
     result=lookup(c,inv,no,number)
    return self.out(json.dumps(result or {},ensure_ascii=False).encode(),'application/json',200 if result else 404)
   finally:c.close()
  if u.path=='/api/ai-analysis-detail':
   inv=q.get('inv',[''])[0];no=deed_no_value(q.get('no',['0'])[0])
   preview=q.get('preview',[''])[0]=='1'
   with closing(viewer_con() if preview else con()) as c:
    d=c.execute('select deed_uid from deeds where inventory_id=? and deed_no=?',(inv,no)).fetchone()
    if preview and not d:
     return self.out('{"error":"Akte niet gevonden."}'.encode(),'application/json',404)
    uid=d['deed_uid'] if d else None
    uq='inventory_id=? and ((deed_uid=? and ? is not null) or (deed_uid is null and deed_no=?))'
    ua=(inv,uid,uid,no)
    fields='samenvatting,scheepsnamen,schippers,locaties,raw_json' if preview else '*'
    a=c.execute(f'select {fields} from deed_ai_analysis where {uq} order by case when deed_uid is not null then 0 else 1 end limit 1',ua).fetchone()
    hs=_analysis_hash_status(c,inv,no,'deed_ai_analysis')
    blocked=hs[0]=='stale'

    def entities(table, order):
     return [] if blocked else [dict(x) for x in c.execute(f'select * from {table} where {uq} order by {order}',ua)]

    persons=[] if blocked else [dict(x) for x in naamkoppeling_patch.person_detail(c,uq,ua)]
    skippers=[] if blocked else [dict(x) for x in naamkoppeling_patch.skipper_detail(c,uq,ua)]
    ships=entities('deed_ai_ships','ship_no')
    locations=entities('deed_ai_locations','location_no')
    if preview:
     ai=dict(a) if a and not blocked else {}
     raw=ai.pop('raw_json','')
     ai['samenvatting']=ai.get('samenvatting') or _ai_json_value(raw,'Samenvatting')
     return self.out(json.dumps({
      'summary':ai['samenvatting'],'blocked_stale':blocked,
      'persons':_report_preview_person_names(persons,raw),
      'ships':[s['moderne_scheepsnaam'] or s['scheepsnaam'] for s in ships],
      'skippers':[s['canonieke_naam'] or s['moderne_naam'] or s['naam'] for s in skippers],
      'locations':[p['moderne_naam'] or p['naam'] for p in locations],
      'legacy_ships':ai.get('scheepsnamen') or _ai_json_value(raw,'Schepen','Scheepsnamen'),
      'legacy_skippers':ai.get('schippers') or _ai_json_value(raw,'Schippers'),
      'legacy_locations':ai.get('locaties') or _ai_json_value(raw,'Locaties')
     },ensure_ascii=False).encode(),'application/json')
    rev=c.execute('select scheepswrak_beoordeling from deed_manual_review where '+uq+' order by case when deed_uid is not null then 0 else 1 end limit 1',ua).fetchone()
    details={
     'analysis':dict(a) if a and not blocked else None,'persons':persons,'ships':ships,
     'skippers':skippers,'locations':locations,'goods':entities('deed_ai_goods','goods_no'),
     'organizations':entities('deed_ai_organizations','organization_no'),
     'artworks':entities('deed_ai_artworks','artwork_no'),'estate_items':entities('deed_ai_estate_items','item_no'),
     'scheepswrak_beoordeling':rev['scheepswrak_beoordeling'] if rev else '',
     'source_hash_status':hs[0],'blocked_stale':blocked
    }
   return self.out(json.dumps(details,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/translation-job-status':
   with TRANSLATE_LOCK:z=dict(TRANSLATE_JOB)
   return self.out(json.dumps(z,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/translation-quality-job-status':
   with TRANSLATION_QUALITY_LOCK:z=dict(TRANSLATION_QUALITY_JOB)
   return self.out(json.dumps(z,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/lmstudio-settings':
   
   try: models=lmstudio_models()
   except Exception: models=[]
   return self.out(json.dumps({'base_url':lmstudio_base_url(),'model':lmstudio_model(),'models':models,'chunk_size':lmstudio_chunk_size(),'full_rewrite':lmstudio_full_rewrite()},ensure_ascii=False).encode(),'application/json')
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
   z['avg_worker_wait_sec']=round(float(z.get('timing_worker_wait_sec') or 0)/tc,3);z['avg_active_snapshot_sec']=round(float(z.get('timing_active_snapshot_sec') or 0)/tc,3);z['avg_lm_prompt_sec']=round(float(z.get('lm_prompt_sec') or 0)/tc,3);z['avg_lm_payload_sec']=round(float(z.get('lm_payload_sec') or 0)/rq,3);z['avg_lm_postprocess_sec']=round(float(z.get('lm_postprocess_sec') or 0)/tc,3);z['avg_lm_settings_sec']=round(float(z.get('lm_settings_sec') or 0)/tc,3);z['avg_lm_request_build_sec']=round(float(z.get('lm_request_build_sec') or 0)/rq,3);z['avg_lm_response_decode_sec']=round(float(z.get('lm_response_decode_sec') or 0)/rq,3);z['avg_prepare_sec']=round(float(z.get('timing_prepare_sec') or 0)/tc,3);z['avg_protect_sec']=round(float(z.get('timing_protect_sec') or 0)/tc,3);z['avg_status_sec']=round(float(z.get('timing_ui_sec') or 0)/tc,3);z['avg_pre_lm_other_sec']=round(float(z.get('timing_call_setup_sec') or 0)/tc,3);z['avg_lm_sec']=round(float(z.get('timing_lm_sec') or 0)/tc,3);z['avg_lm_http_per_deed_sec']=round(float(z.get('lm_request_sec') or 0)/tc,3);z['avg_lm_outside_http_sec']=round(max(0.0,float(z.get('timing_lm_sec') or 0)/tc-float(z.get('lm_request_sec') or 0)/tc),3);z['avg_db_queue_sec']=round(float(z.get('timing_db_queue_sec') or 0)/max(1,int(z.get('saved') or 0)),3);z['avg_db_write_sec']=round(float(z.get('timing_db_write_sec') or 0)/max(1,int(z.get('saved') or 0)),3);z['avg_lm_request_sec']=round(float(z.get('lm_request_sec') or 0)/rq,3)
   z.pop('completion_times',None);z.pop('started_monotonic',None)
   return self.out(json.dumps(z,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/deepseek-model':
   return self.out(json.dumps({'ok':True,'model':deepseek_selected_model(),'models':[{'id':'deepseek-v4-pro','label':'V4 Pro'},{'id':'deepseek-flash','label':'V4.1 Flash (actueel)'}]},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/deepseek-settings':
   return self.out(json.dumps({'key_file':deepseek_key_file(),'configured':bool(deepseek_key()),'global_file':True},ensure_ascii=False).encode(),'application/json')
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
   if not SESSION_PROJECT_OPEN:
    return self.out(json.dumps({'languages':[],'mixed':0,'review':0,'none':0,'project_open':False},ensure_ascii=False).encode(),'application/json')
   c=con()
   rows=c.execute("""select main_language,count(*) n from deed_language
                     where main_language is not null and trim(main_language)<>''
                     group by main_language order by main_language""").fetchall()
   mixed=c.execute("select count(*) n from deed_language where mixed=1").fetchone()['n']
   review=c.execute("select count(*) n from deed_language where needs_review=1").fetchone()['n']
   none=c.execute("""select count(*) n from deeds d left join deed_language l
                     on l.inventory_id=d.inventory_id and ((l.deed_uid=d.deed_uid) or (l.deed_uid is null and l.deed_no=d.deed_no)) where l.deed_no is null""").fetchone()['n']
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
          from deeds d left join deed_language l on l.inventory_id=d.inventory_id and ((l.deed_uid=d.deed_uid) or (l.deed_uid is null and l.deed_no=d.deed_no))
          where '''+' and '.join(wh)+' order by d.inventory_id,d.deed_no'
   rows=[dict(r) for r in c.execute(sql,tuple(args)).fetchall()]
   for d in rows:
    _b=_deed_body(d.get('source_text') or '');d['text_chars']=len(_b);d['text_words']=len(re.findall(r"(?u)\b[^\W\d_][^\W_]*\b",_b))
   _add_inventory_periods(c,rows)
   c.close()
   return self.out(json.dumps({'deeds':rows,'count':len(rows)},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/deeds':
   cc=con();dc=[x[1] for x in cc.execute('pragma table_info(deeds)')]
   for col,typ in [('source_year','INTEGER'),('source_month','INTEGER'),('source_day','INTEGER'),('source_year_raw','INTEGER'),('source_year_origin','TEXT')]:
    if col not in dc:cc.execute(f'alter table deeds add column {col} {typ}')
   cc.commit();cc.close()

   c=con();inv=q.get('inv',[''])[0].strip();st=deed_cache_status(c,inv);deeds=cached_deeds(c,inv)
   _add_inventory_periods(c,deeds)
   total=c.execute("select count(*) n from pages where "+_inv_read_clause('inventory_id'),(inv,)).fetchone()['n']
   cached=c.execute("select count(*) n from page_analysis_cache where "+_inv_read_clause('inventory_id')+" and analysis_version=?",(inv,ANALYSIS_CACHE_VERSION)).fetchone()['n']
   c.close()
   return self.out(json.dumps({'status':st,'deeds':deeds,'page_cache':{'cached':cached,'total':total}},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/ai-split-reviews':
   c=con();inv=q.get('inv',[''])[0].strip();args=[];wh=[]
   if inv:wh.append('r.inventory_id=?');args.append(inv)
   sql='''select r.*,p.scan,p.side,p.jpg from deed_split_ai_review r left join pages p on p.id=r.page_id'''
   if wh:sql+=' where '+' and '.join(wh)
   sql+=' order by r.inventory_id,r.deed_no,r.page_id'
   rows=[dict(x) for x in c.execute(sql,args).fetchall()]
   for x in rows:
    x['bestandsnaam']=Path(x.get('jpg') or '').name
    x['locatie']='scan/JPG '+str(x.get('scan') or '?')+((' · '+str(x.get('side'))) if x.get('side') else '')+((' · '+x['bestandsnaam']) if x['bestandsnaam'] else '')
   c.close();return self.out(json.dumps({'rows':rows,'count':len(rows)},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/rebuild-deeds':
   inv=q.get('inv',[''])[0].strip();ok,need=_approval_ok(q)
   if not ok:return self.out(json.dumps({'error':'bevestiging ontbreekt','required':need},ensure_ascii=False).encode(),'application/json',400)
   # v29.492: registreer de job VOOR de (mogelijk trage) veiligheidsbackup, zodat de UI
   # vanaf de eerste seconde echte voortgang kan pollen in plaats van een lege grijze balk te tonen.
   _prep_started=_clock(); _prep_mono=time.monotonic()
   try:
    _pc=con(); _ptotal=int(_pc.execute("select count(*) from pages where inventory_id=?",(inv,)).fetchone()[0] or 0); _pc.close()
   except Exception:_ptotal=0
   job_update(inv,status='starten',phase='veiligheidsbackup',current=0,total=_ptotal,percent=0,message=f'Veiligheidsbackup voorbereiden · 0s actief',worker='-',started_at=_prep_started,elapsed_sec=0)
   try: backup_path=_backup_before_rebuild(inv)
   except Exception as e:
    job_update(inv,status='fout',phase='veiligheidsbackup',current=0,total=_ptotal,percent=0,message='Backup mislukt: '+str(e),worker='-',started_at=_prep_started,elapsed_sec=int(time.monotonic()-_prep_mono))
    return self.out(json.dumps({'error':'Herberekening niet gestart: backup mislukt: '+str(e)},ensure_ascii=False).encode(),'application/json',500)
   _prep_elapsed=int(time.monotonic()-_prep_mono)
   job_update(inv,status='wachten',phase='wachtrij',current=0,total=_ptotal,percent=0,message=f'Backup gereed · wacht op worker · {_prep_elapsed}s actief',worker='-',started_at=_prep_started,elapsed_sec=_prep_elapsed)
   ai_split=q.get('ai_split',['0'])[0]=='1'
   EXECUTOR.submit(rebuild_job,inv,ai_split)
   return self.out(json.dumps({'queued':True,'inventory_id':inv,'backup':str(backup_path)},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/deed-pages':
   c=con();inv=q.get('inv',[''])[0].strip();no=deed_no_value(q.get('no',['0'])[0] or 0)
   rows=[x['page_id'] for x in c.execute("select page_id from deed_pages where "+_inv_read_clause('inventory_id')+" and deed_no=? order by seq",(inv,no))]
   dr=c.execute("select * from deeds where "+_inv_read_clause('inventory_id')+" and deed_no=?",(inv,no)).fetchone();dd=dict(dr) if dr else {};dd['page_ids']=rows;c.close()
   return self.out(json.dumps(dd,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/page-context':
   # v29.419: uitsluitend opgeslagen deed_pages/deeds gebruiken; seq is al 1-based. De oude route
   # bouwde bij ELKE paginawissel alle aktegrenzen van het inventaris opnieuw op.
   # v29.577: deze route wordt bij iedere paginawissel gebruikt en is uitsluitend read-only.
   c=viewer_con();pid=int(q.get('id',['0'])[0] or 0)
   p=c.execute('select * from pages where id=?',(pid,)).fetchone()
   if not p:
    c.close();return self.out(json.dumps({'error':'pagina niet gevonden'}).encode(),'application/json',404)
   inv=p['inventory_id'] or '';memberships=[];begins=[]
   for r in c.execute('select dp.deed_no,dp.seq,d.work_date,d.date_status,d.start_page_id from deed_pages dp join deeds d on d.inventory_id=dp.inventory_id and d.deed_no=dp.deed_no where dp.inventory_id=? and dp.page_id=? order by dp.deed_no',(inv,pid)):
    cnt=c.execute('select count(*) from deed_pages where inventory_id=? and deed_no=?',(inv,r['deed_no'])).fetchone()[0]
    memberships.append({'deed_no':r['deed_no'],'work_date':r['work_date'],'date_status':r['date_status'],'page_no':int(r['seq'] or 1),'page_count':int(cnt or 0)})
    if r['start_page_id']==pid:
     mr=None
     try: mr=c.execute('select start_region_id,start_line_id,start_line_seq,start_text from deed_manual_boundaries where inventory_id=? and deed_no=?',(inv,r['deed_no'])).fetchone()
     except sqlite3.Error: pass
     if mr:
      rid=mr['start_region_id']; begins.append({'deed_no':r['deed_no'],'region_id':rid,'line_id':mr['start_line_id'],'line_seq':mr['start_line_seq'],'start_text':mr['start_text'],'manual_split':True,'work_date':r['work_date']})
     else:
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
  if u.path=='/api/first-page':
   # v29.577: viewer-read gebruikt viewer_con; geen journal_mode/schema-wachttijd.
   # v29.505: ultralichte eerste pagina voor directe viewerweergave.
   # De volledige /api/pages-lijst mag daarna op de achtergrond binnenkomen.
   c=viewer_con()
   try:
    r=c.execute('select id,scan from pages order by id limit 1').fetchone()
    data=dict(r) if r else None
   finally:c.close()
   return self.out(json.dumps(data,ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/pages':
   _pl_t0=time.perf_counter()
   _pl_marks=[]
   def _pl_mark(name):
    now=time.perf_counter(); prev=_pl_marks[-1][1] if _pl_marks else _pl_t0; _pl_marks.append((name,now,now-prev))
   _ilog('PAGELOAD-TIMING','START '+u.query)
   # v29.577: dit endpoint is puur read-only. con() zet journal_mode=WAL en
   # controleert schema's en kan daardoor tientallen seconden wachten op een writer.
   c=viewer_con();_pl_mark('DB connect')
   # v29.419: de paginalijst heeft voor normale navigatie alleen page-id en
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
    _pl_mark('SQL bouwen')
    _cur=c.execute(sql,args);_pl_mark('SQL execute')
    _rows=_cur.fetchall();_pl_mark('fetchall')
    r=[dict(x) for x in _rows];_pl_mark('rows naar dict')
    _ilog('PAGELOAD',f'database={DB} rows={len(r)} filters={int(need_inventory)}')
   except Exception as e:
    _ilog('PAGELOAD',f'ERROR database={DB} sql={sql!r} args={args!r} error={type(e).__name__}: {e}')
    c.close();raise
   c.close();_pl_mark('DB close')
   _body=json.dumps(r,ensure_ascii=False).encode();_pl_mark('JSON encode')
   _parts=' · '.join(f'{n}={dt:.3f}s' for n,_,dt in _pl_marks)
   _ilog('PAGELOAD-TIMING',f'rows={len(r)} total={time.perf_counter()-_pl_t0:.3f}s · '+_parts)
   return self.out(_body,'application/json')
  if u.path=='/api/meta-options':
   # v29.577: ook filtermetadata is read-only; voorkom con()/WAL-wachttijd.
   # v29.419: de viewer kan dit endpoint al vragen vóór een nieuw project is
   # geïnitialiseerd. Geef dan lege filters terug in plaats van een traceback.
   c=viewer_con()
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
   # v29.419: inventarisregisters zijn aanvullende metadata. Oudere project-DB's
   # hoeven deze tabel niet te hebben; geef dan een leeg register terug in plaats
   # van de hele viewer/request te laten crashen.
   has_regrows=c.execute("select 1 from sqlite_master where type='table' and name='inventory_register_rows'").fetchone()
   regcount=c.execute("select count(*) from inventory_register_rows").fetchone()[0] if has_regrows else 0
   # v29.419: het algemene invnr-*.xlsx register is de bron. Bij oudere project-DB's
   # kan de afgeleide SQLite-tabel ontbreken. Bouw hem pas op wanneer de gebruiker
   # Inventarisregisters opent; zo blijft gewoon project openen snel en ongewijzigd.
   if not has_regrows or regcount==0:
    # Sluit deze request-verbinding VOOR het wachten op de lock. Zo houdt een
    # tweede browserrequest geen SQLite-transactie vast terwijl de eerste schrijft.
    c.close()
    try:
     regcount=ensure_inventory_register_rows()
    except Exception as e:
     _ilog('REGISTER',f'ERROR bij geserialiseerde opbouw: {type(e).__name__}: {e}')
     return self.out(json.dumps({'registers':[],'rows':[],'count':0,'available':False,'error':str(e)},ensure_ascii=False).encode(),'application/json')
    if not regcount:
     _ilog('REGISTER','geen registerregels beschikbaar')
     return self.out(json.dumps({'registers':[],'rows':[],'count':0,'available':False},ensure_ascii=False).encode(),'application/json')
    c=con()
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
   c.close();return self.out(json.dumps({'registers':regs,'rows':rows,'count':len(rows),'available':True},ensure_ascii=False).encode(),'application/json')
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
     mode,_=_image_source_settings()
     if mode=='local':
      p=JPG/Path(name).name
      if not p.exists():errors.append(name+' ontbreekt');continue
      st=p.stat();key=re.sub(r'[^A-Za-z0-9_.-]+','_',p.stem)+f'_{st.st_size}_{int(st.st_mtime)}_800.jpg'
     else:
      key=re.sub(r'[^A-Za-z0-9_.-]+','_',Path(name).stem)+'_IIIF_800.jpg'
     tp=THUMB_DIR/key
     if tp.exists():existing+=1
     else:
      data=thumb_bytes(name,800)
      if data:made+=1
      else:errors.append(name+' niet beschikbaar')
    except Exception as e:errors.append(f'{name}: {e}')
   return self.out(json.dumps({'total':len(names),'made':made,'existing':existing,'errors':errors[:10]},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/image-actual':
   name=q.get('name',[''])[0];w=q.get('w',['800'])[0]
   try:
    w=max(400,min(2200,int(w or 800)));info=_image_info(name,w);info['actual_source']=_cached_image_actual_source(name,w)
    return self.out(json.dumps(info,ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',500)
  if u.path=='/api/image-info':
   name=q.get('name',[''])[0];w=q.get('w',['2200'])[0]
   try:
    w=max(400,min(3000,int(w or 2200)))
    return self.out(json.dumps(_image_info(name,w),ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',500)
  if u.path=='/api/thumb-warm':
   name=q.get('name',[''])[0]
   try:
    data=thumb_bytes(name,650)
    return self.out(json.dumps({'ok':bool(data),'jpg':name}).encode(),'application/json')
   except Exception as e:
    return self.out(json.dumps({'ok':False,'jpg':name,'error':str(e)},ensure_ascii=False).encode(),'application/json',500)
  if u.path=='/scaninfo':
   q=parse_qs(u.query);name=q.get('name',[''])[0];row=_central_scan_row(name) or {}
   return self.out(json.dumps({'asset_id':row.get('asset_id'),'bestandsnaam':row.get('bestandsnaam'),'iiif_info':row.get('iiif_info')},ensure_ascii=False).encode('utf-8'),'application/json')
  if u.path=='/thumb':
   name=q.get('name',[''])[0];maxw=q.get('w',['800'])[0]
   try:data=thumb_bytes(name,maxw)
   except Exception as e:return self.out(('thumbnail fout: '+str(e)).encode(),'text/plain',500)
   return self.out(data,'image/jpeg',cache=True) if data is not None else self.out(b'not found','text/plain',404)
  if u.path=='/image':
   name=q.get('name',[''])[0]
   data=source_image_bytes(name,2200)
   return self.out(data,'image/jpeg',cache=True) if data is not None else self.out(b'not found','text/plain',404)
  self.out(b'not found','text/plain',404)
 def do_POST(self):
  exclusive=urlparse(self.path).path=='/api/inventory-delete'
  _project_request_enter(exclusive,drain=exclusive)
  try:return self._do_POST_impl()
  finally:_project_request_exit(exclusive)
 def _do_POST_impl(self):
  u=urlparse(self.path);n=int(self.headers.get('Content-Length','0'));d=json.loads(self.rfile.read(n) or b'{}')
  if u.path=='/api/journey/translate':
   try:
    from journeys.translate import translate as _vj_tr
    fb=deepseek_selected_model(); models=['deepseek-flash']+([fb] if fb and fb!='deepseek-flash' else [])
    got,left=_vj_tr(list(d.get('texts') or []),deepseek_key(),models,_deepseek_content)
    return self.out(json.dumps({'translations':got,'untranslated':len(left),'ai':bool(deepseek_key())},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'translations':{},'error':str(e)},ensure_ascii=False).encode(),'application/json',200)
  if u.path=='/api/er/decision':
   try:
    er=_load_er_module()
    pid=int(d.get('pair_id') or 0)
    dec=str(d.get('decision') or '').strip()
    note=str(d.get('note') or '')
    with _ER_LOCK:res=er.set_er_decision(pid,dec,note,ROOT)
    return self.out(json.dumps(res,ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/er/ai-review/start':
   try:return self.out(json.dumps(er_ai_review_start(d),ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'ok':False,'error':str(e)},ensure_ascii=False).encode(),'application/json',500)
  if u.path=='/api/er/ai-review/stop':
   ai=_load_ai_review(); ai.JOB.stop=True
   return self.out(b'{"ok":true}','application/json')
  if u.path=='/api/er/ai-review/undo':
   try:
    ai=_load_ai_review()
    if ai.JOB.running:return self.out(json.dumps({'ok':False,'error':'Wacht tot de AI-controle klaar is.'}).encode(),'application/json',409)
    with _ER_LOCK:
     c=ai._conn(); n=ai.undo(c); c.close()
    return self.out(json.dumps({'ok':True,'removed':n}).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'ok':False,'error':str(e)},ensure_ascii=False).encode(),'application/json',500)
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
  if u.path=='/api/inventory-delete':
   inv=str(d.get('inventory_id') or '').strip()
   if not inv or str(d.get('confirm') or '').strip()!=inv:
    return self.out(json.dumps({'error':'Bevestig het exacte inventarisnummer.'}).encode(),'application/json',400)
   try:
    return self.out(json.dumps(delete_project_inventory(inv),ensure_ascii=False).encode(),'application/json')
   except ValueError as e:
    return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
   except RuntimeError as e:
    return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',409)
   except sqlite3.Error as e:
    return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',500)
  if u.path=='/api/patch-naamkoppeling':
   if not SESSION_PROJECT_OPEN:
    return self.out(json.dumps({'error':'Open eerst een project.'}).encode(),'application/json',400)
   target=Path(_context_db()).resolve()
   if not target.is_file():
    return self.out(json.dumps({'error':'Projectdatabase ontbreekt.'}).encode(),'application/json',400)
   if not naamkoppeling_patch.PATCH_LOCK.acquire(blocking=False):
    return self.out(json.dumps({'error':'De naamkoppelingspatch loopt al.'}).encode(),'application/json',409)
   try:
    naamkoppeling_patch.begin_progress(target)
    c=viewer_con(target)
    try:
     result=naamkoppeling_patch.run_patch(c,progress=lambda step,**counts:naamkoppeling_patch.update_progress(target,step,**counts))
    finally:c.close()
    naamkoppeling_patch.finish_progress(target,result=result)
    return self.out(json.dumps(result,ensure_ascii=False).encode(),'application/json')
   except Exception as e:
    naamkoppeling_patch.finish_progress(target,error=str(e))
    return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',500)
   finally:naamkoppeling_patch.PATCH_LOCK.release()
  if u.path=='/api/analysis-archive-execute':
   try:
    if str(d.get('confirm') or '')!='ARCHIVEER':raise ValueError('Bevestiging ontbreekt')
    return self.out(json.dumps(analysis_archive_execute(),ensure_ascii=False,default=str).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/multiple-deeds-review':
   try:
    inv=str(d.get('inventory_id') or '').strip();no=deed_no_value(d.get('deed_no') or 0);status=str(d.get('status') or '').strip().lower()
    if not inv or no in (None,''):raise ValueError('Akte ontbreekt')
    if status not in ('te_controleren','afgewerkt','niet_relevant'):raise ValueError('Ongeldige status')
    token=d.get('split_token')
    if token is not None and not SESSION_PROJECT_OPEN:raise ValueError('Open eerst een project.')
    with closing(con()) as c,c:
     c.execute('BEGIN IMMEDIATE')
     row=c.execute('select deed_uid,content_hash,source_text from deeds where inventory_id=? and deed_no=?',(inv,no)).fetchone()
     if not row:raise ValueError('Akte niet gevonden.')
     if token is not None and token!=source_token(row['source_text'] or ''):
      raise ValueError('De akte is intussen gewijzigd. Vernieuw de lijst.')
     review_hash=(row['content_hash'] or _content_hash_text(row['source_text'])) if status=='niet_relevant' else None
     c.execute("""insert into deed_multiple_acts_review(inventory_id,deed_no,deed_uid,status,reviewed_at,split_source_hash)
       values(?,?,?,?,CURRENT_TIMESTAMP,?) on conflict(inventory_id,deed_no) do update set
       deed_uid=excluded.deed_uid,status=excluded.status,reviewed_at=CURRENT_TIMESTAMP,split_source_hash=excluded.split_source_hash""",
       (inv,no,row['deed_uid'],status,review_hash))
     saved=c.execute('select reviewed_at from deed_multiple_acts_review where inventory_id=? and deed_no=?',(inv,no)).fetchone()
    return self.out(json.dumps({'ok':True,'status':status,'reviewed_at':saved[0]},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/report-settings':
   try:
    kind=str(d.get('report') or '').strip();settings=d.get('settings') or {}
    base=_report_kind(kind)
    if base not in REPORT_DEFS:raise ValueError('Onbekend rapport')
    if not isinstance(settings,dict):raise ValueError('Ongeldige rapportinstellingen')
    if base in naamkoppeling_patch.REPORT_NAME_COLUMNS:settings['naamkolommen_v29_700_bekend']=True
    if base in ('naamkoppeling','akten'):settings['multiple_scheepsvelden_bekend']=True
    if base=='naamkoppeling':
     settings['naamkoppeling_aktekolommen_bekend']=True
     settings['naamkoppeling_aktekolommen_v2']=True
    c=con();vr=c.execute('select 1 from report_variants where variant_id=?',(kind,)).fetchone()
    if vr:
     c.execute('update report_variants set settings_json=?,updated_at=CURRENT_TIMESTAMP where variant_id=?',(json.dumps(settings,ensure_ascii=False),kind));c.commit();c.close();return self.out(b'{"ok":true}','application/json')
    c.execute("insert into report_settings(report_id,settings_json,updated_at) values(?,?,CURRENT_TIMESTAMP) on conflict(report_id) do update set settings_json=excluded.settings_json,updated_at=CURRENT_TIMESTAMP",(kind,json.dumps(settings,ensure_ascii=False)));c.commit();c.close();
    return self.out(json.dumps({'ok':True},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/report-save-as':
   try:
    base=_report_kind(str(d.get('report') or 'akten'));title=str(d.get('title') or '').strip();settings=d.get('settings') or {}
    if base not in REPORT_DEFS or not title:raise ValueError('Titel ontbreekt')
    if not isinstance(settings,dict):raise ValueError('Ongeldige rapportinstellingen')
    if base in naamkoppeling_patch.REPORT_NAME_COLUMNS:settings['naamkolommen_v29_700_bekend']=True
    if base in ('naamkoppeling','akten'):settings['multiple_scheepsvelden_bekend']=True
    if base=='naamkoppeling':
     settings['naamkoppeling_aktekolommen_bekend']=True
     settings['naamkoppeling_aktekolommen_v2']=True
    vid='custom_'+datetime.now().strftime('%Y%m%d%H%M%S%f');c=con();c.execute('insert into report_variants(variant_id,title,base_report,settings_json) values(?,?,?,?)',(vid,title,base,json.dumps(settings,ensure_ascii=False)));c.commit();c.close();return self.out(json.dumps({'ok':True,'id':vid,'title':title,'base':base},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/report-rename':
   try:
    vid=str(d.get('report') or '');title=str(d.get('title') or '').strip();
    if not title:raise ValueError('Titel ontbreekt')
    c=con();cur=c.execute('update report_variants set title=?,updated_at=CURRENT_TIMESTAMP where variant_id=?',(title,vid));c.commit();c.close();
    if not cur.rowcount:raise ValueError('Alleen gekopieerde rapporten kunnen worden hernoemd')
    return self.out(b'{"ok":true}','application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/report-variant-delete':
   try:
    vid=str(d.get('report') or '');c=con();cur=c.execute('delete from report_variants where variant_id=?',(vid,));c.commit();c.close();
    if not cur.rowcount:raise ValueError('Alleen gekopieerde rapporten kunnen worden verwijderd')
    return self.out(b'{"ok":true}','application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/report-settings-delete':
   try:
    kind=str(d.get('report') or '').strip();c=con();c.execute('delete from report_settings where report_id=?',(kind,));c.commit();c.close();return self.out(b'{"ok":true}','application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/closing-text-knowledge':
   try:
    pat=str(d.get('pattern') or '').strip();note=str(d.get('note') or '').strip()
    if not pat:raise ValueError('Afsluittekst ontbreekt')
    kc=closing_knowledge_con();kc.execute("insert into closing_text_knowledge(pattern,active,note) values(?,1,?) on conflict(pattern) do update set active=1,note=excluded.note",(pat,note));kc.commit();kc.close()
    return self.out(b'{"ok":true}','application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/closing-text-knowledge-delete':
   try:
    rid=int(d.get('id'));kc=closing_knowledge_con();kc.execute("delete from closing_text_knowledge where id=?",(rid,));kc.commit();kc.close();return self.out(b'{"ok":true}','application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/date-knowledge-delete':
   try:
    rid=int(d.get('id'));kc=knowledge_con();rule=kc.execute("select component,pattern from date_knowledge where id=?",(rid,)).fetchone();kc.execute("delete from date_knowledge where id=?",(rid,));kc.commit();kc.close()
    cleaned=cleanup_stale_knowledge_months() if rule and str(rule['component'])=='month' else 0
    return self.out(json.dumps({'ok':True,'cleaned':cleaned},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/date-knowledge':
   try:
    comp=d.get('component');pat=d.get('pattern');val=d.get('value');scope=d.get('scope','global')
    # v29.650: gebruik na opslaan uitsluitend de werkelijk opgeslagen/canonieke regel.
    saved=add_knowledge(comp,pat,val,scope,d.get('note',''));res=reapply_knowledge_rule(comp,saved['pattern'],saved['value'],saved['scope'])
    # Diagnoseer de akte waaruit de gebruiker leerde opnieuw rechtstreeks uit SQLite.
    verify=None; vinv=str(d.get('inventory_id') or '').strip(); vno=deed_no_value(d.get('deed_no') or 0)
    if vinv and vno:
     vc=viewer_con()
     scol={'year':'source_year','month':'source_month','day':'source_day'}[comp]
     tcol={'year':'text_year','month':'text_month','day':'text_day'}[comp]
     rcol={'year':'source_year_raw','month':'source_month_raw','day':'source_day_raw'}[comp]
     vr=vc.execute(f"select {scol} source_value,{tcol} text_value,{rcol} source_raw from deeds where inventory_id=? and deed_no=?",(vinv,vno)).fetchone();vc.close()
     if vr:
      still_unknown=(vr['source_value'] is None and vr['text_value'] is None and not str(vr['source_raw'] or '').strip())
      verify={'inventory_id':vinv,'deed_no':vno,'source_value':vr['source_value'],'text_value':vr['text_value'],'source_raw':vr['source_raw'],'still_unknown':still_unknown}
    return self.out(json.dumps({'ok':True,'saved_rule':saved,'verify':verify,**res},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/date-knowledge-selected-deed':
   try:
    comp=d.get('component');pat=d.get('pattern');val=d.get('value');scope=d.get('scope','global')
    # Eerst centraal leren: deze kennisbank staat buiten het project en is dus ook voor nieuwe projecten beschikbaar.
    saved=add_knowledge(comp,pat,val,scope,d.get('note',''))
    pat=saved['pattern'];val=saved['value'];scope=saved['scope']
    selected=correct_selected_deed_date(comp,pat,val,d.get('inventory_id'),d.get('deed_no'),scope)
    worklist=reapply_knowledge_rule(comp,pat,val,scope)
    return self.out(json.dumps({'ok':True,'selected':selected,'worklist':worklist},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/date-knowledge-rollback':
   try:
    res=rollback_knowledge_batch(int(d.get('batch_id') or 0));return self.out(json.dumps({'ok':True,**res},ensure_ascii=False).encode(),'application/json')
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
  if u.path=='/api/splitproef-batch-start':
   try:
    result=_start_split_batch(str(d.get('inventory_id') or '').strip())
    return self.out(json.dumps(result,ensure_ascii=False).encode(),'application/json')
   except Exception as error:return self.out(json.dumps({'error':str(error)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/splitproef-batch-stop':
   key=d.get('job')
   if not isinstance(key,str) or not _split_batch_status(_context_db().resolve(),key):
    return self.out(b'{"error":"Batch niet gevonden."}','application/json',404)
   job_update(key,stop=True)
   return self.out(b'{"ok":true}','application/json')
  if u.path=='/api/splitproef-ai':
   try:
    if not SESSION_PROJECT_OPEN:raise ValueError('Open eerst een project.')
    inv=str(d.get('inventory_id') or '').strip();no=deed_no_value(d.get('deed_no'))
    if not inv or not no:raise ValueError('Inventarisnummer of aktenummer ontbreekt.')
    target=_context_db().resolve()
    _TASK_CONTEXT.db=target
    try:
     result=_suggest_summary_split(inv,no,d.get('token'))
    finally:
     del _TASK_CONTEXT.db
    if not SESSION_PROJECT_OPEN or _context_db().resolve()!=target:
     raise ValueError('Het project is intussen gesloten of gewijzigd.')
    return self.out(json.dumps(result,ensure_ascii=False).encode(),'application/json')
   except Exception as error:return self.out(json.dumps({'error':str(error)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/split-scans-repair':
   try:
    if not SESSION_PROJECT_OPEN:raise ValueError('Open eerst een project.')
    inv=str(d.get('inventory_id') or '').strip();base=deed_no_value(d.get('deed_no'))
    if not inv or not isinstance(base,int) or base<=0:
     raise ValueError('Geef het inventarisnummer en het hele aktenummer op, bijvoorbeeld 16.')
    if project_background_busy():raise ValueError('Wacht tot de lopende achtergrondverwerking klaar is.')
    with closing(con()) as c,c:
     c.execute('BEGIN IMMEDIATE')
     exclude=None
     if d.get('pagina_loskoppelen') is not None:
      part=deed_no_value(d.get('akte_deel'))
      pid=d['pagina_loskoppelen']
      if not part or type(pid) is not int or pid<1:raise ValueError('Selecteer de laatste scan opnieuw.')
      exclude=part,pid
     result=_repair_split_scans(c,inv,base,exclude=exclude)
    return self.out(json.dumps({'akten':result},ensure_ascii=False).encode(),'application/json')
   except Exception as error:return self.out(json.dumps({'error':str(error)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/deed-split':
   try:
    trial_token=d.get('splitproef_token')
    inv=str(d.get('inventory_id') or '').strip();base=deed_no_value(d.get('deed_no'))
    cuts=sorted(set(int(x) for x in (d.get('cuts') or []) if str(x).isdigit()))
    result,targets=_save_deed_split(inv,base,cuts,trial_token)
    if trial_token is not None:
     result['job']=_start_summary_split_reanalysis(inv,targets,_context_db().resolve())
     result['reanalyse']='splitproef'
    else:
     _start_split_reanalysis(inv,result['deeds'])
     result.update(job=None,reanalyse='steekwoorden_en_deepseek_indien_maritiem')
    return self.out(json.dumps(result,ensure_ascii=False).encode(),'application/json')
   except Exception as error:return self.out(json.dumps({'error':str(error)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/keyword-analysis-run':
   try:
    scope=str(d.get('scope') or 'stale');inv=str(d.get('inventory_id') or '').strip();selected=d.get('selected') or []
    if scope=='selected' and not selected:return self.out(json.dumps({'error':'Geen akten geselecteerd'},ensure_ascii=False).encode(),'application/json',400)
    if scope=='stale' and bool(d.get('preview')):
     pc=viewer_con();pv=keyword_pattern_version();prows,pcounts=_keyword_stale_selection(pc,pv,log_rows=False);pc.close()
     return self.out(json.dumps({'ok':True,'preview':True,'selected':len(prows),**pcounts},ensure_ascii=False).encode(),'application/json')
    with KEYWORD_JOB_LOCK:
     if KEYWORD_JOB.get('running'):return self.out(json.dumps({'ok':True,'already_running':True},ensure_ascii=False).encode(),'application/json')
     KEYWORD_JOB.update(running=True,status='wachten',total=0,done=0,inventories_total=0,inventories_done=0,workers=3,active={},errors=[],n_to_y=0,y_to_n=0,ai_candidates=0)
    threading.Thread(target=keyword_analysis_job,args=(scope,inv,selected),daemon=True).start()
    return self.out(json.dumps({'ok':True,'started':True},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/keyword-pattern-add':
   try:
    cat=str(d.get('category') or '').strip();kw=str(d.get('keyword') or '').strip();whole=bool(d.get('whole_word'));nots=str(d.get('exclude') or '').strip()
    if cat not in KEYWORD_PATTERN_FILES:raise ValueError('Ongeldige patrooncategorie')
    if not kw:raise ValueError('Geen woord of tekstdeel opgegeven')
    fp=_keyword_pattern_path(KEYWORD_PATTERN_FILES[cat]);PATTERN_DIR.mkdir(parents=True,exist_ok=True)
    existing=fp.read_text(encoding='utf-8-sig') if fp.exists() else ''
    line=kw+('#H' if whole else '')+(('#'+nots) if nots else '')
    normalized=[x.strip().lower() for x in existing.splitlines() if x.strip() and not x.lstrip().startswith('#')]
    if line.lower() not in normalized:
     with fp.open('a',encoding='utf-8') as f:
      if existing and not existing.endswith('\n'):f.write('\n')
      f.write(line+'\n')
    return self.out(json.dumps({'ok':True,'line':line,'file':fp.name,'version':keyword_pattern_version()},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
  if u.path=='/api/begin-pattern-save':
   try:
    content=str(d.get('content') or '')
    PATTERN_DIR.mkdir(parents=True,exist_ok=True)
    fp=PATTERN_DIR/'beginpatronen.txt'
    # Maak vóór iedere wijziging een eenvoudige lokale backup.
    if fp.exists():
     bak=PATTERN_DIR/'beginpatronen.backup.txt'
     bak.write_text(fp.read_text(encoding='utf-8-sig'),encoding='utf-8')
    fp.write_text(content,encoding='utf-8')
    modified=datetime.fromtimestamp(fp.stat().st_mtime).strftime('%Y-%m-%d %H:%M:%S')
    return self.out(json.dumps({'ok':True,'file':fp.name,'modified_at':modified,'message':'Beginpatronen opgeslagen. Pagina-analyse gebruikt de nieuwe patronen bij de volgende heranalyse.'},ensure_ascii=False).encode(),'application/json')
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
   base=str(d.get('base_url') or 'http://127.0.0.1:1234/v1').strip().rstrip('/');model=str(d.get('model') or '').strip();chunk_size=max(250,min(12000,int(d.get('chunk_size') or 1500)));full_rewrite=bool(d.get('full_rewrite',False))
   c=con();c.execute("insert into project_meta(key,value) values('lmstudio_base_url',?) on conflict(key) do update set value=excluded.value",(base,));c.execute("insert into project_meta(key,value) values('lmstudio_model',?) on conflict(key) do update set value=excluded.value",(model,));c.execute("insert into project_meta(key,value) values('lmstudio_chunk_size',?) on conflict(key) do update set value=excluded.value",(str(chunk_size),));c.execute("insert into project_meta(key,value) values('lmstudio_full_rewrite',?) on conflict(key) do update set value=excluded.value",('1' if full_rewrite else '0',));c.commit();c.close();return self.out(json.dumps({'ok':True,'chunk_size':chunk_size,'full_rewrite':full_rewrite}).encode(),'application/json')
  if u.path=='/api/lmstudio-test':
   return self.out(json.dumps(lmstudio_connection_test(),ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/lm-analysis-preview':
   scope=str(d.get('scope') or 'all');inv=str(d.get('inventory_id') or '');items=d.get('items') or [];skip=bool(d.get('skip_existing',True));overwrite_local=bool(d.get('overwrite_local',False))
   with closing(con()) as c:rows=_lm_analysis_rows(c,scope,inv,items)
   protected=sum(skip and _lm_skip_analysis(r['status'],r['provider'],overwrite_local) for r in rows)
   return self.out(json.dumps({'ok':True,'found':len(rows),'existing_ok':protected,'to_process':len(rows)-protected},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/lm-analysis-job-stop':
   with LM_ANALYSIS_LOCK:LM_ANALYSIS_JOB['stop_requested']=True;LM_ANALYSIS_JOB['message']='Stop aangevraagd'
   return self.out(json.dumps({'ok':True}).encode(),'application/json')
  if u.path=='/api/lm-analysis-job-start':
   scope=str(d.get('scope') or 'all');inv=str(d.get('inventory_id') or '');items=d.get('items') or [];skip=bool(d.get('skip_existing',True));overwrite_local=bool(d.get('overwrite_local',False));workers=max(1,min(24,int(d.get('workers') or 1)))
   try:jobs=lm_analysis_candidates(scope,inv,items,skip,overwrite_local)
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
   with LM_ANALYSIS_LOCK:
    if LM_ANALYSIS_JOB['running']:return self.out(json.dumps({'error':'Lokale analyse draait al.'},ensure_ascii=False).encode(),'application/json',409)
    LM_ANALYSIS_JOB.update(running=bool(jobs),stop_requested=False,done=0,total=len(jobs),errors=0,lm_errors=0,db_errors=0,db_retries=0,saved=0,repaired=0,retried=0,current='',message=(f'{len(jobs)} akten geselecteerd' if jobs else 'Geen passende akten gevonden'),workers=workers,last_errors=[],scope=scope,active=[],chunk_size=lmstudio_chunk_size(),full_rewrite=lmstudio_full_rewrite(),model=lmstudio_model(),started_monotonic=(time.monotonic() if jobs else 0.0),completion_times=[],timing_count=0,timing_prepare_sec=0.0,timing_lm_sec=0.0,timing_db_queue_sec=0.0,timing_db_write_sec=0.0,lm_requests=0,lm_request_sec=0.0,lm_full_deeds=0,lm_fallback_deeds=0,lm_fallback_requests=0,lm_main_requests=0,lm_json_repair_requests=0,lm_extra_requests=0,timing_worker_wait_sec=0.0,lm_prompt_sec=0.0,lm_payload_sec=0.0,lm_postprocess_sec=0.0,lm_settings_sec=0.0,lm_request_build_sec=0.0,lm_response_decode_sec=0.0,timing_active_snapshot_sec=0.0)
   job_db=str(DB)
   with LM_ANALYSIS_LOCK: LM_ANALYSIS_JOB['database']=job_db;LM_ANALYSIS_JOB['project_no']=NOTARY_NO
   if jobs:threading.Thread(target=lm_analysis_job_run,args=(jobs,workers,skip,job_db,overwrite_local),daemon=True).start()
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
    jobs,st=_ai_analysis_candidate_scan(scope,inv,no,mar,items,skip_existing)
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
   return self.out(json.dumps({'ok':True,'found':st['found'],'existing_ok':st['current'],'new':st['new'],'stale':st['stale'],'to_process':st['to_process'],'skip_existing':skip_existing},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/ai-analysis-job-start':
   if not deepseek_key():return self.out(json.dumps({'error':'Geen AI API-sleutel beschikbaar.'},ensure_ascii=False).encode(),'application/json',400)
   scope=str(d.get('scope') or 'all');inv=str(d.get('inventory_id') or '');no=d.get('deed_no');items=d.get('items') or [];mar=bool(d.get('maritime_only',True));skip_existing=bool(d.get('skip_existing',True));workers=max(1,min(100,int(d.get('workers') or 25)))
   if scope not in ('all','inventory','selected'):return self.out(json.dumps({'error':'Ongeldig bereik'},ensure_ascii=False).encode(),'application/json',400)
   if scope=='selected':mar=False
   with AI_ANALYSIS_LOCK:
    if AI_ANALYSIS_JOB['running']:return self.out(json.dumps({'error':'AI-analyse draait al.'},ensure_ascii=False).encode(),'application/json',409)
    AI_ANALYSIS_JOB.update(running=True,stop_requested=False,done=0,main_done=0,wrak_done=0,total=0,errors=0,current='',message='Voorselectie starten…',workers=workers,last_errors=[],scope=scope,maritime_only=mar,skip_existing=skip_existing,active=[],timeout_seconds=180,phase='scanning',scan_done=0,scan_total=0,selected=0,started_monotonic=time.monotonic(),completion_times=[],main_timing_count=0,main_timing_sec=0.0,wrak_timing_count=0,wrak_timing_sec=0.0,main_db_timing_count=0,main_db_timing_sec=0.0,wrak_db_timing_count=0,wrak_db_timing_sec=0.0,total_timing_count=0,total_timing_sec=0.0,main_http_count=0,main_http_sec=0.0,wrak_http_count=0,wrak_http_sec=0.0,main_db_connect_sec=0.0,main_db_work_sec=0.0,main_db_commit_sec=0.0,wrak_db_connect_sec=0.0,wrak_db_work_sec=0.0,wrak_db_commit_sec=0.0,phase_stats={},db_queue=0,db_retries=0,db_errors=0,db_batches=0,db_batch_items=0,db_parts={},sqlite_diag={})
   threading.Thread(target=ai_analysis_stream_job,args=(scope,inv,no,mar,items,skip_existing,workers),daemon=True).start()
   return self.out(json.dumps({'ok':True,'total':0,'workers':workers,'scanning':True},ensure_ascii=False).encode(),'application/json')
  if u.path=='/api/translation-boundaries-run':
   try:
    inv=str(d.get('inventory_id') or '').strip();res=run_translation_boundary_detection(inv);return self.out(json.dumps({'ok':True,**res},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':'Vertaalgrenzen mislukt: '+str(e)},ensure_ascii=False).encode(),'application/json',500)
  if u.path=='/api/translation-quality-check':
   inv=str(d.get('inventory_id') or '').strip();repair=bool(d.get('repair',False));workers=max(1,min(8,int(d.get('workers') or 4)))
   try:checked,bad=translation_quality_scan(inv)
   except Exception as e:return self.out(json.dumps({'error':'Vertaalcontrole mislukt: '+str(e)},ensure_ascii=False).encode(),'application/json',500)
   if repair and bad:
    if not deepseek_key():return self.out(json.dumps({'error':'Geen DeepSeek API-sleutel beschikbaar.','checked':checked,'failed':len(bad)},ensure_ascii=False).encode(),'application/json',400)
    with TRANSLATION_QUALITY_LOCK:
     if TRANSLATION_QUALITY_JOB['running']:return self.out(json.dumps({'error':'Herstel van vertalingen draait al.'},ensure_ascii=False).encode(),'application/json',409)
    threading.Thread(target=translation_quality_repair_job,args=(bad,workers),daemon=True).start()
   return self.out(json.dumps({'ok':True,'checked':checked,'failed':len(bad),'items':bad[:250],'repair_started':bool(repair and bad)},ensure_ascii=False).encode(),'application/json')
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
   # De DeepSeek-sleutel is vanaf v29.419 globaal: APP_DIR/apikeydeepseek.txt.
   # Geen projectspecifieke sleutel/pad meer opslaan.
   p=str(DEEPSEEK_GLOBAL_KEY_FILE)
   if not DEEPSEEK_GLOBAL_KEY_FILE.is_file():
    return self.out(json.dumps({'error':'Globaal API-keybestand ontbreekt: '+p},ensure_ascii=False).encode(),'application/json',400)
   if not _read_deepseek_key_file(DEEPSEEK_GLOBAL_KEY_FILE):
    return self.out(json.dumps({'error':'Globaal API-keybestand is leeg of ongeldig: '+p},ensure_ascii=False).encode(),'application/json',400)
   return self.out(json.dumps({'ok':True,'key_file':p,'configured':True,'global_file':True},ensure_ascii=False).encode(),'application/json')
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
  if u.path=='/api/language-inventory-job-start':
   try:
    inv=str(d.get('inventory_id') or '').strip();skip=bool(d.get('skip_existing',True))
    if not inv:raise ValueError('inventarisnummer ontbreekt')
    key=LANG_INV_JOB_PREFIX+inv
    with JOB_LOCK:
     cur=JOBS.get(key,{})
     if cur.get('status') in ('bezig','wachten'):
      return self.out(json.dumps({'ok':True,'already_running':True},ensure_ascii=False).encode(),'application/json')
    job_update(key,status='wachten',phase='voorbereiden',inventory=inv,current=0,total=0,percent=0,message=f'Taalanalyse inventaris {inv} wordt gestart')
    threading.Thread(target=language_inventory_job,args=(inv,skip),daemon=True).start()
    return self.out(json.dumps({'ok':True,'started':True,'inventory_id':inv},ensure_ascii=False).encode(),'application/json')
   except Exception as e:return self.out(json.dumps({'error':str(e)},ensure_ascii=False).encode(),'application/json',400)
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
 print(f'Akteherkenning v{APP_VERSION}: {url}')
 print(f'Sessie-ID: {SESSION_ID} · poort {port} · PID {os.getpid()}')
 print('LET OP: een tweede sessie moet een ANDERE poort tonen (bijv. 9283).')
 print('Vrije lokale poort automatisch gekozen; meerdere projectsessies kunnen naast elkaar draaien.')
 print('Bronbestanden worden niet gewijzigd. Stoppen: Ctrl+C')
 threading.Thread(target=lambda:(time.sleep(.6),webbrowser.open(url+'/?v='+APP_VERSION+'&session='+SESSION_ID)),daemon=True).start()
 server.serve_forever()
