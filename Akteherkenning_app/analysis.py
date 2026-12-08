import re, unicodedata, statistics
BEGIN_PATTERNS=[(r'\bop huijden\b','op huijden'),(r'\bop heden\b','op heden'),(r'\bcompareerd(?:e|en)?\b','compareerde(n)'),(r'\bcompareerden\b','compareerden'),(r'\bvoor mij\b.{0,45}\bnot','voor mij ... notaris')]
END_PATTERNS=[(r'\baldus (?:gedaen|gedaan)\b','aldus gedaan'),(r'\bactum\b','actum'),(r'\bquod attestor\b','quod attestor'),(r'\bter presentie\b','ter presentie'),(r'\bgetuijg','getuigen')]
def normtxt(t):
 t=unicodedata.normalize('NFKD',(t or '').lower()); t=''.join(ch for ch in t if not unicodedata.combining(ch)); return re.sub(r'\s+',' ',re.sub(r'[^a-z0-9]+',' ',t)).strip()
def hits(text,pats):
 t=normtxt(text); return [label for pat,label in pats if re.search(pat,t)]
def classify(lines,order):
 widths=[max(0,x['x2']-x['x1']) for x in lines if x['x2']>x['x1']]; med=statistics.median(widths) if widths else 0; by={}
 for x in lines: by.setdefault(x['region_id'],[]).append(x)
 stats={}
 for rid,rs in by.items():
  p=[100*(x['x2']-x['x1'])/med for x in rs if med]; txt=' '.join(x['text'] for x in rs)
  stats[rid]={'count':len(rs),'long':sum(q>=70 for q in p)/len(p) if p else 0,'begin':hits(txt,BEGIN_PATTERNS),'end':hits(txt,END_PATTERNS),'x1':min(x['x1'] for x in rs),'x2':max(x['x2'] for x in rs)}
 px1=min((x['x1'] for x in lines),default=0); px2=max((x['x2'] for x in lines),default=1); span=max(1,px2-px1); kinds={}; sig=False; ordered=sorted(by,key=lambda r:order.get(r,999999))
 for pos,rid in enumerate(ordered,1):
  s=stats[rid]; margin=pos<=3 and s['count']<=2 and not s['begin'] and (s['x2']<px1+.28*span or s['x1']>px1+.72*span)
  if margin:k='margin'
  elif s['begin']:k='begin';sig=False
  elif sig:
   if s['count']<=12 and s['long']<.70:k='signature'
   elif s['long']>=.50:k='text';sig=False
   else:k='signature'
  else:
   prev=next((kinds[r] for r in reversed(ordered[:pos-1]) if kinds.get(r)!='margin'),None)
   if prev in ('text','begin') and s['count']<=12 and (s['long']<.50 or s['end']):k='signature';sig=True
   elif s['long']>=.50:k='text'
   else:k='other'
  kinds[rid]=k
 return kinds,stats


# --- TextLine-niveau: overgang lopende tekst -> afsluiting/handtekeningen ---
# Dit staat bewust los van de TextRegion-classificatie. Een enkele TextRegion
# kan immers eerst gewone aktekst en daarna getuigen/notaris/handtekeningen bevatten.
LINE_CLOSING_STRONG = [
    (r"\bquod attestor\b", "quod attestor"),
    (r"\bnotaris pub", "notaris pub."),
    (r"\bnots?\b", "nots."),
    (r"\bals get\b", "als getuige"),
    (r"\bgetuijg", "getuige(n)"),
]
LINE_CLOSING_LEAD = [
    (r"\bter presenti", "ter presentie"),
    (r"\bter presentie\b", "ter presentie"),
    (r"\baldus (?:gedaen|gedaan)\b", "aldus gedaan"),
    (r"\bactum\b", "actum"),
]

def classify_lines(lines, region_order=None, region_kinds=None):
    """Afsluiting primair op regelgeometrie; woorden zijn alleen bevestiging."""
    region_order=region_order or {}
    region_kinds=region_kinds or {}
    by={}
    for x in lines: by.setdefault(x.get("region_id",""),[]).append(x)
    ordered=sorted(by,key=lambda r:region_order.get(r,999999))
    result={}
    closing_active=False
    closing_bottom=None

    def nt(x): return normtxt(x.get("text",""))

    def confirm_words(t):
        hits=[]
        # Alleen bevestiging; deze woorden starten NOOIT zelfstandig een afsluiting.
        for pat,label in [
            (r"\bter presenti(?:e)?\b","ter presentie"),
            (r"\bquod attestor\b","quod attestor"),
            (r"\bals get(?:uige|uijge|uijgen)?\b","als get."),
            (r"\bnots\b","Nots."),
            (r"\bnotaris pub(?:l)?\b","Notaris Pub."),
            (r"\baldus (?:gedaen|gedaan)\b","aldus gedaan"),
            (r"\bactum\b","actum"),
        ]:
            if re.search(pat,t): hits.append(label)
        return hits

    # Vertical extent of all detected text on this physical page.
    all_y2=[float(x.get("y2",0)) for x in lines if float(x.get("y2",0))>0]
    all_y1=[float(x.get("y1",0)) for x in lines if float(x.get("y1",0))>=0]
    page_text_top=min(all_y1) if all_y1 else 0
    page_text_bottom=max(all_y2) if all_y2 else 0

    for rid in ordered:
        rs=sorted(by[rid],key=lambda x:int(x.get("seq",0)))
        n=len(rs); texts=[nt(x) for x in rs]
        widths=[max(0,float(x.get("x2",0))-float(x.get("x1",0))) for x in rs]
        chars=sum(len(t) for t in texts)

        # Ruis/marge eerst en definitief uitsluiten.
        if region_kinds.get(rid)=="margin" or (n<=2 and chars<=6 and not any(confirm_words(t) for t in texts)):
            for x in rs:
                result[x.get("line_id","")]={"kind":"margin","reason":["paginanummer/kantlijn/ruis"],"region_id":rid}
            continue

        start=None; why=[]

        # PRIMAIRE DETECTOR: regellengte / geometrische omslag.
        # Alleen in onderste 45% van een substantieel tekstblok.
        if n>=10:
            begin=max(3,int(n*.55))
            for j in range(begin,n-1):
                prev=[w for w in widths[max(0,j-12):j] if w>0]
                if len(prev)<5: continue
                ref=statistics.median(prev)
                tail=widths[j:]
                if ref<=0 or len(tail)<2 or len(tail)>14: continue

                ratios=[w/ref for w in tail]
                short=sum(1 for r in ratios if r<.84)
                veryshort=sum(1 for r in ratios if r<.65)
                avg=sum(ratios)/len(ratios)

                # Duidelijke omslag: meerderheid korter, minstens één sterk korte
                # regel en de staart gemiddeld substantieel smaller.
                geometry = (
                    short >= max(2, round(len(tail)*.60))
                    and veryshort >= 1
                    and avg < .82
                )
                if geometry:
                    hits=[]
                    for t in texts[j:]: hits += confirm_words(t)
                    # Kantlijncorrecties en tussengevoegde tekst worden in PAGE vaak als
                    # losse fragmenten binnen hetzelfde TextRegion gezet. Dan springen de
                    # linker beginpunten sterk heen en weer. Dat mag zonder expliciet
                    # slotwoord geen afsluitingszone starten.
                    tail_x1=[float(x.get("x1",0)) for x in rs[j:]]
                    xspread=(max(tail_x1)-min(tail_x1)) if tail_x1 else 0
                    fragmented = xspread > ref*.55
                    if fragmented and not hits:
                        continue
                    start=j
                    why=["regellengte/lay-out"] + (["bevestigd: "+", ".join(dict.fromkeys(hits))] if hits else [])
                    break

        # CONTEXT: klein cluster na het hoofdtekstblok + groot leeg vlak eronder.
        # Dit is typisch voor handtekeningen/slotnotitie. Woorden zijn hier niet
        # nodig om de zone te starten.
        if start is None and n<=4:
            y1=min(float(x.get("y1",0)) for x in rs)
            y2=max(float(x.get("y2",0)) for x in rs)
            # Zoek een substantieel eerder region op dezelfde fysieke pagina.
            earlier=[]
            for erid in ordered:
                if region_order.get(erid,999999) >= region_order.get(rid,999999): break
                ers=by.get(erid,[])
                if len(ers)>=8:
                    ey2=max(float(x.get("y2",0)) for x in ers)
                    if ey2 <= y2: earlier.append((erid,ey2))
            # Gebruik beeldhoogte indien aanwezig in lijngegevens; anders de
            # verticale tekstspreiding als conservatieve benadering.
            heights=[float(x.get("image_height",0) or 0) for x in lines]
            H=max(heights) if heights and max(heights)>0 else max(page_text_bottom*1.35, y2+1)
            blank_below=max(0,H-y2)
            large_blank = blank_below >= H*.22
            near_after_text = bool(earlier) and (y1-max(e[1] for e in earlier)) < H*.18
            if large_blank and near_after_text:
                start=0
                hits=[]
                for t in texts: hits += confirm_words(t)
                why=["klein slotblok vóór groot leeg vlak"] + (["bevestigd: "+", ".join(dict.fromkeys(hits))] if hits else [])

        # Aparte TextRegion met handtekeningen: alleen vertrouwen als de vorm
        # dit ondersteunt of als hij aansluit op een al gevonden afsluitingszone.
        # Een aparte kleine region wordt alleen als voortzetting gezien wanneer hij
        # ook werkelijk ONDER/AANSLUITEND op de gevonden afsluiting ligt. Een region die
        # verticaal naast de hoofdtekst ligt is typisch een kantlijnnotitie/correctie.
        ry1=min(float(x.get("y1",0)) for x in rs) if rs else 0
        region_hits=[]
        for t in texts: region_hits += confirm_words(t)
        heights=[float(x.get("image_height",0) or 0) for x in lines]
        HH=max(heights) if heights and max(heights)>0 else max(page_text_bottom*1.35,1)
        follows_closing = closing_active and closing_bottom is not None and ry1 >= closing_bottom-HH*.035

        if start is None and region_kinds.get(rid)=="signature":
            if n>=2:
                if follows_closing:
                    start=0; why=["voortzetting afsluitingszone"]
                elif n>=3 and region_hits:
                    start=0; why=["aparte korte afsluitingsregion", "bevestigd: "+", ".join(dict.fromkeys(region_hits))]
            elif follows_closing and region_hits:
                start=0; why=["voortzetting afsluitingszone", "bevestigd: "+", ".join(dict.fromkeys(region_hits))]

        # Kleine losse regions na een afsluiting alleen meenemen als ze verticaal aansluiten.
        if start is None and n<=4 and follows_closing:
            start=0; why=["voortzetting afsluitingszone"]

        for i,x in enumerate(rs):
            close=start is not None and i>=start
            result[x.get("line_id","")]={"kind":"signature" if close else "text",
                "reason":why if close and i==start else [],"region_id":rid}

        if start is not None:
            closing_active=True
            closing_bottom=max(float(x.get("y2",0)) for x in rs[start:]) if rs[start:] else closing_bottom
        elif n>=8:
            closing_active=False
            closing_bottom=None

    return result


# --- v16: begin- en datumherkenning -----------------------------------------
MONTHS = {
 'januari':1,'januarij':1,'january':1,'januarius':1,'jan':1,
 'februari':2,'februarij':2,'february':2,'febr':2,'feb':2,
 'maart':3,'mart':3,'maerte':3,'maerte':3,'mrt':3,
 'april':4,'aprill':4,'apr':4,
 'mei':5,'meij':5,'maij':5,'may':5,
 'juni':6,'junij':6,'juny':6,'junii':6,'juny':6,'juny':6,'jun':6,
 'juli':7,'julij':7,'july':7,'julii':7,'jul':7,
 # v29.579: veelvoorkomende HTR/OCR-lezing waarbij de l van Julij als r wordt gelezen.
 # Voorbeeld: '11 Jurij 1636. Compareerde'. Dit moet dag+maand+jaar als bronbewijs opleveren.
 'jurij':7,'jurii':7,'juri':7,'jury':7,
 'augustus':8,'augusti':8,'augustij':8,'augusty':8,'aug':8,
 'september':9,'septemb':9,'sept':9,
 'october':10,'oktober':10,'octob':10,'oct':10,
 'november':11,'novemb':11,'nov':11,
 'december':12,'decemb':12,'dec':12
}
ROMAN = {'i':1,'v':5,'x':10,'l':50,'c':100,'d':500,'m':1000}

def roman_int(x):
 """Romeinse dag 1-31; historische eind-j geldt als i."""
 raw=unicodedata.normalize('NFKD',str(x).lower())
 raw=''.join(ch for ch in raw if not unicodedata.combining(ch))
 token=re.sub(r'[^ivxj]','',raw).replace('j','i')
 if not token:return None
 val={'i':1,'v':5,'x':10};total=0
 for i,ch in enumerate(token):
  v=val[ch];total += -v if i+1<len(token) and v<val[token[i+1]] else v
 return total if 1<=total<=31 else None

ORDINAL_DAYS = {
 'eerste':1,'eersten':1,'eerst':1,
 'tweede':2,'tweeden':2,'tweerde':2,'tweerden':2,
 'derde':3,'derden':3,
 'vierde':4,'vierden':4,'vierden':4,
 'vijfde':5,'vijfden':5,'vijffen':5,'vijffden':5,'vyfden':5,'vyffen':5,
 'zesde':6,'zesden':6,'seste':6,'sesten':6,
 'zevende':7,'zevenden':7,'sevende':7,'sevenden':7,
 'achtste':8,'achtsten':8,
 'negende':9,'negenden':9,
 'tiende':10,'tienden':10,
 'elfde':11,'elfden':11,
 'twaalfde':12,'twaalfden':12,
 'dertiende':13,'dertienden':13,
 'veertiende':14,'veertienden':14,
 'vijftiende':15,'vijftienden':15,
 'zestiende':16,'zestienden':16,
 'zeventiende':17,'zeventienden':17,
 'achttiende':18,'achttienden':18,
 'negentiende':19,'negentienden':19,
 'twintigste':20,'twintigsten':20,'twintighste':20,'twintighsten':20,'twintichste':20,'twintichsten':20,
 'eenentwintigste':21,'eenentwintigsten':21,
 'tweeentwintigste':22,'tweeentwintigsten':22,
 'drieentwintigste':23,'drieentwintigsten':23,
 'vierentwintigste':24,'vierentwintigsten':24,
 'vijfentwintigste':25,'vijfentwintigsten':25,
 'zesentwintigste':26,'zesentwintigsten':26,
 'zevenentwintigste':27,'zevenentwintigsten':27,
 'achtentwintigste':28,'achtentwintigsten':28,
 'negenentwintigste':29,'negenentwintigsten':29,
 'dertigste':30,'dertigsten':30,
 'eenendertigste':31,'eenendertigsten':31
}

def _date_phrase_normalize(clean):
 """Normaliseer historische uitgeschreven datumdelen zonder de brontekst te wijzigen."""
 reps={
  r'\been\s+en\s+twintigste?n?\b':'eenentwintigste',
  r'\btwee\s+en\s+twintigste?n?\b':'tweeentwintigste',
  r'\bdrie\s+en\s+twintigste?n?\b':'drieentwintigste',
  r'\bvier\s+en\s+twintigste?n?\b':'vierentwintigste',
  r'\bvijf\s+en\s+twintigste?n?\b':'vijfentwintigste',
  r'\bzes\s+en\s+twintigste?n?\b':'zesentwintigste',
  r'\bzeven\s+en\s+twintigste?n?\b':'zevenentwintigste',
  r'\bacht\s+en\s+twintigste?n?\b':'achtentwintigste',
  r'\bnegen\s+en\s+twintigste?n?\b':'negenentwintigste',
 }
 for a,b in reps.items(): clean=re.sub(a,b,clean)
 return clean

_TENS={'twintig':20,'twintich':20,'dertig':30,'veertig':40,'vijftig':50,'vijftich':50,'sestig':60,'zestig':60,'seventig':70,'zeventig':70,'tachtig':80,'negentig':90}
_UNITS={'een':1,'twee':2,'drie':3,'vier':4,'vijf':5,'vijff':5,'ses':6,'zes':6,'seven':7,'zeven':7,'acht':8,'negen':9}
def _written_year(clean):
 """Lees o.a. 'sestien hondert negen en vijftich' als 1659."""
 # expliciete eeuw in woorden; tolerant voor HTR-spelling
 m=re.search(r'\b(?:(?:sestien|zestien|16)\s+|(?:duysent|duizent|duizend)\s+(?:ses|zes)\s+)(?:hondert|honderd)\s+([a-z]+)(?:\s+en\s+([a-z]+))?\b',clean)
 if not m:return None
 a,b=m.group(1),m.group(2)
 # 'negen en vijftich' = 59; ook 'vijftich negen' ondersteunen
 if a in _UNITS and b in _TENS:return 1600+_TENS[b]+_UNITS[a]
 if a in _TENS:return 1600+_TENS[a]+(_UNITS.get(b,0) if b else 0)
 if a in _UNITS and not b:return 1600+_UNITS[a]
 return None

def detect_dates(text):
 """Lees dag, maand en jaar als afzonderlijk bewijs.
 Romeinse dagen (incl. historische eind-j) blijven bruikbaar als het jaartal OCR-fout is."""
 raw=text or ''
 low=unicodedata.normalize('NFKD',raw.lower())
 low=''.join(ch for ch in low if not unicodedata.combining(ch))
 clean=re.sub(r'[^a-z0-9]+',' ',low)
 clean=_date_phrase_normalize(clean)
 months='|'.join(sorted(MONTHS,key=len,reverse=True))
 ordinals='|'.join(sorted(ORDINAL_DAYS,key=len,reverse=True))
 out=[]

 # Dag + maand + optioneel Ao/Anno + jaar. Jaar mag ontbreken: dag/maand blijft bewijs.
 rx_dm=re.compile(r'\b(?:(?:op|o)?\s*(?:huijden|huyden|huiden|heden)\s+den\s+)?'
                  r'([0-3]?\d|[ivxj]{1,12}e?|'+ordinals+r')\s+('+months+r')'
                  r'(?:\s+(?:(?:ao|anno|a o)\s+)?(1[456789]\d{2}))?\b')
 for m in rx_dm.finditer(clean):
  ds,ms,ys=m.group(1),m.group(2),m.group(3)
  day=int(ds) if ds.isdigit() else (ORDINAL_DAYS.get(ds) if ds in ORDINAL_DAYS else roman_int(ds))
  mon=MONTHS.get(ms)
  if not day or not mon:continue
  year=int(ys) if ys else None
  iso=f'{year:04d}-{mon:02d}-{day:02d}' if year else f'--{mon:02d}-{day:02d}'
  out.append({'raw':m.group(0),'iso':iso,'day':day,'month':mon,'year':year,
              'level':'volledig' if year else 'dag-maand','complete':bool(year),
              'day_source':'arabisch' if ds.isdigit() else ('uitgeschreven' if ds in ORDINAL_DAYS else 'romeins'),
              'day_confidence':'hoog','month_confidence':'hoog',
              'year_confidence':'middel' if year else 'ontbreekt'})
 if out:
  wy=_written_year(clean)
  if wy:
   for z in out:
    if not z.get('year'):
     z['year']=wy;z['iso']=f"{wy:04d}-{int(z.get('month')):02d}-{int(z.get('day')):02d}";z['level']='volledig';z['complete']=True;z['year_confidence']='middel';z['raw']=(z.get('raw') or '')+' [jaar voluit]'
  return out

 rx_part=re.compile(r'\b('+months+r')\s+(?:(?:ao|anno|a o)\s+)?(1[456789]\d{2})\b')
 for m in rx_part.finditer(clean):
  mon=MONTHS.get(m.group(1));year=int(m.group(2))
  if mon:out.append({'raw':m.group(0),'iso':f'{year:04d}-{mon:02d}','month':mon,'year':year,
    'level':'gedeeltelijk','complete':False,'month_confidence':'hoog','year_confidence':'middel'})
 if out:return out
 m=re.search(r'\b(?:ao|anno|a o|inden jare|in den jare|inde jaare)\s+(1[456789]\d{2})\b',clean)
 if m:out.append({'raw':m.group(0),'iso':m.group(1),'year':int(m.group(1)),
   'level':'alleen jaar','complete':False,'year_confidence':'middel'})
 if out:return out
 # v29.579: datumcomponenten zijn VOLLEDIG onafhankelijk bewijs.
 # Een onbekende/verminkte maand mag nooit verhinderen dat dag en jaar worden
 # herkend.  Dit is belangrijk bij HTR zoals '11 Xxxxx 1636. Compareerde'.
 # We blijven bewust in een datumachtige openingscontext: dag + een woordslot +
 # jaartal, of een los jaartal vlak bij een klassiek notarieel beginwoord.
 mon=None; monraw=None
 mm=re.search(r'\b('+months+r')\b',clean)
 if mm: mon=MONTHS.get(mm.group(1)); monraw=mm.group(0)
 day=None; dayraw=None
 dm=re.search(r'\b([0-3]?\d|[ivxj]{1,12}e?|'+ordinals+r')\b(?=\s+(?:'+months+r')\b)',clean)
 if dm:
  ds=dm.group(1);day=int(ds) if ds.isdigit() else (ORDINAL_DAYS.get(ds) if ds in ORDINAL_DAYS else roman_int(ds));dayraw=dm.group(0)
 wy=_written_year(clean)
 yearraw=str(wy) if wy else None

 # Onafhankelijke fallback: dag <onbekende maandlezing> jaar. De maand hoeft
 # dus NIET in MONTHS te staan. Dag en jaar worden afzonderlijk bewaard.
 unknown_slot=re.search(r'\b([0-3]?\d|[ivxj]{1,12}e?|'+ordinals+r')\s+([a-z]{3,18})\s+(1[456789]\d{2})\b',clean)
 if unknown_slot:
  ds=unknown_slot.group(1)
  d2=int(ds) if ds.isdigit() else (ORDINAL_DAYS.get(ds) if ds in ORDINAL_DAYS else roman_int(ds))
  if d2 and day is None: day=d2;dayraw=ds
  if wy is None: wy=int(unknown_slot.group(3));yearraw=unknown_slot.group(3)

 # Jaar is eveneens zelfstandig bewijs. Beperk een kaal jaartal tot de
 # openings-/datumcontext zodat een willekeurig jaartal verderop niet meetelt.
 if wy is None:
  ym=re.search(r'\b(1[456789]\d{2})\b',clean)
  if ym and (re.search(r'\b(?:compareerde|compareren|verscheen|verschenen|huijden|huyden|huiden|heden|dato|ao|anno|jare|jaere)\b',clean) or day or mon):
   wy=int(ym.group(1));yearraw=ym.group(1)

 # Dag kan ook zelfstandig uit een duidelijke datumopening komen wanneer maand
 # én jaar niet leesbaar zijn. Alleen de eerste dagpositie na heden/den/dato telt.
 if day is None:
  dd=re.search(r'\b(?:huijden|huyden|huiden|heden|dato)\s+(?:den\s+)?([0-3]?\d|[ivxj]{1,12}e?|'+ordinals+r')\b',clean)
  if dd:
   ds=dd.group(1);d2=int(ds) if ds.isdigit() else (ORDINAL_DAYS.get(ds) if ds in ORDINAL_DAYS else roman_int(ds))
   if d2:day=d2;dayraw=ds

 if mon or day or wy:
  iso=(f'{wy:04d}' if wy else '--')+(f'-{mon:02d}' if mon else '')+(f'-{day:02d}' if day else '')
  out.append({'raw':' '.join(x for x in (dayraw,monraw,yearraw) if x),'iso':iso,'day':day,'month':mon,'year':wy,
   'level':'componenten','complete':False,'day_confidence':'middel' if day else 'ontbreekt','month_confidence':'hoog' if mon else 'ontbreekt','year_confidence':'middel' if wy else 'ontbreekt'})
 return out

def wildcard_regex(pattern):
 parts=[re.escape(normtxt(x)) for x in pattern.split('*')]
 return re.compile(r'.{0,90}?'.join(parts))

def load_begin_patterns(path):
 pats=[]
 try:
  rows=[x.strip() for x in open(path,encoding='utf-8-sig') if x.strip()]
 except Exception:
  rows=[]
 for i,pat in enumerate(rows,1):
  n=normtxt(pat.replace('*',' '))
  literal=sum(ch.isalnum() for ch in n)
  stars=pat.count('*')
  # langere samengestelde patronen zijn sterker; zeer korte patronen zwak
  strength='strong' if literal>=22 and stars>=1 else ('medium' if literal>=12 else 'weak')
  pats.append({'id':i,'pattern':pat,'rx':wildcard_regex(pat),'strength':strength})
 return pats

def begin_pattern_word_evidence(text,pats):
 """Aanvullend patroonbewijs onafhankelijk van woordvolgorde.
 Bouw de woordenschat rechtstreeks uit beginpatronen.txt. Algemene functiewoorden
 tellen niet los mee; karakteristieke woorden en korte combinaties wel.
 Dit vangt nieuwe/afwijkende openingsformules zonder ze vooraf exact te kennen.
 """
 nt=normtxt(text); words=nt.split(); wordset=set(words)
 stop={'de','den','der','des','het','een','en','ende','in','op','te','ten','ter','van','voor','mij','my','ick','ik','tot','als','bij','aen','aan'}
 vocab=set(); bigrams=set()
 for p in pats:
  pw=normtxt(p['pattern'].replace('*',' ')).split()
  for w in pw:
   if len(w)>=3 and w not in stop:vocab.add(w)
  for a,b in zip(pw,pw[1:]):
   # ook algemene woorden mogen als kenmerkende combinatie meetellen, bv. 'in den'.
   if len(a)>=2 and len(b)>=2:bigrams.add(a+' '+b)
 hits=sorted((w for w in vocab if w in wordset),key=lambda x:(-len(x),x))
 txt2=' '+nt+' '
 bhits=sorted((g for g in bigrams if ' '+g+' ' in txt2),key=lambda x:(-len(x),x))
 # Unieke losse woorden zijn het belangrijkste. Bigrams geven extra bewijs maar
 # mogen de score niet door overlappende varianten onbeperkt opblazen.
 points=min(5, len(hits)//2 + min(2,len(bhits)))
 return {'words':hits,'bigrams':bhits,'count':len(hits),'bigram_count':len(bhits),'points':points}

def detect_beginnings(lines, region_order, region_kinds, pattern_path):
 """Combineer wildcardpatroon, datum, positie/layout en documentcontext.
 Woord/patroon alleen splitst nooit midden in een region."""
 pats=load_begin_patterns(pattern_path)
 by={}
 for x in lines:by.setdefault(x.get('region_id',''),[]).append(x)
 ordered=sorted(by,key=lambda r:region_order.get(r,999999))
 result={}
 page_seq=min((int(x.get('seq',999999)) for x in lines),default=1)

 for rid in ordered:
  rs=sorted(by[rid],key=lambda x:int(x.get('seq',0)))
  if not rs:continue
  # Alleen de eerste regels zijn begin-kandidaat. Dit voorkomt splitsen op strings middenin.
  head=rs[:min(6,len(rs))]
  headtxt=' '.join(x.get('text','') for x in head)
  nhead=normtxt(headtxt)
  matches=[]
  for p in pats:
   m=p['rx'].search(nhead)
   if m:
    literal_words=[w for w in re.findall(r'[a-z0-9]+',normtxt(p['pattern'].replace('*',' '))) if len(w)>1]
    matches.append({'pattern':p['pattern'],'strength':p['strength'],'matched_text':m.group(0),'word_count':len(literal_words)})
  wordev=begin_pattern_word_evidence(headtxt,pats)
  dates=[]
  for x in head:
   for dt in detect_dates(x.get('text','')):
    dt=dict(dt);dt['seq']=x.get('seq');dates.append(dt)
  # v29.365: een notariële datum kan door PAGE/HTR over twee regels zijn verdeeld.
  # Analyseer daarom ook de samengevoegde openingsregels; dedupliceer componenten later.
  for dt in detect_dates(headtxt):
   dt=dict(dt);dt['seq']=head[0].get('seq') if head else None
   sig=(dt.get('day'),dt.get('month'),dt.get('year'),dt.get('raw'))
   if not any((x.get('day'),x.get('month'),x.get('year'),x.get('raw'))==sig for x in dates):
    dates.append(dt)

  first_seq=int(rs[0].get('seq',999999))
  at_page_start=(first_seq-page_seq)<=2
  first_region=(region_order.get(rid,999999)<=2)
  # y-gap boven eerste regel is extra lay-outsignaal indien aanwezig.
  gap=float(rs[0].get('gap',-1) or -1)
  large_gap=gap>=45

  score=0; reasons=[]
  if matches:
   best=max(({'weak':1,'medium':2,'strong':3}[m['strength']] for m in matches),default=0)
   maxwords=max((m.get('word_count',0) for m in matches),default=0)
   pattern_points=min(6,max(best, 1 + maxwords//2 + min(2,max(0,len(matches)-1))))
   score+=pattern_points
   reasons.append('wildcardpatroon')
  # Woordbewijs staat bewust BOVENOP de exacte/wildcard frasehit. Zo worden
  # nog niet opgenomen formuleringen zichtbaar en sterker naarmate meer bekende
  # beginwoorden in dezelfde openingsregels voorkomen.
  if wordev['points']:
   score+=wordev['points']; reasons.append(f"{wordev['count']} beginpatroonwoorden / {wordev['bigram_count']} combinaties")
  complete_date=any(x.get('level')=='volledig' for x in dates)
  partial_date=any(x.get('level') in ('gedeeltelijk','dag-maand','componenten') for x in dates)
  year_only=any(x.get('level')=='alleen jaar' for x in dates)
  if complete_date:
   score+=3;reasons.append('volledige datum in eerste regels')
  elif partial_date:
   score+=2;reasons.append('gedeeltelijke datum in eerste regels')
  elif year_only:
   # Alleen Ao/Anno + jaar is bewust slechts een klein ondersteunend signaal.
   score+=1;reasons.append('alleen jaartal in eerste regels')
  if at_page_start:
   score+=2;reasons.append('begin fysieke pagina')
  # De combinatie volledige datum + paginabegin is veel sterker dan beide los.
  if complete_date and at_page_start:
   score+=2;reasons.append('volledige datum + paginabegin')
  elif partial_date and at_page_start:
   score+=1;reasons.append('gedeeltelijke datum + paginabegin')
  elif first_region:
   score+=1;reasons.append('vroeg TextRegion')
  if large_gap:
   score+=1;reasons.append('witruimte vóór begin')
  # Een bestaand structureel begin is ondersteunend, niet beslissend.
  if region_kinds.get(rid)=='begin':
   score+=1;reasons.append('bestaande beginindicatie')

  # Een datum is belangrijke datering, maar géén zelfstandige aktegrens.
  # Binnen een fysieke pagina moet een tweede beginregion naast datum/witruimte
  # ook zelfstandig beginbewijs hebben. Zo splitst "6 november 1656" in een
  # voortlopende passage niet automatisch een nieuwe akte af.
  meaningful_before=any(
      region_order.get(orid,999999) < region_order.get(rid,999999)
      and region_kinds.get(orid) in ('begin','text')
      for orid in ordered
  )
  # Typische terugverwijzende/voortzettende formuleringen verlagen de beginscore.
  continuation = bool(re.search(
      r'^\s*(?:de\s+)?(?:voornde|voorn(?:oemde)?|voorsz|voorss|deselve|dezelve|'
      r'voorts|mitsgaders|item|ende|alsmede|welcke|welke|denselven|denzelven)\b',
      nhead
  ))
  if continuation:
   score=max(0,score-3);reasons.append('voortzettende formulering')

  has_begin_pattern=bool(matches)
  structural_begin=(region_kinds.get(rid)=='begin')
  # v29.83: de primaire automatische aktegrens is de COMBINATIE in dezelfde
  # openingsregels van hetzelfde tekstblok: datum + beginpatroon.
  # Een patroon alleen (bv. 'compareerde' op een vervolgpagina) mag een lopende
  # akte niet meer splitsen. Een datum alleen blijft dateringsinformatie, maar
  # is evenmin zelfstandig voldoende voor een nieuwe akte.
  has_date_context=complete_date or partial_date
  # v29.83: datumcontext + beginpatroon aan het begin van hetzelfde tekstblok
  # is voldoende voor een nieuw aktebegin, ook midden op een fysieke pagina.
  # Afsluiting, witruimte en paginabegin blijven versterkende signalen.
  candidate = bool(
   has_begin_pattern and not continuation and (
    (complete_date and score>=4) or
    (partial_date and score>=4)
   )
  )
  if candidate and partial_date and not complete_date:
   reasons.append('sterk begin: gedeeltelijke datum + patroon aan begin tekstblok')
  if has_begin_pattern and not has_date_context:
   reasons.append('beginpatroon zonder datum: geen nieuwe aktegrens')
  if has_date_context and not has_begin_pattern:
   reasons.append('datum zonder beginpatroon: geen nieuwe aktegrens')
  if candidate and complete_date:
   reasons.append('sterk begin: volledige datum + patroon in openingsregels')
  certainty='hoog' if candidate and score>=7 else ('middel' if candidate and score>=5 else ('laag' if candidate else 'geen'))
  bestpat=max(({'weak':1,'medium':2,'strong':3}[m['strength']] for m in matches),default=0)
  maxwords=max((m.get('word_count',0) for m in matches),default=0)
  phrase_points=min(6,max(bestpat, 1 + maxwords//2 + min(2,max(0,len(matches)-1)))) if matches else 0
  pattern_points=min(10,phrase_points + wordev['points'])
  pattern_label=('zeer sterk' if pattern_points>=6 else ('sterk' if pattern_points>=4 else ('middel' if pattern_points>=2 else ('zwak' if pattern_points else None))))
  # Combineer datumcomponenten desnoods uit verschillende openingsregels.
  bestdate={}
  for x in dates:
   for k in ('day','month','year'):
    if bestdate.get(k) is None and x.get(k) is not None:bestdate[k]=x.get(k)
  if dates:bestdate.update({'raw':' | '.join(str(x.get('raw') or '') for x in dates if x.get('raw')),'level':'componenten'})
  matrix=[
   {'key':'textblock_start','label':'Begin tekstblok','value':True,'weight':1},
   {'key':'page_start','label':'Begin fysieke pagina','value':bool(at_page_start),'weight':2},
   {'key':'previous_closing','label':'Afsluiter voorafgaand','value':None,'weight':3},
   {'key':'previous_white','label':'Groot wit vlak voorafgaand','value':None,'weight':2},
   {'key':'day','label':'Dag uit tekst','value':bestdate.get('day'),'weight':1},
   {'key':'month','label':'Maand uit tekst','value':bestdate.get('month'),'weight':1},
   {'key':'year','label':'Jaar uit tekst','value':bestdate.get('year'),'weight':1},
   {'key':'pattern','label':'Frasepatroon','value':pattern_label if matches else None,'weight':phrase_points,'detail':f"{len(matches)} frasehit(s); aanvullende woordscore apart hieronder"},
   {'key':'pattern_words','label':'Aanvullende patroonwoorden','value':wordev['count'] if wordev['count'] else None,'weight':wordev['points'],'detail':', '.join(wordev['words'][:20]) + ((' | combinaties: '+', '.join(wordev['bigrams'][:10])) if wordev['bigrams'] else '')},
   {'key':'continuation','label':'Voortzettende formulering','value':bool(continuation),'weight':-4 if continuation else 0},
  ]
  result[rid]={
   'candidate':candidate,'score':score,'certainty':certainty,'reasons':reasons,
   'patterns':matches[:5],'pattern_word_evidence':wordev,'dates':dates[:5],'matrix':matrix,
   'date_parts':{'day':bestdate.get('day'),'month':bestdate.get('month'),'year':bestdate.get('year'),
                 'raw':bestdate.get('raw'),'level':bestdate.get('level')},
   'first_seq':first_seq,'at_page_start':at_page_start,'large_gap':large_gap
  }
 return result
