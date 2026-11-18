#!/usr/bin/env python3
# Controleviewer 2708 - versie met zoomknoppen, slepen en regelaanwijzing.
from pathlib import Path
import unicodedata
import csv, shutil, html, re, statistics
import xml.etree.ElementTree as ET

ROOT=Path(r"E:\test akte herkenning")
CASE=ROOT / r"119 vincent swanenburgh\2708"
JPG=CASE/"jpg"; XML=CASE/"page"; ANA=CASE/"pagina_analyse"; OUT=ANA/"controle"
OV=ANA/"pagina_overzicht.csv"; LI=ANA/"regels.csv"

def read(p):
    with p.open("r",encoding="utf-8-sig",newline="") as f:
        return list(csv.DictReader(f,delimiter=";"))
def sk(v):
    m=re.search(r"(\d+)",str(v)); return m.group(1).zfill(4) if m else str(v)
def n(v,d=0):
    try:return float(str(v).replace(",","."))
    except:return d
def findjpg(name,scan):
    p=JPG/Path(name).name
    if p.exists(): return p
    a=[x for x in JPG.iterdir() if x.is_file() and x.suffix.lower() in (".jpg",".jpeg") and sk(x.stem)==scan]
    return a[0] if len(a)==1 else None



def normtxt(t):
    t=unicodedata.normalize("NFKD", (t or "").lower())
    t="".join(ch for ch in t if not unicodedata.combining(ch))
    t=re.sub(r"[^a-z0-9]+"," ",t)
    return re.sub(r"\s+"," ",t).strip()

# Eerste, bewust brede patronen voor 17e-eeuwse notariële akten.
BEGIN_PATTERNS = [
    (r"\bop huijden\b", "op huijden"),
    (r"\bop heden\b", "op heden"),
    (r"\bcompareerd(?:e|en)?\b", "compareerde(n)"),
    (r"\bcompareerden\b", "compareerden"),
    (r"\bvoor mij\b.{0,45}\bnot", "voor mij ... notaris"),
]
END_PATTERNS = [
    (r"\baldus (?:gedaen|gedaan)\b", "aldus gedaan"),
    (r"\bactum\b", "actum"),
    (r"\bquod attestor\b", "quod attestor"),
    (r"\bter presentie\b", "ter presentie"),
    (r"\bgetuijg", "getuigen"),
]

def pattern_hits(text, patterns):
    t=normtxt(text)
    return [label for pat,label in patterns if re.search(pat,t)]

def xml_layout(xml_name, side):
    """Lees echte PAGE-XML polygonen en echte volgorde van regions/lines."""
    xp=XML/Path(xml_name).name
    if not xp.exists():
        return {}, {}, []
    root=ET.parse(xp).getroot()
    uri=root.tag.split("}")[0].strip("{") if "}" in root.tag else ""
    ns={"p":uri}
    page=root.find(".//p:Page",ns)
    iw=float(page.get("imageWidth","0")) if page is not None else 0
    region_nr={}
    line_nr={}
    polygons=[]
    regs=root.findall(".//p:TextRegion",ns)
    for ri,reg in enumerate(regs,1):
        rid=reg.get("id","")
        region_nr[rid]=ri
        c=reg.find("p:Coords",ns)
        raw=c.get("points","") if c is not None else ""
        points=[]
        for token in raw.split():
            try:
                x,y=token.split(","); points.append((float(x),float(y)))
            except: pass
        # Toon op een 2-pagina scan alleen regions die hoofdzakelijk op deze fysieke pagina liggen.
        include=True
        if side in ("links","rechts") and points and iw:
            cx=sum(x for x,y in points)/len(points)
            include=(cx < iw/2) if side=="links" else (cx >= iw/2)
        if include and points:
            polygons.append((ri,points))
        for li,line in enumerate(reg.findall(".//p:TextLine",ns),1):
            line_nr[line.get("id","")]=li
    return region_nr,line_nr,polygons

if not OV.exists() or not LI.exists():
    raise SystemExit("Draai eerst analyseer_paginas.py")

OUT.mkdir(parents=True,exist_ok=True)
cats={x:OUT/x for x in ["1_pagina","2_paginas","veel_textregions","grote_witruimte","weinig_textlines"]}
for d in cats.values(): d.mkdir(exist_ok=True)

ov=read(OV); lr=read(LI)
pages={(sk(r["scan"]),r["fysieke_pagina"]):r for r in ov}
bp={}
for r in lr:
    bp.setdefault((sk(r["scan"]),r["fysieke_pagina"]),[]).append(r)
for a in bp.values():
    a.sort(key=lambda r:int(float(r["volgorde_pagina"] or 0)))

sp={}
for s,p in pages: sp.setdefault(s,set()).add(p)

def cp(scan,cat):
    r=next((r for (s,_),r in pages.items() if s==scan),None)
    if not r:return
    j=findjpg(r.get("jpg",""),scan)
    if j and not (cats[cat]/j.name).exists(): shutil.copy2(j,cats[cat]/j.name)

ones=sorted(s for s,v in sp.items() if v=={"p1"})
twos=sorted(s for s,v in sp.items() if "links" in v or "rechts" in v)
for s in ones[:25]: cp(s,"1_pagina")
for s in twos[:25]: cp(s,"2_paginas")
for k,r in sorted(pages.items(),key=lambda z:n(z[1].get("textregions_betrokken")),reverse=True)[:25]: cp(k[0],"veel_textregions")
rank=[]
for k,r in pages.items():
    h=n(r.get("mediane_regelhoogte")); g=n(r.get("max_gap"))
    rank.append((g/h if h else g,k))
for _,k in sorted(rank,reverse=True)[:30]: cp(k[0],"grote_witruimte")
few=sorted((int(n(r.get("textlines"))),k) for k,r in pages.items() if 0<int(n(r.get("textlines")))<=10)[:30]
for _,k in few: cp(k[0],"weinig_textlines")

cards=[]
order={"links":0,"p1":0,"rechts":1}
for idx,key in enumerate(sorted(pages,key=lambda k:(k[0],order.get(k[1],2)))):
    scan,side=key; p=pages[key]; arr=bp.get(key,[])
    j=findjpg(p.get("jpg",""),scan); uri=j.resolve().as_uri() if j else ""
    rows=[]
    # Geel is alleen een layoutsignaal, nog geen inhoudelijke classificatie.
    widths=[max(0,n(rr.get("x2"))-n(rr.get("x1"))) for rr in arr]
    widths=[w for w in widths if w>0]
    med_width=statistics.median(widths) if widths else 0
    region_counts={}
    for rr in arr:
        rid0=rr.get("region_id","")
        region_counts[rid0]=region_counts.get(rid0,0)+1

    # Lees eerst de echte XML-volgorde; de contextclassificatie gebruikt deze volgorde.
    region_index,line_index,region_polygons=xml_layout(p.get("xml",""),side)

    # Classificeer TextRegions met vorm + tekstpatronen + volgorde.
    region_stats={}
    for rid0 in region_counts:
        rws=[rr for rr in arr if rr.get("region_id","")==rid0]
        pcts=[]
        texts=[]
        for rr in rws:
            w=max(0,n(rr.get("x2"))-n(rr.get("x1")))
            if w>0 and med_width:
                pcts.append(100.0*w/med_width)
            texts.append(rr.get("tekst","") or "")
        joined=" ".join(texts)
        long_ratio=(sum(1 for q in pcts if q>=70)/len(pcts)) if pcts else 0
        begin_hits=pattern_hits(joined,BEGIN_PATTERNS)
        end_hits=pattern_hits(joined,END_PATTERNS)
        ys=[n(rr.get("y1")) for rr in rws]
        x1s=[n(rr.get("x1")) for rr in rws]
        x2s=[n(rr.get("x2")) for rr in rws]
        region_stats[rid0]={
            "count":len(rws),"long_ratio":long_ratio,
            "begin_hits":begin_hits,"end_hits":end_hits,
            "y":min(ys) if ys else 0,
            "x1":min(x1s) if x1s else 0,
            "x2":max(x2s) if x2s else 0
        }

    # Volgorde is de echte XML TextRegion-volgorde.
    ordered_rids=sorted(region_counts, key=lambda rid: region_index.get(rid,999999))

    # Bepaal globale paginabreedte uit de regels. Voor kantlijn/paginanummer gebruiken we
    # alleen kleine regions bovenaan (eerste drie regions, 1-2 regels) die extreem links/rechts liggen.
    page_x1=min((n(rr.get("x1")) for rr in arr), default=0)
    page_x2=max((n(rr.get("x2")) for rr in arr), default=1)
    page_span=max(1,page_x2-page_x1)

    region_kind={}
    signature_zone=False
    for pos,rid0 in enumerate(ordered_rids,1):
        st=region_stats[rid0]
        far_left=st["x2"] < page_x1 + 0.28*page_span
        far_right=st["x1"] > page_x1 + 0.72*page_span
        margin_candidate=(pos<=3 and st["count"]<=2 and (far_left or far_right)
                          and not st["begin_hits"])

        if margin_candidate:
            kind="margin"
        elif st["begin_hits"]:
            # Een herkenbaar nieuw begin sluit een voorafgaande handtekeningenzone af.
            kind="begin"
            signature_zone=False
        elif signature_zone:
            # Kleine/afwijkende regions tussen afsluiting en volgend aktebegin horen bij dezelfde
            # handtekeningen-/notariële afsluitingszone.
            if st["count"]<=12 and st["long_ratio"]<0.70:
                kind="signature"
            elif st["long_ratio"]>=0.50:
                kind="text"
                signature_zone=False
            else:
                kind="signature"
        else:
            prev_nonmargin=next((region_kind[r] for r in reversed(ordered_rids[:pos-1])
                                 if region_kind.get(r)!="margin"),None)
            if prev_nonmargin in ("text","begin") and st["count"]<=12 and (st["long_ratio"]<0.50 or st["end_hits"]):
                kind="signature"
                signature_zone=True
            elif st["long_ratio"]>=0.50:
                kind="text"
            else:
                kind="other"

        region_kind[rid0]=kind

    # Gebruik de ECHTE volgorde uit PAGE XML, niet de lange technische IDs.
    poly_html=[]
    for regnr,points in region_polygons:
        ptsstr=" ".join(f"{x},{y}" for x,y in points)
        minx=min(x for x,y in points); miny=min(y for x,y in points)
        rid_for_nr=next((rid for rid,nr in region_index.items() if nr==regnr),"")
        kind=region_kind.get(rid_for_nr,"")
        if kind=="text":
            poly_class="regionbox regiontext"
        elif kind=="begin":
            poly_class="regionbox regionbegin"
        elif kind=="signature":
            poly_class="regionbox regionsignature"
        elif kind=="margin":
            poly_class="regionbox regionmargin"
        else:
            poly_class="regionbox"
        poly_html.append(
            f"<polygon class='{poly_class}' points='{ptsstr}'></polygon>"
            f"<text class='regionlabel' x='{minx+8}' y='{max(38,miny+38)}'>{regnr}</text>"
        )
    region_svg="".join(poly_html)
    medgap=n(p.get("mediane_gap")); medh=n(p.get("mediane_regelhoogte"))
    th=max(medgap*3,medh*1.5,1)
    for r in arr:
        rid=r.get("region_id","")
        regnr=region_index.get(rid,0)
        linenr=line_index.get(r.get("line_id",""),0)
        gap=n(r.get("gap_boven"),-999)
        line_width=max(0,n(r.get("x2"))-n(r.get("x1")))
        width_pct=(100.0*line_width/med_width) if med_width else 0
        kind=region_kind.get(rid,"")
        st=region_stats.get(rid,{})
        cls=" biggap" if gap>=th and gap>0 else ""
        if kind=="text": cls += " textblock"
        elif kind=="begin": cls += " beginblock"
        elif kind=="signature": cls += " signatureblock"
        elif kind=="margin": cls += " marginblock"
        y1=r.get("y1",""); y2=r.get("y2","")
        rows.append(
            f"<tr class='line{cls}' "
            f"data-x1='{html.escape(str(r.get('x1','')))}' "
            f"data-y1='{html.escape(str(y1))}' "
            f"data-x2='{html.escape(str(r.get('x2','')))}' "
            f"data-y2='{html.escape(str(y2))}' "
            f"data-region='{regnr}' "
            f"data-line='{linenr}' "
            f"onclick='focusLine(this)'>"
            f"<td>{html.escape(str(r.get('volgorde_pagina','')))}</td>"
            f"<td>{regnr}</td>"
            f"<td>{linenr}</td>"
            f"<td>{'Tekstblok' if kind=='text' else ('Begin akte' if kind=='begin' else ('Handtekeningen' if kind=='signature' else 'Onzeker'))}</td>"
            f"<td>{html.escape(', '.join(pattern_hits(r.get('tekst',''),BEGIN_PATTERNS)+pattern_hits(r.get('tekst',''),END_PATTERNS)))}</td>"
            f"<td>{region_counts.get(rid,0)}</td>"
            f"<td>{width_pct:.0f}%</td>"
            f"<td>{html.escape(str(r.get('x1','')))}</td>"
            f"<td>{html.escape(str(r.get('y1','')))}</td>"
            f"<td>{html.escape(str(r.get('gap_boven','')))}</td>"
            f"<td class='txt'>{html.escape(str(r.get('tekst','')))}</td>"
            f"</tr>"
        )
    if uri:
        img="<img class='scanimg' draggable='false' src='%s' onload='imgLoaded(this)'>"%html.escape(uri)
    else:
        img="<div>JPG niet gevonden</div>"
    meta="%s regels - %s regions - mediane gap %s - max gap %s"%(p.get("textlines","0"),p.get("textregions_betrokken","0"),p.get("mediane_gap",""),p.get("max_gap",""))
    cards.append(f"""
<section class="card" data-card="{idx}" data-layout="{'1' if side == 'p1' else '2'}" data-hastext="{'1' if any((r.get("tekst","") or "").strip() for r in arr) else '0'}" data-righttext="{'1' if any((r.get("tekst","") or "").strip() for r in bp.get((scan,"rechts"),[])) else '0'}">
<h2>Scan {scan} - {html.escape(side)}</h2>
<div class="filename"><b>Foto:</b> {html.escape(Path(p.get("jpg","")).name)}</div>
<div class="meta">{html.escape(meta)}</div>
<div class="cols">
 <div class="left">
  <div class="toolbar">
   <button onclick="zoom(this,-.25)">−</button>
   <button onclick="resetZoom(this)">25%</button>
   <button onclick="zoom(this,.25)">+</button>
   <span class="zoomlabel">100%</span>
   <span class="hint">Sleep de afbeelding om te verschuiven</span>
  </div>
  <div class="viewport">
   <div class="stage">{img}<svg class="overlay">{region_svg}</svg></div>
  </div>
 </div>
 <div class="tablewrap"><table><thead><tr><th>Leesvolgorde</th><th>TextRegion nr.</th><th>TextLine nr.</th><th>Type</th><th>Patroon</th><th>Regels in region</th><th>Regellengte %</th><th>X</th><th>Y</th><th>Gap</th><th>Tekst</th></tr></thead>
 <tbody>{''.join(rows) or "<tr><td colspan='7'>Lege fysieke pagina</td></tr>"}</tbody></table></div>
</div></section>""")

doc = """<!doctype html><html lang="nl"><head><meta charset="utf-8"><title>Controleviewer 2708</title>
<style>
*{box-sizing:border-box} body{font-family:Arial;margin:0;background:#f4f4f4;color:#222}
header{position:sticky;top:0;background:white;padding:12px 18px;border-bottom:1px solid #ccc;z-index:20}
header input{font-size:16px;padding:7px;width:280px} button{padding:6px 11px;cursor:pointer}
.card{background:white;margin:16px;padding:16px;border:1px solid #ccc;border-radius:6px}.filename{font-size:15px;margin:4px 0}.meta{color:#555;margin-bottom:10px}
.cols{display:grid;grid-template-columns:minmax(350px,46%%) 1fr;gap:15px;align-items:start}
.left{position:sticky;top:76px}.toolbar{padding:6px;background:#eee;border:1px solid #bbb}
.toolbar button{font-size:17px;min-width:42px}.zoomlabel{display:inline-block;width:55px;text-align:center;font-weight:bold}.hint{font-size:12px;color:#666}
.viewport{height:76vh;overflow:hidden;border:1px solid #999;background:#ddd;cursor:grab;position:relative}
.viewport.dragging{cursor:grabbing}.stage{position:absolute;left:0;top:0;transform-origin:0 0}
.scanimg{display:block;max-width:none;user-select:none;-webkit-user-drag:none}
.overlay{position:absolute;left:0;top:0;pointer-events:none;overflow:visible}.regiontext{fill:#ffe66d;fill-opacity:.16}.regionsignature{fill:#60a5fa;fill-opacity:.18}.regionbegin{fill:#86efac;fill-opacity:.20}.regionmargin{fill:#fca5a5;fill-opacity:.22}.regionbox{fill:none;stroke:red;stroke-width:5}.regionlabel{fill:red;font:bold 34px Arial;paint-order:stroke;stroke:white;stroke-width:7}.linebox{fill:rgba(0,80,255,.12);stroke:#0050ff;stroke-width:5}
.tablewrap{max-height:82vh;overflow:auto;border:1px solid #ccc}
table{border-collapse:collapse;width:100%%;font-size:13px} th,td{border-bottom:1px solid #ddd;padding:5px;vertical-align:top}
th{position:sticky;top:0;background:#eee;z-index:2}.txt{font-size:14px;line-height:1.3}
tr.line{cursor:pointer} tr.line:hover, tr.selected{background:#fff1a8}.biggap td{border-top:5px solid #222}.hidden{display:none}
@media(max-width:900px){.cols{grid-template-columns:1fr}.left{position:static}}
</style></head><body>
<header><b>Controleviewer 2708</b> <input id="q" placeholder="zoek scan of tekst">
<button onclick="filterCards()">Zoek</button>
<button onclick="setLayout('all')">Alles</button>
<button onclick="setLayout('1')">1 pagina</button>
<button onclick="setLayout('2')">2 pagina's</button>
&nbsp; | &nbsp;
<button onclick="setTextFilter('all')">Alle tekst</button>
<button onclick="setTextFilter('rightyes')">2 pagina's: rechts met tekst</button>
<button onclick="setTextFilter('rightno')">2 pagina's: rechts zonder tekst</button>
<span id="count"></span>
<br><small>Klik rechts op een tekstregel om de hoogte links te markeren. Dikke lijn = opvallend grote verticale gap; nog geen aktegrens.</small>
</header><main>%s</main>
<script>
const states=new WeakMap();
function setup(card){
 const vp=card.querySelector('.viewport'), st=card.querySelector('.stage'), img=card.querySelector('.scanimg');
 if(!img)return;
 const s={scale:1,x:0,y:0,drag:false,sx:0,sy:0,ox:0,oy:0};
 states.set(card,s);
 vp.addEventListener('mousedown',e=>{s.drag=true;s.sx=e.clientX;s.sy=e.clientY;s.ox=s.x;s.oy=s.y;vp.classList.add('dragging');e.preventDefault()});
 window.addEventListener('mouseup',()=>{s.drag=false;vp.classList.remove('dragging')});
 window.addEventListener('mousemove',e=>{if(!s.drag)return;s.x=s.ox+(e.clientX-s.sx);s.y=s.oy+(e.clientY-s.sy);apply(card)});
}
function imgLoaded(img){
 const card=img.closest('.card'), vp=card.querySelector('.viewport'), s=states.get(card);
 if(!s)return;
 const fit=Math.min(vp.clientWidth/img.naturalWidth,vp.clientHeight/img.naturalHeight);
 s.base=fit;s.scale=.25;s.x=(vp.clientWidth-img.naturalWidth*fit*s.scale)/2;s.y=0;apply(card);drawRegions(card);
}
function apply(card){
 const s=states.get(card), st=card.querySelector('.stage'); if(!s)return;
 const z=(s.base||1)*s.scale;st.style.transform=`translate(${s.x}px,${s.y}px) scale(${z})`;
 card.querySelector('.zoomlabel').textContent=Math.round(s.scale*100)+'%%';
}
function zoom(btn,d){
 const card=btn.closest('.card'),s=states.get(card);if(!s)return;
 s.scale=Math.max(.25,Math.min(5,s.scale+d));apply(card);
}
function resetZoom(btn){
 const card=btn.closest('.card'),s=states.get(card),vp=card.querySelector('.viewport'),img=card.querySelector('.scanimg');if(!s||!img)return;
 s.scale=.25;s.x=(vp.clientWidth-img.naturalWidth*(s.base||1)*s.scale)/2;s.y=0;apply(card);
}
function drawRegions(card){
 const img=card.querySelector('.scanimg'),svg=card.querySelector('.overlay');if(!img||!svg)return;
 svg.setAttribute('width',img.naturalWidth);svg.setAttribute('height',img.naturalHeight);
 svg.setAttribute('viewBox',`0 0 ${img.naturalWidth} ${img.naturalHeight}`);
 svg.querySelectorAll('.linebox').forEach(x=>x.remove());
}
function focusLine(row){
 const card=row.closest('.card'),img=card.querySelector('.scanimg'),svg=card.querySelector('.overlay');if(!img||!svg)return;
 card.querySelectorAll('tr.selected').forEach(x=>x.classList.remove('selected'));row.classList.add('selected');drawRegions(card);
 const x1=parseFloat(row.dataset.x1),y1=parseFloat(row.dataset.y1),x2=parseFloat(row.dataset.x2),y2=parseFloat(row.dataset.y2);if(![x1,y1,x2,y2].every(Number.isFinite))return;
 svg.insertAdjacentHTML('beforeend',`<rect class="linebox" x="${x1}" y="${y1}" width="${Math.max(5,x2-x1)}" height="${Math.max(5,y2-y1)}"/>`);
 const st=states.get(card),vp=card.querySelector('.viewport'),z=(st.base||1)*st.scale;st.y=vp.clientHeight/2-y1*z;apply(card);
}
function filterCards(){
 const q=document.getElementById('q').value.toLowerCase().trim();let n=0;
 document.querySelectorAll('.card').forEach(c=>{
   const textok=textFilter==='all'
      ||(textFilter==='rightyes'&&c.dataset.layout==='2'&&c.dataset.righttext==='1')
      ||(textFilter==='rightno'&&c.dataset.layout==='2'&&c.dataset.righttext==='0');
   const show=(!q||c.innerText.toLowerCase().includes(q))&&(layoutFilter==='all'||c.dataset.layout===layoutFilter)&&textok;
   c.classList.toggle('hidden',!show);if(show)n++;
 });
 document.getElementById('count').innerText=n+' fysieke pagina(s)';
}
function setLayout(v){layoutFilter=v;filterCards()}
function setTextFilter(v){textFilter=v;filterCards()}
function resetFilter(){document.getElementById('q').value='';layoutFilter='all';textFilter='all';filterCards()}
document.querySelectorAll('.card').forEach(setup);
document.getElementById('q').addEventListener('keydown',e=>{if(e.key==='Enter')filterCards()});filterCards();
</script></body></html>""" % "".join(cards)

out=OUT/"controleviewer.html"
out.write_text(doc,encoding="utf-8")
print("Klaar:",out)
print("Viewer bevat",len(pages),"fysieke pagina's.")
print("Zoom: - / 100% / +. Klik op tekstregel voor markering op scan.")
