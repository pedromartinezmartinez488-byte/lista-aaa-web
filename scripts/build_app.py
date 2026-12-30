"""Genera la app de consulta (un único archivo HTML, sin conexiones externas) a partir del Excel completo
YA recalculado. Uso: python build_app.py <Completo.xlsx> <salida.html>"""
import json, sys, datetime as dt
from openpyxl import load_workbook
from desc_short import SHORT

SRC, OUT = sys.argv[1], sys.argv[2]
wb = load_workbook(SRC, data_only=True)
R, V, E = wb["Resumen"], wb["VL fin de mes"], wb["Estrategias"]
num = lambda v: round(v, 8) if isinstance(v, (int, float)) else None

MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]
months = []; c = 7
while isinstance(V.cell(6, c).value, str) and V.cell(6, c).value[:3] in MESES and len(V.cell(6, c).value) == 6:
    months.append(V.cell(6, c).value); c += 1
LASTV = 7 + len(months)

funds = []; r = 7
while R.cell(r, 5).value:
    g = lambda col: R.cell(r, col).value
    fecha = g(9)
    funds.append({
        "g": g(1), "cat": g(2), "f": g(3), "cl": g(4), "isin": g(5), "div": g(6),
        "est": str(g(26) or "").startswith("ESTIMADO"), "src": g(26),
        "vl": num(g(8)), "fecha": fecha.date().isoformat() if isinstance(fecha, dt.datetime) else None,
        "r": {k: num(g(col)) for k, col in (("mtd", 10), ("ytd", 11), ("m1", 12), ("m3", 13), ("m6", 14),
                                             ("a1", 15), ("a3", 17), ("a5", 19), ("vol", 25))},
        "y": [num(g(col)) for col in range(20, 25)],
        "s": SHORT.get(g(5), ""), "d": g(27) or "", "ms": E.cell(r, 7).value or "",
        "v": [num(V.cell(r, 7 + j).value) for j in range(len(months))],
    })
    r += 1

ytdlab = R.cell(6, 11).value
if not any(f["r"]["ytd"] is not None for f in funds):     # informe de enero: año recién cerrado
    ytdlab = f"Año {R.cell(6, 20).value}"
    for f in funds: f["r"]["ytd"] = f["y"][0]
DATA = {"months": months, "curlab": R.cell(6, 10).value, "ytdlab": ytdlab,
        "years": [str(R.cell(6, col).value) for col in range(20, 25)], "sub": R["A2"].value,
        "generado": dt.date.today().strftime("%d/%m/%Y"), "funds": funds}
datos = json.dumps(DATA, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")

HTML = r"""<!DOCTYPE html>
<html lang="es"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Lista AAA · Consulta de fondos</title>
<style>
:root{--dark:#1F3B2D;--mid:#2E8B57;--bg:#F6F8F7;--line:#E1E6E3;--txt:#1d2320;--mut:#66706b;--neg:#C00000;--pos:#1E7A46}
*{box-sizing:border-box}body{margin:0;font-family:Arial,Helvetica,sans-serif;background:var(--bg);color:var(--txt);font-size:13px}
header{background:var(--dark);color:#fff;padding:14px 22px}header h1{margin:0;font-size:20px}header p{margin:4px 0 0;font-size:11px;opacity:.85}
nav{display:flex;gap:4px;background:#fff;border-bottom:1px solid var(--line);padding:0 16px;position:sticky;top:0;z-index:5;flex-wrap:wrap}
nav button{border:0;background:none;padding:12px 14px;font-size:13px;cursor:pointer;color:var(--mut);border-bottom:3px solid transparent}
nav button.on{color:var(--dark);font-weight:bold;border-bottom-color:var(--mid)}
main{padding:16px 22px;max-width:1500px;margin:0 auto}.panel{display:none}.panel.on{display:block}
.card{background:#fff;border:1px solid var(--line);border-radius:8px;padding:14px 16px;margin-bottom:14px}
.tools{display:flex;gap:10px;flex-wrap:wrap;align-items:center;margin-bottom:10px}
input,select{font:inherit;padding:6px 8px;border:1px solid #c8d0cc;border-radius:5px;background:#fff}
input[type=search]{min-width:260px}
table{border-collapse:collapse;width:100%}th,td{padding:6px 8px;border-bottom:1px solid var(--line);text-align:right;white-space:nowrap}
th{background:var(--dark);color:#fff;font-weight:bold;font-size:12px;position:sticky;top:0;z-index:2;cursor:pointer;user-select:none}
th.l,td.l{text-align:left}tbody tr:hover{background:#EEF4F0;cursor:pointer}
td.neg{color:var(--neg)}tr.grp td{background:#E8EFEA;font-weight:bold;color:var(--dark);text-align:left;cursor:default}
.est{background:#FCE4D6}.small{font-size:11px;color:var(--mut)}.tag{display:inline-block;padding:1px 6px;border-radius:9px;font-size:10px;color:#fff}
.kpis{display:flex;gap:12px;flex-wrap:wrap}.kpi{background:#fff;border:1px solid var(--line);border-radius:8px;padding:10px 14px;min-width:120px}
.kpi b{display:block;font-size:18px;margin-top:3px}.grid2{display:grid;grid-template-columns:1fr 1fr;gap:14px}
@media(max-width:900px){.grid2{grid-template-columns:1fr}}
.seg button{border:1px solid #c8d0cc;background:#fff;padding:4px 10px;cursor:pointer;font-size:12px}.seg button.on{background:var(--dark);color:#fff;border-color:var(--dark)}
.seg button:first-child{border-radius:5px 0 0 5px}.seg button:last-child{border-radius:0 5px 5px 0}
.cmp th{position:static}.cmp td:first-child{text-align:left;color:var(--mut)}.best{background:#C6EFCE;color:#006100;font-weight:bold}
.sec td{background:#E8EFEA!important;font-weight:bold;color:var(--dark)!important;text-align:left}
svg text{font-family:Arial;font-size:10px;fill:#555}.legend{display:flex;gap:14px;flex-wrap:wrap;font-size:11px;margin-top:4px}
.legend i{display:inline-block;width:12px;height:3px;margin-right:5px;vertical-align:middle}
.desc{line-height:1.45;font-size:12px}.slots{display:grid;grid-template-columns:repeat(4,1fr);gap:8px}
@media(max-width:900px){.slots{grid-template-columns:1fr 1fr}}.slots input{width:100%}
.tip{position:fixed;pointer-events:none;background:#fff;border:1px solid #bbb;border-radius:5px;padding:6px 8px;font-size:11px;box-shadow:0 2px 6px rgba(0,0,0,.15);display:none;z-index:20}
footer{font-size:11px;color:var(--mut);padding:10px 22px 24px;max-width:1500px;margin:0 auto}
@media print{nav,.tools,.seg{display:none}.panel{display:block!important;page-break-after:always}th{position:static}}
</style></head><body>
<header><h1>Lista AAA · Consulta de fondos</h1><p id="sub"></p></header>
<nav><button data-p="fondos" class="on">Fondos</button><button data-p="ficha">Ficha del fondo</button><button data-p="comparador">Comparador</button><button data-p="ranking">Ranking</button><button data-p="notas">Notas</button></nav>
<main>
<section id="fondos" class="panel on">
 <div class="tools"><input type="search" id="q" placeholder="Buscar por nombre, ISIN o categoría…"><select id="fg"></select><select id="fc"></select>
 <span class="small" id="nres"></span></div>
 <div class="card" style="padding:0;overflow:auto;max-height:78vh"><table id="tbl"><thead></thead><tbody></tbody></table></div>
 <p class="small">Pulsa en un fondo para ver su ficha. Pulsa en una cabecera para ordenar. Filas en naranja: datos estimados. Clases USD en dólares.</p>
</section>
<section id="ficha" class="panel">
 <div class="tools"><input id="fq" list="dl" placeholder="Escribe para buscar un fondo…" style="min-width:420px"></div>
 <div id="fbody"></div>
</section>
<section id="comparador" class="panel">
 <div class="card"><div class="small" style="margin-bottom:6px">Elige hasta 4 fondos (escribe parte del nombre o el ISIN). Se recuerdan para la próxima vez. En verde, el mejor valor de cada fila.</div>
 <div class="slots" id="slots"></div></div>
 <div id="cbody"></div>
</section>
<section id="ranking" class="panel">
 <div class="tools"><label>Ordenar por <select id="rm"></select></label><label>Grupo <select id="rg"></select></label></div>
 <div class="card" id="rbody"></div>
</section>
<section id="notas" class="panel"><div class="card desc" id="nbody"></div></section>
</main>
<footer>Rentabilidades pasadas no garantizan rentabilidades futuras. Información orientativa para uso interno; las descripciones son un resumen propio y no sustituyen al folleto ni al KID.</footer>
<datalist id="dl"></datalist><div class="tip" id="tip"></div>
<script>
const D=/*DATA*/;
const F=D.funds, M=D.months, NM=M.length;
const COL={"RENTA FIJA":"#2F6EBA","MIXTOS":"#8E44AD","GESTIÓN ALTERNATIVA":"#E67E22","RENTA VARIABLE":"#1F7A4D","TEMÁTICOS Y SECTORIALES":"#C0392B"};
const SC=["#1F6E43","#2F75B5","#C55A11","#7030A0"];
const $=s=>document.querySelector(s), esc=s=>String(s??"").replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
const pf=new Intl.NumberFormat("es-ES",{style:"percent",minimumFractionDigits:2,maximumFractionDigits:2});
const P=v=>v==null||isNaN(v)?"":pf.format(v), N2=(v,d=2)=>v==null||isNaN(v)?"":v.toLocaleString("es-ES",{minimumFractionDigits:d,maximumFractionDigits:d});
const fd=s=>s?s.split("-").reverse().join("/"):"";
const lab=f=>`${f.f} ${f.cl} · ${f.isin}`, nameOf=f=>`${f.f} ${f.cl}`;
const byLab=Object.fromEntries(F.map(f=>[lab(f),f])), byIsin=Object.fromEntries(F.map(f=>[f.isin,f]));
const find=t=>{t=(t||"").trim();if(!t)return null;if(byLab[t])return byLab[t];const u=t.toUpperCase();return byIsin[u]||F.find(f=>lab(f).toUpperCase().includes(u))||null};
const GROUPS=[...new Set(F.map(f=>f.g))];
$("#sub").textContent=D.sub+" · Archivo generado el "+D.generado+".";
$("#dl").innerHTML=F.map(f=>`<option value="${esc(lab(f))}">`).join("");
const store={get(k,d){try{return JSON.parse(localStorage.getItem("aaa_"+k))??d}catch(e){return d}},set(k,v){try{localStorage.setItem("aaa_"+k,JSON.stringify(v))}catch(e){}}};
// ---------- pestañas
document.querySelectorAll("nav button").forEach(b=>b.onclick=()=>show(b.dataset.p));
function show(p){document.querySelectorAll("nav button").forEach(x=>x.classList.toggle("on",x.dataset.p==p));document.querySelectorAll(".panel").forEach(x=>x.classList.toggle("on",x.id==p));window.scrollTo(0,0)}
// ---------- utilidades de series (cierres de mes)
const monthly=f=>{const r=[];for(let i=1;i<NM;i++){const a=f.v[i-1],b=f.v[i];r.push(a!=null&&b!=null?b/a-1:null)}return r};
function stats(f){const m=monthly(f).slice(-36);const ok=m.filter(x=>x!=null);if(ok.length<36)return{};
 return{worst:Math.min(...ok),best:Math.max(...ok),pos:ok.filter(x=>x>0).length/36,m}}
function corr(a,b){const n=a.length;if(!a||!b||n<2)return null;const ma=a.reduce((s,x)=>s+x,0)/n,mb=b.reduce((s,x)=>s+x,0)/n;let sab=0,sa=0,sb=0;
 for(let i=0;i<n;i++){sab+=(a[i]-ma)*(b[i]-mb);sa+=(a[i]-ma)**2;sb+=(b[i]-mb)**2}return sab/Math.sqrt(sa*sb)}
function windowStart(n){return n=="max"?0:Math.max(0,NM-1-n)}
function rebase(fs,n){// base 100 desde el primer mes en que TODOS tienen dato dentro de la ventana
 let s=windowStart(n);for(const f of fs){let k=s;while(k<NM&&f.v[k]==null)k++;s=Math.max(s,k)}
 if(s>=NM-1)return{start:s,series:fs.map(()=>[])};
 return{start:s,series:fs.map(f=>f.v.slice(s).map(x=>x==null?null:x/f.v[s]*100))}}
function maxDD(vals){let mx=-Infinity,dd=0,any=false;for(const v of vals){if(v==null)continue;any=true;mx=Math.max(mx,v);dd=Math.min(dd,v/mx-1)}return any?dd:null}
// ---------- gráficos SVG
const tip=$("#tip");
function lineChart(el,labels,series,{h=280,fmt=v=>N2(v,1)}={}){
 const W=el.clientWidth||700,H=h,ml=46,mr=14,mt=12,mb=26,w=W-ml-mr,hh=H-mt-mb;const all=series.flatMap(s=>s.v).filter(v=>v!=null);
 if(!all.length){el.innerHTML='<p class="small">Sin datos suficientes para este periodo.</p>';return}
 let lo=Math.min(...all),hi=Math.max(...all);const pad=(hi-lo)*.08||1;lo-=pad;hi+=pad;const n=labels.length;
 const x=i=>ml+(n<2?w/2:i*w/(n-1)),y=v=>mt+hh-(v-lo)/(hi-lo)*hh;let g="";
 for(let k=0;k<=4;k++){const v=lo+(hi-lo)*k/4;g+=`<line x1="${ml}" x2="${W-mr}" y1="${y(v)}" y2="${y(v)}" stroke="#eee"/><text x="${ml-5}" y="${y(v)+3}" text-anchor="end">${fmt(v)}</text>`}
 const step=Math.max(1,Math.ceil(n/10));for(let i=0;i<n;i+=step)g+=`<text x="${x(i)}" y="${H-8}" text-anchor="middle">${labels[i]}</text>`;
 for(const s of series){let d="",pen=false;s.v.forEach((v,i)=>{if(v==null){pen=false;return}d+=(pen?"L":"M")+x(i).toFixed(1)+","+y(v).toFixed(1);pen=true});
  g+=`<path d="${d}" fill="none" stroke="${s.c}" stroke-width="2"/>`}
 el.innerHTML=`<svg width="${W}" height="${H}">${g}<line id="cur" y1="${mt}" y2="${mt+hh}" stroke="#999" stroke-dasharray="3" style="display:none"/><rect x="${ml}" y="${mt}" width="${w}" height="${hh}" fill="transparent"/></svg>`+
  `<div class="legend">${series.map(s=>`<span><i style="background:${s.c}"></i>${esc(s.n)}</span>`).join("")}</div>`;
 const svg=el.querySelector("svg"),cur=svg.querySelector("#cur");
 svg.onmousemove=e=>{const b=svg.getBoundingClientRect();const i=Math.round((e.clientX-b.left-ml)/(w/(Math.max(n-1,1))));if(i<0||i>=n){tip.style.display="none";return}
  cur.setAttribute("x1",x(i));cur.setAttribute("x2",x(i));cur.style.display="";tip.innerHTML=`<b>${labels[i]}</b><br>`+series.map(s=>`<span style="color:${s.c}">■</span> ${esc(s.n)}: ${s.v[i]==null?"–":fmt(s.v[i])}`).join("<br>");
  tip.style.display="block";tip.style.left=(e.clientX+14)+"px";tip.style.top=(e.clientY+10)+"px"};
 svg.onmouseleave=()=>{tip.style.display="none";cur.style.display="none"}}
function barChart(el,cats,series,{h=260,horizontal=false}={}){
 const vals=series.flatMap(s=>s.v).filter(v=>v!=null);if(!vals.length){el.innerHTML='<p class="small">Sin datos.</p>';return}
 let lo=Math.min(0,...vals),hi=Math.max(0,...vals);const pad=(hi-lo)*.1||.01;hi+=hi>0?pad:0;lo-=lo<0?pad:0;
 if(horizontal){const rowH=18,ml=Math.min(330,(el.clientWidth||800)*.42),W=el.clientWidth||800,H=cats.length*rowH+30,w=W-ml-60;const x=v=>ml+(v-lo)/(hi-lo)*w;let g="";
  cats.forEach((c,i)=>{const v=series[0].v[i],col=series[0].colors?series[0].colors[i]:series[0].c,yy=10+i*rowH;
   g+=`<text x="${ml-6}" y="${yy+12}" text-anchor="end">${esc(c.length>52?c.slice(0,50)+"…":c)}</text>`;
   if(v!=null){const a=x(Math.min(0,v)),b=x(Math.max(0,v));g+=`<rect x="${a}" y="${yy+2}" width="${Math.max(1,b-a)}" height="${rowH-5}" fill="${col}"><title>${esc(c)}: ${P(v)}</title></rect><text x="${v>=0?b+4:a-4}" y="${yy+12}" text-anchor="${v>=0?"start":"end"}">${P(v)}</text>`}});
  g+=`<line x1="${x(0)}" x2="${x(0)}" y1="6" y2="${H-18}" stroke="#999"/>`;el.innerHTML=`<svg width="${W}" height="${H}">${g}</svg>`;return}
 const W=el.clientWidth||700,H=h,ml=46,mr=10,mt=12,mb=40,w=W-ml-mr,hh=H-mt-mb,y=v=>mt+hh-(v-lo)/(hi-lo)*hh;let g="";
 for(let k=0;k<=4;k++){const v=lo+(hi-lo)*k/4;g+=`<line x1="${ml}" x2="${W-mr}" y1="${y(v)}" y2="${y(v)}" stroke="#eee"/><text x="${ml-5}" y="${y(v)+3}" text-anchor="end">${pf.format(v).replace(",00","")}</text>`}
 const gw=w/cats.length,bw=Math.min(28,gw*.8/series.length);
 cats.forEach((c,i)=>{g+=`<text x="${ml+gw*i+gw/2}" y="${H-24}" text-anchor="middle">${esc(c)}</text>`;
  series.forEach((s,j)=>{const v=s.v[i];if(v==null)return;const x0=ml+gw*i+gw/2-bw*series.length/2+bw*j,a=y(Math.max(0,v)),b=y(Math.min(0,v));
   g+=`<rect x="${x0}" y="${a}" width="${bw-2}" height="${Math.max(1,b-a)}" fill="${s.colors?s.colors[i]:s.c}"><title>${esc(s.n)} · ${esc(c)}: ${P(v)}</title></rect>`})});
 g+=`<line x1="${ml}" x2="${W-mr}" y1="${y(0)}" y2="${y(0)}" stroke="#999"/>`;
 el.innerHTML=`<svg width="${W}" height="${H}">${g}</svg>`+(series.length>1||series[0].n?`<div class="legend">${series.map(s=>`<span><i style="background:${s.c};height:10px"></i>${esc(s.n)}</span>`).join("")}</div>`:"")}
// ---------- tabla de fondos
const COLS=[["f","Fondo","l"],["cat","Categoría","l"],["div","Div.","l"],["vl","Último VL"],["fecha","Fecha"],["mtd",D.curlab],["ytd",D.ytdlab],["m1","1 mes"],["m3","3 meses"],["m6","6 meses"],["a1","1 año"],["a3","3 años anual."],["a5","5 años anual."],["vol","Volat. 1 año"]];
let sortK=null,sortD=-1;
const val=(f,k)=>k in f.r?f.r[k]:k=="f"?nameOf(f):f[k];
$("#fg").innerHTML='<option value="">Todos los grupos</option>'+GROUPS.map(g=>`<option>${esc(g)}</option>`).join("");
function fillCats(){const g=$("#fg").value;const cs=[...new Set(F.filter(f=>!g||f.g==g).map(f=>f.cat))];$("#fc").innerHTML='<option value="">Todas las categorías</option>'+cs.map(c=>`<option>${esc(c)}</option>`).join("")}
function renderTable(){const q=$("#q").value.trim().toUpperCase(),g=$("#fg").value,c=$("#fc").value;
 let xs=F.filter(f=>(!g||f.g==g)&&(!c||f.cat==c)&&(!q||(lab(f)+" "+f.cat+" "+f.ms).toUpperCase().includes(q)));
 $("#tbl thead").innerHTML="<tr>"+COLS.map(([k,t,a])=>`<th class="${a||""}" data-k="${k}">${esc(t)}${sortK==k?(sortD<0?" ▼":" ▲"):""}</th>`).join("")+"</tr>";
 let html="";
 const row=f=>`<tr data-i="${f.isin}"${f.est?' class="est"':""}>`+COLS.map(([k,t,a])=>{const v=val(f,k);
  if(k=="f")return`<td class="l"><b>${esc(v)}</b> <span class="small">${f.isin}</span></td>`;if(a)return`<td class="l">${esc(v)}</td>`;
  if(k=="vl")return`<td>${N2(v)}</td>`;if(k=="fecha")return`<td>${fd(v)}</td>`;return`<td class="${v<0?"neg":""}">${P(v)}</td>`}).join("")+"</tr>";
 if(sortK){xs=[...xs].sort((a,b)=>{const x=val(a,sortK),y=val(b,sortK);if(x==null)return 1;if(y==null)return -1;return(x>y?1:x<y?-1:0)*sortD});html=xs.map(row).join("")}
 else{let gg=null;for(const f of xs){if(f.g!=gg){gg=f.g;html+=`<tr class="grp"><td colspan="${COLS.length}"><span class="tag" style="background:${COL[gg]||"#333"}">&nbsp;</span> ${esc(gg)}</td></tr>`}html+=row(f)}}
 $("#tbl tbody").innerHTML=html;$("#nres").textContent=xs.length+" de "+F.length+" fondos";
 document.querySelectorAll("#tbl th").forEach(th=>th.onclick=()=>{const k=th.dataset.k;if(sortK==k){if(sortD<0)sortD=1;else{sortK=null}}else{sortK=k;sortD=th.classList.contains("l")?1:-1}renderTable()});
 document.querySelectorAll("#tbl tbody tr[data-i]").forEach(tr=>tr.onclick=()=>{openFicha(byIsin[tr.dataset.i]);show("ficha")})}
$("#q").oninput=renderTable;$("#fg").onchange=()=>{fillCats();renderTable()};$("#fc").onchange=renderTable;fillCats();renderTable();
// ---------- ficha
let fPer=36;
function openFicha(f){if(!f)return;$("#fq").value=lab(f);store.set("ficha",f.isin);const st=stats(f);
 const mets=[[D.curlab,"mtd"],[D.ytdlab,"ytd"],["1 mes","m1"],["3 meses","m3"],["6 meses","m6"],["1 año","a1"],["3 años anual.","a3"],["5 años anual.","a5"]];
 $("#fbody").innerHTML=`<div class="card"><div style="display:flex;justify-content:space-between;gap:10px;flex-wrap:wrap"><div><h2 style="margin:0 0 4px;color:var(--dark)">${esc(nameOf(f))}</h2>
 <div class="small">${esc(f.isin)} · ${esc(f.div)} · <span class="tag" style="background:${COL[f.g]||"#333"}">${esc(f.g)}</span> ${esc(f.cat)}${f.ms?" · Morningstar: "+esc(f.ms):""}</div>
 ${f.est?'<div class="small" style="color:var(--neg);margin-top:4px">DATOS ESTIMADOS: '+esc(f.src)+'</div>':""}</div>
 <div style="text-align:right"><div class="small">Último VL</div><b style="font-size:20px">${N2(f.vl)}</b><div class="small">${fd(f.fecha)}</div></div></div>
 <p class="desc">${esc(f.d)}</p></div>
 <div class="kpis" style="margin-bottom:14px">${mets.map(([t,k])=>`<div class="kpi"><span class="small">${esc(t)}</span><b style="color:${f.r[k]<0?"var(--neg)":"var(--dark)"}">${P(f.r[k])||"–"}</b></div>`).join("")}
 <div class="kpi"><span class="small">Volatilidad 1 año</span><b>${P(f.r.vol)||"–"}</b></div></div>
 <div class="grid2"><div class="card"><div style="display:flex;justify-content:space-between;align-items:center"><b>Evolución de 100 €</b><span class="seg" id="fseg">${[["12","1 año"],["36","3 años"],["60","5 años"],["max","Todo"]].map(([k,t])=>`<button data-k="${k}" class="${String(fPer)==k?"on":""}">${t}</button>`).join("")}</span></div><div id="fline"></div><div class="small" id="fdd"></div></div>
 <div class="card"><b>Rentabilidad mensual – últimos 12 meses cerrados</b><div id="fbar"></div></div></div>
 <div class="grid2"><div class="card"><b>Años naturales</b><div id="fyears"></div></div>
 <div class="card"><b>Riesgo (últimos 36 meses)</b><table class="cmp" style="margin-top:6px"><tbody>
 <tr><td>Peor mes</td><td>${P(st.worst)||"–"}</td></tr><tr><td>Mejor mes</td><td>${P(st.best)||"–"}</td></tr><tr><td>Meses en positivo</td><td>${st.pos==null?"–":Math.round(st.pos*100)+" %"}</td></tr>
 <tr><td>Volatilidad 1 año</td><td>${P(f.r.vol)||"–"}</td></tr><tr><td>Rentabilidad / volatilidad 1 año</td><td>${f.r.vol?N2(f.r.a1/f.r.vol):"–"}</td></tr></tbody></table></div></div>`;
 const draw=()=>{const rb=rebase([f],fPer);lineChart($("#fline"),M.slice(rb.start),[{n:nameOf(f),c:COL[f.g]||"#1F6E43",v:rb.series[0]}]);
  const dd=maxDD(rb.series[0]);$("#fdd").textContent=dd==null?"":"Máxima caída en el periodo (cierres de mes): "+P(dd)};draw();
 document.querySelectorAll("#fseg button").forEach(b=>b.onclick=()=>{fPer=b.dataset.k=="max"?"max":+b.dataset.k;document.querySelectorAll("#fseg button").forEach(x=>x.classList.toggle("on",x==b));draw()});
 const m=monthly(f).slice(-12);barChart($("#fbar"),M.slice(-12),[{n:"",c:"#2E8B57",v:m,colors:m.map(v=>v<0?"#C0392B":"#2E8B57")}]);
 barChart($("#fyears"),D.years.slice().reverse(),[{n:"",c:COL[f.g]||"#2E8B57",v:f.y.slice().reverse()}],{h:220})}
$("#fq").onchange=()=>openFicha(find($("#fq").value));
openFicha(byIsin[store.get("ficha","")]||F[0]);
// ---------- comparador
let cPer=60;const slots=store.get("cmp",F.slice(0,4).map(f=>f.isin));
$("#slots").innerHTML=[0,1,2,3].map(j=>`<div><div class="small" style="color:${SC[j]};font-weight:bold">Fondo ${j+1}</div><input list="dl" data-j="${j}" placeholder="Buscar fondo…" style="border-left:5px solid ${SC[j]}"></div>`).join("");
document.querySelectorAll("#slots input").forEach(inp=>{const f=byIsin[slots[inp.dataset.j]];if(f)inp.value=lab(f);
 inp.onchange=()=>{const f=find(inp.value);slots[inp.dataset.j]=f?f.isin:null;if(f)inp.value=lab(f);store.set("cmp",slots);renderCmp()}});
function renderCmp(){const sel=slots.map(i=>byIsin[i]||null);const fs=sel.filter(Boolean);
 if(!fs.length){$("#cbody").innerHTML='<div class="card small">Elige al menos un fondo.</div>';return}
 const st=sel.map(f=>f?stats(f):{});const base=st[0]&&st[0].m;
 const rows=[["Datos"],["ISIN",f=>f.isin],["Grupo",f=>f.g],["Categoría",f=>f.cat],["Divisa",f=>f.div],["Último VL",f=>N2(f.vl)],["Fecha VL",f=>fd(f.fecha)],
  ["Rentabilidad"],[D.curlab,f=>f.r.mtd,"max"],[D.ytdlab,f=>f.r.ytd,"max"],["1 mes",f=>f.r.m1,"max"],["3 meses",f=>f.r.m3,"max"],["6 meses",f=>f.r.m6,"max"],["1 año",f=>f.r.a1,"max"],
  ["3 años (anualizada)",f=>f.r.a3,"max"],["5 años (anualizada)",f=>f.r.a5,"max"],...D.years.map((y,k)=>[y,f=>f.y[k],"max"]),
  ["Riesgo"],["Volatilidad 1 año",f=>f.r.vol,"min"],["Rentabilidad / volatilidad 1 año",f=>f.r.vol?f.r.a1/f.r.vol:null,"max","n"],
  ["Peor mes (36 meses)",(f,j)=>st[j].worst,"max"],["Mejor mes (36 meses)",(f,j)=>st[j].best,"max"],["Meses en positivo (36 meses)",(f,j)=>st[j].pos,"max","int"],
  ["Correlación con el Fondo 1 (36 meses)",(f,j)=>base&&st[j].m?corr(base,st[j].m):null,null,"n"]];
 let h=`<div class="card" style="overflow:auto"><table class="cmp"><thead><tr><th class="l"></th>${sel.map((f,j)=>`<th class="l" style="background:${SC[j]}">${f?esc(nameOf(f)):"Fondo "+(j+1)}</th>`).join("")}</tr></thead><tbody>`;
 for(const [t,fn,best,kind] of rows){if(!fn){h+=`<tr class="sec"><td colspan="5">${t}</td></tr>`;continue}
  const vs=sel.map((f,j)=>f?fn(f,j):null);const nums=vs.filter(v=>typeof v=="number"&&!isNaN(v));
  const bv=best&&nums.length>1?(best=="max"?Math.max(...nums):Math.min(...nums)):null;
  h+=`<tr><td>${esc(t)}</td>`+vs.map(v=>{let s=typeof v=="number"?(kind=="n"?N2(v):kind=="int"?Math.round(v*100)+" %":P(v)):esc(v??"");
   return`<td class="l ${bv!=null&&v===bv?"best":""}${typeof v=="number"&&v<0&&kind!="n"?" neg":""}" style="text-align:${typeof v=="number"?"right":"left"}">${s}</td>`}).join("")+"</tr>"}
 h+=`<tr class="sec"><td colspan="5">Estrategia</td></tr><tr><td></td>${sel.map(f=>`<td class="l desc" style="white-space:normal;vertical-align:top;min-width:200px">${f?esc(f.d):""}</td>`).join("")}</tr></tbody></table>
 <p class="small">Clases USD en dólares (no comparables directamente con las de euros). Celdas vacías = sin historia suficiente.</p></div>
 <div class="card"><div style="display:flex;justify-content:space-between;align-items:center"><b>Evolución de 100 € (desde el primer mes común)</b><span class="seg" id="cseg">${[["12","1 año"],["36","3 años"],["60","5 años"],["max","Todo"]].map(([k,t])=>`<button data-k="${k}" class="${String(cPer)==k?"on":""}">${t}</button>`).join("")}</span></div><div id="cline"></div><div class="small" id="cdd"></div></div>
 <div class="card"><b>Rentabilidad por periodo</b><div id="cbar"></div></div>`;
 $("#cbody").innerHTML=h;
 const draw=()=>{const idx=sel.map((f,j)=>f?j:-1).filter(j=>j>=0);const rb=rebase(idx.map(j=>sel[j]),cPer);
  lineChart($("#cline"),M.slice(rb.start),idx.map((j,k)=>({n:nameOf(sel[j]),c:SC[j],v:rb.series[k]})),{h:320});
  $("#cdd").innerHTML="Máxima caída en el periodo (cierres de mes): "+idx.map((j,k)=>`<span style="color:${SC[j]}">■</span> ${P(maxDD(rb.series[k]))||"–"}`).join(" &nbsp; ")};draw();
 document.querySelectorAll("#cseg button").forEach(b=>b.onclick=()=>{cPer=b.dataset.k=="max"?"max":+b.dataset.k;document.querySelectorAll("#cseg button").forEach(x=>x.classList.toggle("on",x==b));draw()});
 const per=[[D.ytdlab,"ytd"],["1 año","a1"],["3 años anual.","a3"],["5 años anual.","a5"]];const cats=per.map(p=>p[0]).concat(D.years.slice(0,3));
 barChart($("#cbar"),cats,sel.map((f,j)=>f?{n:nameOf(f),c:SC[j],v:per.map(p=>f.r[p[1]]).concat(f.y.slice(0,3))}:null).filter(Boolean),{h:300})}
renderCmp();
// ---------- ranking
const RM=[["ytd",D.ytdlab],["mtd",D.curlab],["m1","1 mes"],["m3","3 meses"],["m6","6 meses"],["a1","1 año"],["a3","3 años anual."],["a5","5 años anual."],["vol","Volatilidad 1 año"]];
$("#rm").innerHTML=RM.map(([k,t])=>`<option value="${k}">${esc(t)}</option>`).join("");$("#rm").value="a1";
$("#rg").innerHTML='<option value="">Todos</option>'+GROUPS.map(g=>`<option>${esc(g)}</option>`).join("");
function renderRank(){const k=$("#rm").value,g=$("#rg").value;const xs=F.filter(f=>(!g||f.g==g)&&f.r[k]!=null).sort((a,b)=>b.r[k]-a.r[k]);
 barChart($("#rbody"),xs.map(f=>nameOf(f)),[{n:"",c:"#2E8B57",v:xs.map(f=>f.r[k]),colors:xs.map(f=>COL[f.g]||"#2E8B57")}],{horizontal:true});
 $("#rbody").insertAdjacentHTML("beforeend",`<div class="legend">${GROUPS.map(g=>`<span><i style="background:${COL[g]};height:10px"></i>${esc(g)}</span>`).join("")}</div>`)}
$("#rm").onchange=renderRank;$("#rg").onchange=renderRank;renderRank();
// ---------- notas
$("#nbody").innerHTML=`<h3 style="margin-top:0">Cómo usar esta app</h3><p>Es un único archivo: guárdalo en tu ordenador o en una carpeta compartida y ábrelo con doble clic (Edge, Chrome…). Funciona sin internet y no envía datos a ningún sitio. Cada mes llega una versión nueva en el correo de la Lista AAA: sustituye la anterior.</p>
<h3>Datos</h3><p>${esc(D.sub)}</p><p>Fuente principal: FT Markets (valor liquidativo diario). Contraste con Finect, Morningstar y quefondos.com (ver el Excel completo). Rentabilidad mensual = VL del último día hábil del mes / VL del último día hábil del mes anterior − 1; clases de acumulación, rentabilidad neta de comisiones de gestión. 3 y 5 años anualizados. Volatilidad 1 año = desviación típica de las 12 últimas rentabilidades mensuales × √12. Máxima caída: sobre cierres de mes del periodo del gráfico.</p>
<p>Filas en naranja: 4 clases EUR estimadas a partir de su clase USD con el tipo de cambio del BCE. Clases USD en dólares.</p>
<p class="small">Rentabilidades pasadas no garantizan rentabilidades futuras. Información orientativa para uso interno; las descripciones son un resumen propio y no sustituyen al folleto ni al KID.</p>`;
window.addEventListener("resize",()=>{clearTimeout(window._rz);window._rz=setTimeout(()=>{openFicha(find($("#fq").value));renderCmp();renderRank()},200)});
document.querySelectorAll("nav button").forEach(b=>b.addEventListener("click",()=>setTimeout(()=>{if(b.dataset.p=="ficha")openFicha(find($("#fq").value));if(b.dataset.p=="comparador")renderCmp();if(b.dataset.p=="ranking")renderRank()},0)));
</script></body></html>"""
open(OUT, "w", encoding="utf8").write(HTML.replace("/*DATA*/", datos))
print("app ok", OUT, len(funds), "fondos")
