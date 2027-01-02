"""Genera la app de consulta (un único archivo HTML, sin conexiones externas) a partir del Excel completo
YA recalculado. Uso: python build_app.py <Completo.xlsx> <salida.html>
Los logos (carpeta logos/) se incrustan en el propio archivo: la app no descarga nada de internet."""
import base64, json, os, sys, datetime as dt
from openpyxl import load_workbook
from desc_short import SHORT

SRC, OUT = sys.argv[1], sys.argv[2]
HERE = os.path.dirname(os.path.abspath(__file__))
wb = load_workbook(SRC, data_only=True)
R, V, E = wb["Resumen"], wb["VL fin de mes"], wb["Estrategias"]
num = lambda v: round(v, 8) if isinstance(v, (int, float)) else None


def b64(nombre):
    p = os.path.join(HERE, "logos", nombre)
    return "data:image/png;base64," + base64.b64encode(open(p, "rb").read()).decode() if os.path.exists(p) else ""


MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]
months = []; c = 7
while isinstance(V.cell(6, c).value, str) and V.cell(6, c).value[:3] in MESES and len(V.cell(6, c).value) == 6:
    months.append(V.cell(6, c).value); c += 1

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
<title>Lista AAA · Consulta de fondos · Caja Rural de Asturias</title>
<link rel="icon" href="__FAV__">
<style>
:root{color-scheme:light;
 --brand:#00603D;--brand-d:#004a2f;--brand-y:#F7CE10;--bg:#F3F5F4;--card:#ffffff;--txt:#191919;--mut:#666666;--line:#E3E8E5;
 --grid:#e7e7e7;--axis:#c2c2c2;--hover:#EEF5F1;--head:#00603D;--headtxt:#ffffff;--grp:#E6EFEA;--grptxt:#00603D;--estbg:#FCE9DC;
 --neg:#C62828;--pos:#006c10;--bestbg:#D7F0DC;--besttxt:#0b5d1e;--ring:rgba(11,11,11,.10);--shadow:0 1px 2px rgba(0,0,0,.05),0 4px 14px rgba(0,0,0,.04);
 --s1:#257de0;--s2:#f47230;--s3:#00b894;--s4:#f2a600;--s5:#ee7fac;
 --hpos:37 125 224;--hneg:236 70 71;--hmid:#efefef;--onhue:#ffffff}
@media (prefers-color-scheme:dark){:root:where(:not([data-theme="light"])){color-scheme:dark;
 --brand:#0b6e47;--brand-d:#0a3d2a;--bg:#0b0b0b;--card:#191919;--txt:#efefef;--mut:#9c9c9c;--line:#2c2c2c;--grid:#303030;--axis:#474747;
 --hover:#1f2a24;--head:#123d2b;--grp:#16261e;--grptxt:#8fd3ae;--estbg:#3a2a1f;--neg:#ff7b7b;--pos:#53c556;--bestbg:#17402a;--besttxt:#8fe3a8;
 --ring:rgba(255,255,255,.10);--shadow:none;--s1:#338ced;--s2:#e76624;--s3:#00a888;--s4:#d28e05;--s5:#e24d8b;--hpos:51 140 237;--hneg:235 98 99;--hmid:#383838}}
:root[data-theme="dark"]{color-scheme:dark;
 --brand:#0b6e47;--brand-d:#0a3d2a;--bg:#0b0b0b;--card:#191919;--txt:#efefef;--mut:#9c9c9c;--line:#2c2c2c;--grid:#303030;--axis:#474747;
 --hover:#1f2a24;--head:#123d2b;--grp:#16261e;--grptxt:#8fd3ae;--estbg:#3a2a1f;--neg:#ff7b7b;--pos:#53c556;--bestbg:#17402a;--besttxt:#8fe3a8;
 --ring:rgba(255,255,255,.10);--shadow:none;--s1:#338ced;--s2:#e76624;--s3:#00a888;--s4:#d28e05;--s5:#e24d8b;--hpos:51 140 237;--hneg:235 98 99;--hmid:#383838}
*{box-sizing:border-box}
body{margin:0;font-family:system-ui,-apple-system,"Segoe UI",Arial,sans-serif;background:var(--bg);color:var(--txt);font-size:13px}
header.top{background:var(--brand);color:#fff;padding:12px 22px;display:flex;align-items:center;gap:16px;border-bottom:4px solid var(--brand-y)}
header.top img{height:46px;width:auto}
header.top .t1{font-size:12px;letter-spacing:.06em;text-transform:uppercase;opacity:.9;font-weight:600}
header.top h1{margin:1px 0 2px;font-size:21px;font-weight:700;letter-spacing:.01em}
header.top p{margin:0;font-size:11px;opacity:.85}
header.top .sp{flex:1}
.hbtn{background:rgba(255,255,255,.12);color:#fff;border:1px solid rgba(255,255,255,.35);border-radius:6px;padding:6px 10px;font:inherit;font-size:12px;cursor:pointer;white-space:nowrap}
.hbtn:hover{background:rgba(255,255,255,.22)}
nav{display:flex;gap:2px;background:var(--card);border-bottom:1px solid var(--line);padding:0 14px;position:sticky;top:0;z-index:6;overflow-x:auto;scrollbar-width:thin}
nav button{border:0;background:none;padding:12px 13px 10px;font:inherit;font-size:13px;cursor:pointer;color:var(--mut);border-bottom:3px solid transparent;white-space:nowrap}
nav button:hover{color:var(--txt)}
nav button.on{color:var(--txt);font-weight:700;border-bottom-color:var(--brand-y)}
main{padding:16px 22px;max-width:1500px;margin:0 auto}.panel{display:none}.panel.on{display:block}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:14px 16px;margin-bottom:14px;box-shadow:var(--shadow)}
.card h3{margin:0 0 8px;font-size:14px}
.tools{display:flex;gap:10px;flex-wrap:wrap;align-items:center;margin-bottom:12px}
.tools .sp{flex:1}
input,select{font:inherit;padding:6px 9px;border:1px solid var(--line);border-radius:6px;background:var(--card);color:var(--txt)}
input:focus,select:focus{outline:2px solid var(--brand-y);outline-offset:0}
input[type=search]{min-width:260px}
label.chk{display:inline-flex;gap:6px;align-items:center;cursor:pointer;color:var(--mut)}
.btn{border:1px solid var(--line);background:var(--card);color:var(--txt);border-radius:6px;padding:6px 11px;font:inherit;font-size:12px;cursor:pointer;white-space:nowrap}
.btn:hover{border-color:var(--brand);color:var(--brand)}
:root[data-theme="dark"] .btn:hover{color:var(--grptxt);border-color:var(--grptxt)}
table{border-collapse:collapse;width:100%}
th,td{padding:6px 8px;border-bottom:1px solid var(--line);text-align:right;white-space:nowrap;font-variant-numeric:tabular-nums}
th{background:var(--head);color:var(--headtxt);font-weight:600;font-size:12px;position:sticky;top:0;z-index:2;cursor:pointer;user-select:none}
th.l,td.l{text-align:left}
tbody tr[data-i]:hover{background:var(--hover);cursor:pointer}
td.neg,span.neg{color:var(--neg)}
tr.grp td{background:var(--grp);font-weight:700;color:var(--grptxt);text-align:left;cursor:default}
tr.est{background:var(--estbg)}
.small{font-size:11px;color:var(--mut)}
.dot{display:inline-block;width:10px;height:10px;border-radius:3px;vertical-align:-1px;margin-right:6px}
.star{border:0;background:none;cursor:pointer;font-size:15px;line-height:1;color:var(--axis);padding:0 2px}
.star.on{color:#e0a800}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(138px,1fr));gap:12px;margin-bottom:14px}
.kpi{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:11px 14px;box-shadow:var(--shadow)}
.kpi .k{font-size:11px;color:var(--mut)}
.kpi b{display:block;font-size:21px;margin-top:4px;font-weight:700}
.kpi .s{font-size:11px;color:var(--mut);margin-top:2px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.grid2{display:grid;grid-template-columns:1fr 1fr;gap:14px}.grid3{display:grid;grid-template-columns:repeat(3,1fr);gap:14px}
@media(max-width:1000px){.grid3{grid-template-columns:1fr 1fr}}
@media(max-width:900px){.grid2,.grid3{grid-template-columns:1fr}}
.seg{display:inline-flex}.seg button{border:1px solid var(--line);background:var(--card);color:var(--txt);padding:4px 10px;cursor:pointer;font:inherit;font-size:12px;margin-left:-1px}
.seg button.on{background:var(--brand);color:#fff;border-color:var(--brand)}
.seg button:first-child{border-radius:6px 0 0 6px}.seg button:last-child{border-radius:0 6px 6px 0}
.cmp th{position:static}.cmp td:first-child{text-align:left;color:var(--mut)}
table.cmpw{table-layout:fixed;min-width:760px}.cmpw th{white-space:normal;vertical-align:bottom;line-height:1.3}.cmpw td{white-space:normal}
.cmpw col.c0{width:230px}
td.best{background:var(--bestbg);color:var(--besttxt);font-weight:700}
tr.sec td{background:var(--grp)!important;font-weight:700;color:var(--grptxt)!important;text-align:left}
svg{display:block;max-width:100%}svg text{font-family:inherit;font-size:10.5px;fill:var(--mut)}
.gl{stroke:var(--grid)}.ax{stroke:var(--axis)}
.legend{display:flex;gap:14px;flex-wrap:wrap;font-size:11.5px;margin-top:6px;color:var(--mut)}
.legend span{cursor:default}.legend i{display:inline-block;width:12px;height:12px;border-radius:3px;margin-right:6px;vertical-align:-2px}
.legend .off{opacity:.35}
.desc{line-height:1.5;font-size:12.5px}
.slots{display:grid;grid-template-columns:repeat(4,1fr);gap:10px}
@media(max-width:900px){.slots{grid-template-columns:1fr 1fr}}.slots input{width:100%}
.tip{position:fixed;pointer-events:none;background:var(--card);color:var(--txt);border:1px solid var(--line);border-radius:7px;padding:7px 9px;font-size:11.5px;box-shadow:0 4px 14px rgba(0,0,0,.18);display:none;z-index:30;max-width:340px;line-height:1.45}
.hm{border-collapse:separate;border-spacing:2px}.hm td,.hm th{border:0;padding:4px 5px;font-size:10.5px;border-radius:3px}
.hm th{position:sticky;top:0;background:var(--card);color:var(--mut);font-weight:600;cursor:default;z-index:3}
.hm td.nm{position:sticky;left:0;background:var(--card);text-align:left;z-index:2;max-width:300px;overflow:hidden;text-overflow:ellipsis;font-size:11.5px;color:var(--txt)}
.hm tr[data-i]:hover td.nm{color:var(--brand);text-decoration:underline}
:root[data-theme="dark"] .hm tr[data-i]:hover td.nm{color:var(--grptxt)}
.hm td.c{min-width:44px;text-align:center}
.hm tr.grp td{background:var(--grp);font-size:11.5px;position:sticky;left:0}
.scale{display:flex;align-items:center;gap:6px;font-size:11px;color:var(--mut)}
.scale .bar{width:180px;height:10px;border-radius:3px;background:linear-gradient(90deg,rgb(var(--hneg)),var(--hmid),rgb(var(--hpos)))}
.list{width:100%}.list td{border-bottom:1px solid var(--line);padding:6px 4px}.list tr[data-i]:hover{background:var(--hover);cursor:pointer}
.gloss dt{font-weight:700;margin-top:10px;color:var(--grptxt)}.gloss dd{margin:3px 0 0 0;line-height:1.5}
.printhead{display:none}
footer{font-size:11px;color:var(--mut);padding:10px 22px 26px;max-width:1500px;margin:0 auto}
@media(max-width:700px){header.top{padding:10px 14px;gap:10px}header.top img{height:34px}header.top h1{font-size:17px}header.top p{display:none}
 main{padding:12px}input[type=search]{min-width:0;width:100%}.hbtn{padding:5px 8px}.kpi b{font-size:18px}}
@media print{
 :root,:root[data-theme="dark"]{color-scheme:light;--bg:#fff;--card:#fff;--txt:#191919;--mut:#555;--line:#ddd;--grid:#e7e7e7;--axis:#c2c2c2;--head:#00603D;--grp:#E6EFEA;--grptxt:#00603D;
  --estbg:#FCE9DC;--neg:#C62828;--pos:#006c10;--bestbg:#D7F0DC;--besttxt:#0b5d1e;--shadow:none;--s1:#257de0;--s2:#f47230;--s3:#00b894;--s4:#f2a600;--s5:#ee7fac;--hpos:37 125 224;--hneg:236 70 71;--hmid:#efefef}
 *{-webkit-print-color-adjust:exact;print-color-adjust:exact}
 header.top,nav,.tools,.seg,.noprint,footer,.star{display:none!important}.printhead .r{max-width:62%}
 body{font-size:11px}main{padding:0;max-width:none}.card{break-inside:avoid;box-shadow:none}
 .printhead{display:flex;justify-content:space-between;align-items:center;border-bottom:3px solid #F7CE10;padding-bottom:8px;margin-bottom:12px}
 .printhead img{height:40px}.printhead .r{text-align:right;font-size:10px;color:#555}
 .printfoot{display:block!important;font-size:9px;color:#666;margin-top:10px}
 th{position:static}.grid2{grid-template-columns:1fr 1fr}@page{size:A4;margin:12mm}}
.printfoot{display:none}
</style></head><body>
<header class="top"><img src="__ESP__" alt=""><div><div class="t1">Caja Rural de Asturias</div><h1>Lista AAA · Consulta de fondos</h1><p id="sub"></p></div>
<span class="sp"></span><button class="hbtn" id="theme" title="Cambiar entre modo claro y oscuro"></button></header>
<nav><button data-p="inicio" class="on">Inicio</button><button data-p="fondos">Fondos</button><button data-p="ficha">Ficha del fondo</button><button data-p="comparador">Comparador</button><button data-p="mapa">Mapa de calor</button><button data-p="riesgo">Rentabilidad–riesgo</button><button data-p="ranking">Ranking</button><button data-p="glosario">Glosario y notas</button></nav>
<main>
<div class="printhead"><img src="__HZ__" alt="Caja Rural de Asturias"><div class="r"><b>Lista AAA</b><br><span id="phsub"></span></div></div>
<section id="inicio" class="panel on"><div id="ibody"></div></section>
<section id="fondos" class="panel">
 <div class="tools"><input type="search" id="q" placeholder="Buscar por nombre, ISIN o categoría…"><select id="fg"></select><select id="fc"></select>
 <label class="chk"><input type="checkbox" id="ffav"> Solo favoritos ★</label><span class="small" id="nres"></span><span class="sp"></span>
 <button class="btn" id="xfondos">Exportar a Excel</button></div>
 <div class="card" style="padding:0;overflow:auto;max-height:76vh"><table id="tbl"><thead></thead><tbody></tbody></table></div>
 <p class="small">Pulsa en un fondo para ver su ficha y en una cabecera para ordenar. ★ marca tus favoritos (se guardan en este ordenador). Filas en naranja: datos estimados. Clases USD en dólares.</p>
</section>
<section id="ficha" class="panel">
 <div class="tools"><input id="fq" list="dl" placeholder="Escribe para buscar un fondo…" style="min-width:min(440px,100%)"><span class="sp"></span>
 <button class="btn" id="pficha">Imprimir / PDF</button></div>
 <div id="fbody"></div>
</section>
<section id="comparador" class="panel">
 <div class="card noprint"><div class="small" style="margin-bottom:8px">Elige hasta 4 fondos (escribe parte del nombre o el ISIN). Se recuerdan para la próxima vez. En verde, el mejor valor de cada fila.</div>
 <div class="slots" id="slots"></div>
 <div class="tools" style="margin:10px 0 0"><span class="sp"></span><button class="btn" id="xcmp">Exportar a Excel</button><button class="btn" id="pcmp">Imprimir / PDF</button></div></div>
 <div id="cbody"></div>
</section>
<section id="mapa" class="panel">
 <div class="tools"><span class="seg" id="mseg"></span><select id="mg"></select><label class="chk"><input type="checkbox" id="mfav"> Solo favoritos ★</label>
 <label class="chk"><input type="checkbox" id="mval" checked> Mostrar cifras</label><span class="sp"></span>
 <span class="scale"><span id="slo"></span><span class="bar"></span><span id="shi"></span></span></div>
 <div class="card" style="padding:8px;overflow:auto;max-height:78vh"><div id="mbody"></div></div>
 <p class="small">Rentabilidad de cada mes cerrado (VL fin de mes / VL fin del mes anterior − 1). Azul = mes positivo, rojo = negativo; cuanto más intenso, mayor. Pulsa en un fondo para ver su ficha.</p>
</section>
<section id="riesgo" class="panel">
 <div class="tools"><label>Rentabilidad <select id="sy"></select></label><select id="sg"></select><label class="chk"><input type="checkbox" id="sfav"> Rotular favoritos ★</label></div>
 <div class="card"><div id="sbody"></div></div>
 <p class="small">Cada punto es un fondo: a la derecha, más volátil (más riesgo); arriba, más rentable. Las líneas discontinuas marcan la mediana de los fondos mostrados: arriba a la izquierda quedan los que han dado más rentabilidad con menos riesgo. Pulsa en un punto para abrir su ficha; pulsa en la leyenda para ocultar o mostrar un grupo.</p>
</section>
<section id="ranking" class="panel">
 <div class="tools"><label>Ordenar por <select id="rm"></select></label><label>Grupo <select id="rg"></select></label></div>
 <div class="card" id="rbody"></div>
</section>
<section id="glosario" class="panel"><div class="grid2"><div class="card desc" id="gbody"></div><div class="card desc" id="nbody"></div></div></section>
<div class="printfoot">Rentabilidades pasadas no garantizan rentabilidades futuras. Información orientativa; las descripciones son un resumen propio y no sustituyen al folleto ni al documento de datos fundamentales (KID). <span id="pfdate"></span></div>
</main>
<footer>Caja Rural de Asturias · Lista AAA. Rentabilidades pasadas no garantizan rentabilidades futuras. Información orientativa para uso interno; las descripciones son un resumen propio y no sustituyen al folleto ni al KID.</footer>
<datalist id="dl"></datalist><div class="tip" id="tip"></div>
<script>
const D=/*DATA*/;
const F=D.funds, M=D.months, NM=M.length;
const GROUPS=[...new Set(F.map(f=>f.g))];
const GC=Object.fromEntries(GROUPS.map((g,i)=>[g,`var(--s${Math.min(i,4)+1})`]));
const SHAPES=["circle","square","triangle","diamond","cross"];
const SC=["var(--s1)","var(--s2)","var(--s3)","var(--s4)"];
const $=s=>document.querySelector(s), $$=s=>[...document.querySelectorAll(s)];
const esc=s=>String(s??"").replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
const pf=new Intl.NumberFormat("es-ES",{style:"percent",minimumFractionDigits:2,maximumFractionDigits:2});
const P=v=>v==null||isNaN(v)?"":pf.format(v), N2=(v,d=2)=>v==null||isNaN(v)?"":v.toLocaleString("es-ES",{minimumFractionDigits:d,maximumFractionDigits:d});
const fd=s=>s?s.split("-").reverse().join("/"):"";
const lab=f=>`${f.f} ${f.cl} · ${f.isin}`, nameOf=f=>`${f.f} ${f.cl}`;
const byLab=Object.fromEntries(F.map(f=>[lab(f),f])), byIsin=Object.fromEntries(F.map(f=>[f.isin,f]));
const find=t=>{t=(t||"").trim();if(!t)return null;if(byLab[t])return byLab[t];const u=t.toUpperCase();return byIsin[u]||F.find(f=>lab(f).toUpperCase().includes(u))||null};
const mean=a=>{a=a.filter(v=>v!=null&&!isNaN(v));return a.length?a.reduce((s,x)=>s+x,0)/a.length:null};
const median=a=>{a=a.filter(v=>v!=null).sort((x,y)=>x-y);if(!a.length)return null;const m=a.length>>1;return a.length%2?a[m]:(a[m-1]+a[m])/2};
const store={get(k,d){try{return JSON.parse(localStorage.getItem("aaa_"+k))??d}catch(e){return d}},set(k,v){try{localStorage.setItem("aaa_"+k,JSON.stringify(v))}catch(e){}}};
$("#sub").textContent=D.sub+" · Archivo generado el "+D.generado+".";
$("#phsub").textContent=D.sub;$("#pfdate").textContent="Datos: "+D.sub+". Generado el "+D.generado+".";
$("#dl").innerHTML=F.map(f=>`<option value="${esc(lab(f))}">`).join("");
// ---------- tema claro / oscuro
const isDark=()=>{const t=document.documentElement.dataset.theme;return t?t=="dark":matchMedia("(prefers-color-scheme: dark)").matches};
function paintTheme(){$("#theme").textContent=isDark()?"☀ Modo claro":"☾ Modo oscuro"}
{const t=store.get("theme",null);if(t)document.documentElement.dataset.theme=t;paintTheme()}
$("#theme").onclick=()=>{const t=isDark()?"light":"dark";document.documentElement.dataset.theme=t;store.set("theme",t);paintTheme()};
// ---------- favoritos
let FAV=new Set(store.get("fav",[]));
const isFav=f=>FAV.has(f.isin);
function toggleFav(isin){FAV.has(isin)?FAV.delete(isin):FAV.add(isin);store.set("fav",[...FAV]);rerender()}
const starBtn=f=>`<button class="star${isFav(f)?" on":""}" data-fav="${f.isin}" title="${isFav(f)?"Quitar de favoritos":"Añadir a favoritos"}">${isFav(f)?"★":"☆"}</button>`;
document.addEventListener("click",e=>{const b=e.target.closest("[data-fav]");if(b){e.stopPropagation();toggleFav(b.dataset.fav)}},true);
// ---------- tooltip común (cualquier elemento con data-tip)
const tip=$("#tip");
function showTip(html,e){tip.innerHTML=html;tip.style.display="block";const w=tip.offsetWidth,h=tip.offsetHeight;
 let x=e.clientX+14,y=e.clientY+12;if(x+w>innerWidth-6)x=e.clientX-w-14;if(y+h>innerHeight-6)y=e.clientY-h-12;tip.style.left=x+"px";tip.style.top=y+"px"}
const hideTip=()=>tip.style.display="none";
document.addEventListener("mousemove",e=>{if(e.target.closest("svg.lc"))return;const t=e.target.closest("[data-tip]");if(t)showTip(t.dataset.tip,e);else hideTip()});
// ---------- pestañas
let cur="inicio";
$$("nav button").forEach(b=>b.onclick=()=>show(b.dataset.p));
function show(p){cur=p;$$("nav button").forEach(x=>x.classList.toggle("on",x.dataset.p==p));$$(".panel").forEach(x=>x.classList.toggle("on",x.id==p));window.scrollTo(0,0);hideTip();render(p)}
function render(p){({inicio:renderHome,fondos:renderTable,ficha:()=>openFicha(find($("#fq").value)),comparador:renderCmp,mapa:renderHeat,riesgo:renderScatter,ranking:renderRank,glosario:()=>{}})[p]()}
const rerender=()=>render(cur);
function openFund(f){if(!f)return;$("#fq").value=lab(f);show("ficha")}
document.addEventListener("click",e=>{const r=e.target.closest("[data-open]");if(r)openFund(byIsin[r.dataset.open])});
// ---------- series (cierres de mes)
const monthly=f=>{const r=[];for(let i=1;i<NM;i++){const a=f.v[i-1],b=f.v[i];r.push(a!=null&&b!=null?b/a-1:null)}return r};
function stats(f){const m=monthly(f).slice(-36);const ok=m.filter(x=>x!=null);if(ok.length<36)return{};
 return{worst:Math.min(...ok),best:Math.max(...ok),pos:ok.filter(x=>x>0).length/36,m}}
function corr(a,b){const n=a.length;if(!a||!b||n<2)return null;const ma=a.reduce((s,x)=>s+x,0)/n,mb=b.reduce((s,x)=>s+x,0)/n;let sab=0,sa=0,sb=0;
 for(let i=0;i<n;i++){sab+=(a[i]-ma)*(b[i]-mb);sa+=(a[i]-ma)**2;sb+=(b[i]-mb)**2}return sab/Math.sqrt(sa*sb)}
function windowStart(n){return n=="max"?0:Math.max(0,NM-1-n)}
function rebase(fs,n){let s=windowStart(n);for(const f of fs){let k=s;while(k<NM&&f.v[k]==null)k++;s=Math.max(s,k)}
 if(s>=NM-1)return{start:s,series:fs.map(()=>[])};
 return{start:s,series:fs.map(f=>f.v.slice(s).map(x=>x==null?null:x/f.v[s]*100))}}
function maxDD(vals){let mx=-Infinity,dd=0,any=false;for(const v of vals){if(v==null)continue;any=true;mx=Math.max(mx,v);dd=Math.min(dd,v/mx-1)}return any?dd:null}
function ticks(lo,hi,n=5){const span=hi-lo||1,raw=span/n,p=Math.pow(10,Math.floor(Math.log10(raw))),st=[1,2,2.5,5,10].map(k=>k*p).find(k=>k>=raw);
 const out=[];for(let v=Math.ceil(lo/st)*st;v<=hi+st*1e-9;v+=st)out.push(+v.toFixed(12));return out}
const W0=el=>Math.max(320,el.clientWidth||800);
// ---------- gráfico de líneas (cruz + tooltip)
function lineChart(el,labels,series,{h=280,fmt=v=>N2(v,1)}={}){
 const W=W0(el),H=h,ml=46,mr=14,mt=12,mb=26,w=W-ml-mr,hh=H-mt-mb;const all=series.flatMap(s=>s.v).filter(v=>v!=null);
 if(!all.length){el.innerHTML='<p class="small">Sin datos suficientes para este periodo.</p>';return}
 let lo=Math.min(...all),hi=Math.max(...all);const pad=(hi-lo)*.08||1;lo-=pad;hi+=pad;const n=labels.length;
 const x=i=>ml+(n<2?w/2:i*w/(n-1)),y=v=>mt+hh-(v-lo)/(hi-lo)*hh;let g="";
 for(const v of ticks(lo,hi,4))g+=`<line class="gl" x1="${ml}" x2="${W-mr}" y1="${y(v)}" y2="${y(v)}"/><text x="${ml-6}" y="${y(v)+3}" text-anchor="end">${fmt(v)}</text>`;
 const step=Math.max(1,Math.ceil(n/(W/70)));for(let i=0;i<n;i+=step)g+=`<text x="${x(i)}" y="${H-8}" text-anchor="${x(i)>W-mr-24?"end":x(i)<ml+20?"start":"middle"}">${labels[i]}</text>`;
 for(const s of series){let d="",pen=false;s.v.forEach((v,i)=>{if(v==null){pen=false;return}d+=(pen?"L":"M")+x(i).toFixed(1)+","+y(v).toFixed(1);pen=true});
  g+=`<path d="${d}" fill="none" style="stroke:${s.c}" stroke-width="2" stroke-linejoin="round"/>`}
 el.innerHTML=`<svg class="lc" viewBox="0 0 ${W} ${H}" width="100%">${g}<line class="cur ax" y1="${mt}" y2="${mt+hh}" stroke-dasharray="3" style="display:none"/>`+
  series.map(s=>`<circle class="pt" r="4" style="fill:${s.c};stroke:var(--card);stroke-width:2;display:none"/>`).join("")+
  `<rect x="${ml}" y="${mt}" width="${w}" height="${hh}" fill="transparent"/></svg>`+
  (series.length>1?`<div class="legend">${series.map(s=>`<span><i style="background:${s.c}"></i>${esc(s.n)}</span>`).join("")}</div>`:"");
 const svg=el.querySelector("svg"),cl=svg.querySelector(".cur"),pts=[...svg.querySelectorAll(".pt")];
 svg.onmousemove=e=>{const b=svg.getBoundingClientRect(),sc=W/b.width;const i=Math.round(((e.clientX-b.left)*sc-ml)/(w/Math.max(n-1,1)));
  if(i<0||i>=n){hideTip();return}cl.setAttribute("x1",x(i));cl.setAttribute("x2",x(i));cl.style.display="";
  series.forEach((s,k)=>{const v=s.v[i];if(v==null){pts[k].style.display="none";return}pts[k].setAttribute("cx",x(i));pts[k].setAttribute("cy",y(v));pts[k].style.display=""});
  showTip(`<b>${labels[i]}</b><br>`+series.map(s=>`<span style="color:${s.c}">■</span> ${esc(s.n)}: <b>${s.v[i]==null?"–":fmt(s.v[i])}</b>`).join("<br>"),e)};
 svg.onmouseleave=()=>{hideTip();cl.style.display="none";pts.forEach(p=>p.style.display="none")}}
// ---------- barras (verticales agrupadas u horizontales)
function barChart(el,cats,series,{h=260,horizontal=false,open=null}={}){
 const vals=series.flatMap(s=>s.v).filter(v=>v!=null);if(!vals.length){el.innerHTML='<p class="small">Sin datos.</p>';return}
 let lo=Math.min(0,...vals),hi=Math.max(0,...vals);const pad=(hi-lo)*.1||.01;hi+=hi>0?pad:0;lo-=lo<0?pad:0;
 if(horizontal){const rowH=20,W=W0(el),ml=Math.min(340,W*.42),H=cats.length*rowH+16,w=W-ml-64;const x=v=>ml+(v-lo)/(hi-lo)*w;let g="";
  cats.forEach((c,i)=>{const v=series[0].v[i],col=series[0].colors?series[0].colors[i]:series[0].c,yy=6+i*rowH,op=open?` data-open="${open[i]}" style="cursor:pointer"`:"";
   const t=`data-tip="${esc("<b>"+esc(c)+"</b><br>"+P(v))}"`;
   g+=`<g${op} ${t}><rect x="0" y="${yy}" width="${W}" height="${rowH}" fill="transparent"/><text x="${ml-8}" y="${yy+14}" text-anchor="end" style="fill:var(--txt)">${esc(c.length>54?c.slice(0,52)+"…":c)}</text>`;
   if(v!=null){const a=x(Math.min(0,v)),b=x(Math.max(0,v));g+=`<rect x="${a}" y="${yy+3}" width="${Math.max(1,b-a)}" height="${rowH-6}" rx="3" style="fill:${col}"/><text x="${v>=0?b+5:a-5}" y="${yy+14}" text-anchor="${v>=0?"start":"end"}">${P(v)}</text>`}g+="</g>"});
  g+=`<line class="ax" x1="${x(0)}" x2="${x(0)}" y1="2" y2="${H-8}"/>`;el.innerHTML=`<svg viewBox="0 0 ${W} ${H}" width="100%">${g}</svg>`;return}
 const W=W0(el),H=h,ml=50,mr=10,mt=14,mb=40,w=W-ml-mr,hh=H-mt-mb,y=v=>mt+hh-(v-lo)/(hi-lo)*hh;let g="";
 for(const v of ticks(lo,hi,4))g+=`<line class="gl" x1="${ml}" x2="${W-mr}" y1="${y(v)}" y2="${y(v)}"/><text x="${ml-6}" y="${y(v)+3}" text-anchor="end">${pf.format(v).replace(",00","")}</text>`;
 const gw=w/cats.length,bw=Math.min(30,gw*.78/series.length);
 const lst=Math.max(1,Math.ceil(46/gw));
 cats.forEach((c,i)=>{if((cats.length-1-i)%lst==0)g+=`<text x="${ml+gw*i+gw/2}" y="${H-24}" text-anchor="middle">${esc(c)}</text>`;
  series.forEach((s,j)=>{const v=s.v[i];if(v==null)return;const x0=ml+gw*i+gw/2-bw*series.length/2+bw*j,a=y(Math.max(0,v)),b=y(Math.min(0,v));
   g+=`<rect x="${x0+1}" y="${a}" width="${bw-2}" height="${Math.max(1,b-a)}" rx="3" style="fill:${s.colors?s.colors[i]:s.c}" data-tip="${esc((s.n?"<b>"+esc(s.n)+"</b><br>":"")+esc(c)+": <b>"+P(v)+"</b>")}"/>`})});
 g+=`<line class="ax" x1="${ml}" x2="${W-mr}" y1="${y(0)}" y2="${y(0)}"/>`;
 el.innerHTML=`<svg viewBox="0 0 ${W} ${H}" width="100%">${g}</svg>`+(series.length>1?`<div class="legend">${series.map(s=>`<span><i style="background:${s.c}"></i>${esc(s.n)}</span>`).join("")}</div>`:"")}
// ---------- exportar (CSV con ; y coma decimal: Excel en español lo abre directamente)
const xp=v=>v==null||isNaN(v)?"":(v*100).toFixed(2).replace(".",","), xn=(v,d=4)=>v==null||isNaN(v)?"":v.toFixed(d).replace(".",",");
function downloadCSV(name,rows){const s="\ufeff"+rows.map(r=>r.map(c=>{c=c==null?"":String(c);return/[;"\n]/.test(c)?'"'+c.replace(/"/g,'""')+'"':c}).join(";")).join("\r\n");
 const a=document.createElement("a");a.href=URL.createObjectURL(new Blob([s],{type:"text/csv;charset=utf-8"}));a.download=name;document.body.appendChild(a);a.click();setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove()},800)}
const fileTag=()=>D.generado.replace(/\//g,"-");
// ---------- INICIO
function renderHome(){
 // a primeros de mes (web diaria) aún no hay datos del mes en curso: se usa el último mes
 const mk=F.some(f=>f.r.mtd!=null)?"mtd":"m1",ML=mk=="mtd"?D.curlab:"Último mes";
 const withM=F.filter(f=>f.r[mk]!=null).sort((a,b)=>b.r[mk]-a.r[mk]), withY=F.filter(f=>f.r.ytd!=null).sort((a,b)=>b.r.ytd-a.r.ytd);
 const posY=withY.filter(f=>f.r.ytd>0).length, posM=withM.filter(f=>f.r[mk]>0).length;
 const best=withM[0],worst=withM[withM.length-1];
 const kpi=(k,v,s,neg)=>`<div class="kpi"><div class="k">${k}</div><b${neg?' class="neg"':""}>${v}</b><div class="s" title="${esc(s)}">${s}</div></div>`;
 const pct=(a,b)=>b?Math.round(a/b*100)+" % de los fondos":"";
 let h=`<div class="kpis">${kpi("Fondos en la lista",F.length,GROUPS.length+" grupos")}
  ${kpi("En positivo · "+esc(ML),posM+" de "+withM.length,pct(posM,withM.length))}
  ${kpi("En positivo · "+esc(D.ytdlab),posY+" de "+withY.length,pct(posY,withY.length))}
  ${kpi("Media · "+esc(ML),P(mean(F.map(f=>f.r[mk])))||"–","media simple de los fondos",mean(F.map(f=>f.r[mk]))<0)}
  ${kpi("Media · "+esc(D.ytdlab),P(mean(F.map(f=>f.r.ytd)))||"–","media simple de los fondos",mean(F.map(f=>f.r.ytd))<0)}
  ${best?kpi("Mejor · "+esc(ML),P(best.r[mk]),esc(nameOf(best))):""}
  ${worst?kpi("Peor · "+esc(ML),P(worst.r[mk]),esc(nameOf(worst)),worst.r[mk]<0):""}</div>`;
 const gr=GROUPS.map(g=>{const fs=F.filter(f=>f.g==g);return{g,n:fs.length,mtd:mean(fs.map(f=>f.r[mk])),ytd:mean(fs.map(f=>f.r.ytd)),a1:mean(fs.map(f=>f.r.a1)),a3:mean(fs.map(f=>f.r.a3)),vol:mean(fs.map(f=>f.r.vol))}});
 const c=v=>`<td class="${v<0?"neg":""}">${P(v)||"–"}</td>`;
 h+=`<div class="card"><h3>Rentabilidad media por grupo</h3><div style="overflow:auto"><table><thead><tr><th class="l">Grupo</th><th>Fondos</th><th>${esc(ML)}</th><th>${esc(D.ytdlab)}</th><th>1 año</th><th>3 años anual.</th><th>Volat. 1 año</th></tr></thead><tbody>
  ${gr.map(r=>`<tr><td class="l"><span class="dot" style="background:${GC[r.g]}"></span>${esc(r.g)}</td><td>${r.n}</td>${c(r.mtd)}${c(r.ytd)}${c(r.a1)}${c(r.a3)}<td>${P(r.vol)}</td></tr>`).join("")}</tbody></table></div>
  <p class="small" style="margin:8px 0 0">Media simple de los fondos de cada grupo (sin ponderar). Incluye clases en USD.</p></div>`;
 const list=(t,xs,k)=>`<div class="card"><h3>${t}</h3><table class="list"><tbody>${xs.map((f,i)=>`<tr data-i="${f.isin}" data-open="${f.isin}"><td style="width:18px" class="small">${i+1}</td><td class="l" style="white-space:normal"><span class="dot" style="background:${GC[f.g]}"></span>${esc(nameOf(f))}</td><td class="${f.r[k]<0?"neg":""}"><b>${P(f.r[k])}</b></td></tr>`).join("")}</tbody></table></div>`;
 h+=`<div class="grid3">${list("Mejores 5 · "+esc(ML),withM.slice(0,5),mk)}${list("Peores 5 · "+esc(ML),withM.slice(-5).reverse(),mk)}${list("Mejores 5 · "+esc(D.ytdlab),withY.slice(0,5),"ytd")}</div>`;
 const fav=F.filter(isFav);
 h+=`<div class="card"><h3>★ Tus favoritos</h3>${fav.length?`<div style="overflow:auto"><table><thead><tr><th class="l">Fondo</th><th>${esc(ML)}</th><th>${esc(D.ytdlab)}</th><th>1 año</th><th>3 años anual.</th><th>Volat. 1 año</th><th></th></tr></thead><tbody>
  ${fav.map(f=>`<tr data-i="${f.isin}" data-open="${f.isin}"><td class="l"><span class="dot" style="background:${GC[f.g]}"></span><b>${esc(nameOf(f))}</b> <span class="small">${f.isin}</span></td>${c(f.r[mk])}${c(f.r.ytd)}${c(f.r.a1)}${c(f.r.a3)}<td>${P(f.r.vol)}</td><td>${starBtn(f)}</td></tr>`).join("")}</tbody></table></div>`
  :`<p class="small">Aún no tienes favoritos. Márcalos con ☆ en la pestaña Fondos o en la ficha de cada fondo y aparecerán aquí.</p>`}</div>`;
 h+=`<div class="legend">${GROUPS.map(g=>`<span><i style="background:${GC[g]}"></i>${esc(g)}</span>`).join("")}</div>`;
 $("#ibody").innerHTML=h}
// ---------- FONDOS (tabla)
const COLS=[["fav","★","l"],["f","Fondo","l"],["cat","Categoría","l"],["div","Div.","l"],["vl","Último VL"],["fecha","Fecha"],["mtd",D.curlab],["ytd",D.ytdlab],["m1","1 mes"],["m3","3 meses"],["m6","6 meses"],["a1","1 año"],["a3","3 años anual."],["a5","5 años anual."],["vol","Volat. 1 año"]];
let sortK=null,sortD=-1;
const val=(f,k)=>k in f.r?f.r[k]:k=="f"?nameOf(f):k=="fav"?(isFav(f)?1:0):f[k];
$("#fg").innerHTML='<option value="">Todos los grupos</option>'+GROUPS.map(g=>`<option>${esc(g)}</option>`).join("");
function fillCats(){const g=$("#fg").value;const cs=[...new Set(F.filter(f=>!g||f.g==g).map(f=>f.cat))];$("#fc").innerHTML='<option value="">Todas las categorías</option>'+cs.map(c=>`<option>${esc(c)}</option>`).join("")}
function tableRows(){const q=$("#q").value.trim().toUpperCase(),g=$("#fg").value,c=$("#fc").value,fo=$("#ffav").checked;
 let xs=F.filter(f=>(!g||f.g==g)&&(!c||f.cat==c)&&(!fo||isFav(f))&&(!q||(lab(f)+" "+f.cat+" "+f.ms).toUpperCase().includes(q)));
 if(sortK)xs=[...xs].sort((a,b)=>{const x=val(a,sortK),y=val(b,sortK);if(x==null)return 1;if(y==null)return -1;return(x>y?1:x<y?-1:0)*sortD});return xs}
function renderTable(){const xs=tableRows();
 $("#tbl thead").innerHTML="<tr>"+COLS.map(([k,t,a])=>`<th class="${a||""}" data-k="${k}">${esc(t)}${sortK==k?(sortD<0?" ▼":" ▲"):""}</th>`).join("")+"</tr>";
 const row=f=>`<tr data-i="${f.isin}" data-open="${f.isin}"${f.est?' class="est"':""}>`+COLS.map(([k,t,a])=>{const v=val(f,k);
  if(k=="fav")return`<td class="l" data-fav="${f.isin}" style="cursor:pointer">${starBtn(f)}</td>`;
  if(k=="f")return`<td class="l"><span class="dot" style="background:${GC[f.g]}"></span><b>${esc(v)}</b> <span class="small">${f.isin}</span></td>`;if(a)return`<td class="l">${esc(v)}</td>`;
  if(k=="vl")return`<td>${N2(v)}</td>`;if(k=="fecha")return`<td>${fd(v)}</td>`;return`<td class="${v<0?"neg":""}">${P(v)}</td>`}).join("")+"</tr>";
 let html="";
 if(sortK)html=xs.map(row).join("");
 else{let gg=null;for(const f of xs){if(f.g!=gg){gg=f.g;html+=`<tr class="grp"><td colspan="${COLS.length}"><span class="dot" style="background:${GC[gg]}"></span>${esc(gg)}</td></tr>`}html+=row(f)}}
 $("#tbl tbody").innerHTML=html||`<tr><td class="l small" colspan="${COLS.length}">Ningún fondo cumple los filtros.</td></tr>`;$("#nres").textContent=xs.length+" de "+F.length+" fondos";
 $$("#tbl th").forEach(th=>th.onclick=()=>{const k=th.dataset.k;if(sortK==k){if(sortD<0)sortD=1;else{sortK=null}}else{sortK=k;sortD=th.classList.contains("l")?1:-1}renderTable()})}
$("#q").oninput=renderTable;$("#fg").onchange=()=>{fillCats();renderTable()};$("#fc").onchange=renderTable;$("#ffav").onchange=renderTable;fillCats();
$("#xfondos").onclick=()=>downloadCSV(`Lista_AAA_fondos_${fileTag()}.csv`,[["Grupo","Categoría","Fondo","Clase","ISIN","Divisa","Último VL","Fecha VL",D.curlab+" (%)",D.ytdlab+" (%)","1 mes (%)","3 meses (%)","6 meses (%)","1 año (%)","3 años anual. (%)","5 años anual. (%)","Volatilidad 1 año (%)",...D.years.map(y=>y+" (%)"),"Categoría Morningstar","Favorito"],
 ...tableRows().map(f=>[f.g,f.cat,f.f,f.cl,f.isin,f.div,xn(f.vl),fd(f.fecha),...["mtd","ytd","m1","m3","m6","a1","a3","a5","vol"].map(k=>xp(f.r[k])),...f.y.map(xp),f.ms,isFav(f)?"Sí":""])]);
// ---------- FICHA
let fPer=36,curF=null;
function openFicha(f){if(!f)return;curF=f;$("#fq").value=lab(f);store.set("ficha",f.isin);const st=stats(f);
 const mets=[[D.curlab,"mtd"],[D.ytdlab,"ytd"],["1 mes","m1"],["3 meses","m3"],["6 meses","m6"],["1 año","a1"],["3 años anual.","a3"],["5 años anual.","a5"],["Volatilidad 1 año","vol"]];
 $("#fbody").innerHTML=`<div class="card"><div style="display:flex;justify-content:space-between;gap:12px;flex-wrap:wrap"><div style="flex:1;min-width:260px"><h2 style="margin:0 0 5px;font-size:20px">${starBtn(f)} ${esc(nameOf(f))}</h2>
 <div class="small">${esc(f.isin)} · ${esc(f.div)} · <span class="dot" style="background:${GC[f.g]}"></span>${esc(f.g)} · ${esc(f.cat)}${f.ms?" · Morningstar: "+esc(f.ms):""}</div>
 ${f.est?'<div class="small neg" style="margin-top:4px">DATOS ESTIMADOS: '+esc(f.src)+'</div>':""}</div>
 <div style="text-align:right"><div class="small">Último VL</div><b style="font-size:22px">${N2(f.vl)}</b><div class="small">${fd(f.fecha)}</div></div></div>
 <p class="desc" style="margin-bottom:0">${esc(f.d)}</p></div>
 <div class="kpis" style="grid-template-columns:repeat(auto-fit,minmax(112px,1fr))">${mets.map(([t,k])=>`<div class="kpi"><div class="k">${esc(t)}</div><b class="${k!="vol"&&f.r[k]<0?"neg":""}">${P(f.r[k])||"–"}</b></div>`).join("")}</div>
 <div class="grid2"><div class="card"><div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap"><h3 style="margin:0">Evolución de 100 €</h3><span class="seg" id="fseg">${[["12","1 año"],["36","3 años"],["60","5 años"],["max","Todo"]].map(([k,t])=>`<button data-k="${k}" class="${String(fPer)==k?"on":""}">${t}</button>`).join("")}</span></div><div id="fline"></div><div class="small" id="fdd"></div></div>
 <div class="card"><h3>Rentabilidad mensual · últimos 12 meses cerrados</h3><div id="fbar"></div></div></div>
 <div class="grid2"><div class="card"><h3>Años naturales</h3><div id="fyears"></div></div>
 <div class="card"><h3>Riesgo (últimos 36 meses)</h3><table class="cmp"><tbody>
 <tr><td>Peor mes</td><td>${P(st.worst)||"–"}</td></tr><tr><td>Mejor mes</td><td>${P(st.best)||"–"}</td></tr><tr><td>Meses en positivo</td><td>${st.pos==null?"–":Math.round(st.pos*100)+" %"}</td></tr>
 <tr><td>Volatilidad 1 año</td><td>${P(f.r.vol)||"–"}</td></tr><tr><td>Rentabilidad / volatilidad 1 año</td><td>${f.r.vol?N2(f.r.a1/f.r.vol):"–"}</td></tr></tbody></table></div></div>`;
 const draw=()=>{const rb=rebase([f],fPer);lineChart($("#fline"),M.slice(rb.start),[{n:nameOf(f),c:"var(--brand)",v:rb.series[0]}]);
  const dd=maxDD(rb.series[0]);$("#fdd").textContent=dd==null?"":"Máxima caída en el periodo (cierres de mes): "+P(dd)};draw();
 $$("#fseg button").forEach(b=>b.onclick=()=>{fPer=b.dataset.k=="max"?"max":+b.dataset.k;$$("#fseg button").forEach(x=>x.classList.toggle("on",x==b));draw()});
 const m=monthly(f).slice(-12);barChart($("#fbar"),M.slice(-12),[{n:"",c:"var(--s1)",v:m,colors:m.map(v=>v<0?"rgb(var(--hneg))":"rgb(var(--hpos))")}]);
 barChart($("#fyears"),D.years.slice().reverse(),[{n:"",c:"var(--brand)",v:f.y.slice().reverse()}],{h:220})}
$("#fq").onchange=()=>openFicha(find($("#fq").value));
$("#fq").value=lab(byIsin[store.get("ficha","")]||F[0]);
// ---------- COMPARADOR
let cPer=60;const slots=store.get("cmp",F.slice(0,4).map(f=>f.isin));
$("#slots").innerHTML=[0,1,2,3].map(j=>`<div><div class="small" style="font-weight:700;margin-bottom:3px"><span class="dot" style="background:${SC[j]}"></span>Fondo ${j+1}</div><input list="dl" data-j="${j}" placeholder="Buscar fondo…" style="border-left:5px solid ${SC[j]}"></div>`).join("");
$$("#slots input").forEach(inp=>{const f=byIsin[slots[inp.dataset.j]];if(f)inp.value=lab(f);
 inp.onchange=()=>{const f=find(inp.value);slots[inp.dataset.j]=f?f.isin:null;if(f)inp.value=lab(f);store.set("cmp",slots);renderCmp()}});
let CMP_ROWS=[];
function renderCmp(){const sel=slots.map(i=>byIsin[i]||null);const fs=sel.filter(Boolean);
 if(!fs.length){$("#cbody").innerHTML='<div class="card small">Elige al menos un fondo.</div>';CMP_ROWS=[];return}
 const st=sel.map(f=>f?stats(f):{});const base=st[0]&&st[0].m;
 const rows=[["Datos"],["ISIN",f=>f.isin],["Grupo",f=>f.g],["Categoría",f=>f.cat],["Divisa",f=>f.div],["Último VL",f=>f.vl,null,"vl"],["Fecha VL",f=>fd(f.fecha)],
  ["Rentabilidad"],[D.curlab,f=>f.r.mtd,"max"],[D.ytdlab,f=>f.r.ytd,"max"],["1 mes",f=>f.r.m1,"max"],["3 meses",f=>f.r.m3,"max"],["6 meses",f=>f.r.m6,"max"],["1 año",f=>f.r.a1,"max"],
  ["3 años (anualizada)",f=>f.r.a3,"max"],["5 años (anualizada)",f=>f.r.a5,"max"],...D.years.map((y,k)=>[y,f=>f.y[k],"max"]),
  ["Riesgo"],["Volatilidad 1 año",f=>f.r.vol,"min"],["Rentabilidad / volatilidad 1 año",f=>f.r.vol?f.r.a1/f.r.vol:null,"max","n"],
  ["Peor mes (36 meses)",(f,j)=>st[j].worst,"max"],["Mejor mes (36 meses)",(f,j)=>st[j].best,"max"],["Meses en positivo (36 meses)",(f,j)=>st[j].pos,"max","int"],
  ["Correlación con el Fondo 1 (36 meses)",(f,j)=>base&&st[j].m?corr(base,st[j].m):null,null,"n"]];
 CMP_ROWS=[["",...sel.map((f,j)=>f?nameOf(f):"Fondo "+(j+1))]];
 let h=`<div class="card" style="overflow:auto"><table class="cmp cmpw"><colgroup><col class="c0"><col><col><col><col></colgroup><thead><tr><th class="l"></th>${sel.map((f,j)=>`<th class="l" style="border-top:6px solid ${SC[j]}">${f?esc(nameOf(f)):"Fondo "+(j+1)}</th>`).join("")}</tr></thead><tbody>`;
 for(const [t,fn,best,kind] of rows){if(!fn){h+=`<tr class="sec"><td colspan="5">${t}</td></tr>`;CMP_ROWS.push([t.toUpperCase()]);continue}
  const vs=sel.map((f,j)=>f?fn(f,j):null);const nums=vs.filter(v=>typeof v=="number"&&!isNaN(v));
  const bv=best&&nums.length>1?(best=="max"?Math.max(...nums):Math.min(...nums)):null;
  CMP_ROWS.push([t+(typeof nums[0]=="number"&&!kind?" (%)":kind=="int"?" (%)":""),...vs.map(v=>typeof v=="number"?(kind=="n"?xn(v,2):kind=="vl"?xn(v):xp(v)):v??"")]);
  h+=`<tr><td>${esc(t)}</td>`+vs.map(v=>{let s=typeof v=="number"?(kind=="n"?N2(v):kind=="vl"?N2(v):kind=="int"?Math.round(v*100)+" %":P(v)):esc(v??"");
   return`<td class="l ${bv!=null&&v===bv?"best":""}${typeof v=="number"&&v<0&&kind!="n"?" neg":""}" style="text-align:${typeof v=="number"?"right":"left"}">${s}</td>`}).join("")+"</tr>"}
 h+=`<tr class="sec"><td colspan="5">Estrategia</td></tr><tr><td></td>${sel.map(f=>`<td class="l desc" style="white-space:normal;vertical-align:top">${f?esc(f.d):""}</td>`).join("")}</tr></tbody></table>
 <p class="small">Clases USD en dólares (no comparables directamente con las de euros). Celdas vacías = sin historia suficiente.</p></div>
 <div class="card"><div style="display:flex;justify-content:space-between;align-items:center;gap:8px;flex-wrap:wrap"><h3 style="margin:0">Evolución de 100 € (desde el primer mes común)</h3><span class="seg" id="cseg">${[["12","1 año"],["36","3 años"],["60","5 años"],["max","Todo"]].map(([k,t])=>`<button data-k="${k}" class="${String(cPer)==k?"on":""}">${t}</button>`).join("")}</span></div><div id="cline"></div><div class="small" id="cdd"></div></div>
 <div class="card"><h3>Rentabilidad por periodo</h3><div id="cbar"></div></div>`;
 $("#cbody").innerHTML=h;
 const draw=()=>{const idx=sel.map((f,j)=>f?j:-1).filter(j=>j>=0);const rb=rebase(idx.map(j=>sel[j]),cPer);
  lineChart($("#cline"),M.slice(rb.start),idx.map((j,k)=>({n:nameOf(sel[j]),c:SC[j],v:rb.series[k]})),{h:320});
  $("#cdd").innerHTML="Máxima caída en el periodo (cierres de mes): "+idx.map((j,k)=>`<span style="color:${SC[j]}">■</span> ${P(maxDD(rb.series[k]))||"–"}`).join(" &nbsp; ")};draw();
 $$("#cseg button").forEach(b=>b.onclick=()=>{cPer=b.dataset.k=="max"?"max":+b.dataset.k;$$("#cseg button").forEach(x=>x.classList.toggle("on",x==b));draw()});
 const per=[[D.ytdlab,"ytd"],["1 año","a1"],["3 años anual.","a3"],["5 años anual.","a5"]];const cats=per.map(p=>p[0]).concat(D.years.slice(0,3));
 barChart($("#cbar"),cats,sel.map((f,j)=>f?{n:nameOf(f),c:SC[j],v:per.map(p=>f.r[p[1]]).concat(f.y.slice(0,3))}:null).filter(Boolean),{h:300})}
$("#xcmp").onclick=()=>{if(CMP_ROWS.length)downloadCSV(`Lista_AAA_comparador_${fileTag()}.csv`,CMP_ROWS)};
// ---------- MAPA DE CALOR
let mWin=store.get("mwin",12);
$("#mseg").innerHTML=[[12,"12 meses"],[24,"24 meses"],[36,"36 meses"]].map(([k,t])=>`<button data-k="${k}" class="${mWin==k?"on":""}">${t}</button>`).join("");
$$("#mseg button").forEach(b=>b.onclick=()=>{mWin=+b.dataset.k;store.set("mwin",mWin);$$("#mseg button").forEach(x=>x.classList.toggle("on",x==b));renderHeat()});
$("#mg").innerHTML='<option value="">Todos los grupos</option>'+GROUPS.map(g=>`<option>${esc(g)}</option>`).join("");
["#mg","#mfav","#mval"].forEach(s=>$(s).onchange=renderHeat);
const CAP=.04;
function renderHeat(){const g=$("#mg").value,fo=$("#mfav").checked,sv=$("#mval").checked;
 const xs=F.filter(f=>(!g||f.g==g)&&(!fo||isFav(f)));const n=Math.min(mWin,NM-1),labs=M.slice(-n);
 $("#slo").textContent="−"+N2(CAP*100,0)+" %";$("#shi").textContent="+"+N2(CAP*100,0)+" %";
 let h=`<table class="hm"><thead><tr><th class="l" style="left:0;z-index:4">Fondo</th>${labs.map(l=>`<th>${l}</th>`).join("")}<th title="Media de las rentabilidades mensuales mostradas">Media mes</th></tr></thead><tbody>`;let gg=null;
 for(const f of xs){if(f.g!=gg&&!fo){gg=f.g;h+=`<tr class="grp"><td colspan="${n+2}"><span class="dot" style="background:${GC[gg]}"></span>${esc(gg)}</td></tr>`}
  const m=monthly(f).slice(-n);
  h+=`<tr data-i="${f.isin}" data-open="${f.isin}" style="cursor:pointer"><td class="nm" title="${esc(nameOf(f))}">${isFav(f)?"★ ":""}${esc(nameOf(f))}</td>`+m.map((v,i)=>{
   if(v==null)return`<td class="c small">–</td>`;const a=Math.min(1,Math.abs(v)/CAP),hue=v>=0?"--hpos":"--hneg",strong=a>.55;
   return`<td class="c" style="background:rgb(var(${hue}) / ${(.08+a*.86).toFixed(2)});color:${strong?"#fff":"var(--txt)"}" data-tip="${esc("<b>"+esc(nameOf(f))+"</b><br>"+labs[i]+": <b>"+P(v)+"</b>")}">${sv?N2(Math.abs(v)<.0005?0:v*100,1):""}</td>`}).join("")+
   (()=>{const av=mean(m);return`<td class="c ${av<0?"neg":""}" style="font-weight:700">${av==null?"–":N2(av*100,2)}</td>`})()+"</tr>"}
 h+="</tbody></table>";$("#mbody").innerHTML=xs.length?h:'<p class="small">Ningún fondo cumple los filtros.</p>'}
// ---------- RENTABILIDAD–RIESGO (dispersión)
const SY=[["a1","1 año"],["a3","3 años anual."],["ytd",D.ytdlab],["a5","5 años anual."]];
$("#sy").innerHTML=SY.map(([k,t])=>`<option value="${k}">${esc(t)}</option>`).join("");
$("#sg").innerHTML='<option value="">Todos los grupos</option>'+GROUPS.map(g=>`<option>${esc(g)}</option>`).join("");
let HIDE=new Set();
["#sy","#sg","#sfav"].forEach(s=>$(s).onchange=renderScatter);
function shape(k,x,y,r,st){switch(SHAPES[k%5]){case"square":return`<rect x="${x-r}" y="${y-r}" width="${2*r}" height="${2*r}" rx="1.5" style="${st}"/>`;
 case"triangle":return`<path d="M${x},${y-r*1.2}L${x+r*1.1},${y+r*.8}L${x-r*1.1},${y+r*.8}Z" style="${st}"/>`;
 case"diamond":return`<path d="M${x},${y-r*1.25}L${x+r*1.25},${y}L${x},${y+r*1.25}L${x-r*1.25},${y}Z" style="${st}"/>`;
 case"cross":{const t=r*.45;return`<path d="M${x-t},${y-r}H${x+t}V${y-t}H${x+r}V${y+t}H${x+t}V${y+r}H${x-t}V${y+t}H${x-r}V${y-t}H${x-t}Z" style="${st}"/>`}
 default:return`<circle cx="${x}" cy="${y}" r="${r}" style="${st}"/>`}}
const legShape=(k,c)=>`<svg width="14" height="14" style="display:inline-block;vertical-align:-2px;margin-right:6px">${shape(k,7,7,5,`fill:${c};stroke:var(--card);stroke-width:1`)}</svg>`;
function renderScatter(){const k=$("#sy").value,g=$("#sg").value,lf=$("#sfav").checked,el=$("#sbody");
 const xs=F.filter(f=>(!g||f.g==g)&&!HIDE.has(f.g)&&f.r.vol!=null&&f.r[k]!=null);
 const W=W0(el),H=Math.max(380,Math.min(560,W*.55)),ml=56,mr=18,mt=16,mb=44,w=W-ml-mr,hh=H-mt-mb;
 let g2="";
 if(xs.length){let x0=0,x1=Math.max(...xs.map(f=>f.r.vol)),y0=Math.min(0,...xs.map(f=>f.r[k])),y1=Math.max(0,...xs.map(f=>f.r[k]));
  x1+=(x1-x0)*.06||.01;const py=(y1-y0)*.08||.01;y0-=py;y1+=py;
  const X=v=>ml+(v-x0)/(x1-x0)*w,Y=v=>mt+hh-(v-y0)/(y1-y0)*hh;
  for(const v of ticks(y0,y1,6))g2+=`<line class="gl" x1="${ml}" x2="${W-mr}" y1="${Y(v)}" y2="${Y(v)}"/><text x="${ml-6}" y="${Y(v)+3}" text-anchor="end">${pf.format(v).replace(",00","")}</text>`;
  for(const v of ticks(x0,x1,8))g2+=`<line class="gl" y1="${mt}" y2="${mt+hh}" x1="${X(v)}" x2="${X(v)}"/><text x="${X(v)}" y="${mt+hh+15}" text-anchor="middle">${pf.format(v).replace(",00","")}</text>`;
  g2+=`<line class="ax" x1="${ml}" x2="${W-mr}" y1="${Y(0)}" y2="${Y(0)}"/>`;
  const mx=median(xs.map(f=>f.r.vol)),my=median(xs.map(f=>f.r[k]));
  g2+=`<line class="ax" stroke-dasharray="4 4" x1="${X(mx)}" x2="${X(mx)}" y1="${mt}" y2="${mt+hh}"/><line class="ax" stroke-dasharray="4 4" x1="${ml}" x2="${W-mr}" y1="${Y(my)}" y2="${Y(my)}"/>`;
  g2+=`<text x="${W-mr}" y="${H-6}" text-anchor="end">Volatilidad 1 año →</text><text x="${ml}" y="${mt-4}" text-anchor="start">↑ Rentabilidad ${esc(SY.find(s=>s[0]==k)[1])}</text>`;
  const sorted=[...xs].sort((a,b)=>isFav(a)-isFav(b));
  for(const f of sorted){const gi=GROUPS.indexOf(f.g),x=X(f.r.vol),y=Y(f.r[k]),fv=isFav(f);
   const t=esc(`<b>${esc(nameOf(f))}</b><br>${esc(f.g)} · ${esc(f.cat)}<br>Rentabilidad ${esc(SY.find(s=>s[0]==k)[1])}: <b>${P(f.r[k])}</b><br>Volatilidad 1 año: <b>${P(f.r.vol)}</b>${f.r.vol?"<br>Rentab. 1 año / volat.: <b>"+N2(f.r.a1/f.r.vol)+"</b>":""}`);
   g2+=`<g data-open="${f.isin}" data-tip="${t}" style="cursor:pointer"><circle cx="${x}" cy="${y}" r="11" fill="transparent"/>${shape(gi,x,y,fv?6.5:5,`fill:${GC[f.g]};stroke:${fv?"var(--txt)":"var(--card)"};stroke-width:${fv?1.6:1.2}`)}</g>`;
   if(lf&&fv)g2+=`<text x="${x+9}" y="${y-7}" style="fill:var(--txt);font-weight:600;pointer-events:none;paint-order:stroke;stroke:var(--card);stroke-width:3px;stroke-linejoin:round">${esc(nameOf(f).slice(0,38))}</text>`}}
 el.innerHTML=(xs.length?`<svg viewBox="0 0 ${W} ${H}" width="100%">${g2}</svg>`:'<p class="small">No hay fondos con datos para esta combinación.</p>')+
  `<div class="legend">${GROUPS.map((gr,i)=>`<span data-g="${esc(gr)}" class="${HIDE.has(gr)?"off":""}" style="cursor:pointer">${legShape(i,GC[gr])}${esc(gr)}</span>`).join("")}<span class="small">· ${xs.length} fondos</span></div>`;
 $$("#sbody .legend [data-g]").forEach(s=>s.onclick=()=>{const gr=s.dataset.g;HIDE.has(gr)?HIDE.delete(gr):HIDE.add(gr);renderScatter()})}
// ---------- RANKING
const RM=[["ytd",D.ytdlab],["mtd",D.curlab],["m1","1 mes"],["m3","3 meses"],["m6","6 meses"],["a1","1 año"],["a3","3 años anual."],["a5","5 años anual."],["vol","Volatilidad 1 año"]];
$("#rm").innerHTML=RM.map(([k,t])=>`<option value="${k}">${esc(t)}</option>`).join("");$("#rm").value="a1";
$("#rg").innerHTML='<option value="">Todos</option>'+GROUPS.map(g=>`<option>${esc(g)}</option>`).join("");
function renderRank(){const k=$("#rm").value,g=$("#rg").value;const xs=F.filter(f=>(!g||f.g==g)&&f.r[k]!=null).sort((a,b)=>b.r[k]-a.r[k]);
 barChart($("#rbody"),xs.map(f=>(isFav(f)?"★ ":"")+nameOf(f)),[{n:"",c:"var(--s1)",v:xs.map(f=>f.r[k]),colors:xs.map(f=>GC[f.g])}],{horizontal:true,open:xs.map(f=>f.isin)});
 $("#rbody").insertAdjacentHTML("beforeend",`<div class="legend">${GROUPS.map(g=>`<span><i style="background:${GC[g]}"></i>${esc(g)}</span>`).join("")}<span class="small">· pulsa en un fondo para ver su ficha</span></div>`)}
$("#rm").onchange=renderRank;$("#rg").onchange=renderRank;
// ---------- GLOSARIO Y NOTAS
const GL=[["Valor liquidativo (VL)","Precio de una participación del fondo en una fecha. Se publica cada día hábil; la app usa el último disponible y los cierres de cada mes."],
 ["Rentabilidad del mes / del año ("+D.curlab+" · "+D.ytdlab+")","Lo que ha ganado o perdido el fondo en el mes del informe y desde el 1 de enero hasta el cierre de ese mes."],
 ["Rentabilidad anualizada (3 y 5 años)","Rentabilidad media por año que, repetida cada año, daría el mismo resultado acumulado. Permite comparar periodos de distinta duración."],
 ["Años naturales","Rentabilidad de cada año completo, del 1 de enero al 31 de diciembre."],
 ["Volatilidad","Cuánto oscila el valor del fondo. Se calcula con las 12 últimas rentabilidades mensuales (desviación típica × √12). A más volatilidad, más riesgo de ver caídas a corto plazo."],
 ["Rentabilidad / volatilidad","Rentabilidad de 1 año dividida entre la volatilidad: cuánta rentabilidad ha dado el fondo por cada unidad de riesgo. Cuanto más alta, mejor."],
 ["Máxima caída","La mayor bajada desde un máximo anterior hasta un mínimo posterior en el periodo del gráfico (con cierres de mes). Indica la peor pérdida que habría visto quien entró en el peor momento."],
 ["Peor / mejor mes y meses en positivo","Peor y mejor rentabilidad mensual de los últimos 36 meses y porcentaje de esos meses que acabaron en positivo."],
 ["Correlación","Del −1 al +1: cuánto se parecen los movimientos mensuales de dos fondos. Cerca de +1 se mueven igual; cerca de 0 o negativa ayudan a diversificar."],
 ["Evolución de 100 €","Cuánto valdrían 100 € invertidos al principio del periodo elegido. En el comparador, todos empiezan en el primer mes en que todos tienen datos."],
 ["Clase de acumulación","Clase que no reparte dividendos: los reinvierte, y por eso su rentabilidad incluye todo lo generado por el fondo."],
 ["Clases en USD","Clases que cotizan en dólares: su rentabilidad está en dólares y no es directamente comparable con la de las clases en euros."],
 ["ISIN","Código internacional de 12 caracteres que identifica cada clase de un fondo."],
 ["Categoría Morningstar","Clasificación de Morningstar según en qué invierte el fondo, útil para compararlo con fondos similares."],
 ["Datos estimados","Clases EUR sin VL público, estimadas a partir de su clase en USD con el tipo de cambio del BCE (filas en naranja)."]];
$("#gbody").innerHTML=`<h3 style="margin-top:0">Glosario</h3><dl class="gloss">${GL.map(([t,d])=>`<dt>${esc(t)}</dt><dd>${esc(d)}</dd>`).join("")}</dl>`;
$("#nbody").innerHTML=`<h3 style="margin-top:0">Cómo usar esta app</h3><p>Es un único archivo: guárdalo en tu ordenador o en una carpeta compartida y ábrelo con doble clic (Edge, Chrome…). Funciona sin internet y no envía datos a ningún sitio. Cada mes llega una versión nueva en el correo de la Lista AAA: sustituye la anterior (tus favoritos y los fondos del comparador se conservan si la guardas con el mismo nombre y en la misma carpeta).</p>
<ul><li><b>Inicio</b>: resumen del mes, medias por grupo, mejores y peores, y tus favoritos.</li><li><b>Fondos</b>: buscador, filtros y exportación a Excel de lo que ves.</li><li><b>Ficha</b>: todo sobre un fondo; con <b>Imprimir / PDF</b> sale en una página lista para entregar.</li>
<li><b>Comparador</b>: hasta 4 fondos lado a lado; se puede exportar e imprimir.</li><li><b>Mapa de calor</b>: rentabilidad mes a mes de todos los fondos.</li><li><b>Rentabilidad–riesgo</b>: cada fondo según su volatilidad y su rentabilidad.</li></ul>
<p>Para guardar en PDF: botón <b>Imprimir / PDF</b> → en la impresora elige «Guardar como PDF» (o «Microsoft Print to PDF»). El modo oscuro no afecta a la impresión.</p>
<h3>Datos</h3><p>${esc(D.sub)}</p><p>Fuente principal: FT Markets (valor liquidativo diario). Contraste con Finect, Morningstar y quefondos.com (ver el Excel completo). Rentabilidad mensual = VL del último día hábil del mes / VL del último día hábil del mes anterior − 1; clases de acumulación, rentabilidad neta de comisiones de gestión. 3 y 5 años anualizados. Volatilidad 1 año = desviación típica de las 12 últimas rentabilidades mensuales × √12. Máxima caída: sobre cierres de mes del periodo del gráfico.</p>
<p>Filas en naranja: clases EUR estimadas a partir de su clase USD con el tipo de cambio del BCE. Clases USD en dólares.</p>
<p class="small">Rentabilidades pasadas no garantizan rentabilidades futuras. Información orientativa para uso interno; las descripciones son un resumen propio y no sustituyen al folleto ni al KID.</p>`;
// ---------- impresión
function printNow(){render(cur);setTimeout(()=>window.print(),60)}
$("#pficha").onclick=printNow;$("#pcmp").onclick=printNow;
window.addEventListener("beforeprint",()=>{document.body.style.width="186mm";render(cur)});
window.addEventListener("afterprint",()=>{document.body.style.width="";render(cur)});
window.addEventListener("resize",()=>{clearTimeout(window._rz);window._rz=setTimeout(rerender,200)});
renderHome();
</script></body></html>"""
out = (HTML.replace("/*DATA*/", datos).replace("__ESP__", b64("espigas.png"))
       .replace("__HZ__", b64("logo_horizontal.png")).replace("__FAV__", b64("favicon.png")))
open(OUT, "w", encoding="utf8").write(out)
print("app ok", OUT, len(funds), "fondos", f"{len(out) // 1024} KB")
