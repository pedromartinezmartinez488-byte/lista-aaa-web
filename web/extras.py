"""Herramientas para reuniones con clientes (solo en la web):
  - Imprimir / guardar en PDF la ficha, la cartera o el simulador.
  - Modo presentación (pantalla completa, letra grande, sin menús de búsqueda).
  - Simulador "¿y si hubiera invertido?" con aportaciones periódicas, frente al benchmark.
  - Cartera combinada: varios fondos con pesos, rebalanceo mensual o sin rebalancear.
Todo se calcula en el navegador con los cierres de mes que ya lleva la página (D.funds[].v) y el último VL.
"""

EXTRAS_CSS = r"""<style>
.btnp{border:1px solid var(--mid);background:#fff;color:var(--dark);padding:6px 12px;border-radius:5px;cursor:pointer;font-size:12px;transition:background .15s}
.btnp:hover{background:#EEF4F0}.btnp.prim{background:var(--dark);color:#fff;border-color:var(--dark)}.btnp.prim:hover{background:#2c5440}
.bar-acc{display:flex;justify-content:flex-end;gap:8px;margin:-4px 0 10px}
#presbtn{margin-left:auto;align-self:center;border:1px solid var(--line);background:#fff;border-radius:5px;padding:5px 10px;font-size:12px;cursor:pointer;color:var(--dark)}
.print-head{display:none}
.frm{display:flex;gap:14px;flex-wrap:wrap;align-items:flex-end}.frm label{display:flex;flex-direction:column;gap:3px;font-size:11px;color:var(--mut)}
.frm input,.frm select{font-size:13px}
.big{font-size:24px;font-weight:bold;color:var(--dark)}.pos{color:var(--pos)}
.crow{display:grid;grid-template-columns:minmax(260px,1fr) 110px 30px;gap:8px;align-items:center;margin-bottom:6px}
.crow input[type=number]{width:100%}.crow button{border:0;background:none;color:var(--neg);cursor:pointer;font-size:16px}
.heat td{text-align:center;font-size:11px;min-width:46px}.heat td.l{text-align:left;max-width:220px;overflow:hidden;text-overflow:ellipsis}
.warn{color:var(--neg);font-size:12px}
/* modo presentación */
body.pres header p,body.pres .tools input[type=search],body.pres p.small,body.pres .bar-acc{display:none}
body.pres main{max-width:none;padding:18px 30px;font-size:15px}body.pres .kpi b{font-size:24px}body.pres h2{font-size:28px}
body.pres nav button{font-size:15px;padding:14px 16px}body.pres .card{padding:18px 22px}
body.pres .cmp td,body.pres .cmp th{font-size:14px;padding:8px 10px}
/* transición suave al cambiar de pestaña */
.panel.on{animation:fadein .25s ease}@keyframes fadein{from{opacity:0;transform:translateY(4px)}to{opacity:1;transform:none}}
body.printing main{width:740px;max-width:740px;padding:0}
@media print{
 @page{size:A4;margin:11mm}
 body{background:#fff;font-size:10.5px}header,nav,.tools,.bar-acc,.seg,#presbtn,.noprint,.slots{display:none!important}
 main{padding:0;max-width:none;width:auto}.panel{display:none!important}.panel.on{display:block!important;animation:none}
 .card{break-inside:avoid;border-color:#ccc;padding:9px 11px;margin-bottom:9px}.kpi{padding:6px 9px}.kpi b{font-size:14px}
 .grid2{grid-template-columns:1fr 1fr!important;gap:9px}svg{max-width:100%}
 .print-head{display:flex!important;justify-content:space-between;align-items:flex-end;border-bottom:2px solid var(--dark);padding-bottom:5px;margin-bottom:9px}
 .print-head b{font-size:15px;color:var(--dark)}a{color:var(--dark);text-decoration:none}
 .docs a span::after{content:""}tbody tr:hover{background:none}
}
</style>"""

EXTRAS_HTML = r"""<section id="cartera" class="panel">
 <div class="print-head"><b>Cartera combinada</b><span class="small ph-fecha"></span></div>
 <div class="bar-acc"><button class="btnp" data-print>Imprimir / guardar PDF</button></div>
 <div class="card noprint"><div class="small" style="margin-bottom:8px">Elige hasta 8 fondos y su peso (%). Solo clases en euros. Se recuerda para la próxima vez.</div>
  <div id="crows"></div>
  <div class="frm" style="margin-top:8px"><button class="btnp" id="cadd">+ Añadir fondo</button><button class="btnp" id="ceq">Repartir a partes iguales</button>
  <label>Periodo<select id="cper"><option value="12">1 año</option><option value="36" selected>3 años</option><option value="60">5 años</option><option value="max">Todo</option></select></label>
  <label>Rebalanceo<select id="creb"><option value="1">Mensual (pesos constantes)</option><option value="0">Sin rebalancear</option></select></label>
  <span class="small" id="csum"></span></div></div>
 <div id="cout"></div>
</section>
<section id="simulador" class="panel">
 <div class="print-head"><b>Simulación de inversión</b><span class="small ph-fecha"></span></div>
 <div class="bar-acc"><button class="btnp" data-print>Imprimir / guardar PDF</button></div>
 <div class="card noprint"><div class="frm">
  <label>Fondo<input id="sq" list="dl" placeholder="Escribe para buscar un fondo…" style="min-width:380px"></label>
  <label>Importe inicial<input id="simp" type="number" min="0" step="1000" value="100000" style="width:130px"></label>
  <label>Aportación mensual<input id="sap" type="number" min="0" step="100" value="0" style="width:120px"></label>
  <label>Desde el cierre de<select id="sini"></select></label></div>
  <p class="small" style="margin:8px 0 0">Compra al valor liquidativo del cierre de mes elegido y aportaciones al cierre de cada mes siguiente. Valoración al último VL. Sin comisiones de suscripción ni impuestos.</p></div>
 <div id="sout"></div>
</section>
"""

EXTRAS_JS = r"""<script>
(function(){
const B=D.bench||{},FI=D.fichas||{};
const mil=v=>(v<0?"-":"")+String(Math.round(Math.abs(v))).replace(/\B(?=(\d{3})+(?!\d))/g,".");
const money=(v,f)=>v==null||isNaN(v)?"–":mil(v)+" "+(f&&f.div=="USD"?"$":"€");
const ultFecha=F.map(f=>f.fecha).filter(Boolean).sort().pop();
document.querySelectorAll(".ph-fecha").forEach(e=>e.textContent="Datos al "+fd(ultFecha));
// ---------- impresión / PDF
let printing=false;
function rerender(){const p=document.querySelector(".panel.on");if(!p)return;
 if(p.id=="ficha")openFicha(byIsin[store.get("ficha","")]||F[0]);else if(p.id=="cartera")calcCartera();else if(p.id=="simulador")calcSim();
 else if(p.id=="benchmark"&&typeof window.renderBenchActual=="function")window.renderBenchActual()}
window.addEventListener("beforeprint",()=>{printing=true;document.body.classList.add("printing");rerender()});
window.addEventListener("afterprint",()=>{printing=false;document.body.classList.remove("printing");rerender()});
document.addEventListener("click",e=>{if(e.target.closest("[data-print]"))window.print()});
// ficha: botón y cabecera de impresión
const _of=openFicha;
openFicha=function(f){_of(f);if(!f)return;const b=$("#fbody");
 b.insertAdjacentHTML("afterbegin",`<div class="print-head"><b>Ficha del fondo</b><span class="small">Datos al ${fd(f.fecha||ultFecha)}</span></div><div class="bar-acc"><button class="btnp" data-print>Imprimir / guardar PDF</button></div>`)};
// ---------- modo presentación
const nav=document.querySelector("nav");
nav.insertAdjacentHTML("beforeend",'<button id="presbtn" title="Pantalla completa con letra grande (Esc para salir)">⛶ Modo presentación</button>');
function setPres(on){document.body.classList.toggle("pres",on);$("#presbtn").textContent=on?"✕ Salir de presentación":"⛶ Modo presentación";
 if(on&&document.documentElement.requestFullscreen&&!document.fullscreenElement)document.documentElement.requestFullscreen().catch(()=>{});
 if(!on&&document.fullscreenElement)document.exitFullscreen().catch(()=>{});setTimeout(rerender,250)}
$("#presbtn").onclick=()=>setPres(!document.body.classList.contains("pres"));
document.addEventListener("fullscreenchange",()=>{if(!document.fullscreenElement&&document.body.classList.contains("pres"))setPres(false)});
// redibujar gráficos al cambiar de pestaña (las ocultas no tienen ancho)
document.querySelectorAll("nav button[data-p]").forEach(b=>b.addEventListener("click",()=>setTimeout(rerender,30)));

// ---------- utilidades
// serie mensual de un fondo + último VL: [{lab, v}], desde el índice i0
function serie(f){const pts=M.map((m,i)=>({lab:m,v:f.v[i]}));const last=f.fecha?{lab:fd(f.fecha),v:f.vl}:null;
 if(last&&last.v!=null&&f.v[NM-1]!=null&&last.v!==f.v[NM-1])pts.push(last);return pts}
function irr(flujos){// flujos mensuales (negativo = aportación); TIR anual
 const npv=r=>flujos.reduce((s,c,t)=>s+c/Math.pow(1+r,t),0);let lo=-0.99,hi=1;if(npv(lo)*npv(hi)>0)return null;
 for(let k=0;k<200;k++){const mid=(lo+hi)/2;if(npv(lo)*npv(mid)<=0)hi=mid;else lo=mid}const m=(lo+hi)/2;return Math.pow(1+m,12)-1}

// ---------- simulador
const sel=$("#sini");
function llenarInicio(f){const prev=sel.value;sel.innerHTML=M.map((m,i)=>f&&f.v[i]!=null&&i<NM-1?`<option value="${i}">${m}</option>`:"").join("");
 const def=Math.max(0,NM-1-36);if([...sel.options].some(o=>o.value==prev))sel.value=prev;else if([...sel.options].some(o=>o.value==def))sel.value=def;}
function calcSim(){const f=find($("#sq").value)||byIsin[store.get("sim","")];const out=$("#sout");if(!f){out.innerHTML="";return}
 store.set("sim",f.isin);if($("#sq").value!=lab(f))$("#sq").value=lab(f);if(!sel.options.length||sel.dataset.f!=f.isin){llenarInicio(f);sel.dataset.f=f.isin}
 const i0=+sel.value,imp=Math.max(0,+$("#simp").value||0),ap=Math.max(0,+$("#sap").value||0);
 const pts=serie(f).slice(i0).filter(p=>p.v!=null);if(pts.length<2){out.innerHTML='<div class="card">Sin datos suficientes.</div>';return}
 const e=B[f.isin],bser=e&&e.bm?e.bm.slice(i0).concat(pts.length>NM-i0?[e.bfin]:[]):null;
 const conB=bser&&bser[0]!=null&&bser.every(v=>v!=null);
 let u=imp/pts[0].v,ub=conB?imp/bser[0]:0,inv=imp,val=[],valb=[],cap=[],flu=[-imp],flb=[-imp],pico=0,peor=0,peorLab="";
 pts.forEach((p,k)=>{const esMes=k<NM-i0;if(k>0&&esMes&&ap>0){u+=ap/p.v;if(conB)ub+=ap/bser[k];inv+=ap}
  const vv=u*p.v;val.push(vv);cap.push(inv);if(conB)valb.push(ub*bser[k]);pico=Math.max(pico,vv);const dd=vv/pico-1;if(dd<peor){peor=dd;peorLab=p.lab}
  if(k>0){flu.push(k<pts.length-1&&esMes&&ap>0?-ap:0);flb.push(k<pts.length-1&&esMes&&ap>0?-ap:0)}});
 // el último flujo incluye el valor final (y la aportación de ese mes si la hubo)
 const n=pts.length;const lastAp=(n-1<NM-i0&&ap>0)?-ap:0;flu[n-1]=lastAp+val[n-1];if(conB)flb[n-1]=lastAp+valb[n-1];
 // meses reales entre puntos (el último tramo puede ser parcial): se aproxima con TIR mensual
 const fin=val[n-1],gan=fin-inv,tir=irr(flu),tirb=conB?irr(flb):null,finb=conB?valb[n-1]:null;
 const cls=v=>v<0?"neg":"pos";
 out.innerHTML=`<div class="card"><h2 style="margin:0 0 4px;color:var(--dark)">${esc(nameOf(f))}</h2><div class="small">${esc(f.isin)} · ${esc(f.div)} · desde el cierre de ${esc(pts[0].lab)} hasta ${esc(pts[n-1].lab)}</div></div>
 <div class="kpis" style="margin-bottom:14px">
  <div class="kpi"><span class="small">Total aportado</span><b>${money(inv,f)}</b></div>
  <div class="kpi"><span class="small">Valor hoy</span><b class="big">${money(fin,f)}</b></div>
  <div class="kpi"><span class="small">Ganancia / pérdida</span><b class="${cls(gan)}">${(gan>=0?"+":"")+money(gan,f)}</b></div>
  <div class="kpi"><span class="small">Rentabilidad total</span><b class="${cls(gan)}">${P(fin/inv-1)}</b></div>
  <div class="kpi"><span class="small">Rentabilidad anual (TIR)</span><b>${tir==null?"–":P(tir)}</b></div>
  <div class="kpi"><span class="small">Peor caída de la inversión</span><b class="neg">${P(peor)||"0,00 %"}</b><span class="small">${peorLab?"a "+esc(peorLab):""}</span></div></div>
 <div class="grid2"><div class="card"><b>Evolución del valor de la inversión</b><div id="schart"></div></div>
 <div class="card"><b>Frente a su benchmark</b>${conB?`<table class="cmp" style="margin-top:6px"><thead><tr><th class="l"></th><th>Fondo</th><th>Benchmark</th></tr></thead><tbody>
  <tr><td>Valor hoy</td><td>${money(fin,f)}</td><td>${money(finb,f)}</td></tr>
  <tr><td>Ganancia</td><td class="${cls(gan)}">${money(gan,f)}</td><td class="${cls(finb-inv)}">${money(finb-inv,f)}</td></tr>
  <tr><td>Rentabilidad total</td><td>${P(fin/inv-1)}</td><td>${P(finb/inv-1)}</td></tr>
  <tr><td>Rentabilidad anual (TIR)</td><td>${tir==null?"–":P(tir)}</td><td>${tirb==null?"–":P(tirb)}</td></tr></tbody></table>
  <p class="small">Benchmark: ${esc(e.of)}. Mismas fechas e importes que el fondo. El índice no tiene comisiones.</p>`:
  `<p class="small" style="margin-top:8px">${e&&e.sin?esc(e.sin):"No hay datos del benchmark para todo el periodo elegido."}</p>`}</div></div>`;
 const labs=pts.map(p=>p.lab),ser=[{n:nameOf(f),c:SC[0],v:val}];if(conB)ser.push({n:"Benchmark",c:SC[2],v:valb});ser.push({n:"Capital aportado",c:"#9aa5a0",v:cap});
 lineChart($("#schart"),labs,ser,{fmt:mil})}
["#simp","#sap"].forEach(s=>$(s).oninput=calcSim);sel.onchange=calcSim;$("#sq").onchange=()=>{sel.dataset.f="";calcSim()};

// ---------- cartera
const EURF=F.filter(f=>f.div!="USD");
let filas=store.get("cartera",null)||[];
if(!filas.length){const g=(n,i)=>(EURF.filter(f=>f.g==n)[i]||EURF[0]).isin;filas=[[g("RENTA FIJA",4),40],[g("MIXTOS",0),30],[g("RENTA VARIABLE",5),30]]}
function pintarFilas(){$("#crows").innerHTML=filas.map(([i,w],k)=>{const f=byIsin[i];return`<div class="crow"><input list="dl" data-k="${k}" class="cf" value="${f?esc(lab(f)):""}" placeholder="Fondo…"><input type="number" min="0" max="100" step="5" data-k="${k}" class="cw" value="${w}"><button data-k="${k}" class="cx" title="Quitar">✕</button></div>`}).join("");
 document.querySelectorAll(".cf").forEach(x=>x.onchange=()=>{const f=find(x.value);filas[+x.dataset.k][0]=f?f.isin:"";guardar()});
 document.querySelectorAll(".cw").forEach(x=>x.oninput=()=>{filas[+x.dataset.k][1]=+x.value||0;guardar(false)});
 document.querySelectorAll(".cx").forEach(x=>x.onclick=()=>{filas.splice(+x.dataset.k,1);guardar()})}
function guardar(repintar=true){store.set("cartera",filas);if(repintar)pintarFilas();calcCartera()}
$("#cadd").onclick=()=>{if(filas.length<8){filas.push(["",0]);guardar()}};
$("#ceq").onclick=()=>{const n=filas.length;if(!n)return;const b=Math.floor(100/n);filas.forEach((r,k)=>r[1]=k==n-1?100-b*(n-1):b);guardar()};
$("#cper").onchange=calcCartera;$("#creb").onchange=calcCartera;
function calcCartera(){const out=$("#cout");const sel_=filas.map(([i,w])=>({f:byIsin[i],w:+w||0})).filter(x=>x.f&&x.w>0);
 const tot=sel_.reduce((s,x)=>s+x.w,0);$("#csum").innerHTML=`Suma de pesos: <b style="color:${Math.abs(tot-100)<0.01?"var(--pos)":"var(--neg)"}">${N2(tot,0)} %</b>`+(Math.abs(tot-100)<0.01?"":" (se reparte en proporción)");
 const usd=sel_.filter(x=>x.f.div=="USD");
 if(sel_.length<1){out.innerHTML='<div class="card">Añade al menos un fondo con peso.</div>';return}
 if(usd.length){out.innerHTML=`<div class="card warn">Las clases en dólares no se pueden mezclar: elige su clase en euros (${usd.map(x=>esc(nameOf(x.f))).join(", ")}).</div>`;return}
 const per=$("#cper").value,reb=$("#creb").value=="1";
 let s=per=="max"?0:Math.max(0,NM-1-(+per));for(const x of sel_){let k=s;while(k<NM&&x.f.v[k]==null)k++;s=Math.max(s,k)}
 if(s>=NM-2){out.innerHTML='<div class="card">No hay historia común suficiente para estos fondos en el periodo elegido.</div>';return}
 const W=sel_.map(x=>x.w/tot),labs=M.slice(s);let v=100,vals=[100],rets=[];let pesos=W.slice();
 for(let i=s+1;i<NM;i++){const r=sel_.map(x=>x.f.v[i]/x.f.v[i-1]-1);const rp=pesos.reduce((a,w,k)=>a+w*r[k],0);rets.push(rp);v*=1+rp;vals.push(v);
  if(!reb){const nw=pesos.map((w,k)=>w*(1+r[k]));const sm=nw.reduce((a,b)=>a+b,0);pesos=nw.map(w=>w/sm)}}
 const n=rets.length,anios=n/12,ra=Math.pow(v/100,1/anios)-1,m=rets.reduce((a,b)=>a+b,0)/n;
 const vol=Math.sqrt(rets.reduce((a,b)=>a+(b-m)**2,0)/(n-1))*Math.sqrt(12),dd=maxDD(vals);
 const neg=rets.filter(r=>r<0).length,peor=Math.min(...rets),mejor=Math.max(...rets);
 const occ=sel_.reduce((a,x,k)=>{const fi=FI[x.f.isin]||{},c=fi.costes_corrientes??fi.gastos_corrientes;return c==null?a:{s:a.s+W[k]*c,w:a.w+W[k]}},{s:0,w:0});
 const sri=sel_.reduce((a,x,k)=>{const r=(FI[x.f.isin]||{}).sri;return r?{s:a.s+W[k]*r,w:a.w+W[k]}:a},{s:0,w:0});
 const fstats=sel_.map((x,k)=>{const vs=x.f.v.slice(s);const rr=[];for(let i=1;i<vs.length;i++)rr.push(vs[i]/vs[i-1]-1);const mm=rr.reduce((a,b)=>a+b,0)/rr.length;
  return{x,w:W[k],ra:Math.pow(vs[vs.length-1]/vs[0],1/anios)-1,vol:Math.sqrt(rr.reduce((a,b)=>a+(b-mm)**2,0)/(rr.length-1))*Math.sqrt(12),rr,ct:W[k]*(vs[vs.length-1]/vs[0]-1)}});
 const heat=c=>{if(c==null)return"";const a=Math.abs(c);return c>=0?`background:rgba(192,57,43,${(a*0.55).toFixed(2)})`:`background:rgba(46,139,87,${(a*0.55).toFixed(2)})`};
 out.innerHTML=`<div class="kpis" style="margin-bottom:14px">
  <div class="kpi"><span class="small">Rentabilidad anualizada</span><b class="${ra<0?"neg":""}">${P(ra)}</b></div>
  <div class="kpi"><span class="small">Rentabilidad acumulada</span><b class="${v<100?"neg":""}">${P(v/100-1)}</b></div>
  <div class="kpi"><span class="small">Volatilidad anual</span><b>${P(vol)}</b></div>
  <div class="kpi"><span class="small">Máxima caída</span><b class="neg">${P(dd)}</b></div>
  <div class="kpi"><span class="small">Peor / mejor mes</span><b style="font-size:15px"><span class="neg">${P(peor)}</span> / ${P(mejor)}</b></div>
  <div class="kpi"><span class="small">Meses en positivo</span><b>${Math.round((n-neg)/n*100)} %</b></div>
  <div class="kpi"><span class="small">Gastos corrientes ponderados</span><b>${occ.w?N2(occ.s/occ.w)+" %":"–"}</b></div>
  <div class="kpi"><span class="small">Riesgo medio (SRI)</span><b>${sri.w?N2(sri.s/sri.w,1):"–"}</b></div></div>
 <div class="grid2"><div class="card"><b>Evolución de 100 € · ${esc(labs[0])} – ${esc(labs[labs.length-1])}</b><div id="cchart"></div></div>
 <div class="card"><b>Composición</b><table class="cmp" style="margin-top:6px"><thead><tr><th class="l">Fondo</th><th>Peso</th><th>Rent. anual.</th><th>Volat.</th><th>Riesgo</th><th>Aporta</th></tr></thead><tbody>
  ${fstats.map(o=>`<tr><td class="l" style="white-space:normal">${esc(nameOf(o.x.f))}</td><td>${N2(o.w*100,0)} %</td><td class="${o.ra<0?"neg":""}">${P(o.ra)}</td><td>${P(o.vol)}</td><td>${sriB((FI[o.x.f.isin]||{}).sri)}</td><td class="${o.ct<0?"neg":""}">${N2(o.ct*100)} pp</td></tr>`).join("")}
 </tbody></table><p class="small">"Aporta": peso inicial × rentabilidad acumulada de cada fondo (aproximado si se rebalancea).</p></div></div>
 ${sel_.length>1?`<div class="card"><b>Correlación entre los fondos (rentabilidades mensuales)</b><table class="heat cmp" style="margin-top:6px"><thead><tr><th class="l"></th>${fstats.map((o,k)=>`<th title="${esc(nameOf(o.x.f))}">${k+1}</th>`).join("")}</tr></thead><tbody>
  ${fstats.map((a,i)=>`<tr><td class="l" title="${esc(nameOf(a.x.f))}">${i+1}. ${esc(nameOf(a.x.f))}</td>${fstats.map((b,j)=>{const c=i==j?1:corr(a.rr,b.rr);return`<td style="${i==j?"background:#eee":heat(c)}">${c==null?"–":N2(c)}</td>`}).join("")}</tr>`).join("")}
 </tbody></table><p class="small">Cerca de 1: se mueven igual (diversifican poco). Cerca de 0 o negativo: diversifican más.</p></div>`:""}
 <p class="small">Cálculo con cierres de mes de cada fondo, en euros, sin comisiones de suscripción ni impuestos. ${reb?"Pesos constantes: se rebalancea cada mes.":"Sin rebalancear: cada fondo evoluciona libremente desde los pesos iniciales."}</p>`;
 lineChart($("#cchart"),labs,[{n:"Cartera",c:SC[0],v:vals}])}
// arranque
const fs=byIsin[store.get("sim","")]||F[0];$("#sq").value=lab(fs);
pintarFilas();
})();
</script>"""


VISUAL_CSS = r"""<style>
/* paleta y tipografía: cambiar aquí para adaptarlo a la guía de estilo del banco */
:root{--neg:#A33A30;--gris:#7A8580;--sombra:0 1px 2px rgba(20,40,30,.06),0 2px 8px rgba(20,40,30,.05)}
body{font-family:"Segoe UI",system-ui,-apple-system,Roboto,"Helvetica Neue",Arial,sans-serif;-webkit-font-smoothing:antialiased}
td,.kpi b,.big,svg text{font-variant-numeric:tabular-nums}svg text{font-family:inherit}
header{background:linear-gradient(100deg,#1F3B2D 0%,#28503C 100%)}header h1{letter-spacing:.2px;font-weight:600}
.card,.kpi{box-shadow:var(--sombra);border-color:#E6EBE8}.kpi{transition:transform .15s,box-shadow .15s}
.kpi:hover{transform:translateY(-1px);box-shadow:0 3px 12px rgba(20,40,30,.09)}
nav{box-shadow:0 1px 4px rgba(0,0,0,.05)}nav button{transition:color .15s,border-color .2s}nav button:hover{color:var(--dark)}
.bneg{color:var(--gris)}
#qnav{margin-left:auto;align-self:center;min-width:280px;font-size:12px;padding:5px 9px}#qnav+#presbtn{margin-left:0}
/* gráficos: las líneas se dibujan de izquierda a derecha y las barras aparecen */
svg path.draw{stroke-dasharray:1;stroke-dashoffset:1;animation:dibuja .9s cubic-bezier(.4,0,.2,1) forwards}
@keyframes dibuja{to{stroke-dashoffset:0}}
svg.aparece rect[fill]:not([fill=transparent]){animation:aparece .5s ease both}@keyframes aparece{from{opacity:0}to{opacity:1}}
@media (prefers-reduced-motion:reduce){svg path.draw{animation:none;stroke-dashoffset:0}svg.aparece rect{animation:none}.panel.on{animation:none}}
@media print{#qnav{display:none}.card,.kpi{box-shadow:none}svg path.draw{animation:none;stroke-dashoffset:0;stroke-dasharray:none}}
</style>"""

VISUAL_JS = r"""<script>
(function(){
const quieto=()=>document.body.classList.contains("printing")||matchMedia("(prefers-reduced-motion: reduce)").matches;
// líneas: se animan solo cuando cambia lo que se dibuja (no al mover controles que redibujan lo mismo)
const _lc=lineChart;
lineChart=function(el,labels,series,o){_lc(el,labels,series,o);if(!el||quieto())return;
 const k=(labels[0]||"")+"|"+labels.length+"|"+series.map(s=>s.n).join(",");if(el.dataset.ak===k)return;el.dataset.ak=k;
 el.querySelectorAll('svg path[fill="none"]').forEach(p=>{p.setAttribute("pathLength","1");p.classList.add("draw")})};
const _bc=barChart;
barChart=function(el,cats,series,o){_bc(el,cats,series,o);if(!el||quieto())return;
 const k=cats.join(",")+"|"+series.map(s=>s.n).join(",");if(el.dataset.ak===k)return;el.dataset.ak=k;
 const sv=el.querySelector("svg");if(!sv)return;sv.classList.add("aparece");
 sv.querySelectorAll("rect").forEach((r,i)=>r.style.animationDelay=Math.min(i*18,450)+"ms")};
// cifras clave que cuentan hasta su valor al abrir la ficha de un fondo
function fmtES(v,dec){const s=Math.abs(v).toFixed(dec).split(".");return(v<0?"-":"")+s[0].replace(/\B(?=(\d{3})+(?!\d))/g,".")+(dec?","+s[1]:"")}
function cuenta(b){const m=b.textContent.trim().match(/^([+-]?)(\d{1,3}(?:\.\d{3})*|\d+)(?:,(\d+))?(.*)$/);if(!m)return;
 const dec=m[3]?m[3].length:0,fin=parseFloat(m[2].replace(/\./g,"")+(dec?"."+m[3]:""))*(m[1]=="-"?-1:1),suf=m[4],pre=m[1]=="+"?"+":"";
 if(!isFinite(fin))return;const t0=performance.now(),dur=700;
 const paso=t=>{const p=Math.min(1,(t-t0)/dur),e=1-Math.pow(1-p,3);b.textContent=(fin>=0?pre:"")+fmtES(fin*e,dec)+suf;if(p<1)requestAnimationFrame(paso)};
 requestAnimationFrame(paso)}
let ultima="";const _of=openFicha;
openFicha=function(f){_of(f);if(!f||quieto()||f.isin===ultima){if(f)ultima=f.isin;return}ultima=f.isin;
 document.querySelectorAll("#fbody .kpis .kpi b, #fbody .card:first-of-type b[style*='font-size:20px']").forEach(cuenta)};
// buscador siempre a mano en la barra de pestañas: abre la ficha del fondo
const nav=document.querySelector("nav"),pb=document.getElementById("presbtn");
const q=document.createElement("input");q.id="qnav";q.type="search";q.setAttribute("list","dl");q.placeholder="Ir a la ficha de un fondo (nombre o ISIN)…";
nav.insertBefore(q,pb||null);
q.onchange=()=>{const f=find(q.value);if(!f)return;const b=nav.querySelector('button[data-p="ficha"]');if(b)b.click();openFicha(f);q.value="";q.blur();window.scrollTo({top:0,behavior:"smooth"})};
})();
</script>"""


def anadir_extras(html, avisos):
    a = '<button data-p="ranking">Ranking</button>'
    b = '<section id="ranking" class="panel">'
    if a not in html or b not in html or "</body>" not in html or "</head>" not in html:
        avisos.append("Herramientas (cartera, simulador, PDF): no encuentro dónde añadirlas."); return html
    html = html.replace(a, '<button data-p="cartera">Cartera</button><button data-p="simulador">Simulador</button>' + a, 1)
    html = html.replace(b, EXTRAS_HTML + b, 1)
    html = html.replace("</head>", EXTRAS_CSS + VISUAL_CSS + "</head>", 1)
    # frente al benchmark: verde cuando lo bate, gris (no rojo) cuando queda por detrás
    for a_, b_ in (("(x>=0?' class=\"best\"':' class=\"neg\"')", "(x>=0?' class=\"best\"':' class=\"bneg\"')"),
                   ("(x>=0?' style=\"color:#006100\"':' class=\"neg\"')", "(x>=0?' style=\"color:#006100\"':' class=\"bneg\"')")):
        if a_ in html:
            html = html.replace(a_, b_)
        else:
            avisos.append("Detalles visuales: no encuentro el color de la diferencia con el benchmark.")
    # colores de grupo neutros: el rojo y el verde quedan solo para negativo / positivo
    cambios = {
        'const COL={"RENTA FIJA":"#2F6EBA","MIXTOS":"#8E44AD","GESTIÓN ALTERNATIVA":"#E67E22","RENTA VARIABLE":"#1F7A4D","TEMÁTICOS Y SECTORIALES":"#C0392B"};':
            'const COL={"RENTA FIJA":"#2F6EBA","MIXTOS":"#7E5AA8","GESTIÓN ALTERNATIVA":"#B9852B","RENTA VARIABLE":"#1F7F8C","TEMÁTICOS Y SECTORIALES":"#5B6770"};',
        # el ranking se abre dentro de un grupo (comparar monetarios con temáticos no tiene sentido) y recuerda la elección
        '$("#rm").onchange=renderRank;$("#rg").onchange=renderRank;renderRank();':
            '$("#rg").value=store.get("rg",GROUPS[0]);$("#rm").onchange=renderRank;'
            '$("#rg").onchange=()=>{store.set("rg",$("#rg").value);renderRank()};renderRank();',
        'colors:xs.map(f=>COL[f.g]||"#2E8B57")}],{horizontal:true});':
            'colors:xs.map(f=>k!="vol"&&f.r[k]<0?"#C98A84":COL[f.g]||"#2E8B57")}],{horizontal:true});',
        '<div class="card" id="rbody"></div>':
            '<div class="card" id="rbody"></div><p class="small">Para comparar con sentido, mejor entre fondos del mismo grupo: '
            'tienen riesgos y objetivos parecidos. Rentabilidades pasadas no garantizan rentabilidades futuras.</p>',
    }
    for a_, b_ in cambios.items():
        if a_ in html:
            html = html.replace(a_, b_, 1)
        else:
            avisos.append(f"Detalles visuales: no encuentro «{a_[:40]}…».")
    i = html.rindex("</body>")
    return html[:i] + EXTRAS_JS + VISUAL_JS + html[i:]
