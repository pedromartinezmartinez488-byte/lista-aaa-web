"""Web diaria de la Lista AAA (GitHub Pages). Proceso APARTE del informe mensual por correo:
no envía nada, no usa secretos y no toca el repositorio privado.

Pasos: descarga los VL (FT, BCE, quefondos) -> Excel completo (mismo cálculo que el informe)
-> recálculo -> app HTML -> carpeta _site/ (index.html + estado.json) que publica GitHub Pages.

Uso:  python web/run_web.py                 (nube: recálculo con LibreOffice)
      python web/run_web.py --sin-descargas --excel   (prueba local con los datos guardados y Excel)
"""
import datetime as dt, json, os, shutil, subprocess, sys, threading, time
from zoneinfo import ZoneInfo

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
S = os.path.join(BASE, "scripts"); LO = os.path.join(BASE, "nube", "lo")
TMP = os.path.join(BASE, "tmp"); SITE = os.path.join(BASE, "_site")
PY = sys.executable
os.environ.setdefault("PYTHONUTF8", "1")
SIN_DESCARGAS = "--sin-descargas" in sys.argv
EXCEL = "--excel" in sys.argv
try:
    AHORA = dt.datetime.now(ZoneInfo("Europe/Madrid"))
except Exception:   # Windows sin tzdata (solo pruebas locales)
    AHORA = dt.datetime.now().astimezone()
avisos = []


def paso(nombre, args, fatal=True, cwd=S, timeout=1800):
    print(f"\n=== {nombre} ===", flush=True)
    t0 = time.time(); lineas = []
    p = subprocess.Popen(args if args[0].lower().endswith("powershell") else [PY, "-X", "utf8", "-u"] + args,
                         cwd=cwd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, bufsize=1,
                         encoding="utf8", errors="replace")
    vigia = threading.Timer(timeout, p.kill); vigia.start()
    try:
        for l in p.stdout:
            print(l, end="", flush=True); lineas.append(l)
        p.wait()
    finally:
        vigia.cancel()
    salida = "".join(lineas)
    if p.returncode != 0:
        msg = f"{nombre} falló (código {p.returncode}): {salida.strip()[-400:]}"
        if fatal:
            raise RuntimeError(msg)
        avisos.append(f"{nombre}: algunas descargas fallaron; se usan los datos guardados.")
    print(f"--- {nombre}: {time.time() - t0:.0f} s", flush=True)
    return salida


def recalcular(xlsx):
    if EXCEL:   # prueba local en Windows
        paso("Recálculo con Excel", ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                                     os.path.join(BASE, "web", "recalc.ps1"), xlsx], cwd=BASE)
        return
    out = paso("Recálculo con LibreOffice", [os.path.join(LO, "recalc.py"), xlsx, "600"], cwd=LO)
    rc = json.JSONDecoder().raw_decode(out[out.index("{"):])[0]
    errs = rc.get("error_summary") or {}
    previstos = rc.get("status") == "errors_found" and set(errs) <= {"#N/A"} and all(
        loc.startswith(("Base 100!", "Datos comparador!")) for e in errs.values() for loc in e.get("locations", []))
    if rc.get("status") != "success" and not previstos:
        raise RuntimeError(f"Recálculo con errores: {json.dumps(rc, ensure_ascii=False)[:800]}")
    print(f"Recálculo correcto: {rc.get('total_formulas')} fórmulas.")


PERIODOS = (("m1", 1, 1), ("m3", 3, 1), ("m6", 6, 1), ("a1", 12, 1), ("a3", 36, 3), ("a5", 60, 5))


def series_diarias():
    """Series diarias de VL, construidas igual que en build.py (incluidas las clases estimadas en EUR)."""
    sys.path.insert(0, S)
    import csv
    import prep
    funds = list(csv.DictReader(open(os.path.join(S, "funds.csv"), encoding="utf8"), delimiter=";"))
    ser = {}
    for f in funds:
        i = f["isin"]
        ser[i] = prep.pseries(i) if i in prep.precise else prep.to_eur(prep.pseries("SIS_" + i))
    if os.environ.get("LISTA_AAA_HOY"):
        hoy = dt.date.fromisoformat(os.environ["LISTA_AAA_HOY"])
        ser = {k: {d: v for d, v in s.items() if d < hoy} for k, s in ser.items()}
    return ser


def meses_atras(d, n):
    import calendar
    t = d.year * 12 + d.month - 1 - n
    y, m = t // 12, t % 12 + 1
    return dt.date(y, m, min(d.day, calendar.monthrange(y, m)[1]))


def rent_periodos(s, hasta=None):
    """Rentabilidades 1/3/6 meses y 1/3/5 años (anualizadas 3 y 5) hasta el último VL (o hasta 'hasta').
    Base = último VL publicado en o antes de la misma fecha N meses atrás (si el fondo ya existía)."""
    fechas = sorted(d for d in s if hasta is None or d <= hasta)
    if not fechas:
        return {}
    fin = fechas[-1]
    # con 'hasta' a fin de mes, se mide de cierre de mes a cierre de mes (igual que el Excel)
    ref = hasta or fin
    out = {}
    for k, n, anios in PERIODOS:
        obj = meses_atras(ref, n)
        if hasta is not None:
            import calendar
            obj = obj.replace(day=calendar.monthrange(obj.year, obj.month)[1])
        prev = [d for d in fechas if d <= obj]
        if not prev or (obj - prev[-1]).days > 10:
            out[k] = None; continue
        r = s[fin] / s[prev[-1]] - 1
        out[k] = round((1 + r) ** (1 / anios) - 1 if anios > 1 else r, 8)
    return out


def actualizar_periodos(d):
    """Sustituye en los datos de la app las rentabilidades por periodo (a cierre de mes) por las calculadas
    hasta el último VL de cada fondo. Devuelve cuántos fondos se han actualizado."""
    ser = series_diarias(); n = 0
    for f in d["funds"]:
        s = ser.get(f["isin"])
        if not s:
            continue
        nuevo = rent_periodos(s)
        for k, _, _ in PERIODOS:
            if k in nuevo:
                f["r"][k] = nuevo[k]
        n += 1
    return n


# ---------------------------------------------------------------- pestaña Benchmark
def _asof(fechas, valores, d, tol=7):
    """Último valor en o antes de d (como mucho 'tol' días antes)."""
    import bisect
    i = bisect.bisect_right(fechas, d) - 1
    if i < 0 or (d - fechas[i]).days > tol:
        return None
    return valores[i]


def _serie_ord(s):
    ks = sorted(s)
    return ks, [s[k] for k in ks]


def _convertir(tipo, modo, x, d, fx_on, hf):
    """Lleva un precio a la divisa de la clase. fx = USD por EUR (BCE); hf = factor de cobertura EUR/USD
    (MSCI World cubierto / MSCI World en USD), que recoge el coste o beneficio de cubrir el dólar.
    tipo: c liquidez EUR, u ETF sin cubrir en EUR, h ETF cubierto a EUR, d ETF sin cubrir en USD.
    modo: eur (clase EUR sin cubrir), eurh (clase cubierta a EUR), usd (clase en USD)."""
    if modo == "eur":
        if tipo in ("c", "u", "h"):
            return x
        f = fx_on(d); return x / f if f else None
    if modo == "eurh":
        if tipo in ("c", "h"):
            return x
        f, h = fx_on(d), hf(d)
        if not (f and h):
            return None
        return x * f * h if tipo == "u" else x * h
    # usd
    if tipo == "d":
        return x
    if tipo == "h":
        h = hf(d); return x / h if h else None
    f = fx_on(d); return x * f if f else None


def indice_benchmark(spec, raw, fx_on, hf):
    """Serie diaria del benchmark en la divisa de la clase del fondo (dict fecha -> valor)."""
    modo = spec["modo"]; base_usd = modo in ("usd", "usd2eur")

    def preparar(comp):
        comps = []
        for w, k in comp:
            tipo, s = raw[k]["tipo"], raw[k]["s"]
            conv = {}
            for d, x in s.items():
                v = _convertir(tipo, "usd" if base_usd else modo, x, d, fx_on, hf)
                if v is not None:
                    conv[d] = v
            if spec.get("spread"):
                d0 = min(conv)
                conv = {d: v * (1 + spec["spread"]) ** ((d - d0).days / 365) for d, v in conv.items()}
            comps.append((w, conv))
        return comps

    comps = preparar(spec["comp"])
    # "antes": benchmark anterior vigente hasta una fecha (cambio de índice oficial).
    antes = spec.get("antes"); hasta = None; comps_ant = []
    if antes:
        hasta = dt.date.fromisoformat(antes["hasta"]); comps_ant = preparar(antes["comp"])
    fechas = sorted(set.intersection(*[set(c) for _, c in comps + comps_ant]))
    if len(fechas) < 2:
        return {}
    out = {fechas[0]: 100.0}; v = 100.0
    for a, b in zip(fechas, fechas[1:]):
        cs = comps_ant if (hasta and b <= hasta) else comps
        v *= 1 + sum(w * (c[b] / c[a] - 1) for w, c in cs)
        out[b] = v
    if modo == "usd2eur":
        out = {d: x / fx_on(d) for d, x in out.items() if fx_on(d)}
    return out


def datos_benchmark(d):
    """Rentabilidades fondo vs benchmark (mismas fechas) y evolución semanal base 100 para la pestaña."""
    import calendar
    sys.path.insert(0, S)
    import prep
    cfg = json.load(open(os.path.join(S, "benchmarks.json"), encoding="utf8"))
    pb = os.path.join(S, "bench.json")
    if not os.path.exists(pb):
        avisos.append("Benchmark: no hay series descargadas; la pestaña no se muestra."); return None
    bj = json.load(open(pb, encoding="utf8"))
    hoy = dt.date.fromisoformat(os.environ["LISTA_AAA_HOY"]) if os.environ.get("LISTA_AAA_HOY") else None
    raw = {}
    for k, s in cfg["series"].items():
        ser = {dt.date.fromisoformat(a): b for a, b in bj.get(k, []) if hoy is None or dt.date.fromisoformat(a) < hoy}
        raw[k] = {"tipo": s["tipo"], "s": ser, "etf": s["etf"]}
    for k, s in cfg["series"].items():   # empalme: historia anterior tomada de otra serie, reescalada
        e = s.get("empalme")
        if e and raw[k]["s"] and raw[e]["s"]:
            d0 = min(raw[k]["s"]); ef, ev = _serie_ord(raw[e]["s"]); b0 = _asof(ef, ev, d0)
            if b0:
                esc = raw[k]["s"][d0] / b0
                raw[k]["s"] = {**{dd: v * esc for dd, v in raw[e]["s"].items() if dd < d0}, **raw[k]["s"]}
    wf, wv = _serie_ord(raw["WORLD"]["s"]); hf_, hv = _serie_ord(raw["WORLDH"]["s"])

    def hf(dd):
        a, b, f = _asof(wf, wv, dd), _asof(hf_, hv, dd), prep.fx_on(dd)
        return b / (a * f) if a and b and f else None
    fondos = series_diarias(); res = {}
    for f in d["funds"]:
        i = f["isin"]; spec = cfg["fondos"].get(i)
        if not spec:
            continue
        e = {"of": spec["oficial"], "fu": spec.get("fuente", ""), "no": spec.get("nota", "")}
        s = fondos.get(i) or {}
        if not spec.get("comp"):
            e["sin"] = spec.get("sin_serie", "Fondo sin índice de referencia: no hay comparación.")
            res[i] = e; continue
        e["se"] = " + ".join((f"{round(w * 100)}% " if len(spec["comp"]) > 1 else "") + raw[k]["etf"] for w, k in spec["comp"]) \
            + (f" + {spec['spread'] * 100:.2f}% anual".replace(".", ",") if spec.get("spread") else "")
        b = indice_benchmark(spec, raw, prep.fx_on, hf)
        if not s or not b:
            e["sin"] = "Sin datos suficientes."; res[i] = e; continue
        ff, fv = _serie_ord(s); bf, bv = _serie_ord(b)
        fin = ff[-1]; e["fin"] = fin.isoformat(); e["desde"] = bf[0].isoformat()
        rf, rb = {}, {}
        objetivos = [(k, meses_atras(fin, n), anios) for k, n, anios in PERIODOS]
        objetivos.append(("ytd", dt.date(fin.year - 1, 12, 31), 1))
        for k, obj, anios in objetivos:
            prev = [x for x in ff if x <= obj]
            if not prev or (obj - prev[-1]).days > 10:
                rf[k] = rb[k] = None; continue
            d0 = prev[-1]
            r = s[fin] / s[d0] - 1
            rf[k] = round((1 + r) ** (1 / anios) - 1 if anios > 1 else r, 6)
            b0, b1 = _asof(bf, bv, d0), _asof(bf, bv, fin)
            if b0 and b1 and bf[0] <= d0 + dt.timedelta(days=3):
                r = b1 / b0 - 1
                rb[k] = round((1 + r) ** (1 / anios) - 1 if anios > 1 else r, 6)
            else:
                rb[k] = None
        e["rf"], e["rb"] = rf, rb
        # evolución semanal (último dato de cada semana), 5 años
        ini = meses_atras(fin, 60); sem = {}
        for x in ff:
            if x >= ini:
                sem[x.isocalendar()[:2]] = x
        pts = sorted(sem.values())
        if pts and pts[-1] != fin:
            pts.append(fin)
        e["t"] = [x.strftime("%d/%m/%y") for x in pts]
        vb = [None if x < bf[0] else _asof(bf, bv, x) for x in pts]
        b0 = next((v for v in vb if v), None)
        e["vf"] = [round(s[x] / s[pts[0]] * 100, 2) for x in pts]
        e["vb"] = [None if v is None else round(v / b0 * 100, 2) for v in vb]
        res[i] = e
    return res


BENCH_HTML = """<section id="benchmark" class="panel">
 <div class="tools"><input id="bq" list="dl" placeholder="Escribe para buscar un fondo…" style="min-width:420px"></div>
 <div id="bbody"></div>
 <div class="card" style="padding:0;overflow:auto;max-height:70vh"><table id="btbl"><thead><tr><th class="l">Fondo</th><th class="l">Benchmark oficial</th><th>1 año fondo</th><th>1 año bench.</th><th>Dif. 1 año</th><th>Dif. 3 años anual.</th><th>Dif. 5 años anual.</th></tr></thead><tbody></tbody></table></div>
 <p class="small">Benchmark oficial según el folleto, KID o ficha de cada gestora. Como los índices oficiales no se publican gratis, se calculan con el ETF o fondo índice que los replica, sin sus comisiones. Las clases cubiertas se comparan con el índice cubierto a euros y las clases en dólares con el índice en dólares. Rentabilidades medidas entre las mismas fechas que el fondo, hasta su último VL. Pulsa en una fila para ver el detalle.</p>
</section>
"""

BENCH_JS = r"""<script>
(function(){const B=D.bench||{};const BP=[["ytd",null],["m1","1 mes"],["m3","3 meses"],["m6","6 meses"],["a1","1 año"],["a3","3 años (anual.)"],["a5","5 años (anual.)"]];
const dif=(a,b)=>a==null||b==null?null:a-b,cls=v=>v!=null&&v<0?' class="neg"':"";
let bwin=store.get("bwin",36);
function ytdLab(e){return e.fin?"Año "+e.fin.slice(0,4):"Año"}
function renderB(f){const box=$("#bbody");if(!f){box.innerHTML="";return}const e=B[f.isin];store.set("bench",f.isin);$("#bq").value=lab(f);
 if(!e){box.innerHTML='<div class="card">Sin información de benchmark para este fondo.</div>';return}
 let h=`<div class="card"><b>${esc(nameOf(f))}</b> <span class="small">${esc(f.isin)}</span><table class="cmp" style="margin-top:8px"><tbody>
 <tr><td>Benchmark oficial</td><td class="l" style="white-space:normal">${esc(e.of)}</td></tr>
 ${e.se?`<tr><td>Serie usada para calcularlo</td><td class="l" style="white-space:normal">${esc(e.se)}${e.desde?` <span class="small">(datos desde ${fd(e.desde)})</span>`:""}</td></tr>`:""}
 ${e.no?`<tr><td>Nota</td><td class="l" style="white-space:normal">${esc(e.no)}</td></tr>`:""}
 <tr><td>Fuente</td><td class="l" style="white-space:normal">${esc(e.fu)}</td></tr></tbody></table></div>`;
 if(e.sin){box.innerHTML=h+`<div class="card">${esc(e.sin)}</div>`;return}
 h+=`<div class="grid2"><div class="card"><b>Rentabilidad hasta ${fd(e.fin)}</b><table class="cmp" style="margin-top:6px"><thead><tr><th class="l"></th><th>Fondo</th><th>Benchmark</th><th>Diferencia</th></tr></thead><tbody>`+
 BP.map(([k,n])=>{const a=e.rf[k],b=e.rb[k],x=dif(a,b);return `<tr><td>${n||ytdLab(e)}</td><td${cls(a)}>${P(a)||"–"}</td><td${cls(b)}>${P(b)||"–"}</td><td${x!=null?(x>=0?' class="best"':' class="neg"'):""}>${x==null?"–":(x>=0?"+":"")+N2(x*100)+" pp"}</td></tr>`}).join("")+
 `</tbody></table><p class="small">Diferencia en puntos porcentuales; en verde, cuando el fondo bate a su benchmark.</p></div>
 <div class="card"><div style="display:flex;justify-content:space-between;align-items:center"><b>Evolución de 100 €</b><span class="seg" id="bseg">${[[12,"1 año"],[36,"3 años"],[60,"5 años"]].map(([m,t])=>`<button data-m="${m}" class="${m==bwin?"on":""}">${t}</button>`).join("")}</span></div><div id="bchart"></div></div></div>`;
 box.innerHTML=h;const T=(D.bcal||[])[e.t]||[];
 const draw=()=>{let s=Math.max(0,T.length-1-Math.round(bwin*52/12));while(s<T.length&&(e.vf[s]==null||e.vb[s]==null))s++;
  if(s>=T.length-1){$("#bchart").innerHTML='<p class="small">Sin datos comunes suficientes para este periodo.</p>';return}
  lineChart($("#bchart"),T.slice(s),[{n:nameOf(f),c:SC[0],v:e.vf.slice(s).map(v=>v==null?null:v/e.vf[s]*100)},{n:"Benchmark",c:SC[2],v:e.vb.slice(s).map(v=>v==null?null:v/e.vb[s]*100)}])};
 draw();document.querySelectorAll("#bseg button").forEach(b=>b.onclick=()=>{bwin=+b.dataset.m;store.set("bwin",bwin);document.querySelectorAll("#bseg button").forEach(x=>x.classList.toggle("on",x==b));draw()})}
function renderBT(){let g="",h="";for(const f of F){const e=B[f.isin];if(!e)continue;if(f.g!=g){g=f.g;h+=`<tr class="grp"><td colspan="7">${esc(g)}</td></tr>`}
 const rf=e.rf||{},rb=e.rb||{},c=v=>`<td${v!=null&&v<0?' class="neg"':""}>${v==null?"–":P(v)}</td>`,dd=k=>{const x=dif(rf[k],rb[k]);return `<td${x!=null?(x>=0?' style="color:#006100"':' class="neg"'):""}>${x==null?"–":(x>=0?"+":"")+N2(x*100)+" pp"}</td>`};
 h+=`<tr data-i="${f.isin}"><td class="l">${esc(nameOf(f))}</td><td class="l" style="white-space:normal;min-width:260px;font-size:12px">${esc(e.of)}</td>${c(rf.a1)}${c(rb.a1)}${dd("a1")}${dd("a3")}${dd("a5")}</tr>`}
 const tb=$("#btbl tbody");tb.innerHTML=h;tb.querySelectorAll("tr[data-i]").forEach(r=>r.onclick=()=>{renderB(byIsin[r.dataset.i]);window.scrollTo(0,0)})}
$("#bq").onchange=()=>renderB(find($("#bq").value));
renderBT();renderB(byIsin[store.get("bench","")]||F[0]);
})();
</script>
"""


def anadir_pestana_benchmark(html):
    a = '<button data-p="ranking">Ranking</button>'
    b = '<section id="ranking" class="panel">'
    if a not in html or b not in html or "</body>" not in html:
        raise RuntimeError("No encuentro dónde añadir la pestaña Benchmark.")
    html = html.replace(a, '<button data-p="benchmark">Benchmark</button>' + a, 1)
    html = html.replace(b, BENCH_HTML + b, 1)
    i = html.rindex("</body>")
    return html[:i] + BENCH_JS + html[i:]


def adaptar_a_web(html, fecha_datos):
    """Textos de la versión web (la lógica y las cifras son las mismas que las del archivo del correo)."""
    cambios = {
        '" · Archivo generado el "+D.generado+"."':
            '" · Web actualizada el "+D.generado+" (cada día laborable)."',
        "Es un único archivo: guárdalo en tu ordenador o en una carpeta compartida y ábrelo con doble clic (Edge, Chrome…). "
        "Funciona sin internet y no envía datos a ningún sitio. Cada mes llega una versión nueva en el correo de la Lista AAA: sustituye la anterior.":
            "Esta es la versión web: se actualiza sola cada día laborable con el último valor liquidativo publicado de cada fondo. "
            "No guarda ni envía datos tuyos; las selecciones del comparador solo se recuerdan en tu navegador. "
            "El informe mensual oficial sigue llegando por correo el día 4.",
        "<title>Lista AAA · Consulta de fondos</title>": "<title>Lista AAA · Consulta diaria de fondos</title>",
    }
    for a, b in cambios.items():
        if a not in html:
            raise RuntimeError(f"No encuentro el texto a adaptar: {a[:60]}…")
        html = html.replace(a, b)
    return html.replace("<head>", '<head><meta name="robots" content="noindex,nofollow">', 1)


def main():
    print(f"Web diaria · {AHORA:%Y-%m-%d %H:%M} (Madrid) · descargas={not SIN_DESCARGAS}", flush=True)
    os.makedirs(TMP, exist_ok=True)
    if not SIN_DESCARGAS:
        paso("Descarga FT (clases hermanas), BCE y quefondos", ["fetch_extra.py"], fatal=False, timeout=1200)
        paso("Descarga VL de FT", ["fetch_precise.py"], fatal=False, timeout=1200)
        paso("Descarga series de benchmarks (FT)", ["fetch_benchmarks.py"], fatal=False, timeout=900)
    full = os.path.join(TMP, "Completo.xlsx")
    paso("Excel completo (mismo cálculo que el informe)", ["build.py", full])
    recalcular(full)
    app = os.path.join(TMP, "app.html")
    paso("App HTML", ["build_app.py", full, app])
    html = open(app, encoding="utf8").read()
    pre, resto = html.split("const D=", 1)
    js, post = resto.split(";\n", 1)
    d = json.loads(js)
    n = actualizar_periodos(d)
    print(f"Rentabilidades por periodo recalculadas hasta el último VL: {n} fondos")
    mes_cierre = d["sub"].split("(", 1)[1].split(")", 1)[0] if "(" in d["sub"] else "último cierre de mes"
    d["sub"] = (f"Rentabilidades hasta el último VL de cada fondo (columna Fecha); '{d['curlab']}' y '{d['ytdlab']}' "
                f"también. Gráficos, años naturales y volatilidad, con cierres de mes (hasta {mes_cierre}).")
    try:
        bench = datos_benchmark(d)
    except Exception as e:   # la pestaña es un añadido: si falla, se publica el resto igual
        import traceback; traceback.print_exc()
        avisos.append(f"Benchmark: no se ha podido calcular ({type(e).__name__}: {e})."); bench = None
    if bench:
        cal = {}   # las fechas del gráfico se comparten entre fondos (ocupa mucho menos)
        for e in bench.values():
            if "t" in e:
                e["t"] = cal.setdefault(tuple(e["t"]), len(cal))
        d["bench"] = bench; d["bcal"] = [list(t) for t in cal]
        print(f"Benchmark: {sum(1 for e in bench.values() if 'rf' in e)} fondos con comparación, "
              f"{sum(1 for e in bench.values() if 'sin' in e)} sin serie o sin índice")
    html =pre + "const D=" + json.dumps(d, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/") + ";\n" + post
    fechas = sorted(f["fecha"] for f in d.get("funds", []) if f.get("fecha"))
    fecha_datos = fechas[-1] if fechas else None
    shutil.rmtree(SITE, ignore_errors=True); os.makedirs(SITE)
    html = adaptar_a_web(html, fecha_datos)
    if bench:
        html = anadir_pestana_benchmark(html)
    open(os.path.join(SITE, "index.html"), "w", encoding="utf8").write(html)
    open(os.path.join(SITE, ".nojekyll"), "w").close()
    open(os.path.join(SITE, "robots.txt"), "w").write("User-agent: *\nDisallow: /\n")
    estado = {"actualizado": AHORA.isoformat(timespec="minutes"), "ultimo_vl": fecha_datos,
              "fondos": len(d.get("funds", [])), "avisos": avisos}
    json.dump(estado, open(os.path.join(SITE, "estado.json"), "w", encoding="utf8"), ensure_ascii=False, indent=1)
    print("\nESTADO", json.dumps(estado, ensure_ascii=False))
    if estado["fondos"] < 80:
        raise RuntimeError(f"Solo {estado['fondos']} fondos en la app: no se publica.")


if __name__ == "__main__":
    main()
