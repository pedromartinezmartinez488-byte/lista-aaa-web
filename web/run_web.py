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
        # años naturales: fondo frente a benchmark (el año en curso, hasta el último VL)
        an = []
        for y in range(fin.year - 5, fin.year + 1):
            d0 = _asof(ff, ff, dt.date(y - 1, 12, 31), 10)
            d1 = fin if y == fin.year else _asof(ff, ff, dt.date(y, 12, 31), 10)
            if not d0 or not d1 or d1 <= d0:
                continue
            a = s[d1] / s[d0] - 1
            b0_, b1_ = _asof(bf, bv, d0), _asof(bf, bv, d1)
            bb = b1_ / b0_ - 1 if b0_ and b1_ and bf[0] <= d0 + dt.timedelta(days=3) else None
            an.append([y, round(a, 6), None if bb is None else round(bb, 6)])
        e["an"] = an
        # benchmark a cada cierre de mes de la web (y al último VL), para el simulador
        bm = []
        for lab_ in d.get("months", []):
            fm = fin_de_mes(lab_)
            v = _asof(bf, bv, fm, 10) if fm and fm >= bf[0] else None
            bm.append(None if v is None else round(v, 4))
        e["bm"] = bm; e["bfin"] = round(_asof(bf, bv, fin, 10) or 0, 4) or None
        res[i] = e
    # métricas de riesgo con datos diarios, para todos los fondos
    try:
        d["riesgo"] = {f["isin"]: riesgo_fondo(fondos.get(f["isin"]) or {},
                                               raw["TBILL"]["s"] if f.get("div") == "USD" else raw["ESTR"]["s"])
                       for f in d["funds"]}
    except Exception as ex:
        import traceback; traceback.print_exc()
        avisos.append(f"Métricas de riesgo: no se han podido calcular ({type(ex).__name__}: {ex}).")
    return res


MESES_ES = {"ene": 1, "feb": 2, "mar": 3, "abr": 4, "may": 5, "jun": 6, "jul": 7, "ago": 8, "sep": 9, "oct": 10, "nov": 11, "dic": 12}


def fin_de_mes(lab_):
    """'dic-20' -> 2020-12-31."""
    import calendar
    try:
        m, y = lab_.split("-"); m = MESES_ES[m.lower()[:3]]; y = 2000 + int(y)
        return dt.date(y, m, calendar.monthrange(y, m)[1])
    except Exception:
        return None


def riesgo_fondo(s, rfs):
    """Volatilidad y Sharpe a 3 años (semanal), máxima caída a 5 años (diaria) y caída actual desde máximos."""
    if len(s) < 60:
        return {}
    ff, fv = _serie_ord(s); fin = ff[-1]; out = {"fin": fin.isoformat()}
    # semanal: último dato de cada semana
    ini3 = meses_atras(fin, 36); sem = {}
    for x in ff:
        if x >= ini3 - dt.timedelta(days=7):
            sem[x.isocalendar()[:2]] = x
    pts = sorted(sem.values())
    rets = [s[b] / s[a] - 1 for a, b in zip(pts, pts[1:])]
    d0 = _asof(ff, ff, ini3, 10)
    if len(rets) >= 130 and d0:
        m = sum(rets) / len(rets)
        vol = (sum((r - m) ** 2 for r in rets) / (len(rets) - 1)) ** 0.5 * 52 ** 0.5
        anios = (fin - d0).days / 365.25
        r3 = (s[fin] / s[d0]) ** (1 / anios) - 1
        out["vol3"] = round(vol, 5); out["r3"] = round(r3, 5)
        rf_f, rf_v = _serie_ord(rfs) if rfs else ([], [])
        a, b = (_asof(rf_f, rf_v, d0), _asof(rf_f, rf_v, fin)) if rf_f else (None, None)
        if a and b and vol > 0:
            rf3 = (b / a) ** (1 / anios) - 1
            out["rf3"] = round(rf3, 5); out["sharpe3"] = round((r3 - rf3) / vol, 3)
    # máxima caída: últimos 5 años (o desde el inicio de la serie)
    ini5 = meses_atras(fin, 60)
    xs = [x for x in ff if x >= ini5]
    out["dd_desde"] = xs[0].isoformat()
    pico_v, pico_d = s[xs[0]], xs[0]; mejor = (0.0, None, None)
    for x in xs:
        v = s[x]
        if v > pico_v:
            pico_v, pico_d = v, x
        dd = v / pico_v - 1
        if dd < mejor[0]:
            mejor = (dd, pico_d, x)
    if mejor[1]:
        dd, p, t = mejor
        rec = next((x for x in xs if x > t and s[x] >= s[p]), None)
        out.update({"dd": round(dd, 5), "dd_pico": p.isoformat(), "dd_valle": t.isoformat(),
                    "dd_rec": rec.isoformat() if rec else None,
                    "dd_dias": (rec - p).days if rec else None})
    maximo = max(s[x] for x in xs)
    out["dd_actual"] = round(s[fin] / maximo - 1, 5)
    return out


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


CAMPOS_FICHA = ["sri", "plazo_anos", "costes_corrientes", "costes_operacion", "costes_entrada", "costes_salida",
                "com_rendimiento", "com_gestion", "com_exito", "com_deposito", "com_suscripcion", "com_reembolso",
                "gastos_corrientes", "sfdr", "gestora", "gestora_finect", "alta", "patrimonio_meur", "patrimonio_fecha", "minima",
                "minima_div", "cnmv_registro", "cnmv_tipo", "cnmv_fecha", "traspasable", "kid_leido", "finect_url"]


def datos_fichas(d):
    """Datos fundamentales (fichas.json) de los fondos de la web, solo con los campos que se muestran."""
    p = os.path.join(S, "fichas.json")
    if not os.path.exists(p):
        avisos.append("Datos fundamentales: falta scripts/fichas.json; la ficha se muestra sin ellos."); return None
    fj = json.load(open(p, encoding="utf8")); out = {}
    for f in d["funds"]:
        x = fj.get(f["isin"])
        if not x:
            continue
        e = {k: x[k] for k in CAMPOS_FICHA if x.get(k) not in (None, "")}
        e["docs"] = [[n, x["docs"][n].get("fecha"), x["docs"][n]["url"]]
                     for n in ("KID", "Folleto", "Ficha mensual", "Informe anual", "Informe semestral") if n in (x.get("docs") or {})]
        out[f["isin"]] = e
    out["_rev"] = fj.get("_actualizado")
    return out


FICHA_CSS = """<style>
.sri{display:inline-flex;gap:3px;vertical-align:middle}.sri i{width:22px;height:22px;border-radius:4px;display:inline-flex;align-items:center;justify-content:center;font-style:normal;font-size:11px;color:#8a948f;background:#EEF1EF;border:1px solid var(--line)}
.sri i.on{color:#fff;font-weight:bold;border-color:transparent;transform:scale(1.12);box-shadow:0 1px 3px rgba(0,0,0,.25)}
.sri-b{display:inline-block;min-width:22px;padding:1px 6px;border-radius:4px;color:#fff;font-weight:bold;font-size:11px;text-align:center}
.docs{display:flex;flex-wrap:wrap;gap:8px;margin-top:8px}.docs a{display:inline-flex;flex-direction:column;padding:8px 12px;border:1px solid var(--line);border-radius:6px;text-decoration:none;color:var(--dark);background:#FAFCFB;min-width:120px;transition:background .15s,border-color .15s}
.docs a:hover{background:#EEF4F0;border-color:var(--mid)}.docs a b{font-size:12px}.docs a span{font-size:10px;color:var(--mut)}
.kv td{white-space:normal}.kv td:first-child{width:46%}
.doc-strip{margin-top:4px;padding-top:10px;border-top:1px solid var(--line)}.doc-strip a{min-width:0;padding:6px 10px}
.ydif{margin-top:4px}.ydif td{text-align:center!important;font-size:12px;padding:4px 2px;border-bottom:0}.ydif td:first-child{text-align:left!important;color:var(--mut);width:70px}
tr.est{background:#FBF7F0}
</style>"""

FICHA_JS = r"""<script>
(function(){const FI=D.fichas||{},RI=D.riesgo||{},B=D.bench||{};
const SRIC=["#2E7D32","#558B2F","#9E9D24","#F9A825","#EF6C00","#D84315","#B71C1C"];
const pc=v=>v==null?"–":N2(v)+" %",fdn=s=>s?fd(s):"–",miles=v=>String(Math.round(v)).replace(/\B(?=(\d{3})+(?!\d))/g,".");
window.sriB=v=>v?`<span class="sri-b" style="background:${SRIC[v-1]}" title="Indicador de riesgo del KID: ${v} de 7">${v}</span>`:'<span class="small">–</span>';
for(const f of F){const x=FI[f.isin]||{};f.sri=x.sri??null;f.oc=x.costes_corrientes??x.gastos_corrientes??null}
function meses(d){return d==null?null:Math.round(d/30.44)}
function fundamentales(f){const x=FI[f.isin];if(!x)return"";
 const sri=x.sri?`<div class="sri">${[1,2,3,4,5,6,7].map(n=>`<i class="${n==x.sri?"on":""}" style="${n==x.sri?"background:"+SRIC[n-1]:""}">${n}</i>`).join("")}</div>`:'<span class="small">No se puede leer del KID: consúltelo en los documentos.</span>';
 const oc=x.costes_corrientes??x.gastos_corrientes;
 const rows=[["Gastos corrientes anuales",oc!=null?pc(oc)+(x.costes_corrientes!=null?' <span class="small">(KID)</span>':""):"–"],
  ["Costes de operación anuales",pc(x.costes_operacion)],["Comisión de gestión",pc(x.com_gestion)],
  ["Comisión de éxito",x.com_exito==null?"–":x.com_exito>0?N2(x.com_exito,0)+" % <span class=\"small\">del exceso de rentabilidad sobre su referencia</span>":"No tiene"],
  ["Comisión de suscripción (máxima)",pc(x.com_suscripcion??x.costes_entrada)],["Comisión de reembolso (máxima)",pc(x.com_reembolso??x.costes_salida)],
  ["Comisión de depósito",pc(x.com_deposito)],
  x.sfdr?["Clasificación SFDR",`Artículo ${x.sfdr} <span class="small">${x.sfdr==9?"(objetivo de inversión sostenible)":"(promueve características medioambientales o sociales)"}</span>`]:null,
  ["Gestora",esc(x.gestora||x.gestora_finect||"–")],["Fecha de constitución",fdn(x.alta)],
  ["Patrimonio del fondo",x.patrimonio_meur!=null?miles(x.patrimonio_meur)+" M€ <span class=\"small\">("+fdn(x.patrimonio_fecha)+")</span>":"–"],
  ["Aportación mínima",x.minima!=null?(x.minima?miles(x.minima)+" "+esc(x.minima_div||""):"Sin mínimo"):"–"],
  x.cnmv_registro?["Registro CNMV",esc((x.cnmv_tipo||"")+" nº "+x.cnmv_registro)+(x.cnmv_fecha?` <span class="small">(${fd(x.cnmv_fecha)})</span>`:"")]:null,
  x.traspasable!=null?["Traspasable sin impacto fiscal",x.traspasable?"Sí <span class=\"small\">(personas físicas residentes en España)</span>":"No"]:null].filter(Boolean);
 return `<div class="card"><b>Datos fundamentales</b>
 <div style="margin:10px 0 6px;display:flex;gap:12px;align-items:center;flex-wrap:wrap"><span class="small">Indicador de riesgo (KID)</span>${sri}${x.plazo_anos?`<span class="small">Plazo recomendado: ${x.plazo_anos} año${x.plazo_anos>1?"s":""}</span>`:""}</div>
 <table class="cmp kv"><tbody>${rows.map(([a,b])=>`<tr><td>${a}</td><td>${b}</td></tr>`).join("")}</tbody></table>
 ${FI._rev?`<p class="small">Datos revisados el ${fd(FI._rev)}.</p>`:""}</div>`}
// documentos: franja de botones en la cabecera de la ficha
function documentos(f){const x=FI[f.isin]||{};
 const docs=(x.docs||[]).map(([n,dd,u])=>`<a href="${esc(u)}" target="_blank" rel="noopener noreferrer"><b>${esc(n)}</b><span>${dd?fd(dd):"PDF"}</span></a>`).join("")+
  (x.finect_url?`<a href="${esc(x.finect_url)}" target="_blank" rel="noopener noreferrer"><b>Todos los documentos</b><span>Página del fondo en Finect</span></a>`:"");
 return docs?`<div class="docs doc-strip">${docs}</div>`:""}
// una sola tarjeta de riesgo (sin repetir la volatilidad, que va en las cifras clave)
function riesgo(f,st){const r=RI[f.isin]||{};
 const rec=r.dd==null?"–":r.dd_rec?`Recuperada en ${meses(r.dd_dias)} meses (${fd(r.dd_rec)})`:"Aún no recuperada";
 const neg=v=>v!=null&&v<0?' class="neg"':"";
 const filas=[];
 if(r.fin){filas.push(["Ratio de Sharpe 3 años",`${r.sharpe3==null?"–":N2(r.sharpe3)} ${r.rf3!=null?`<span class="small">(activo sin riesgo ${P(r.rf3)} anual, ${f.div=="USD"?"letras del Tesoro EE. UU.":"€STR"})</span>`:""}`],
  ["Máxima caída"+(r.dd_desde?" desde "+fd(r.dd_desde):""),`<span${neg(r.dd)}>${P(r.dd)||"–"}</span> ${r.dd_pico?`<span class="small">(${fd(r.dd_pico)} → ${fd(r.dd_valle)})</span>`:""}`],
  ["Recuperación de esa caída",rec],
  ["Distancia a su máximo",r.dd_actual==null?"–":r.dd_actual>-0.0005?"En máximos":`<span class="neg">${P(r.dd_actual)}</span>`])}
 filas.push(["Peor mes (últimos 3 años)",`<span${neg(st.worst)}>${P(st.worst)||"–"}</span>`],["Mejor mes (últimos 3 años)",P(st.best)||"–"],
  ["Meses en positivo (últimos 3 años)",st.pos==null?"–":Math.round(st.pos*100)+" %"]);
 return `<div class="card"><b>Riesgo</b><table class="cmp kv" style="margin-top:6px"><tbody>${filas.map(([a,b])=>`<tr><td>${a}</td><td>${b}</td></tr>`).join("")}</tbody></table>
 <p class="small">${r.fin?"Sharpe con rentabilidades semanales de 3 años; caídas con el valor liquidativo diario de los últimos 5 años; meses, con cierres de mes.":"Con cierres de mes."}</p></div>`}
// años naturales: un solo gráfico, fondo frente a benchmark
function anios(f){const e=B[f.isin]||{};let cats,fv,bv=null,nota="";
 if(e.an&&e.an.length){const fy=e.fin?+e.fin.slice(0,4):null;cats=e.an.map(([y])=>String(y)+(y==fy?"*":""));fv=e.an.map(a=>a[1]);bv=e.an.map(a=>a[2]);
  if(fy)nota=`* ${fy} hasta el ${fd(e.fin)}. `;nota+=`Benchmark: ${esc(e.of||"")}.`}
 else{cats=D.years.slice().reverse().concat([D.ytdlab]);fv=f.y.slice().reverse().concat([f.r.ytd]);nota=e.sin?esc(e.sin):""}
 return{cats,fv,bv,nota}}
openFicha=function(f){if(!f)return;$("#fq").value=lab(f);store.set("ficha",f.isin);const st=stats(f),r=RI[f.isin]||{};
 const mets=[[D.curlab,"mtd"],[D.ytdlab,"ytd"],["3 meses","m3"],["6 meses","m6"],["1 año","a1"],["3 años anual.","a3"],["5 años anual.","a5"]];
 const vol=r.vol3!=null?["Volatilidad 3 años",r.vol3]:["Volatilidad 1 año",f.r.vol];
 const A=anios(f);
 $("#fbody").innerHTML=`<div class="card"><div style="display:flex;justify-content:space-between;gap:10px;flex-wrap:wrap"><div><h2 style="margin:0 0 4px;color:var(--dark)">${esc(nameOf(f))}</h2>
 <div class="small">${esc(f.isin)} · ${esc(f.div)} · <span class="tag" style="background:${COL[f.g]||"#333"}">${esc(f.g)}</span> ${esc(f.cat)}${f.ms?" · Morningstar: "+esc(f.ms):""}</div></div>
 <div style="text-align:right"><div class="small">Último VL${f.est?" (estimado)":""}</div><b style="font-size:20px">${N2(f.vl)}</b><div class="small">${fd(f.fecha)}</div></div></div>
 <p class="desc">${esc(f.d)}</p>${f.est?'<p class="small" style="margin:0 0 6px">Valor liquidativo en euros calculado a partir de su clase en dólares y el tipo de cambio del BCE (ver Metodología).</p>':""}${documentos(f)}</div>
 <div class="kpis" style="margin-bottom:14px">${mets.map(([t,k])=>`<div class="kpi"><span class="small">${esc(t)}</span><b style="color:${f.r[k]<0?"var(--neg)":"var(--dark)"}">${P(f.r[k])||"–"}</b></div>`).join("")}
 <div class="kpi"><span class="small">${vol[0]}</span><b>${P(vol[1])||"–"}</b></div></div>
 <div class="grid2"><div class="card"><div style="display:flex;justify-content:space-between;align-items:center"><b>Evolución de 100 €</b><span class="seg" id="fseg">${[["12","1 año"],["36","3 años"],["60","5 años"],["max","Todo"]].map(([k,t])=>`<button data-k="${k}" class="${String(fPer)==k?"on":""}">${t}</button>`).join("")}</span></div><div id="fline"></div><div class="small" id="fdd"></div></div>
 <div class="card"><b>Años naturales${A.bv?" frente al benchmark":""}</b><div id="fyears"></div><div id="fydif"></div><p class="small">${A.nota}</p></div></div>
 <div class="grid2">${fundamentales(f)||'<div class="card small">Sin datos fundamentales: consúltelos en los documentos.</div>'}${riesgo(f,st)}</div>`;
 const draw=()=>{const rb=rebase([f],fPer);lineChart($("#fline"),M.slice(rb.start),[{n:nameOf(f),c:COL[f.g]||"#1F6E43",v:rb.series[0]}]);
  const dd=maxDD(rb.series[0]);$("#fdd").textContent=dd==null?"":"Máxima caída en el periodo (cierres de mes): "+P(dd)};draw();
 document.querySelectorAll("#fseg button").forEach(b=>b.onclick=()=>{fPer=b.dataset.k=="max"?"max":+b.dataset.k;document.querySelectorAll("#fseg button").forEach(x=>x.classList.toggle("on",x==b));draw()});
 const ser=[{n:"Fondo",c:COL[f.g]||"#1F6E43",v:A.fv}];if(A.bv)ser.push({n:"Benchmark",c:"#A9B4AF",v:A.bv});
 barChart($("#fyears"),A.cats,ser,{h:230});
 if(A.bv)$("#fydif").innerHTML=`<table class="cmp ydif"><tbody><tr><td>Diferencia</td>${A.cats.map((c,i)=>{const x=A.bv[i]==null||A.fv[i]==null?null:A.fv[i]-A.bv[i];
  return`<td${x==null?"":x>=0?' class="best"':' class="bneg"'}><span class="small">${c}</span><br>${x==null?"–":(x>=0?"+":"")+N2(x*100,1)+" pp"}</td>`}).join("")}</tr></tbody></table>`};
const i=COLS.findIndex(c=>c[0]=="vol");COLS.splice(i+1,0,["sri","Riesgo"],["oc","Gastos corr."]);
renderTable();const cur=byIsin[store.get("ficha","")]||F[0];openFicha(cur);
})();
</script>"""


def anadir_fichas(html):
    """Columnas Riesgo y Gastos en la tabla y bloques nuevos en la ficha."""
    a = 'if(k=="vl")return`<td>${N2(v)}</td>`;'
    if a not in html or "</body>" not in html or "</head>" not in html:
        avisos.append("Datos fundamentales: no encuentro dónde añadirlos; la ficha se publica sin ellos."); return html
    html = html.replace(a, 'if(k=="sri")return`<td style="text-align:center">${sriB(v)}</td>`;'
                           'if(k=="oc")return`<td>${v==null?"–":N2(v)+" %"}</td>`;' + a, 1)
    html = html.replace("</head>", FICHA_CSS + "</head>", 1)
    i = html.rindex("</body>")
    return html[:i] + FICHA_JS + html[i:]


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
            '" · Web actualizada el "+D.generado+"."',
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
    html = textos_cliente(html)
    return html.replace("<head>", '<head><meta name="robots" content="noindex,nofollow">', 1)


NOTAS_CLIENTE = r"""$("#nbody").innerHTML=`<h3 style="margin-top:0">Metodología y fuentes</h3>
<p>${esc(D.sub)}. La web se actualiza cada día laborable con el último valor liquidativo publicado de cada fondo.</p>
<p><b>Rentabilidades.</b> Calculadas con el valor liquidativo, netas de las comisiones del fondo (clases de acumulación). Las de 3 y 5 años, anualizadas. Gráficos, años naturales y peor o mejor mes, con cierres de mes (último: ${esc(D.cierre||"")}); volatilidad, ratio de Sharpe y máxima caída, con datos diarios o semanales (se indica en cada caso).</p>
<p><b>Benchmark.</b> Índice de referencia oficial de cada fondo según su documentación. Cuando el índice no es de acceso público, se aproxima con fondos cotizados (ETF) que lo replican; el detalle está en la pestaña Benchmark.</p>
<p><b>Fuentes.</b> Valores liquidativos: FT Markets. Datos fundamentales, costes e indicador de riesgo: documentos de la gestora (KID y folleto), quefondos.com y Finect.</p>
<p><b>Clases estimadas.</b> En las clases en euros que no publican valor liquidativo diario, se calcula a partir de su clase en dólares y el tipo de cambio del BCE; en su ficha se indica.</p>
<p class="small">Rentabilidades pasadas no garantizan rentabilidades futuras. Información orientativa; las descripciones son un resumen propio y no sustituyen al folleto ni al documento de datos fundamentales (KID).</p>`;"""


def textos_cliente(html):
    """Textos pensados para enseñar la web a clientes: sin referencias internas."""
    a = "Información orientativa para uso interno; las descripciones son un resumen propio y no sustituyen al folleto ni al KID."
    if a in html:
        html = html.replace(a, "Información orientativa; las descripciones son un resumen propio y no sustituyen al folleto ni al documento de datos fundamentales (KID).")
    else:
        avisos.append("Textos para clientes: no encuentro el aviso legal del pie.")
    i = html.find('$("#nbody").innerHTML=`'); j = html.find("`;", i)
    if i >= 0 and j > i:
        html = html[:i] + NOTAS_CLIENTE + html[j + 2:]
    else:
        avisos.append("Textos para clientes: no encuentro la pestaña Notas.")
    html = html.replace('<button data-p="notas">Notas</button>', '<button data-p="notas">Metodología</button>', 1)
    return html


def main():
    print(f"Web diaria · {AHORA:%Y-%m-%d %H:%M} (Madrid) · descargas={not SIN_DESCARGAS}", flush=True)
    os.makedirs(TMP, exist_ok=True)
    if not SIN_DESCARGAS:
        paso("Descarga FT (clases hermanas), BCE y quefondos", ["fetch_extra.py"], fatal=False, timeout=1200)
        paso("Descarga VL de FT", ["fetch_precise.py"], fatal=False, timeout=1200)
        paso("Descarga series de benchmarks (FT)", ["fetch_benchmarks.py"], fatal=False, timeout=900)
        paso("Datos fundamentales y documentos (semanal)", ["fetch_fichas.py"], fatal=False, timeout=1800)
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
    ult = max((f["fecha"] for f in d.get("funds", []) if f.get("fecha")), default=None)
    d["sub"] = f"Datos al {ult[8:10]}/{ult[5:7]}/{ult[:4]}" if ult else "Datos al último valor liquidativo"
    d["cierre"] = mes_cierre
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
    try:
        fichas = datos_fichas(d)
        if fichas:
            d["fichas"] = fichas
            print(f"Datos fundamentales: {sum(1 for k, v in fichas.items() if not k.startswith('_') and v.get('sri'))} con SRI, "
                  f"{sum(1 for k, v in fichas.items() if not k.startswith('_') and v.get('docs'))} con documentos")
    except Exception as e:
        import traceback; traceback.print_exc()
        avisos.append(f"Datos fundamentales: no se han podido cargar ({type(e).__name__}: {e}).")
    print(f"Métricas de riesgo: {sum(1 for v in d.get('riesgo', {}).values() if v.get('vol3'))} fondos con volatilidad a 3 años")
    html =pre + "const D=" + json.dumps(d, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/") + ";\n" + post
    fechas = sorted(f["fecha"] for f in d.get("funds", []) if f.get("fecha"))
    fecha_datos = fechas[-1] if fechas else None
    shutil.rmtree(SITE, ignore_errors=True); os.makedirs(SITE)
    html = adaptar_a_web(html, fecha_datos)
    if bench:
        html = anadir_pestana_benchmark(html)
    html = anadir_fichas(html)
    from extras import anadir_extras
    html = anadir_extras(html, avisos)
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
