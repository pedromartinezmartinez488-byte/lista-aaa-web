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
    html = pre + "const D=" + json.dumps(d, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/") + ";\n" + post
    fechas = sorted(f["fecha"] for f in d.get("funds", []) if f.get("fecha"))
    fecha_datos = fechas[-1] if fechas else None
    shutil.rmtree(SITE, ignore_errors=True); os.makedirs(SITE)
    open(os.path.join(SITE, "index.html"), "w", encoding="utf8").write(adaptar_a_web(html, fecha_datos))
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
