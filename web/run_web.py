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
    d = json.loads(html.split("const D=", 1)[1].split(";\n", 1)[0]) if "const D=" in html else {}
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
