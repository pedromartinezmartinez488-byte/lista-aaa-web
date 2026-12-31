"""Datos fundamentales de cada fondo para la ficha de la web.

Fuentes públicas, sin claves:
  - quefondos.com: gestora, fecha de constitución, patrimonio, comisiones, aportación mínima y registro CNMV.
  - finect.com: gastos corrientes, comisiones y enlaces a los documentos legales (KID, folleto, ficha, informes).
  - El propio KID (PDF, leído en memoria): indicador de riesgo SRI, costes PRIIPs y artículo SFDR.

Estos datos cambian poco: se refrescan como mucho una vez por semana (FICHAS_DIAS, por defecto 7)
salvo que falten fondos. Escribe scripts/fichas.json. Si una fuente falla, se conserva el dato anterior.
Uso: python fetch_fichas.py [--forzar] [ISIN ...]
"""
import csv, datetime as dt, html, io, json, os, re, sys, time

import requests

S = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(S, "fichas.json")
H = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131 Safari/537.36",
     "Accept-Language": "es-ES,es;q=0.9"}
SES = requests.Session(); SES.headers.update(H)
PAUSA = 0.6
FORZAR = "--forzar" in sys.argv


def get(url, **kw):
    for intento in range(3):
        try:
            r = SES.get(url, timeout=45, **kw)
            if r.status_code == 200:
                return r
        except requests.RequestException:
            pass
        time.sleep(2 + 3 * intento)
    return None


def texto(h):
    h = re.sub(r"(?s)<script.*?</script>|<style.*?</style>", " ", h)
    return re.sub(r"\s+", " ", html.unescape(re.sub(r"<[^>]+>", " ", h))).strip()


def num(s):
    """'1.234,56' / '1,25%' / '1.46%' -> float."""
    if s is None:
        return None
    s = s.strip().replace("%", "").replace("\u00a0", "").replace(" ", "")
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def entre(t, a, b=None, n=120):
    i = t.find(a)
    if i < 0:
        return None
    s = t[i + len(a): i + len(a) + n]
    if b:
        j = s.find(b)
        s = s[:j] if j >= 0 else s
    return s.strip()


def fecha_es(s):
    m = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", s or "")
    return f"{m.group(3)}-{int(m.group(2)):02d}-{int(m.group(1)):02d}" if m else None


# ---------------------------------------------------------------- quefondos
def quefondos(isin):
    out = {}
    r = get("https://www.quefondos.com/es/fondos/ficha/index.html", params={"isin": isin})
    if r:
        t = texto(r.text)
        g = re.search(r'Gestora:</span><span class="floatright">([^<]+)</span>(?:<span class="mfloatright">([^<]+)</span>)?', r.text)
        if g:
            out["gestora"] = html.unescape(g.group(1)).strip()
            if g.group(2):
                out["grupo"] = html.unescape(g.group(2)).strip()
        c = entre(t, "Categoría VDOS:", "Rating")
        if c:
            out["categoria_vdos"] = c
        v = entre(t, "Rango de volatilidad:", " 20", 10)
        p = re.search(r"Patrimonio \(miles de euros\):\s*([\d\.,]+)\s*Fecha:\s*(\d{2}/\d{2}/\d{4})", t)
        if p:
            out["patrimonio_meur"] = round(num(p.group(1)) / 1000, 1)
            out["patrimonio_fecha"] = fecha_es(p.group(2))
        fc = re.search(r"Fecha de constitución:\s*(\d{2}/\d{2}/\d{4})", t)
        if fc:
            out["alta"] = fecha_es(fc.group(1))
        for clave, etiqueta in [("com_gestion", "Fija:"), ("com_exito", "Variable:"), ("com_deposito", "Depósito:"),
                                ("com_suscripcion", "Suscripción:"), ("com_reembolso", "Reembolso:")]:
            m = re.search(re.escape(etiqueta) + r"\s*(Hasta\s*)?([\d\.,]+)\s*%", t)
            if m:
                out[clave] = num(m.group(2))
                if m.group(1):
                    out[clave + "_max"] = True
        am = re.search(r"Aportación mínima:\s*([\d\.,]+)\s*([A-Z]{3})", t)
        if am:
            out["minima"] = num(am.group(1)); out["minima_div"] = am.group(2)
    time.sleep(PAUSA)
    r = get("https://www.quefondos.com/es/fondos/ficha/legal.html", params={"isin": isin})
    if r:
        t = texto(r.text)
        n = re.search(r"Nº registro oficial:\s*(\d+)", t)
        if n:
            out["cnmv_registro"] = n.group(1)
            out["cnmv_tipo"] = "IIC extranjera" if "IIC extranjera" in t else "IIC española"
            fr = re.search(r"Fecha registro:\s*(\d{2}/\d{2}/\d{4})", t)
            out["cnmv_fecha"] = fecha_es(fr.group(1)) if fr else None
            nm = entre(t, "Nombre:", "Fecha registro")
            if nm and out["cnmv_tipo"] == "IIC extranjera":
                out["cnmv_nombre"] = nm
        out["traspasable"] = "Art. 40 A: SI" in t
    time.sleep(PAUSA)
    return out


# ---------------------------------------------------------------- finect
TIPOS_DOC = {"299": "KID", "1": "Folleto", "52": "Ficha mensual", "4": "Informe anual", "5": "Informe semestral"}


def finect(isin):
    out = {}
    r = get(f"https://www.finect.com/fondos-inversion/{isin}")
    if not r:
        return out
    h = r.text
    out["finect_url"] = r.url
    docs = {}
    for m in re.finditer(r'<div>([^<]{3,70})<br/><small[^>]*><span>([^<]*)</span></small></div></span></div><div[^>]*><a href="([^"]+)"', h):
        url = html.unescape(m.group(3))
        tipo = re.search(r"documenttype=(\d+)", url)
        tipo = tipo.group(1) if tipo else None
        if tipo in TIPOS_DOC and TIPOS_DOC[tipo] not in docs:
            docs[TIPOS_DOC[tipo]] = {"fecha": fecha_es(m.group(2)), "url": url}
    if docs:
        out["docs"] = docs
    t = texto(h)
    gc = re.search(r"Gastos corrientes\s*([\d\.,]+)\s*%", t)
    if gc:
        out["gastos_corrientes"] = num(gc.group(1))
    ce = re.search(r"Comisión de éxito\s*([\d\.,]+\s*%|n/a)", t)
    if ce:
        out["com_exito_finect"] = None if "n/a" in ce.group(1) else num(ce.group(1))
    br = re.search(r'"brand":\{"@type":"Brand","name":"([^"]+)"', h)
    if br:
        out["gestora_finect"] = html.unescape(br.group(1))
    srri = re.search(r'"Nivel de riesgo \(SRRI\)","value":"(\d)/7"', h)
    if srri:
        out["sri_finect"] = int(srri.group(1))
    time.sleep(PAUSA)
    return out


# ---------------------------------------------------------------- KID
PARADAS = r"(costesdeoperaci[oó]n|transactioncosts|costesaccesorios|incidentalcosts|comisionesderendimiento|performancefees|costesdesalida|exitcosts)"


def pct_tras(c, patrones, ventana=160, paradas=PARADAS):
    """Primer porcentaje tras la etiqueta, en el texto compacto (sin espacios); se detiene en la siguiente partida."""
    for p in patrones:
        for m in re.finditer(p, c, re.I):
            s = c[m.end(): m.end() + ventana]
            st = re.search(paradas, s, re.I) if paradas else None
            if st:
                s = s[:st.start()]
            n = re.search(r"(\d+(?:[.,]\d+)?)%", s)
            if n:
                return num(n.group(1))
    return None


def leer_pdf(url):
    try:
        import logging
        from pypdf import PdfReader
        logging.getLogger("pypdf").setLevel(logging.ERROR)
    except ImportError:
        return None
    r = get(url)
    if not r or r.content[:5] != b"%PDF-":
        return None
    try:
        pags = PdfReader(io.BytesIO(r.content)).pages
        import unicodedata
        return re.sub(r"\s+", " ", unicodedata.normalize("NFKC", " ".join((p.extract_text() or "") for p in pags[:4])))
    except Exception:
        return None


def kid(url, isin):
    t = leer_pdf(url)
    if not t:
        return {}
    c = re.sub(r"\s+", "", t)
    if isin not in c:          # el documento debe ser de esta clase
        return {"_otro": True}
    out = {}
    m = (re.search(r"clasederiesgo([1-7])(?:enunaescalade|de|sobre)7", c, re.I)
         or re.search(r"riskclass([1-7])(?:outof|onascaleof|of)7", c, re.I)
         or re.search(r"\(([1-7])(?:outof|sobre|de)7\)", c, re.I)
         or re.search(r"(?:calificaci[oó]n|categor[ií]a|clase|nivel|class|category|level)(?:de)?([1-7])(?:sobre|de|outof|enunaescalade|onascaleof)7(?!\d)", c, re.I)
         or re.search(r"(?:clasificado|classified|rated)[^.]{0,80}?(?<!\d)([1-7])(?:sobre|de|outof|onascaleof)7(?!\d)", c, re.I))
    if m:
        out["sri"] = int(m.group(1))
    out["costes_corrientes"] = (
        pct_tras(c, [r"Comisionesdegesti[oó]nyotroscostesadministrativos(?:o|y)defuncionamiento",
                     r"Managementfeesandotheradministrative(?:or|and)operating(?:costs|fees|expenses)"])
        or pct_tras(c, [r"Costescorrientes(?:\[?detra[ií]doscadaaño\]?)?", r"Ongoingcosts(?:\[?takeneachyear\]?)?"], 60))
    out["costes_operacion"] = pct_tras(c, [r"Costesdeoperaci[oó]n(?!y)", r"Transactioncosts"],
                                       paradas=r"(comisionesderendimiento|performancefees|costesaccesorios|incidentalcosts)")
    out["costes_entrada"] = pct_tras(c, [r"Costesdeentrada", r"Entrycosts"], 90, paradas=r"(costesdesalida|exitcosts)")
    out["costes_salida"] = pct_tras(c, [r"Costesdesalida", r"Exitcosts"], 90, paradas=r"(costescorrientes|ongoingcosts)")
    out["com_rendimiento"] = pct_tras(c, [r"Comisionesderendimiento", r"Performancefees?"], 160,
                                      paradas=r"(\?|enquéconsisteel|howlongshould|cuántotiempo)")
    if re.search(r"Comisiones de rendimiento[^.]{0,80}(no se aplica|no hay|no existe|ninguna|no se cobra|no cobramos)|Performance fees?[^.]{0,80}(no performance fee|there is no|not applicable|n/a)", t, re.I):
        out["com_rendimiento"] = 0.0
    a = re.search(r"art[ií]culo\s*([89])\b[^.]{0,120}(Reglamento|SFDR|Divulgaci|2019/2088)|(?:SFDR|2019/2088|Divulgaci[oó]n)[^.]{0,120}art[ií]culo\s*([89])\b"
                  r"|article\s*([89])\b[^.]{0,120}(Regulation|SFDR|2019/2088)", t, re.I)
    if a:
        out["sfdr"] = int(next(g for g in (a.group(1), a.group(3), a.group(4)) if g))
    mr = re.search(r"(?:periodo de mantenimiento recomendado|recommended holding period)[^\d]{0,40}(\d+)\s*(años|año|years|year)", t, re.I)
    if mr:
        out["plazo_anos"] = int(mr.group(1))
    return {k: v for k, v in out.items() if v is not None}


# ---------------------------------------------------------------- principal
def doc_por_id(docs, tipo):
    """Si Finect no lista un documento, se pide con el identificador de clase de otro documento de la misma página."""
    ids = []
    for d in (docs or {}).values():
        m = re.search(r"investmentid=([A-Z0-9]+)", d["url"])
        if m and m.group(1) not in ids:
            ids.append(m.group(1))
    for i in ids:
        for lang in (471, 451):
            url = (f"https://www.finect.com/doclegal?language={lang}&investmentid={i}&documenttype={tipo}"
                   "&market=1440&investmenttype=1&format=PDF&frame=0")
            try:
                r = SES.head(url, timeout=30, allow_redirects=True)
                if r.status_code == 200 and "pdf" in r.headers.get("Content-Type", ""):
                    return url
            except requests.RequestException:
                pass
    return None


def ficha(isin, anterior):
    f = dict(anterior or {})
    f.update(quefondos(isin))
    fi = finect(isin)
    f.update(fi)
    docs = f.setdefault("docs", {})
    for tipo, nombre in (("299", "KID"), ("1", "Folleto")):
        if nombre not in docs:
            url = doc_por_id(docs, tipo)
            if url:
                docs[nombre] = {"fecha": None, "url": url}
    url_kid = docs.get("KID", {}).get("url")
    fecha_kid = docs.get("KID", {}).get("fecha")
    if url_kid and (FORZAR or fecha_kid is None or fecha_kid != (anterior or {}).get("kid_leido") or "sri" not in f):
        k = kid(url_kid, isin)
        if k.get("_otro"):
            docs.pop("KID", None)   # el PDF no es de esta clase: no se enlaza
        elif k:
            for c in ("sri", "costes_corrientes", "costes_operacion", "costes_entrada", "costes_salida", "com_rendimiento", "sfdr", "plazo_anos"):
                f.pop(c, None)
            f.update(k); f["kid_leido"] = fecha_kid
        time.sleep(PAUSA)
    f["revisado"] = dt.date.today().isoformat()
    return f


def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--")]
    forzar = "--forzar" in sys.argv
    funds = list(csv.DictReader(open(os.path.join(S, "funds.csv"), encoding="utf8"), delimiter=";"))
    isins = args or [f["isin"] for f in funds]
    datos = json.load(open(OUT, encoding="utf8")) if os.path.exists(OUT) else {}
    dias = int(os.environ.get("FICHAS_DIAS", "7"))
    ult = datos.get("_actualizado")
    faltan = [i for i in isins if i not in datos]
    if not forzar and not args and ult and not faltan and (dt.date.today() - dt.date.fromisoformat(ult)).days < dias:
        print(f"fichas.json al día ({ult}); nada que hacer")
        return 0
    limite = time.time() + float(os.environ.get("FICHAS_LIMITE_S", "1500"))
    fallos = 0
    for n, i in enumerate(isins, 1):
        if time.time() > limite:
            print("límite de tiempo alcanzado; se sigue en la próxima ejecución"); break
        try:
            datos[i] = ficha(i, datos.get(i))
            f = datos[i]
            print(n, i, "SRI", f.get("sri"), "OC", f.get("costes_corrientes"), "SFDR", f.get("sfdr"),
                  "docs", ",".join((f.get("docs") or {}).keys()), flush=True)
        except Exception as e:
            fallos += 1; print(n, i, "ERROR", e, flush=True)
    if not args:
        datos["_actualizado"] = dt.date.today().isoformat()
    tmp = OUT + ".tmp"
    json.dump(datos, open(tmp, "w", encoding="utf8"), ensure_ascii=False, indent=1, sort_keys=True)
    os.replace(tmp, OUT)
    print("DONE", len([k for k in datos if not k.startswith("_")]), "fondos;", fallos, "fallos")
    return 0


if __name__ == "__main__":
    sys.exit(main())
