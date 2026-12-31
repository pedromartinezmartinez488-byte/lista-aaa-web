"""Descarga de FT las series diarias (ETF/fondos índice) que aproximan el benchmark oficial de cada fondo.
Lee benchmarks.json y guarda bench.json  {serie: [[fecha, cierre], ...]}. Solo para la web diaria."""
import requests, json, os, time, datetime
H = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/131 Safari/537.36",
     "Content-Type": "application/json"}
D = os.path.dirname(os.path.abspath(__file__))
cfg = json.load(open(os.path.join(D, "benchmarks.json"), encoding="utf8"))
p = os.path.join(D, "bench.json")
out = json.load(open(p, encoding="utf8")) if os.path.exists(p) else {}
S = requests.Session(); S.headers.update(H)
LIMITE = time.time() + float(os.environ.get("FETCH_LIMITE_S", "600"))
fallos = []
for n, (k, s) in enumerate(cfg["series"].items(), 1):
    if time.time() > LIMITE:
        fallos.append(k); continue
    body = {"days": (datetime.date.today() - datetime.date(2019, 11, 1)).days, "dataNormalized": False,
            "dataPeriod": "Day", "dataInterval": 1, "realtime": False, "yFormat": "0.######",
            "timeServiceFormat": "JSON", "returnDateType": "ISO8601",
            "elements": [{"Type": "price", "Symbol": s["xid"], "OverlayIndicators": [], "Params": {}}]}
    ok = False
    for t in range(3):
        try:
            j = S.post("https://markets.ft.com/data/chartapi/series", data=json.dumps(body), timeout=(10, 45)).json()
            close = [c for c in j["Elements"][0]["ComponentSeries"] if c["Type"] == "Close"][0]["Values"]
            new = {d[:10]: v for d, v in zip(j["Dates"], close) if v is not None}
            if not new:
                raise ValueError("vacío")
            merged = {d: v for d, v in out.get(k, [])}; merged.update(new)
            out[k] = sorted([d, v] for d, v in merged.items()); ok = True; break
        except Exception as e:
            print("  reintento", t + 1, k, type(e).__name__, flush=True); time.sleep(3 + 3 * t)
    if not ok:
        fallos.append(k)
    print(n, k, len(out.get(k, [])), out.get(k, [[None]])[-1][0], "" if ok else "FALLO (dato anterior)", flush=True)
    time.sleep(0.4)
with open(p + ".tmp", "w", encoding="utf8") as fh:
    json.dump(out, fh, separators=(",", ":"))
os.replace(p + ".tmp", p)
print("DONE")
if fallos:
    print("FALLOS:", ", ".join(fallos)); raise SystemExit(2)
