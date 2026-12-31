# Lista AAA · web diaria (prueba)

Web de consulta de los fondos de la Lista AAA, publicada con GitHub Pages y actualizada
automáticamente de lunes a viernes.

- Es un proyecto **aparte** del informe mensual por correo: no envía correos, no usa secretos
  y no depende del otro repositorio.
- Las cifras salen del mismo cálculo que el Excel del informe (`scripts/build.py`),
  recalculado con LibreOffice, y la página es la misma app de consulta (`scripts/build_app.py`).
- Proceso: `.github/workflows/web.yml` → `web/run_web.py` → carpeta `_site/` → GitHub Pages.
- Fuentes públicas: FT (valores liquidativos), BCE (tipo EUR/USD) y quefondos.
- Pestaña **Benchmark** (solo en la web): `scripts/benchmarks.json` recoge el índice de referencia
  oficial de cada fondo (folleto/KID/ficha de la gestora) y el ETF o fondo índice que lo replica;
  `scripts/fetch_benchmarks.py` descarga esas series de FT a `scripts/bench.json`.

Datos con fines informativos; no constituyen recomendación de inversión.
