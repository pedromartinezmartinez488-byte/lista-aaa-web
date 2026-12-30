# Lista AAA · web diaria (prueba)

Web de consulta de los fondos de la Lista AAA, publicada con GitHub Pages y actualizada
automáticamente de lunes a viernes.

- Es un proyecto **aparte** del informe mensual por correo: no envía correos, no usa secretos
  y no depende del otro repositorio.
- Las cifras salen del mismo cálculo que el Excel del informe (`scripts/build.py`),
  recalculado con LibreOffice, y la página es la misma app de consulta (`scripts/build_app.py`).
- Proceso: `.github/workflows/web.yml` → `web/run_web.py` → carpeta `_site/` → GitHub Pages.
- Fuentes públicas: FT (valores liquidativos), BCE (tipo EUR/USD) y quefondos.

Datos con fines informativos; no constituyen recomendación de inversión.
