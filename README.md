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
- **Datos fundamentales** en la ficha y columnas *Riesgo* y *Gastos corr.* en la tabla: `scripts/fetch_fichas.py` (una vez por semana)
  recoge de quefondos (gestora, comisiones, patrimonio, registro CNMV) y Finect (enlaces a KID, folleto, ficha e informes),
  y lee el propio KID para el indicador de riesgo SRI, los costes y el artículo SFDR. Se guarda en `scripts/fichas.json`.
  Si un dato no se puede leer del KID se deja en blanco (no se toma de agregadores). Volatilidad, Sharpe y caídas se calculan con el VL diario.

Datos con fines informativos; no constituyen recomendación de inversión.
- **Herramientas para reuniones** (`web/extras.py`): pestañas *Cartera* (varios fondos con pesos, rebalanceo, correlaciones)
  y *Simulador* (importe inicial y aportaciones mensuales frente al benchmark), botón *Imprimir / guardar PDF*
  en la ficha, la cartera y el simulador, y *Modo presentación* (pantalla completa y letra grande).
- **Detalles visuales** (`web/extras.py`, `VISUAL_CSS`): gráficos animados, cifras que cuentan al abrir la ficha,
  buscador en la barra de pestañas y diferencias frente al benchmark en verde o gris. La paleta y la tipografía
  están al principio de `VISUAL_CSS` para adaptarlas a la guía de estilo del banco.
