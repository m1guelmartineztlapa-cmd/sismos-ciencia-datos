# Magnitud y muertes en sismos significativos: resto del mundo, México y Oaxaca (1900–2021)

Proyecto final del curso **Introducción a la Ciencia de Datos** (Universidad Veracruzana, Región Xalapa), Equipo 5.

## Pregunta

¿Qué relación hay entre la magnitud de los sismos significativos y el número de muertes que provocan, y cómo cambia esa relación entre el resto del mundo, México y Oaxaca?

Se describe cada nivel geográfico, se mide la correlación de Spearman de la magnitud y de la profundidad con las muertes, y se comparan las muertes entre categorías de magnitud (Kruskal-Wallis con prueba de Dunn y corrección de Bonferroni). El diseño es no experimental, retrospectivo y transversal: no se busca establecer causalidad.

## Datos

- `insumos/Earthquake.csv`: *Earthquakes*, de Tripodis, C. (2021), Kaggle: https://www.kaggle.com/datasets/christostripodis/earthquakes. Su autor lo armó a partir de la *Global Significant Earthquake Database* de la NOAA (NGDC/WDS, https://doi.org/10.7289/V5TD9V7K). Se distribuye con licencia **Open Database License (ODbL)**; se incluye aquí sin cambios y con esa misma licencia.
- `analisis/sismos_limpio.csv`: la base después de la limpieza (3,482 registros desde 1900).

## Estructura

| Carpeta / archivo | Contenido |
|---|---|
| `analisis/Analisis_Final_Sismos.ipynb` | Cuaderno con la limpieza y todo el análisis. Es el punto de partida para reproducir los resultados. |
| `analisis/tablas/` | Tablas de resultados en CSV y `cifras_clave.json` con las cifras que usan el documento y las diapositivas. |
| `analisis/fuentes_verificadas.md` | Registro de las fuentes citadas y de cómo se comprobó cada una. |
| `analisis/scripts/` | Scripts que generan y verifican el documento (`.docx`) y las diapositivas (`.pptx`) a partir de las tablas. |
| `entregables/` | Documento final entregado (`.pdf`, versión editada por el equipo el 7 de diciembre de 2026), diapositivas y figuras (PNG a 300 dpi y SVG). |

## Cómo reproducir

```bash
pip install -r requirements.txt
cd analisis
jupyter notebook Analisis_Final_Sismos.ipynb   # ejecutar todas las celdas
```

El cuaderno lee `../insumos/Earthquake.csv` y regenera la base limpia, las tablas y las figuras.

Los scripts de `analisis/scripts/` necesitan además `python-docx`, `python-pptx` y `pymupdf`; `docx_postproceso.py` y `render_pptx.py` usan Microsoft Word y PowerPoint en Windows (`pywin32`). `construir_notebook.py` y `similitud_8gramas.py` leen documentos internos del equipo que no se publican, así que no corren desde este repositorio.

## Resultados clave

- **Resto del mundo** (n = 1,306 sismos con muertes): correlación positiva y moderada entre magnitud y muertes (ρ = 0.38, p < 0.001). Las muertes medianas suben por categoría de magnitud: 3 (< 6.0), 11 (6.0–6.9), 25 (7.0–7.9) y 103 (≥ 8.0).
- **México** (n = 42): correlación más fuerte (ρ = 0.61, p < 0.001), que se mantiene en el análisis de sensibilidad (sin el registro de 1985, desde 1960, o con el registro del Chichón).
- **Oaxaca** (n = 14): sin correlación significativa (ρ = 0.13, p = 0.66). Con tan pocos casos el resultado no permite concluir que no exista relación.
- **Profundidad**: sin correlación significativa con las muertes en ningún nivel.
- La magnitud no lo explica todo: el sismo más mortal de la base (Haití, 2010, 316,000 muertes) fue de magnitud 7.0, y en 2017 el sismo de Puebla-Morelos (7.1) causó casi cuatro veces más muertes que el de Tehuantepec (8.2).

El documento completo está en `entregables/Proyecto_Final_Sismos_Equipo5.pdf`.

## Declaración de uso de IA

En este proyecto se usó una sola herramienta de inteligencia artificial: Claude (Anthropic), a través de Claude Code. Claude escribió y ejecutó el código de Python del análisis, generó las figuras, buscó y comprobó las fuentes y redactó el documento y las diapositivas. La pregunta de investigación, los objetivos, la base de datos y la limpieza vienen del protocolo y del avance hechos por el equipo. El detalle está en el apartado «Reporte de uso de IA» del documento final.
