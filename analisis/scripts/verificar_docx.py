# -*- coding: utf-8 -*-
"""Verifica el docx final contra el prompt y la plantilla. Imprime ✅/❌ por criterio.
Ejecutar desde la carpeta del proyecto:  python analisis/scripts/verificar_docx.py
"""
import json, pathlib, re, sys, unicodedata
import pymupdf
from docx import Document
from docx.shared import Cm
import pandas as pd

sys.stdout.reconfigure(encoding="utf-8")
RAIZ = pathlib.Path(__file__).resolve().parents[2]
DOCX = RAIZ / "entregables" / "Proyecto_Final_Sismos_Equipo5.docx"
PDF = RAIZ / "entregables" / "Proyecto_Final_Sismos_Equipo5.pdf"
d = Document(DOCX)
pars = d.paragraphs
texto = "\n".join(p.text for p in pars)
res = []


def ok(nombre, cond, detalle=""):
    res.append((nombre, bool(cond), detalle))


# --- páginas
paginas = len(pymupdf.open(PDF))
ok("Páginas del PDF entre 20 y 25", 20 <= paginas <= 25, f"{paginas} páginas")

# --- formato de página y estilo
s = d.sections[0]
ok("Márgenes 2.5 / 2.5 / 3 / 3 cm",
   all(abs(a - b) < 0.02 for a, b in [(s.top_margin.cm, 2.5), (s.bottom_margin.cm, 2.5), (s.left_margin.cm, 3), (s.right_margin.cm, 3)]),
   f"sup {s.top_margin.cm:.2f}, inf {s.bottom_margin.cm:.2f}, izq {s.left_margin.cm:.2f}, der {s.right_margin.cm:.2f}")
st = d.styles["Normal"]
ok("Fuente Normal Times New Roman 12", st.font.name == "Times New Roman" and st.font.size.pt == 12)
ok("Interlineado doble y justificado en el estilo Normal", st.paragraph_format.line_spacing_rule == 2 and st.paragraph_format.alignment == 3,
   f"regla {st.paragraph_format.line_spacing_rule}, alineación {st.paragraph_format.alignment}")
fuentes_otras = {r.font.name for p in pars for r in p.runs if r.font.name not in (None, "Times New Roman")}
ok("Ningún párrafo usa otra fuente", not fuentes_otras, str(fuentes_otras))

# --- secciones
ENC = ["RESUMEN", "INTRODUCCIÓN", "MATERIALES Y MÉTODOS", "RESULTADOS", "CONCLUSIONES", "REFERENCIAS", "REPORTE DE USO DE IA", "ANEXO"]
idx = {}
for i, p in enumerate(pars):
    if p.text.strip() in ENC:
        idx[p.text.strip()] = i
        bold = all(r.bold for r in p.runs if r.text.strip())
        ok(f"Encabezado {p.text.strip()}: mayúsculas, negritas, centrado, sin número",
           bold and p.alignment == 1 and not re.match(r"^\d", p.text))
ok("Secciones en el orden de la plantilla", list(idx) == ENC, " → ".join(idx))

# --- título y autores
titulo = pars[0].text
ok("Título en mayúsculas, negritas, centrado, ≤15 palabras",
   titulo == titulo.upper() and all(r.bold for r in pars[0].runs) and pars[0].alignment == 1 and len(titulo.split()) <= 15,
   f"{len(titulo.split())} palabras: {titulo}")
AUT = ["MIGUEL ÁNGEL MARTÍNEZ TLAPA", "RODRIGO MALDONADO VERA", "BRUNO MARTÍNEZ AMARO", "JOSÉ GABRIEL CÓRDOBA DURÁN", "ADRIEL JESÚS FLORES MARTÍNEZ"]
aut_ok = [any(p.text.strip().startswith(a) for p in pars[:12]) for a in AUT]
ok("5 autores en orden y en mayúsculas", all(aut_ok) and [next(i for i, p in enumerate(pars) if p.text.startswith(a)) for a in AUT] == sorted(next(i for i, p in enumerate(pars) if p.text.startswith(a)) for a in AUT))
xml = (pathlib.Path(DOCX)).read_bytes()
import zipfile
z = zipfile.ZipFile(DOCX)
fn = z.read("word/footnotes.xml").decode("utf-8") if "word/footnotes.xml" in z.namelist() else ""
n_fn = fn.count("Región Xalapa")
ok("Nota al pie de cada autor con la adscripción", n_fn == 5, f"{n_fn} notas con «Región Xalapa»")

# --- resumen, palabras clave, JEL
i_res = idx["RESUMEN"]
resumen = pars[i_res + 1].text
n_pal = len(re.findall(r"\S+", resumen))
ok("Resumen ≤ 150 palabras", n_pal <= 150, f"{n_pal} palabras")
for clave, patron in [("problemática", r"magnitud suele tomarse"), ("objetivo", r"El objetivo es"), ("metodología", r"metodología"),
                      ("resultados", r"ρ ="), ("conclusión", r"Se concluye")]:
    ok(f"Resumen incluye {clave}", re.search(patron, resumen))
ok("Resumen impersonal (sin 'nosotros/hicimos/realizamos')", not re.search(r"\b(nosotros|hicimos|realizamos|analizamos|encontramos)\b", resumen, re.I))
kw = next(p.text for p in pars if p.text.startswith("Palabras clave:"))
n_kw = len([k for k in kw.split(":", 1)[1].strip(" .").split(";") if k.strip()])
ok("De 3 a 5 palabras clave", 3 <= n_kw <= 5, f"{n_kw}: {kw}")
ok("Línea «Clasificación JEL: Q54, C14»", any(p.text.strip() == "Clasificación JEL: Q54, C14." for p in pars))

# --- objetivo en el último párrafo de la introducción
i_int, i_met = idx["INTRODUCCIÓN"], idx["MATERIALES Y MÉTODOS"]
ultimo = [p.text for p in pars[i_int + 1:i_met] if p.text.strip()][-1]
ok("Último párrafo de la introducción contiene el objetivo general", "objetivo general" in ultimo and "1900–2021" in ultimo, ultimo[:90] + "…")
intro = "\n".join(p.text for p in pars[i_int:i_met])
ok("Introducción con negocio y stakeholders", "negocio" in intro and all(s in intro for s in ["Protección Civil", "Servicio Sismológico Nacional", "población", "aseguradoras"]))

# --- 10 etapas IBM
etapas = [p.text for p in pars if re.match(r"^Etapa \d+\.", p.text)]
ok("10 etapas IBM con su encabezado", len(etapas) == 10, "; ".join(e.split(".")[0] for e in etapas))

# --- sangría desde el segundo párrafo de cada sección
mal = 0
seccion_abierta = False
for p in pars:
    t = p.text.strip()
    if p.style.name != "Normal":
        continue
    # encabezados (centrados en negrita o subtítulos en negrita a la izquierda)
    if t and p.runs and all(r.bold for r in p.runs if r.text.strip()) and len(t) < 120:
        seccion_abierta = True; contador = 0; continue
    if seccion_abierta and t and p.paragraph_format.line_spacing_rule is None and p.alignment in (None, 3):
        contador += 1
        ind = p.paragraph_format.first_line_indent
        if contador == 1 and ind not in (None, 0):
            mal += 1
ok("Sin sangría en el primer párrafo tras cada encabezado", mal == 0, f"{mal} incumplimientos")

# --- tablas: solo líneas horizontales, fuente 11
t_ok = True; det = []
for k, t in enumerate(d.tables, 1):
    x = t._tbl.xml
    if re.search(r"<w:(left|right|insideV)\b[^>]*w:val=\"single\"", x):
        t_ok = False; det.append(f"T{k} tiene línea vertical")
    tam = {r.font.size.pt for row in t.rows for c in row.cells for p in c.paragraphs for r in p.runs if r.font.size}
    if tam != {11.0}:
        t_ok = False; det.append(f"T{k} tamaños {tam}")
ok("Tablas: solo líneas horizontales y fuente 11", t_ok, "; ".join(det) or f"{len(d.tables)} tablas")

# --- rótulos de tablas/figuras, notas y citas en el texto
rotulos = [(p.text.strip(), pars[i + 1].text.strip(), pars[i + 1].runs[0].italic if pars[i + 1].runs else None)
           for i, p in enumerate(pars) if re.fullmatch(r"(Tabla|Figura) [A0-9]+", p.text.strip())]
ok("Cada «Tabla/Figura N» en negritas con título en cursiva debajo",
   all(it for _, _, it in rotulos) and all(next(q for q in pars if q.text.strip() == r).runs[0].bold for r, _, _ in rotulos),
   f"{len(rotulos)} rótulos")
notas = [p for p in pars if p.text.startswith("Nota: Elaboración propia con información de")]
ok("Cada tabla/figura tiene nota en 10 pt que empieza «Nota: Elaboración propia con información de»",
   len(notas) == len(rotulos) and all(r.font.size.pt == 10 for p in notas for r in p.runs), f"{len(notas)} notas / {len(rotulos)} rótulos")
cuerpo = "\n".join(p.text for p in pars if not re.fullmatch(r"(Tabla|Figura) [A0-9]+", p.text.strip()) and not p.text.startswith("Nota:"))
faltan = [r for r, _, _ in rotulos if not re.search(rf"\b{r.split()[0]}s? {re.escape(r.split()[1])}\b", cuerpo)]
ok("Cada tabla y figura se cita en el texto por su número", not faltan, f"sin cita: {faltan}" if faltan else "todas citadas")

# --- figuras: PNG 300 dpi y 13 cm (archivos) + ancho en el docx
from PIL import Image
figs = sorted((RAIZ / "entregables" / "figuras").glob("*.png"))
dpi_ok = all(abs(Image.open(f).info.get("dpi", (0, 0))[0] - 300) < 1 for f in figs)
svgs = sorted((RAIZ / "entregables" / "figuras").glob("*.svg"))
ok("Figuras PNG a 300 dpi y su copia SVG", dpi_ok and len(svgs) == len(figs), f"{len(figs)} PNG, {len(svgs)} SVG")
anchos = [round(s.width.cm, 1) for s in d.inline_shapes]
ok("Figuras insertadas a 13 cm de ancho", all(abs(a - 13) < 0.05 for a in anchos), str(anchos))

# --- citas ↔ referencias
i_ref, i_ia, i_anx = idx["REFERENCIAS"], idx["REPORTE DE USO DE IA"], idx["ANEXO"]
refs = [p.text for p in pars[i_ref + 1:i_ia] if p.text.strip()]
claves = []
for r in refs:
    m = re.match(r"^(.+?)\. \((\d{4}[a-z]?|s\.f\.)", r)
    autor_txt, anio = m.group(1), m.group(2)
    claves.append((autor_txt, anio, r))
texto_sin_refs = "\n".join(p.text for p in pars[:i_ref]) + "\n" + "\n".join(p.text for p in pars[i_ia:])
CORTO = {"National Geophysical Data Center / World Data Service": "NGDC/WDS", "United States Geological Survey": "USGS",
         "Servicio Sismológico Nacional": "SSN", "N+": "N+"}
no_citadas = []
for autor_txt, anio, r in claves:
    apellido = CORTO.get(autor_txt, autor_txt.split(",")[0])
    patron_anio = re.escape(anio) if anio != "s.f." else r"s\.f\."
    if anio[-1] in "ab":  # SSN 2017a / 2017b pueden aparecer como "2017a, 2017b"
        patron = rf"(SSN|Servicio Sismológico Nacional)[^)]*?{anio[:-1]}[ab, ]*{anio[-1]}|{anio}"
        hallado = re.search(rf"(SSN|Servicio Sismológico Nacional)[^)]*{re.escape(anio)}", texto_sin_refs) or \
                  re.search(rf"(SSN|Servicio Sismológico Nacional)[^)]*{anio[:-1]}a, {anio}", texto_sin_refs)
    else:
        hallado = re.search(rf"{re.escape(apellido)}[^()]{{0,60}}?\(?{patron_anio}", texto_sin_refs) or \
                  re.search(rf"{re.escape(apellido)}[^)]{{0,60}}, {patron_anio}", texto_sin_refs)
    if not hallado:
        no_citadas.append(f"{apellido} {anio}")
ok("Cada referencia está citada en el texto", not no_citadas, f"sin cita: {no_citadas}" if no_citadas else f"{len(refs)} referencias citadas")

# citas del texto → referencia
citas = set()
for m in re.finditer(r"\(([^()]*?\d{4}[a-z]?|[^()]*?s\.f\.)\)", texto_sin_refs):
    for parte in re.split(r";", m.group(1)):
        parte = parte.strip()
        mm = re.match(r"^(.*?),? (\d{4}[a-z]?(?:, \d{4}[a-z]?)*|s\.f\.)$", parte)
        if mm and re.search(r"[A-Za-zÁÉÍÓÚ]", mm.group(1)):
            citas.add((mm.group(1).strip(), mm.group(2)))
for m in re.finditer(r"([A-ZÁÉÍÓÚ][\wáéíóúñ\-]+(?: et al\.| y [A-ZÁÉÍÓÚ][\wáéíóúñ\-]+)?) \((\d{4}[a-z]?)\)", texto_sin_refs):
    citas.add((m.group(1), m.group(2)))
huerfanas = []
for autor, anio in citas:
    a0 = re.sub(r"^(United States Geological Survey \[USGS\]|National Geophysical Data Center / World Data Service \[NGDC/WDS\]|Servicio Sismológico Nacional \[SSN\])", lambda x: x.group(0), autor)
    apellido = autor.split(" et al.")[0].split(" y ")[0].split(",")[0].strip()
    apellido = {"United States Geological Survey [USGS]": "United States Geological Survey", "USGS": "United States Geological Survey",
                "National Geophysical Data Center / World Data Service [NGDC/WDS]": "National Geophysical Data Center",
                "NGDC/WDS": "National Geophysical Data Center", "SSN": "Servicio Sismológico Nacional",
                "Servicio Sismológico Nacional [SSN]": "Servicio Sismológico Nacional"}.get(apellido, apellido)
    anios = [a.strip() for a in anio.split(",")]
    for a in anios:
        if not any(r.startswith(apellido) and (f"({a})" in r or f"({a}," in r) for r in refs):
            huerfanas.append(f"{autor} {a}")
ok("Cada cita del texto tiene su referencia", not huerfanas, f"sin referencia: {sorted(set(huerfanas))}" if huerfanas else f"{len(citas)} citas distintas")
orden = [unicodedata.normalize("NFD", r).encode("ascii", "ignore").decode().lower() for r in refs]
ok("Referencias en orden alfabético", orden == sorted(orden))
ok("Referencias con sangría francesa y sin viñetas",
   all(p.paragraph_format.first_line_indent is not None and p.paragraph_format.first_line_indent < 0 for p in pars[i_ref + 1:i_ia] if p.text.strip())
   and all(p.style.name == "Normal" for p in pars[i_ref + 1:i_ia]))
fuentes_md = (RAIZ / "analisis" / "fuentes_verificadas.md").read_text(encoding="utf-8")
no_md = [r[:40] for r in refs if not any(tok in fuentes_md for tok in [re.search(r"https?://\S+", r).group(0).rstrip(".")])]
ok("Todas las referencias están en fuentes_verificadas.md (por su DOI/URL)", not no_md, str(no_md))

# --- apartado de uso de IA (plantilla del 2/dic/2026, rubro 10)
ok("«REPORTE DE USO DE IA» va entre REFERENCIAS y ANEXO", i_ref < i_ia < i_anx, f"párrafos {i_ref} < {i_ia} < {i_anx}")
ia = "\n".join(p.text for p in pars[i_ia + 1:i_anx] if p.text.strip())
n_ia = len(re.findall(r"\S+", ia))
ok("Apartado de IA de 180 a 260 palabras", 180 <= n_ia <= 260, f"{n_ia} palabras")
ok("Apartado de IA menciona «Claude» y «Anthropic»", "Claude" in ia and "Anthropic" in ia)
ETAPAS_IBM = ["comprensión del negocio", "enfoque analítico", "requisitos de datos", "recolección de datos", "comprensión de datos",
              "preparación", "modelado", "evaluación", "despliegue", "retroalimentación"]
et_ia = [e for e in ETAPAS_IBM if e in ia.lower()]
ok("Apartado de IA nombra al menos 3 etapas IBM", len(et_ia) >= 3, ", ".join(et_ia))
ok("Apartado de IA describe la verificación («verific»)", "verific" in ia.lower())
ok("Apartado de IA no afirma revisiones del resto del equipo",
   not re.search(r"(equipo|integrantes)[^.]{0,40}(revis|verific|cotej)", ia, re.I), "busca «equipo/integrantes … revisó/verificó/cotejó»")

# --- números del texto contra las tablas del notebook
sp = pd.read_csv(RAIZ / "analisis" / "tablas" / "t_spearman.csv")
for _, r in sp.iterrows():
    ok(f"ρ {r.variable} {r.nivel} = {r.rho:.3f} aparece en el texto", f"{r.rho:.3f}" in texto)
C = json.loads((RAIZ / "analisis" / "tablas" / "cifras_clave.json").read_text(encoding="utf-8"))
for v in [C["registros"], C["con_muertes"], C["por_nivel"]["Resto del mundo"], C["por_nivel"]["México (total)"], C["por_nivel"]["Oaxaca"]]:
    ok(f"Cifra {v:,} aparece en el texto", f"{v:,}" in texto)
ok("Sin marcas [[NOTA]] sin convertir", "[[NOTA]]" not in texto)

for nombre, c, det in res:
    print(("✅" if c else "❌"), nombre, ("— " + det if det else ""))
print(f"\nResumen: {sum(c for _, c, _ in res)}/{len(res)} criterios cumplidos")
