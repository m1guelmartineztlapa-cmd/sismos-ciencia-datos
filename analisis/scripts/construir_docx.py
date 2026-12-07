# -*- coding: utf-8 -*-
"""Genera entregables/Proyecto_Final_Sismos_Equipo5.docx con el formato de la plantilla.
Todas las cifras del texto se leen de analisis/tablas/*.csv (salida del notebook), para que coincidan.
Las notas al pie de los autores se insertan después con Word (ver docx_postproceso.py).
Ejecutar desde la carpeta del proyecto:  python analisis/scripts/construir_docx.py
"""
import json, pathlib
import pandas as pd
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

RAIZ = pathlib.Path(__file__).resolve().parents[2]
TAB = RAIZ / "analisis" / "tablas"
FIG = RAIZ / "entregables" / "figuras"
SALIDA = RAIZ / "entregables" / "Proyecto_Final_Sismos_Equipo5.docx"

# ----------------------------------------------------------------- datos
C = json.loads((TAB / "cifras_clave.json").read_text(encoding="utf-8"))
desc = pd.read_csv(TAB / "t_descriptivos.csv")
spear = pd.read_csv(TAB / "t_spearman.csv")
med = pd.read_csv(TAB / "t_medianas_categoria_nivel.csv")
kw = pd.read_csv(TAB / "t_kruskal_wallis.csv")
dunn = pd.read_csv(TAB / "t_dunn_bonferroni.csv")
kwn = pd.read_csv(TAB / "t_kruskal_niveles.csv")
sens = pd.read_csv(TAB / "t_sensibilidad.csv")
casos = pd.read_csv(TAB / "t_casos_1985_2017.csv")
frec = pd.read_csv(TAB / "t_frecuencia_categorias.csv", index_col=0)
limpio = pd.read_csv(RAIZ / "analisis" / "sismos_limpio.csv")


def n(x, d=0):
    """Número con separador de miles (coma) y punto decimal, como en el resto del trabajo."""
    return f"{x:,.{d}f}"


def r3(x):
    return f"{x:.3f}"


def fp(p):
    return "p < 0.001" if p < 0.001 else f"p = {p:.3f}"


def D(nivel, var, col):
    return desc[(desc.nivel == nivel) & (desc.variable == var)][col].iloc[0]


def S(nivel, var):
    return spear[(spear.nivel == nivel) & (spear.variable == var)].iloc[0]


def M(nivel, cat):
    return med[(med.nivel == nivel) & (med.categoria == cat)].iloc[0]


def K(nivel):
    return kw[kw.nivel == nivel].iloc[0]


def DU(nivel, comp):
    return dunn[(dunn.nivel == nivel) & (dunn.comparacion == comp)].iloc[0]


def SE(esc, nivel):
    return sens[(sens.escenario == esc) & (sens.nivel == nivel)].iloc[0]


RM, MX, OA = "Resto del mundo", "México (total)", "Oaxaca"
sR, sM, sO = S(RM, "Magnitud"), S(MX, "Magnitud"), S(OA, "Magnitud")
pR, pM, pO = S(RM, "Profundidad"), S(MX, "Profundidad"), S(OA, "Profundidad")
kR, kM = K(RM), K(MX)
kw_all = kwn.iloc[0]; kw_7 = kwn.iloc[1]
c85 = casos[(casos.anio == 1985) & (casos.magnitud == 8.1)].iloc[0]
c17a = casos[(casos.anio == 2017) & (casos.magnitud == 8.2)].iloc[0]
c17b = casos[(casos.anio == 2017) & (casos.magnitud == 7.1)].iloc[0]
c17c = casos[(casos.anio == 2017) & (casos.magnitud == 6.1)].iloc[0]
cm = limpio[limpio.muertes.notna()]
menos10 = int((cm.muertes < 10).sum())
pct_m75_R = (limpio[limpio.mexico == "Resto del mundo"].magnitud >= 7.5).mean() * 100
pct_m75_M = (limpio[limpio.mexico == "México"].magnitud >= 7.5).mean() * 100
oax_max = limpio[limpio.nivel == "Oaxaca"].sort_values("muertes", ascending=False).iloc[0]
pct = C["pct_con_muertes"]; falt = C["faltantes_pct"]

# ----------------------------------------------------------------- formato base
doc = Document()
sec = doc.sections[0]
sec.page_height, sec.page_width = Cm(27.94), Cm(21.59)          # carta
sec.top_margin = sec.bottom_margin = Cm(2.5)
sec.left_margin = sec.right_margin = Cm(3)

st = doc.styles["Normal"]
st.font.name = "Times New Roman"; st.font.size = Pt(12)
st.element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
pf = st.paragraph_format
pf.line_spacing_rule = WD_LINE_SPACING.DOUBLE
pf.space_before = Pt(0); pf.space_after = Pt(0)
pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
doc.core_properties.title = "Magnitud y muertes por sismos significativos: mundo, México y Oaxaca, 1900–2021"
doc.core_properties.author = "Equipo 5"
doc.core_properties.language = "es-MX"

# idioma español para revisión ortográfica
rpr = st.element.get_or_add_rPr()
lang = OxmlElement("w:lang"); lang.set(qn("w:val"), "es-MX"); rpr.append(lang)

# número de página en el pie
fp_par = sec.footer.paragraphs[0]; fp_par.alignment = WD_ALIGN_PARAGRAPH.RIGHT
for t, txt in (("begin", None), (None, "PAGE"), ("end", None)):
    r = fp_par.add_run()
    if t:
        e = OxmlElement("w:fldChar"); e.set(qn("w:fldCharType"), t); r._r.append(e)
    else:
        e = OxmlElement("w:instrText"); e.set(qn("xml:space"), "preserve"); e.text = txt; r._r.append(e)

SANGRIA = Cm(1.25)
_primer = {"v": True}


def _runs(p, texto, size=None):
    """Admite *cursiva* y **negrita** sencillas dentro del texto."""
    import re
    partes = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*)", texto)
    for parte in partes:
        if not parte:
            continue
        if parte.startswith("**"):
            r = p.add_run(parte[2:-2]); r.bold = True
        elif parte.startswith("*"):
            r = p.add_run(parte[1:-1]); r.italic = True
        else:
            r = p.add_run(parte)
        if size:
            r.font.size = Pt(size)
    return p


def H1(texto):
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = True
    r = p.add_run(texto.upper()); r.bold = True
    _primer["v"] = True
    return p


def H2(texto):
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.keep_with_next = True
    r = p.add_run(texto); r.bold = True
    _primer["v"] = True
    return p


def P(texto):
    p = doc.add_paragraph()
    if not _primer["v"]:
        p.paragraph_format.first_line_indent = SANGRIA
    _primer["v"] = False
    return _runs(p, texto)


def _sencillo(p, size=None, after=0, before=0, align=None):
    f = p.paragraph_format
    f.line_spacing_rule = WD_LINE_SPACING.SINGLE
    f.space_after = Pt(after); f.space_before = Pt(before)
    if align is not None:
        p.alignment = align
    return p


def titulo_objeto(tipo, num, titulo):
    p = _sencillo(doc.add_paragraph(), before=10, align=WD_ALIGN_PARAGRAPH.LEFT)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(f"{tipo} {num}"); r.bold = True
    p2 = _sencillo(doc.add_paragraph(), after=4, align=WD_ALIGN_PARAGRAPH.LEFT)
    p2.paragraph_format.keep_with_next = True
    r = p2.add_run(titulo); r.italic = True


def nota(texto):
    p = _sencillo(doc.add_paragraph(), after=10, before=3, align=WD_ALIGN_PARAGRAPH.JUSTIFY)
    _runs(p, texto, size=10)
    _primer["v"] = True   # el párrafo que sigue a una tabla o figura no lleva sangría


def _borde(celda, lado, val="single", sz=8):
    tcPr = celda._tc.get_or_add_tcPr()
    b = tcPr.find(qn("w:tcBorders"))
    if b is None:
        b = OxmlElement("w:tcBorders"); tcPr.append(b)
    e = OxmlElement(f"w:{lado}"); e.set(qn("w:val"), val); e.set(qn("w:sz"), str(sz)); e.set(qn("w:color"), "000000")
    b.append(e)


def tabla(num, titulo, encabezado, filas, nota_txt, anchos=None, alinear=None):
    titulo_objeto("Tabla", num, titulo)
    t = doc.add_table(rows=1 + len(filas), cols=len(encabezado))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.style = doc.styles["Normal Table"]
    for j, h in enumerate(encabezado):
        c = t.rows[0].cells[j]; c.text = ""
        p = _sencillo(c.paragraphs[0], align=WD_ALIGN_PARAGRAPH.CENTER)
        r = p.add_run(h); r.bold = True; r.font.size = Pt(11)
        _borde(c, "top"); _borde(c, "bottom")
    for i, fila in enumerate(filas, start=1):
        for j, v in enumerate(fila):
            c = t.rows[i].cells[j]; c.text = ""
            al = (alinear[j] if alinear else (WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.CENTER))
            p = _sencillo(c.paragraphs[0], align=al)
            _runs(p, str(v), size=11)
            if i == len(filas):
                _borde(c, "bottom")
    for row in t.rows:                                   # que una fila no se parta entre páginas
        trPr = row._tr.get_or_add_trPr(); e = OxmlElement("w:cantSplit"); trPr.append(e)
        for c in row.cells:
            for p in c.paragraphs:
                p.paragraph_format.keep_with_next = True
    if anchos:
        t.autofit = False
        for j, w in enumerate(anchos):
            t.columns[j].width = Cm(w)
        for row in t.rows:
            for j, w in enumerate(anchos):
                row.cells[j].width = Cm(w)
    nota(nota_txt)
    return t


def figura(num, archivo, titulo, nota_txt, ancho_cm=13):
    titulo_objeto("Figura", num, titulo)
    p = _sencillo(doc.add_paragraph(), align=WD_ALIGN_PARAGRAPH.CENTER)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(FIG / archivo), width=Cm(ancho_cm))
    nota(nota_txt)


FUENTE = "Nota: Elaboración propia con información de Tripodis (2021)."

# =================================================================== PORTADA / TÍTULO
p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run("MAGNITUD Y MUERTES POR SISMOS SIGNIFICATIVOS: MUNDO, MÉXICO Y OAXACA, 1900–2021"); r.bold = True
doc.add_paragraph()
AUTORES = ["MIGUEL ÁNGEL MARTÍNEZ TLAPA", "RODRIGO MALDONADO VERA", "BRUNO MARTÍNEZ AMARO",
           "JOSÉ GABRIEL CÓRDOBA DURÁN", "ADRIEL JESÚS FLORES MARTÍNEZ"]
for a in AUTORES:
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run(a + "[[NOTA]]")
doc.add_paragraph()

# =================================================================== RESUMEN
H1("Resumen")
RESUMEN = (
    "La magnitud suele tomarse como la medida principal del peligro sísmico, aunque las víctimas dependen también de "
    "la exposición y la vulnerabilidad. El objetivo es analizar la relación entre la magnitud y las muertes "
    "de los sismos significativos en el mundo, México y Oaxaca entre 1900 y 2021. Se aplica la metodología de ciencia "
    f"de datos de IBM a {n(C['registros'])} registros de la base de la NOAA publicada en Kaggle, con correlación de "
    "Spearman, Kruskal-Wallis y prueba de Dunn. La asociación resulta positiva y significativa en el "
    f"resto del mundo (ρ = {r3(sR.rho)}) y en México (ρ = {r3(sM.rho)}). En Oaxaca no lo es (ρ = {r3(sO.rho)}; "
    f"{fp(sO.p)}; n = {int(sO.n)}), y la profundidad no se asocia con ellas. Las medianas de muertes crecen con "
    "la categoría de magnitud. Se concluye que la magnitud orienta la prevención, pero no basta para priorizarla, sobre "
    "todo en Oaxaca."
)
P(RESUMEN)
p = doc.add_paragraph(); _primer["v"] = False
r = p.add_run("Palabras clave: "); r.bold = True
p.add_run("sismos significativos; mortalidad sísmica; correlación de Spearman; Oaxaca; ciencia de datos.")
p = doc.add_paragraph()
r = p.add_run("Clasificación JEL: "); r.bold = True
p.add_run("Q54, C14.")

# =================================================================== INTRODUCCIÓN
H1("Introducción")
P("Los sismos se reparten de forma muy desigual en el planeta. Alrededor del 90 % de los sismos del mundo se genera en "
  "el Cinturón de Fuego, la franja de subducción que rodea al océano Pacífico; el cinturón Alpino, segunda zona más "
  "activa, reúne apenas entre el 5 y el 6 % (United States Geological Survey [USGS], s.f.). La geografía de las "
  "muertes no sigue con exactitud a la de los sismos. Entre 1900 y 2021, la base de sismos significativos de la NOAA "
  f"registra {n(cm.muertes.sum())} muertes en {n(C['con_muertes'])} eventos con víctimas reportadas (Tripodis, 2021), "
  "y los casos más letales no siempre son los de mayor magnitud. El sismo de Haití de 2010, de magnitud 7.0, es el más "
  "mortal de toda la base y supera a eventos de magnitud mayor que 9.")
P("México forma parte de esa franja de alta actividad. Frente a su costa del Pacífico, la placa de Cocos se hunde bajo "
  "las de Norteamérica y del Caribe. Ese proceso produce sismos de subducción y también sismos de falla normal dentro "
  "de la placa que se hunde, como los dos grandes eventos de septiembre de 2017 (Servicio Sismológico Nacional [SSN], "
  "2017a, 2017b). En la memoria colectiva del país pesan el sismo de Michoacán de 1985, de magnitud "
  f"{c85.magnitud}, con {n(c85.muertes)} muertes registradas en la base, y la secuencia de 2017 (Tripodis, 2021). "
  "El 7 de septiembre, un sismo de magnitud "
  f"{c17a.magnitud} en el golfo de Tehuantepec dejó {int(c17a.muertes)} muertes; doce días después, otro de magnitud "
  f"{c17b.magnitud}, con epicentro en el límite entre Puebla y Morelos y a unos 120 km de la capital, dejó "
  f"{int(c17b.muertes)} (SSN, 2017a, 2017b; Tripodis, 2021). El segundo liberó decenas de veces menos energía y causó "
  "casi cuatro veces más víctimas.")
P("Dentro del país, Oaxaca es el estado con mayor actividad. Según los mapas de sismicidad anual del SSN, cerca de uno "
  "de cada cuatro sismos registrados en México tiene su epicentro en territorio oaxaqueño, y en 2025 volvió a ser el "
  "estado con más eventos (N+, 2026). Para quien decide dónde invertir "
  "en prevención, importa saber si la magnitud anticipa bien las consecuencias de un sismo en Oaxaca.")
P("De ahí surge la problemática de este trabajo. En la comunicación pública, la magnitud funciona casi como el único "
  "resumen del peligro. Si su relación con las muertes es débil, o cambia de una región a otra, priorizar solo "
  "por magnitud puede dejar desatendidas zonas donde sismos moderados resultan letales por la cercanía a la población, "
  "el tipo de suelo o la fragilidad de las construcciones.")
H2("Entendimiento del negocio y stakeholders")
P("En este proyecto, el «negocio» es la gestión del riesgo sísmico. El análisis busca apoyar una decisión: si basta la "
  "magnitud para priorizar acciones de prevención (simulacros, revisión estructural, campañas informativas y "
  "protocolos de respuesta) o si hace falta combinarla con indicadores de exposición y vulnerabilidad.")
P("Esa respuesta interesa a cuatro grupos. Las unidades de Protección Civil y los gobiernos federal, estatal y "
  "municipal necesitan criterios para repartir recursos limitados y fijar umbrales de respuesta. Al Servicio "
  "Sismológico Nacional le interesa que la magnitud que informa se interprete con su alcance real y no como una "
  "predicción de daños. La población de Oaxaca y del resto de México "
  "necesita una percepción del riesgo que no se relaje ante sismos «moderados» que pueden ser mortales. Las "
  "constructoras y aseguradoras, por último, necesitan saber qué factores, además de la magnitud, explican "
  "las pérdidas, para orientar normas de diseño y primas.")
H2("Revisión de la literatura")
P("La literatura coincide en que la magnitud es una condición necesaria, pero no suficiente, para explicar las "
  "muertes. Jaiswal y Wald (2010) construyeron el modelo empírico que usa el sistema PAGER del Servicio Geológico de "
  "Estados Unidos. En él, las muertes de un sismo se estiman al multiplicar la población expuesta a cada nivel de "
  "intensidad por una tasa de mortalidad propia de cada país o región, de modo que dos sismos iguales pueden dejar "
  "saldos muy distintos según dónde ocurran. Li et al. (2021) ajustaron para China continental modelos regionales que "
  "combinan población expuesta e Índice de Desarrollo Humano. Aun así, solo consiguieron que más del 85 % de sus "
  "estimaciones cayera dentro de un orden de magnitud del valor real.")
P("Otros estudios subrayan el papel de la exposición y del desarrollo. Con datos de 73 países, Kahn (2005) mostró que "
  "las naciones más ricas no sufren menos desastres, pero sí menos muertes, y que las democracias y las instituciones "
  "de mayor calidad reducen la mortalidad. He et al. (2021) analizaron las zonas sísmicas del mundo entre 1990 y 2015. "
  "Al controlar otros factores, el tamaño de la población se asoció positivamente con las muertes y la superficie "
  "urbana, negativamente; casi tres cuartas partes de las muertes ocurrieron en países en desarrollo con tasas de "
  "urbanización de entre 20 y 60 %. Según Holzer y Savage (2013), los sismos con más de 100,000 muertes se han vuelto "
  "más frecuentes conforme crece la población mundial.")
P("Wyss et al. (2023) compilaron un "
  "catálogo mundial de 2,795 reportes de muertes por sismo y advierten que eventos de magnitud cercana a 5 pueden "
  "causar un número considerable de víctimas. Estiman también que el registro de sismos mortales solo es completo a "
  "partir de 1927 para eventos con más de 16 muertes. Los mismos autores proponen medir la «carga» anual de muertes en "
  "relación con la población y muestran que esa carga ha disminuido en 18 países, algo que atribuyen a construcciones "
  "más resistentes y a la migración hacia edificios más sólidos (Wyss et al., 2024).")
P("Para México, los estudios del sismo del 19 de septiembre de 2017 confirman que las condiciones locales pesan tanto "
  "como la energía liberada. Roeslin et al. (2020) documentaron 77 edificios con colapso total o parcial y más de 8,000 "
  "con daños, concentrados en los suelos blandos y de transición de la Ciudad de México; los inmuebles reforzados "
  "después de 1985 se comportaron bien. Álvarez-Díaz (2020) encontró que en ese sismo murieron más mujeres que "
  "hombres, y que la diferencia no se explica por la distribución de la población ni por el azar.")
P("Queda así un vacío. Los estudios citados estiman modelos de pérdidas con datos de exposición que no siempre están "
  "disponibles, o se concentran en un solo evento. Son escasos los análisis que, con una misma base pública, comparan "
  "la fuerza de la asociación entre magnitud y muertes en tres escalas geográficas anidadas (el mundo, un país y un "
  "estado). Esa comparación permite ver si la regla «a mayor magnitud, más muertes» se sostiene en la escala donde se "
  "decide la prevención.")
P("Por lo anterior, el objetivo general de este proyecto es analizar la relación entre la magnitud de los sismos "
  "significativos y el número de muertes que provocan, y comparar su comportamiento en el resto del mundo, en México "
  "y en Oaxaca durante el periodo 1900–2021, mediante la descripción de los sismos, la correlación de Spearman de la "
  "magnitud y de la profundidad con las muertes, y la comparación de muertes entre categorías de magnitud.")

# =================================================================== MATERIALES Y MÉTODOS
H1("Materiales y métodos")
P("La investigación tuvo un enfoque cuantitativo, un alcance descriptivo y correlacional y un diseño no experimental, "
  "retrospectivo y transversal, sin pretender establecer causalidad. La unidad de análisis fue el sismo "
  "significativo; la población de estudio, los sismos registrados en la base de la NOAA entre 1900 y 2021.")
P("El trabajo siguió la metodología fundamental de ciencia de datos de IBM (Rollins, 2015), que organiza un proyecto "
  "en diez etapas, desde la definición del problema hasta el uso y la mejora de la solución (Figura 1). Es "
  "iterativa: los hallazgos de una etapa pueden obligar a volver a otra anterior, como ocurrió en la preparación de "
  "los datos. En el documento original "
  "en español, las etapas 4 y 9 se llaman «recopilación de datos» e «implementación».")
figura(1, "fig01_ciclo_ibm.png", "Etapas de la metodología fundamental de ciencia de datos de IBM",
       "Nota: Elaboración propia con información de Rollins (2015). Los colores agrupan las etapas por propósito: "
       "definir el problema, obtener y preparar los datos, modelar y evaluar, y usar y mejorar la solución.")

ETAPAS = [
    ("Etapa 1. Comprensión del negocio",
     "Es el punto de partida. Quienes necesitan la solución definen el problema, los objetivos y los requisitos desde "
     "su propia perspectiva, y esa definición guía el resto del proceso (Rollins, 2015).",
     "El problema se definió como la posible sobrevaloración de la magnitud como indicador del peligro. La decisión que "
     "el análisis podía apoyar era la priorización de acciones de prevención en México y en Oaxaca. Se identificaron "
     "cuatro stakeholders (Protección Civil y gobiernos, SSN, población, constructoras y aseguradoras), cuyas "
     "necesidades se tradujeron en la pregunta general y en cuatro objetivos específicos."),
    ("Etapa 2. Enfoque analítico",
     "Consiste en expresar el problema en términos de técnicas estadísticas o de aprendizaje automático y en elegir "
     "las que mejor se ajustan al resultado buscado.",
     "Puesto que la pregunta busca asociar y comparar, y no predecir, se eligió un enfoque descriptivo y correlacional "
     "con pruebas no paramétricas. La correlación de Spearman midió la fuerza y la dirección de la relación, y la "
     "prueba de Kruskal-Wallis (Kruskal y Wallis, 1952), con comparaciones de Dunn (1964), contrastó las muertes entre "
     "categorías de magnitud. Los modelos predictivos se descartaron porque no forman parte del objetivo y porque la "
     "base no contiene variables de exposición ni de vulnerabilidad."),
    ("Etapa 3. Requisitos de datos",
     "Aquí se definen el contenido, el formato y las fuentes de datos que exige el enfoque elegido.",
     "Para cada sismo se requirió magnitud, profundidad, intensidad, muertes, año, país y ubicación. La fuente debía "
     "tener cobertura mundial, con detalle suficiente para identificar México y Oaxaca, empezar en la era instrumental "
     "(1900) y ser pública y citable."),
    ("Etapa 4. Recolección de datos",
     "Se obtienen los datos de las fuentes disponibles y se valora si alcanzan. Si hay vacíos, puede ser necesario "
     "revisar los requisitos.",
     "Se descargó el archivo Earthquake.csv del conjunto *Earthquakes*, publicado en Kaggle con licencia Open "
     "Database (Tripodis, 2021). Su autor lo armó con consultas SQL a la *Global Significant Earthquake Database* "
     "de la NOAA (National Geophysical Data Center / World Data Service [NGDC/WDS], s.f.). Esa base solo incluye "
     "eventos que cumplen al menos un criterio de relevancia: daño de alrededor de un millón de dólares o más, 10 o más "
     "muertes, magnitud de 7.5 o más, intensidad de Mercalli de X o más, o generación de tsunami. El archivo tiene "
     "4,483 registros y 18 columnas."),
    ("Etapa 5. Comprensión de datos",
     "Los datos se exploran con estadística descriptiva y gráficas para conocer su contenido y su calidad, y para "
     "detectar problemas que haya que corregir.",
     "Se revisaron los tipos de datos, los valores faltantes y la cobertura temporal. Las seis columnas de magnitud por "
     "escala estaban casi vacías, mientras que la magnitud principal no tenía faltantes. En la mayoría de los registros "
     f"faltaban las muertes; en la base final, el {n(falt['muertes'],1)} % no las reporta. La intensidad falta en el "
     f"{n(falt['intensidad'],1)} % y la profundidad en el {n(falt['profundidad_km'],1)} %. También se observó que el "
     "estado de los sismos de México viene dentro del nombre de la ubicación y no en su propia columna. La base incluye "
     f"además {n(menos10)} sismos con menos de 10 muertes reportadas, que entraron por otro de los criterios de la NOAA."),
    ("Etapa 6. Preparación de datos",
     "Agrupa la limpieza, la integración y la transformación que dejan los datos listos para el modelado. Suele ser la "
     "etapa que más tiempo consume.",
     "Se reutilizó sin cambios el cuaderno de limpieza en Python (pandas) aprobado en el avance, cuyos pasos resume la "
     "Tabla 1. Las muertes faltantes no se imputaron, porque un vacío significa «no reportado» y no «cero». Los valores "
     "extremos se conservaron, ya que corresponden a sismos reales. Se excluyó el registro de Chiapas de 1982 (magnitud "
     "3.5 y 1,879 muertes), cuyas víctimas se deben a la erupción del Chichón, que causó cerca de 2,000 muertes "
     "(Tilling, 2009). El diccionario de variables está en la Tabla A1 del Anexo."),
]
for titulo_et, que, hicimos in ETAPAS:
    H2(titulo_et)
    P(que)
    P(hicimos)
    if titulo_et.startswith("Etapa 6"):
        tabla(1, "Pasos de la curación de los datos y registros resultantes",
              ["Paso", "Acción", "Registros"],
              [["1. Carga", "Lectura de Earthquake.csv", "4,483"],
               ["2. Duplicados", "Se eliminó 1 fila idéntica", "4,482"],
               ["3. Selección", "12 variables; se descartan las 6 magnitudes por escala", "4,482"],
               ["4. Periodo", "Sismos de 1900 en adelante (era instrumental)", "3,483"],
               ["5. Rangos", "Profundidad, magnitud, intensidad, coordenadas y muertes en rangos válidos", "3,483"],
               ["6. Faltantes", "Sin imputar; indicador de muertes reportadas", "3,483"],
               ["7. Variables nuevas", "Nivel geográfico y categoría de magnitud", "3,483"],
               ["8. Atípicos", "Criterio de Tukey: se conservan", "3,483"],
               ["9. Exclusión", "Registro de Chiapas 1982 (erupción del Chichón)", n(C["registros"])]],
              f"Nota: Elaboración propia con información de Tripodis (2021). De los {n(C['registros'])} registros finales, "
              f"{n(C['con_muertes'])} reportan muertes. Por nivel: resto del mundo {n(C['por_nivel'][RM])}, México "
              f"{n(C['por_nivel'][MX])} (de ellos, Oaxaca {n(C['por_nivel'][OA])}).",
              anchos=[3.2, 9.2, 2.6], alinear=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER])

H2("Etapa 7. Modelado")
P("Aquí se aplican las técnicas definidas en el enfoque analítico para obtener modelos descriptivos o predictivos "
  "que respondan la pregunta.")
P("En este proyecto, el «modelo» fue un conjunto de pruebas estadísticas no paramétricas. Se eligieron porque las "
  "muertes tienen una distribución muy asimétrica, con muchos eventos de pocas víctimas y unos cuantos de decenas de "
  "miles. Para el objetivo 1 se calcularon n, media, mediana, desviación estándar, cuartiles, mínimo y máximo por "
  "nivel, con histogramas y un mapa de epicentros. Para los objetivos 2 y 3 se calculó, solo con los sismos que "
  "reportan muertes, la correlación de Spearman, que trabaja con rangos y resiste los valores extremos, junto con un "
  "intervalo de confianza del 95 % por remuestreo (5,000 repeticiones). Para el objetivo 4 se obtuvo la mediana de "
  "muertes por categoría de magnitud (menor de 6.0, de 6.0 a 6.9, de 7.0 a 7.9 y de 8.0 o más) y por nivel, y se "
  "aplicó Kruskal-Wallis; si resultaba significativa, se aplicaba Dunn con corrección de Bonferroni. El tamaño del "
  "efecto se expresó con ε² = H/(n − 1).")
P("Los niveles fueron el resto del mundo, México en total (con Oaxaca) y Oaxaca. Para compararlos entre sí se usaron "
  "grupos excluyentes (México sin Oaxaca). El análisis se hizo en Python con pandas, SciPy, scikit-posthocs y "
  "Matplotlib, con α = 0.05.")

H2("Etapa 8. Evaluación")
P("La evaluación revisa la calidad de los resultados y si de verdad responden al problema planteado antes de "
  "ponerlos en uso.")
P("Se aplicaron tres controles. Primero, la significancia se leyó junto con el intervalo de confianza de cada "
  "correlación. Segundo, una regla de tamaño de muestra: una categoría entraba a Kruskal-Wallis solo con al menos "
  "cinco sismos con muertes, y la prueba requería dos categorías o más, lo que dejó fuera a Oaxaca. Tercero, un "
  "análisis de sensibilidad repitió la correlación conservando el registro del Chichón, solo con sismos desde 1960 y "
  "sin el sismo de 1985. Se comprobó también que las cifras básicas coincidieran con las del avance.")
H2("Etapa 9. Despliegue")
P("El despliegue pone los resultados en manos de quienes los usarán, en un formato que puedan aprovechar.")
P("Al tratarse de un proyecto académico, el despliegue se plantea como una propuesta para los stakeholders con tres "
  "productos ya listos: el cuaderno reproducible, que puede actualizarse cuando la NOAA agregue eventos; una ficha "
  "técnica de una página para las unidades de Protección Civil de Oaxaca, que recomienda no usar la magnitud como "
  "criterio único de prioridad, y las figuras en formato editable. Se propone que el sistema estatal de protección "
  "civil combine la magnitud con un indicador de vulnerabilidad municipal (por ejemplo, tipo de vivienda y densidad "
  "de población) al priorizar simulacros y revisiones estructurales.")
H2("Etapa 10. Retroalimentación")
P("La retroalimentación recoge la experiencia de uso de la solución para refinarla en un nuevo ciclo.")
P("Se propone revisar la ficha con Protección Civil después de su primer uso y abrir un segundo ciclo con datos de "
  "exposición y vulnerabilidad del censo y con el catálogo completo del SSN. Así se pasaría de describir la asociación "
  "a explicar las muertes.")

# =================================================================== RESULTADOS
H1("Resultados")
P(f"La base final quedó con {n(C['registros'])} sismos, {n(C['con_muertes'])} de ellos con muertes reportadas, las "
  f"mismas cifras del avance. Por nivel, {n(C['por_nivel'][RM])} corresponden al resto del mundo y "
  f"{n(C['por_nivel'][MX])} a México; de estos, {n(C['por_nivel'][OA])} mencionan a Oaxaca en su ubicación. Los "
  "resultados se presentan por objetivo específico.")

H2("Objetivo 1. Características de los sismos por nivel geográfico")
P("La Tabla 2 resume las cuatro variables. En general, los sismos de México y de Oaxaca son más grandes que los del "
  f"resto del mundo. La mediana de magnitud es {D(MX,'Magnitud','mediana'):.1f} en México y "
  f"{D(OA,'Magnitud','mediana'):.1f} en Oaxaca, frente a {D(RM,'Magnitud','mediana'):.1f} en el resto del mundo, y el "
  f"{n(pct_m75_M,1)} % de los sismos mexicanos alcanza magnitud 7.5 o más, contra el {n(pct_m75_R,1)} % del resto. "
  "Esto concuerda con el origen de los datos, ya que México entra a la base sobre todo por sus grandes sismos de "
  "subducción, mientras que de otros países entran muchos eventos moderados por los daños que causaron. Los sismos "
  f"mexicanos también son algo más profundos (mediana de {D(MX,'Profundidad (km)','mediana'):.1f} km en México y "
  f"{D(OA,'Profundidad (km)','mediana'):.0f} km en Oaxaca, frente a {D(RM,'Profundidad (km)','mediana'):.0f} km).")
filas = []
for nivel, et in [(RM, "Resto del mundo"), (MX, "México (total)"), (OA, "Oaxaca")]:
    for var, d in [("Magnitud", 1), ("Profundidad (km)", 1), ("Intensidad (MMI)", 1), ("Muertes", 1)]:
        g = desc[(desc.nivel == nivel) & (desc.variable == var)].iloc[0]
        if var == "Muertes":
            f = lambda x: f"{x:,.2f}".rstrip("0").rstrip(".")
        else:
            f = lambda x: n(x, 1)
        filas.append([et if var == "Magnitud" else "", var, n(g.n), n(g.media, 1), f(g.mediana),
                      n(g.de, 1), f(g.q1), f(g.q3), f(g["min"]), f(g["max"])])
tabla(2, "Estadísticos descriptivos de magnitud, profundidad, intensidad y muertes por nivel geográfico",
      ["Nivel", "Variable", "n", "Media", "Mediana", "DE", "Q1", "Q3", "Mín.", "Máx."], filas,
      "Nota: Elaboración propia con información de Tripodis (2021). n = registros con dato; las muertes se describen "
      "solo con los sismos que las reportan. DE = desviación estándar; Q1 y Q3 = primer y tercer cuartil; "
      "MMI = intensidad de Mercalli modificada.",
      anchos=[2.6, 2.9, 1.2, 1.3, 1.4, 1.3, 1.1, 1.2, 1.0, 1.6])
P(f"Las muertes tienen una asimetría extrema en los tres niveles. En el resto del mundo la mediana es de "
  f"{D(RM,'Muertes','mediana'):.0f} muertes, pero la media sube a {n(D(RM,'Muertes','media'))} por unos cuantos "
  f"desastres, el mayor con {n(D(RM,'Muertes','max'))} víctimas. En México la mediana es "
  f"{D(MX,'Muertes','mediana'):.1f} y la media, {n(D(MX,'Muertes','media'),1)}, arrastrada por el sismo de 1985. "
  f"En Oaxaca la mediana es {D(OA,'Muertes','mediana'):.0f}; el máximo, {n(oax_max.muertes)} muertes, corresponde al "
  f"sismo de {int(oax_max.anio)} cerca de Huajuapan de León, de magnitud {oax_max.magnitud}. La proporción de sismos "
  f"con muertes reportadas también cambia de un nivel a otro: {n(pct[RM],1)} % en el resto del mundo, "
  f"{n(pct[MX],1)} % en México y {n(pct[OA],1)} % en Oaxaca. La Figura 2 compara las distribuciones en porcentaje "
  "dentro de cada nivel, de modo que el tamaño tan distinto de los grupos no estorbe la comparación. En la Figura 3, "
  "los epicentros del resto del mundo dibujan los bordes de placa y los de México y Oaxaca se alinean con la costa del "
  "Pacífico.")
figura(2, "fig02_distribuciones.png", "Distribución de magnitud, profundidad y muertes por nivel geográfico",
       f"{FUENTE} Cada curva suma 100 % dentro de su nivel. Muertes en escala logarítmica; profundidad recortada a 300 km.")
figura(3, "fig03_mapa_epicentros.png", "Epicentros de los sismos significativos por nivel geográfico, 1900–2021",
       f"{FUENTE} México (otros estados) excluye los {n(C['por_nivel'][OA])} sismos de Oaxaca.")

H2("Objetivo 2. Asociación entre magnitud y muertes")
P(f"La Tabla 3 y la Figura 4 presentan el resultado central. En el resto del mundo la correlación es positiva, "
  f"moderada y significativa (ρ = {r3(sR.rho)}; {fp(sR.p)}; n = {n(sR.n)}), con un intervalo de confianza estrecho "
  f"({r3(sR.ic95_inf)} a {r3(sR.ic95_sup)}). En México la asociación es más fuerte (ρ = {r3(sM.rho)}; {fp(sM.p)}; "
  f"n = {int(sM.n)}), aunque el intervalo es amplio ({r3(sM.ic95_inf)} a {r3(sM.ic95_sup)}) porque hay menos casos. "
  f"En Oaxaca la correlación es débil y no significativa (ρ = {r3(sO.rho)}; {fp(sO.p)}; n = {int(sO.n)}), con un "
  f"intervalo que va de {r3(sO.ic95_inf)} a {r3(sO.ic95_sup)}. Con solo {int(sO.n)} sismos con muertes, los datos son "
  "compatibles tanto con una asociación nula como con una moderada.")
filas = []
for var in ["Magnitud", "Profundidad"]:
    for nivel in [RM, MX, OA]:
        s = S(nivel, var)
        filas.append([var if nivel == RM else "", nivel, n(s.n), r3(s.rho), f"[{r3(s.ic95_inf)}, {r3(s.ic95_sup)}]",
                      "< 0.001" if s.p < 0.001 else f"{s.p:.3f}", "Sí" if s.p < 0.05 else "No"])
tabla(3, "Correlación de Spearman de la magnitud y de la profundidad con el número de muertes",
      ["Variable", "Nivel", "n", "ρ", "IC 95 %", "Valor p", "¿Signif.?"], filas,
      "Nota: Elaboración propia con información de Tripodis (2021). Solo sismos con muertes reportadas (y, para la "
      "profundidad, con profundidad registrada). IC 95 % por remuestreo con 5,000 repeticiones. α = 0.05.",
      anchos=[2.4, 3.2, 1.3, 1.5, 3.2, 1.7, 1.6])
figura(4, "fig04_dispersion_magnitud.png", "Magnitud y número de muertes por nivel geográfico",
       f"{FUENTE} Eje vertical en escala logarítmica. Solo sismos con muertes reportadas.")
P(f"Los casos de la propia base muestran por qué la relación no es determinista. En 1985, un sismo de magnitud "
  f"{c85.magnitud} y {c85.profundidad_km:.0f} km de profundidad dejó {n(c85.muertes)} muertes. En 2017, el sismo de "
  f"Tehuantepec, de magnitud {c17a.magnitud}, el mayor de la serie mexicana y clasificado en Oaxaca, dejó "
  f"{int(c17a.muertes)}, mientras que el de Puebla-Morelos, de magnitud {c17b.magnitud}, dejó {int(c17b.muertes)} "
  f"(Tripodis, 2021). Ese mismo año la base registra un sismo de magnitud {c17c.magnitud} en Oaxaca con "
  f"{int(c17c.muertes)} muertes, que coincide con la réplica de esa magnitud reportada el 23 de septiembre cerca de "
  "Unión Hidalgo (SSN, 2017a). La diferencia entre los dos grandes eventos de 2017 se explica mejor por la distancia "
  "al área metropolitana y por el suelo blando de la capital, donde se concentró el daño (Roeslin et al., "
  "2020), que por la magnitud.")
P("Estos resultados coinciden con la literatura en que la magnitud explica una parte de la variación y deja mucho sin "
  "explicar. Un ρ de 0.378 en el resto del mundo indica una tendencia entre rangos. Aun así, en la Figura 4 aparecen "
  "sismos de magnitud 6 con miles de muertes y otros de magnitud 8 con muy pocas, como predicen los modelos que hacen "
  "depender la mortalidad de la población expuesta y de su vulnerabilidad (Jaiswal y Wald, 2010; He et al., 2021). "
  "La correlación más alta de México puede deberse a que su serie es más homogénea, pues casi todos sus sismos "
  "significativos son de subducción en la misma costa y afectan a ciudades de características similares.")

H2("Objetivo 3. Asociación entre profundidad y muertes")
P(f"La profundidad no mostró asociación significativa con las muertes en ninguno de los tres niveles (Tabla 3 y "
  f"Figura 5). En el resto del mundo la correlación es prácticamente nula (ρ = {r3(pR.rho)}; {fp(pR.p)}; "
  f"n = {n(pR.n)}); en México, débil y positiva (ρ = {r3(pM.rho)}; {fp(pM.p)}; n = {int(pM.n)}), y en Oaxaca, "
  f"moderada pero no significativa (ρ = {r3(pO.rho)}; {fp(pO.p)}; n = {int(pO.n)}). La mayoría de los sismos mortales "
  "ocurre entre 10 y 60 km de profundidad, el intervalo propio de los sismos corticales y de subducción, así que la "
  "variable tiene poco recorrido para diferenciar los saldos.")
figura(5, "fig05_dispersion_profundidad.png", "Profundidad focal y número de muertes por nivel geográfico",
       f"{FUENTE} Eje vertical logarítmico; eje horizontal lineal hasta 10 km y logarítmico después, para que se "
       "vean los sismos someros y los profundos.")
P("Conviene leer este resultado con cautela. La profundidad influye en la intensidad con que se siente un sismo en "
  "superficie, pero su efecto se mezcla con la distancia horizontal a la población, dato que la base no contiene. "
  "Las profundidades de la base pueden, además, diferir de las que reportan las agencias nacionales. Para el sismo del "
  f"19 de septiembre de 2017 la base registra {c17b.profundidad_km:.0f} km, y el reporte del SSN indica 57 km "
  "(SSN, 2017b). Esa incertidumbre de medición también debilita cualquier correlación.")

H2("Objetivo 4. Muertes por categoría de magnitud y nivel")
P(f"En los tres niveles, la mediana de muertes aumenta con la categoría de magnitud (Tabla 4 y Figura 6). En el resto "
  f"del mundo pasa de {M(RM,'< 6.0').mediana:.0f} muertes en los sismos menores de 6.0 a {M(RM,'6.0 a 6.9').mediana:.0f}, "
  f"{M(RM,'7.0 a 7.9').mediana:.0f} y {M(RM,'≥ 8.0').mediana:.0f} en las categorías siguientes. México sigue un patrón "
  f"parecido ({M(MX,'6.0 a 6.9').mediana:g}, {M(MX,'7.0 a 7.9').mediana:g} y {M(MX,'≥ 8.0').mediana:g}), aunque no "
  "tiene sismos menores de 6.0 con muertes reportadas. Oaxaca solo tiene sismos con muertes en tres categorías, y "
  f"la de 8.0 o más contiene un único evento, el de 2017.")
filas = []
for cat in ["< 6.0", "6.0 a 6.9", "7.0 a 7.9", "≥ 8.0"]:
    fila = [cat]
    for nivel in [RM, MX, OA]:
        m = M(nivel, cat)
        if m.n == 0:
            fila += ["0", "—"]
        else:
            fila += [n(m.n), f"{m.mediana:g} ({m.q1:g}–{m.q3:g})"]
    filas.append(fila)
tabla(4, "Mediana de muertes por categoría de magnitud y nivel geográfico",
      ["Categoría", "n", "Resto del mundo", "n", "México (total)", "n", "Oaxaca"], filas,
      "Nota: Elaboración propia con información de Tripodis (2021). Mediana y, entre paréntesis, primer y tercer "
      "cuartil de muertes; solo sismos con muertes reportadas. «—» indica que no hay sismos con muertes en esa "
      "categoría.", anchos=[2.4, 1.2, 3.3, 1.0, 3.0, 1.0, 2.8])
figura(6, "fig06_cajas_categoria.png", "Distribución de muertes por categoría de magnitud: resto del mundo y México",
       f"{FUENTE} Eje vertical logarítmico. La línea negra es la mediana; los puntos son valores atípicos según el "
       "criterio de 1.5 veces el rango intercuartílico. Oaxaca se omite por su tamaño de muestra.")
P(f"La prueba de Kruskal-Wallis encontró diferencias significativas entre categorías en el resto del mundo "
  f"(H = {kR.H:.2f}; gl = {int(kR.gl)}; {fp(kR.p)}; ε² = {kR.epsilon2:.3f}) y en México (H = {kM.H:.2f}; "
  f"gl = {int(kM.gl)}; {fp(kM.p)}; ε² = {kM.epsilon2:.3f}); en este último se usaron las tres categorías con al menos "
  "cinco casos (Tabla 5). En Oaxaca no se aplicó, porque solo la categoría de 7.0 a 7.9 llega a ese mínimo. Según "
  "las comparaciones de Dunn con corrección de Bonferroni, en el resto del mundo todas las categorías difieren entre "
  "sí, salvo la de 7.0 a 7.9 frente a la de 8.0 o más "
  f"(p = {DU(RM,'7.0 a 7.9 vs ≥ 8.0').p_bonferroni:.3f}); en México solo difieren los sismos de 6.0 a 6.9 frente a los "
  f"de 8.0 o más (p = {DU(MX,'6.0 a 6.9 vs ≥ 8.0').p_bonferroni:.3f}).")
filas = []
for nivel in [RM, MX, OA]:
    k = K(nivel)
    if pd.isna(k.H):
        filas.append([nivel, k.categorias, n(k.n), "—", "—", "—", "No aplica (n insuficiente)"])
    else:
        sig = dunn[(dunn.nivel == nivel) & (dunn.significativo)].comparacion.tolist()
        filas.append([nivel, k.categorias, n(k.n), f"{k.H:.2f} ({int(k.gl)})", "< 0.001" if k.p < 0.001 else f"{k.p:.3f}",
                      f"{k.epsilon2:.3f}", f"{len(sig)} de {len(dunn[dunn.nivel == nivel])} pares difieren"])
tabla(5, "Prueba de Kruskal-Wallis de las muertes entre categorías de magnitud y comparaciones de Dunn",
      ["Nivel", "Categorías incluidas", "n", "H (gl)", "Valor p", "ε²", "Dunn-Bonferroni"], filas,
      "Nota: Elaboración propia con información de Tripodis (2021). Entran las categorías con al menos cinco sismos con "
      "muertes. ε² = H/(n − 1). Los valores p de cada par de Dunn están en el cuaderno de análisis.",
      anchos=[2.6, 3.6, 1.2, 1.9, 1.5, 1.2, 3.0])
P("Entre niveles, en cambio, no hubo diferencias. Con los grupos excluyentes (resto del mundo, México sin Oaxaca y "
  f"Oaxaca), las muertes no difieren de forma significativa (H = {kw_all.H:.2f}; {fp(kw_all.p)}), ni siquiera al "
  "comparar solo los sismos de 7.0 a 7.9, la categoría con casos suficientes en los tres grupos "
  f"(H = {kw_7.H:.2f}; {fp(kw_7.p)}; medianas de {kw_7['mediana_Resto del mundo']:g}, "
  f"{kw_7['mediana_México (otros estados)']:g} y {kw_7['mediana_Oaxaca']:g}). La Figura 7 resume el patrón. Las "
  "medianas crecen con la magnitud en los tres niveles y, en las categorías intermedias, las de México y Oaxaca "
  "quedan por debajo de las del resto del mundo, sin que esa diferencia alcance significancia.")
figura(7, "fig07_medianas_categoria.png", "Mediana de muertes por categoría de magnitud y nivel geográfico",
       f"{FUENTE} Eje vertical logarítmico; dentro de cada barra se indica el número de sismos con muertes. Las barras "
       "con n pequeño (por ejemplo, Oaxaca en 8.0 o más, n = 1) no deben interpretarse como tendencia.")

H2("Evaluación de la robustez")
P("El análisis de sensibilidad confirmó que las conclusiones son estables. Si se hubiera conservado el "
  f"registro del Chichón, la correlación de México bajaría de {r3(sM.rho)} a {r3(SE('Con el registro del Chichón', MX).rho)}; "
  "excluirlo era necesario para no mezclar muertes volcánicas con sísmicas. Con los sismos desde 1960, las "
  f"correlaciones bajan ligeramente (ρ = {r3(SE('Desde 1960', RM).rho)} en el "
  f"resto del mundo y {r3(SE('Desde 1960', MX).rho)} en México, ambas con {fp(max(SE('Desde 1960', RM).p, SE('Desde 1960', MX).p)).replace('p = ', 'p ≤ ')}), "
  f"y Oaxaca sigue sin asociación significativa (ρ = {r3(SE('Desde 1960', OA).rho)}; {fp(SE('Desde 1960', OA).p)}). Excluir el sismo de 1985 apenas mueve la "
  f"correlación de México (ρ = {r3(SE('Sin México 1985', MX).rho)}).")
H2("Aportaciones y limitaciones")
P("La principal aportación del estudio es mostrar, con una base pública y un procedimiento reproducible, que la "
  "regla «a mayor magnitud, más muertes» se cumple en promedio a escala mundial y nacional, pero pierde capacidad "
  "explicativa en la escala estatal, que es donde se planifica la prevención. Para Oaxaca, el estado con más sismos "
  "del país, el hallazgo sugiere que la prevención no debe esperar a los grandes eventos, porque sismos de magnitud "
  "intermedia han causado allí saldos comparables o mayores.")
P("El estudio tiene varias limitaciones. La base solo contiene sismos significativos, lo que sesga la muestra hacia "
  f"eventos con consecuencias y deja fuera los sismos sin daños. El {n(falt['muertes'],1)} % de los registros no "
  "reporta muertes, y esos vacíos no pueden tomarse como ceros. Oaxaca tiene solo 14 sismos con muertes, lo que "
  "limita la potencia de cualquier prueba. Faltan variables de exposición y de vulnerabilidad (población cercana, "
  "tipo de vivienda, nivel de desarrollo), que la literatura identifica como determinantes (Kahn, 2005; "
  "Wyss et al., 2024), y el registro de víctimas anterior a 1927 es incompleto (Wyss et al., 2023). Por último, la "
  "asignación de un sismo a Oaxaca se basó en el texto de la ubicación, así que un evento que afectó a varios "
  "estados cuenta en ese nivel si lo menciona.")

# =================================================================== CONCLUSIONES
H1("Conclusiones")
P("La respuesta a la pregunta general es afirmativa, con matices. La magnitud de un sismo y el número de muertes que "
  "provoca tienen una relación positiva y significativa en el resto del mundo y en México, más fuerte en "
  f"México (ρ = {r3(sM.rho)}) que en el resto del mundo (ρ = {r3(sR.rho)}). En Oaxaca no se observa esa relación "
  f"(ρ = {r3(sO.rho)}; {fp(sO.p)}), aunque con tan pocos casos no puede afirmarse que sea nula. La profundidad no "
  "mostró asociación con las muertes en ningún nivel. Las muertes sí difieren entre categorías de magnitud en el "
  "resto del mundo y en México, pero no entre niveles geográficos.")
P("Los hallazgos indican que la magnitud es un buen punto de partida para estimar la gravedad de un sismo y un mal "
  "criterio único para decidir dónde prevenir. Como muestran los dos sismos de septiembre de 2017, la ubicación, el "
  "suelo y las construcciones pueden pesar más que la energía liberada. A los stakeholders se les recomienda combinar "
  "la magnitud con indicadores de exposición y vulnerabilidad al priorizar acciones, en especial en Oaxaca.")
P("El estudio está limitado por el sesgo de la base hacia sismos significativos, por los faltantes, por el tamaño de "
  "muestra de Oaxaca y por la ausencia de variables de vulnerabilidad. Para trabajos futuros se proponen tres líneas. "
  "La primera es incorporar datos del censo de población y vivienda y de exposición por municipio, para explicar las "
  "diferencias en mortalidad y no solo describirlas. La segunda, usar el catálogo completo del SSN para trabajar con "
  "todos los sismos de Oaxaca y no solo con los significativos. La tercera, repetir el análisis por periodos para "
  "evaluar si la mortalidad por sismo ha disminuido en México después de las reformas de construcción posteriores a "
  "1985, como sugiere la experiencia internacional.")

# =================================================================== REFERENCIAS
H1("Referencias")
REFS = [
    "Álvarez-Díaz, J. A. (2020). Género, desastres y mortalidad: Sismo en Ciudad de México, 19/septiembre/2017. *Ciência & Saúde Coletiva, 25*(7), 2831–2836. https://doi.org/10.1590/1413-81232020257.30802018",
    "Dunn, O. J. (1964). Multiple comparisons using rank sums. *Technometrics, 6*(3), 241–252. https://doi.org/10.1080/00401706.1964.10490181",
    "He, C., Huang, Q., Bai, X., Robinson, D. T., Shi, P., Dou, Y., Zhao, B., Yan, J., Zhang, Q., Xu, F., & Daniell, J. (2021). A global analysis of the relationship between urbanization and fatalities in earthquake-prone areas. *International Journal of Disaster Risk Science, 12*(6), 805–820. https://doi.org/10.1007/s13753-021-00385-z",
    "Holzer, T. L., & Savage, J. C. (2013). Global earthquake fatalities and population. *Earthquake Spectra, 29*(1), 155–175. https://doi.org/10.1193/1.4000106",
    "Jaiswal, K., & Wald, D. (2010). An empirical model for global earthquake fatality estimation. *Earthquake Spectra, 26*(4), 1017–1037. https://doi.org/10.1193/1.3480331",
    "Kahn, M. E. (2005). The death toll from natural disasters: The role of income, geography, and institutions. *Review of Economics and Statistics, 87*(2), 271–284. https://doi.org/10.1162/0034653053970339",
    "Kruskal, W. H., & Wallis, W. A. (1952). Use of ranks in one-criterion variance analysis. *Journal of the American Statistical Association, 47*(260), 583–621. https://doi.org/10.1080/01621459.1952.10483441",
    "Li, Y., Xin, D., & Zhang, Z. (2021). A rapid-response earthquake fatality estimation model for mainland China. *International Journal of Disaster Risk Reduction, 66*, Artículo 102618. https://doi.org/10.1016/j.ijdrr.2021.102618",
    "N+. (2026, 13 de julio). *Temblor en Chiapas: ¿Cuál es el estado de México en dónde más tiembla?* https://www.nmas.com.mx/sociedad/temblor-chiapas-hoy-cual-es-el-estado-en-mexico-donde-hay-mas-sismos/",
    "National Geophysical Data Center / World Data Service. (s.f.). *NCEI/WDS Global Significant Earthquake Database* [Conjunto de datos]. NOAA National Centers for Environmental Information. https://doi.org/10.7289/V5TD9V7K",
    "Roeslin, S., Juárez-Garcia, H., Elwood, K., Dhakal, R., & Gómez-Bernal, A. (2020). The September 19th, 2017 Puebla, Mexico earthquake. *Bulletin of the New Zealand Society for Earthquake Engineering, 53*(3), 150–172. https://doi.org/10.5459/bnzsee.53.3.150-172",
    "Rollins, J. B. (2015). *Metodología fundamental para la ciencia de datos* [Documento técnico]. IBM Analytics. https://www.ibm.com/downloads/cas/WKK9DX51",
    "Servicio Sismológico Nacional. (2017a). *Reporte especial: Sismo de Tehuantepec (2017-09-07 23:49 Mw 8.2)*. Universidad Nacional Autónoma de México. http://www.ssn.unam.mx/sismicidad/reportes-especiales/2017/SSNMX_rep_esp_20170907_Tehuantepec_M82.pdf",
    "Servicio Sismológico Nacional. (2017b). *Reporte especial: Sismo del día 19 de septiembre de 2017, Puebla-Morelos (M 7.1)*. Universidad Nacional Autónoma de México. http://www.ssn.unam.mx/sismicidad/reportes-especiales/2017/SSNMX_rep_esp_20170919_Puebla-Morelos_M71.pdf",
    "Tilling, R. I. (2009). El Chichón's \"surprise\" eruption in 1982: Lessons for reducing volcano risk. *Geofísica Internacional, 48*(1), 3–19. https://doi.org/10.22201/igeof.00167169p.2009.48.1.96",
    "Tripodis, C. (2021). *Earthquakes* [Conjunto de datos]. Kaggle. https://www.kaggle.com/datasets/christostripodis/earthquakes",
    "United States Geological Survey. (s.f.). *Ring of fire* [Imagen]. https://www.usgs.gov/media/images/ringoffiregif",
    "Wyss, M., Speiser, M., & Tolis, S. (2023). Earthquake fatalities and potency. *Natural Hazards, 119*(2), 1091–1106. https://doi.org/10.1007/s11069-022-05627-x",
    "Wyss, M., Speiser, M., & Tolis, S. (2024). The earthquake fatality load: A measure of impact. *Bulletin of the Seismological Society of America, 114*(3), 1437–1443. https://doi.org/10.1785/0120230187",
]
for ref in REFS:
    p = doc.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.left_indent = SANGRIA
    p.paragraph_format.first_line_indent = -SANGRIA
    _runs(p, ref)

# =================================================================== REPORTE DE USO DE IA
H1("Reporte de uso de IA")
P("En este proyecto se usó una sola herramienta de inteligencia artificial: Claude, el modelo de Anthropic, a través "
  "de Claude Code. Claude escribió y ejecutó el código de Python del análisis en el cuaderno "
  "Analisis_Final_Sismos.ipynb, que reutiliza la limpieza aprobada y hecha por el equipo en el avance e incluye "
  "estadísticos descriptivos, Spearman, Kruskal-Wallis, Dunn y el análisis de sensibilidad. También generó las "
  "figuras, buscó fuentes, comprobó cada referencia y redactó este documento, las diapositivas y una guía de "
  "exposición. Se usó en las etapas de enfoque analítico, comprensión de datos, preparación (solo al reutilizar el "
  "código ya aprobado), modelado, evaluación y despliegue, y en la revisión de literatura. La pregunta de "
  "investigación, los objetivos, la operacionalización, la base de datos y la limpieza vienen del protocolo y del "
  "avance del equipo, de noviembre de 2026; el equipo decidió también la extensión y la autoría.")
P("Lo generado se verificó así. El cuaderno se re-ejecutó de principio a fin sin errores, y una comprobación "
  "automática confirmó 3,482 registros y 1,348 con muertes, iguales al avance. Las 19 referencias se comprobaron una "
  "por una (DOI que resuelve, o página o PDF leídos, con autor, año y título cotejados); el registro está en "
  "fuentes_verificadas.md y se descartaron 5 fuentes que no pudieron comprobarse. Varios scripts cotejaron cada cifra "
  "del texto con las tablas del análisis y que citas y referencias cuadren una a una. Se midió el solapamiento de "
  "frases con documentos previos del equipo (1.24 %). Miguel Ángel Martínez Tlapa revisó los archivos finales "
  "en Word y PowerPoint.")

# =================================================================== ANEXO
H1("Anexo")
DICC = [
    ["anio", "Año del sismo (tiempo universal)", "Cuantitativa discreta", "Intervalo"],
    ["profundidad_km", "Profundidad focal en km (0 a 700)", "Cuantitativa continua", "Razón"],
    ["magnitud", "Magnitud principal (mejor escala disponible)", "Cuantitativa continua", "Intervalo"],
    ["intensidad", "Intensidad de Mercalli modificada (I a XII)", "Cualitativa", "Ordinal"],
    ["pais", "País del epicentro", "Cualitativa", "Nominal"],
    ["ubicacion", "Descripción del lugar afectado", "Cualitativa", "Nominal"],
    ["latitud, longitud", "Coordenadas del epicentro en grados", "Cuantitativa continua", "Intervalo"],
    ["muertes", "Total de muertes por el sismo y sus efectos", "Cuantitativa discreta", "Razón"],
    ["muertes_reportadas*", "Indica si el sismo reporta muertes", "Cualitativa", "Nominal"],
    ["nivel*", "Resto del mundo, México (otros estados) u Oaxaca", "Cualitativa", "Nominal"],
    ["mexico*", "México o resto del mundo", "Cualitativa", "Nominal"],
    ["cat_magnitud*", "< 6.0; 6.0 a 6.9; 7.0 a 7.9; ≥ 8.0", "Cualitativa", "Ordinal"],
]
tabla("A1", "Diccionario de las variables de la base limpia usadas en el análisis", ["Variable", "Descripción", "Tipo", "Escala"], DICC,
      "Nota: Elaboración propia con información de NGDC/WDS (s.f.) y Tripodis (2021). * Variables creadas durante la "
      "curación de los datos.", anchos=[3.4, 6.4, 3.6, 1.8], alinear=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT])

doc.save(SALIDA)
print("Escrito:", SALIDA)
