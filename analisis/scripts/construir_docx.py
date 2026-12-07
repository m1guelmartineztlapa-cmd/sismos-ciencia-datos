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
    mar = OxmlElement("w:tblCellMar")                    # márgenes de celda chicos: que las cifras no se partan
    for lado in ("left", "right"):
        e = OxmlElement(f"w:{lado}"); e.set(qn("w:w"), "45"); e.set(qn("w:type"), "dxa"); mar.append(e)
    t._tbl.tblPr.append(mar)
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
    "La magnitud suele tomarse como el dato que resume el peligro de un sismo, aunque el número de muertes depende "
    "también de la exposición y la vulnerabilidad. El objetivo es analizar la relación entre la "
    "magnitud y las muertes de los sismos significativos en el mundo, México y Oaxaca entre 1900 y 2021. Se "
    f"sigue la metodología de ciencia de datos de IBM con {n(C['registros'])} registros de la NOAA y se aplican "
    f"Spearman, Kruskal-Wallis y Dunn. La asociación es positiva y significativa en el resto del mundo (ρ = {r3(sR.rho)}) "
    f"y en México (ρ = {r3(sM.rho)}), pero no en Oaxaca (ρ = {r3(sO.rho)}; {fp(sO.p)}; n = {int(sO.n)}). Con la "
    "profundidad no hay relación; las medianas de muertes, en cambio, sí crecen con la categoría de "
    "magnitud. Se concluye que la magnitud sirve para orientar la prevención, pero no basta para fijar prioridades, y "
    "en Oaxaca todavía menos."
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
P("Casi todos los sismos del planeta se concentran en una sola franja. Alrededor del 90 % ocurre en el Cinturón de "
  "Fuego, la zona de subducción que rodea al Pacífico, y el cinturón Alpino, el segundo en importancia, reúne apenas "
  "entre el 5 y el 6 % (United States Geological Survey [USGS], s.f.). Las muertes no siguen ese patrón. La base de "
  f"sismos significativos de la NOAA registra {n(cm.muertes.sum())} muertes entre 1900 y 2021, en "
  f"{n(C['con_muertes'])} eventos con víctimas reportadas (Tripodis, 2021), y los más letales no siempre son los de "
  "mayor magnitud. Haití, en 2010, tuvo magnitud 7.0 y aun así es el sismo con más muertes de toda la base; varios de "
  "magnitud mayor que 9 dejaron menos.")
P("México forma parte de esa franja. Frente a la costa del Pacífico, la placa de Cocos se mete por debajo de la de "
  "Norteamérica y de la del Caribe, y eso produce dos tipos de sismos: los de subducción y los de falla normal, que "
  "se rompen dentro de la placa que se hunde. Los dos grandes sismos de septiembre de 2017 fueron de falla normal "
  "(Servicio Sismológico Nacional [SSN], 2017a, 2017b). Dos fechas siguen pesando en la memoria del país: el sismo de "
  f"Michoacán de 1985 (magnitud {c85.magnitud}, {n(c85.muertes)} muertes en la base) y la secuencia de 2017 "
  "(Tripodis, 2021). El 7 de septiembre de ese año, un sismo de magnitud "
  f"{c17a.magnitud} en el golfo de Tehuantepec causó {int(c17a.muertes)} muertes. Doce días después, otro de "
  f"magnitud {c17b.magnitud}, con epicentro entre Puebla y Morelos, a unos 120 km de la capital, causó "
  f"{int(c17b.muertes)} (SSN, 2017a, 2017b; Tripodis, 2021). El segundo liberó decenas de veces menos energía y, sin "
  "embargo, murieron casi cuatro veces más personas.")
P("Oaxaca es el estado que más tiembla. En los mapas anuales de sismicidad del SSN, cerca de uno de cada cuatro "
  "sismos registrados en México tiene ahí su epicentro, y en 2025 volvió a ocupar el primer lugar en número de "
  "eventos (N+, 2026). Para quien decide en qué invertir para prevenir, es útil saber si la magnitud de un sismo en "
  "Oaxaca permite anticipar lo que pasará después.")
P("De ahí sale el problema de este trabajo. En las noticias, la magnitud suele ser casi el único dato que se da de un "
  "sismo. Si su relación con las muertes es débil, o cambia de una región a otra, fijarse solo en ella puede dejar "
  "sin atención lugares donde un sismo moderado mata porque la gente vive cerca, el suelo es blando o las viviendas "
  "son frágiles.")
H2("Entendimiento del negocio y stakeholders")
P("En este caso, el «negocio» es la gestión del riesgo sísmico. La decisión que buscamos apoyar se puede plantear "
  "así: ¿basta la magnitud para decidir dónde hacer primero simulacros, revisiones estructurales, campañas y "
  "protocolos de respuesta, o hace falta sumarle indicadores de exposición y vulnerabilidad?")
P("La respuesta le interesa a cuatro grupos. Protección Civil y los gobiernos (federal, estatal y municipal) reparten "
  "un presupuesto limitado y tienen que fijar desde qué punto se activa una respuesta. Al Servicio Sismológico "
  "Nacional le importa que la magnitud que publica no se interprete como un pronóstico de daños. La población de "
  "Oaxaca y del resto del país no debería confiarse cuando escucha «sismo moderado», porque esos sismos también "
  "pueden ser mortales. Por último, a constructoras y aseguradoras les sirve saber qué otros factores, además de la "
  "magnitud, explican las pérdidas, ya que de eso dependen las normas de diseño y las primas.")
H2("Revisión de la literatura")
P("Los estudios que revisamos coinciden en algo: sin magnitud no hay muertes, pero la magnitud sola no las explica. Jaiswal y "
  "Wald (2010) desarrollaron el modelo empírico que usa PAGER, el sistema del Servicio Geológico de Estados Unidos. La "
  "idea es multiplicar la población expuesta a cada nivel de intensidad por una tasa de mortalidad que cambia según "
  "el país o la región; por eso dos sismos idénticos pueden terminar con saldos muy distintos. Li et al. (2021) "
  "probaron algo parecido para China continental, con modelos regionales que usan población expuesta e Índice de "
  "Desarrollo Humano. Aun así, solo consiguieron que más del 85 % de sus estimaciones quedara a menos de un orden de "
  "magnitud del valor real.")
P("El nivel de ingreso y la exposición también influyen. Kahn (2005) usó datos de 73 países y encontró que los países "
  "ricos no tienen menos desastres, pero sí menos muertes, y que la democracia y las buenas instituciones reducen la mortalidad. He et al. "
  "(2021) revisaron las zonas sísmicas del mundo entre 1990 y 2015: con los demás factores controlados, más "
  "población iba con más muertes, y más superficie urbana, con menos. Casi tres de cada cuatro muertes fueron en "
  "países en desarrollo con una urbanización de entre 20 y 60 %. Holzer y Savage (2013) agregan otro dato: los "
  "sismos de más de 100,000 muertes se han vuelto más frecuentes a medida que crece la población del mundo.")
P("Wyss et al. (2023) reunieron 2,795 reportes de muertes por sismo de todo el mundo. De su trabajo tomamos dos "
  "cosas. Una, que un sismo de magnitud cercana a 5 puede causar un número considerable de víctimas. Otra, que el "
  "registro de sismos mortales solo está completo desde 1927, y únicamente para los de más de 16 muertes. Un año "
  "después propusieron medir la «carga» anual de muertes respecto a la población. Esa carga bajó en 18 países, "
  "según ellos por construcciones más resistentes y porque la población se fue mudando a edificios más sólidos "
  "(Wyss et al., 2024).")
P("Sobre México, los estudios del sismo del 19 de septiembre de 2017 van en la misma línea: las condiciones del "
  "lugar pesan tanto como la energía. Roeslin et al. (2020) documentaron 77 edificios con colapso total o parcial y más "
  "de 8,000 con daños, concentrados en los suelos blandos y de transición de la Ciudad de México. Los que se habían "
  "reforzado después de 1985 resistieron bien. Álvarez-Díaz (2020), por su parte, encontró que murieron más mujeres "
  "que hombres, y que eso no se explica por cómo está distribuida la población ni por azar.")
P("¿Qué falta? Los trabajos anteriores estiman pérdidas con datos de exposición que muchas veces no existen, o "
  "estudian un solo sismo. No encontramos muchos que usen una misma base pública para comparar qué tan fuerte es la "
  "relación entre magnitud y muertes en tres escalas, una dentro de otra: el mundo, un país y un estado. Con esa "
  "comparación se puede ver si «a mayor magnitud, más muertes» sigue siendo cierto en la escala donde de verdad se "
  "decide la prevención.")
P("Por eso nuestro objetivo general es analizar la relación entre la magnitud de los sismos significativos y el "
  "número de muertes que causan, comparando el resto del mundo, México y Oaxaca en el periodo 1900–2021. Para eso "
  "describimos los sismos de cada nivel, medimos con Spearman cómo se relacionan la magnitud y la profundidad con "
  "las muertes, y comparamos las muertes entre categorías de magnitud.")

# =================================================================== MATERIALES Y MÉTODOS
H1("Materiales y métodos")
P("El enfoque fue cuantitativo y el alcance, descriptivo y correlacional. El diseño fue no experimental, retrospectivo "
  "y transversal: trabajamos con sismos que ya habían ocurrido y no intentamos probar causas. Cada sismo significativo fue "
  "una unidad de análisis, y la población, todos los registrados en la base de la NOAA entre 1900 y 2021.")
P("Seguimos la metodología fundamental de ciencia de datos de IBM (Rollins, 2015). Tiene diez etapas, de definir el "
  "problema a usar y mejorar la solución (Figura 1), y no es lineal: lo que uno encuentra en una etapa lo puede "
  "mandar de regreso a otra. A nosotros nos pasó con la preparación de los datos. Un detalle de nombres: en la "
  "versión en español del documento, las etapas 4 y 9 se llaman «recopilación de datos» e «implementación».")
figura(1, "fig01_ciclo_ibm.png", "Etapas de la metodología fundamental de ciencia de datos de IBM",
       "Nota: Elaboración propia con información de Rollins (2015). Los colores agrupan las etapas por propósito: "
       "definir el problema, obtener y preparar los datos, modelar y evaluar, y usar y mejorar la solución.")

ETAPAS = [
    ("Etapa 1. Comprensión del negocio",
     "Es el punto de partida. Quienes necesitan la solución definen el problema, lo que quieren lograr y lo que piden, y "
     "eso marca el rumbo del resto (Rollins, 2015).",
     "Para nosotros el problema era que la magnitud quizá se sobrevalora como indicador del peligro, y la decisión que "
     "podíamos apoyar era cómo priorizar la prevención en México y en Oaxaca. Pensamos en cuatro stakeholders "
     "(Protección Civil y gobiernos, SSN, población, constructoras y aseguradoras), y de lo que cada uno necesita "
     "salieron la pregunta general y los cuatro objetivos específicos."),
    ("Etapa 2. Enfoque analítico",
     "El problema se pasa al lenguaje de la estadística o del aprendizaje automático, y se escogen las técnicas que "
     "sirven para lo que se busca.",
     "No queríamos predecir, sino ver si dos variables van juntas y comparar grupos. Por eso el enfoque fue "
     "descriptivo y correlacional, con pruebas no paramétricas. Spearman nos sirvió para medir qué tan fuerte era la relación y "
     "hacia dónde iba. Kruskal-Wallis (Kruskal y Wallis, 1952), seguida de las comparaciones de Dunn (1964), comparó "
     "las muertes entre categorías de magnitud. ¿Por qué no un modelo predictivo? Porque no está en el objetivo y "
     "porque a la base le faltan variables de exposición y de vulnerabilidad."),
    ("Etapa 3. Requisitos de datos",
     "Se decide qué datos hacen falta para ese enfoque, en qué formato y de dónde van a salir.",
     "De cada sismo necesitábamos magnitud, profundidad, intensidad, muertes, año, país y ubicación. Y la fuente tenía "
     "que cumplir cuatro cosas: cubrir el mundo, tener detalle suficiente para ubicar México y Oaxaca, empezar en la "
     "era instrumental (1900) y ser pública para poder citarla."),
    ("Etapa 4. Recolección de datos",
     "Se reúnen los datos y se revisa si alcanzan. Si no, a veces hay que volver a los requisitos.",
     "Descargamos el archivo Earthquake.csv del conjunto *Earthquakes*, que está en Kaggle con licencia Open Database "
     "(Tripodis, 2021). Su autor lo obtuvo con consultas SQL de la *Global Significant Earthquake Database* de la NOAA "
     "(National Geophysical Data Center / World Data Service [NGDC/WDS], s.f.). Hay que tener en cuenta que esa base "
     "no tiene todos los sismos, solo los que cumplen por lo menos un criterio: daños de alrededor de un millón de "
     "dólares o más, 10 muertes o más, magnitud de 7.5 o más, intensidad de Mercalli X o más, o que hayan provocado un "
     "tsunami. El archivo tiene 4,483 registros y 18 columnas."),
    ("Etapa 5. Comprensión de datos",
     "Con estadística descriptiva y gráficas se ve qué contienen los datos, qué calidad tienen y qué hay que corregir.",
     "Revisamos tipos de datos, faltantes y años cubiertos. Las seis columnas de magnitud por escala estaban casi "
     "vacías; la magnitud principal, en cambio, estaba completa. Lo que más faltaba eran las muertes: en la base "
     f"final, el {n(falt['muertes'],1)} % de los sismos no las reporta. A la intensidad le falta el "
     f"{n(falt['intensidad'],1)} % y a la profundidad, el {n(falt['profundidad_km'],1)} %. También notamos que en los "
     "sismos de México el estado no tiene su propia columna: viene escrito dentro de la ubicación. Y hay "
     f"{n(menos10)} sismos con menos de 10 muertes reportadas, que entraron a la base por algún otro criterio de la NOAA."),
    ("Etapa 6. Preparación de datos",
     "Consiste en limpiar, integrar y transformar los datos hasta dejarlos listos para modelar. Normalmente es la etapa más "
     "larga.",
     "Usamos sin cambios el cuaderno de limpieza en Python (pandas) que se aprobó en el avance; sus pasos están en la "
     "Tabla 1. Las muertes faltantes no las rellenamos, porque un vacío significa «no se reportó», no «cero». "
     "Tampoco quitamos los valores extremos, que son sismos que sí pasaron. Lo único que excluimos fue un registro de "
     "Chiapas de 1982 con magnitud 3.5 y 1,879 muertes. Esas muertes no fueron por el sismo sino por la erupción del "
     "Chichón, que causó cerca de 2,000 muertes (Tilling, 2009). El diccionario de variables está en la Tabla A1 del "
     "Anexo."),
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
P("Se aplican las técnicas elegidas en el enfoque analítico para obtener modelos, descriptivos o predictivos, que "
  "contesten la pregunta.")
P("Nuestro «modelo» no fue uno solo, sino un grupo de pruebas no paramétricas. Las elegimos por la forma de las "
  "muertes: hay muchos sismos con pocas víctimas y unos cuantos con decenas de miles, una distribución que no se "
  "parece en nada a la normal. Para el objetivo 1 calculamos por nivel n, media, mediana, desviación estándar, "
  "cuartiles, mínimo y máximo, y elaboramos histogramas y un mapa de epicentros. Para los objetivos 2 y 3 nos quedamos "
  "solo con los sismos que reportan muertes y calculamos Spearman, que usa rangos y resiste mejor los "
  "valores extremos. Le agregamos un intervalo de confianza del 95 % por remuestreo (5,000 repeticiones). Para el "
  "objetivo 4 calculamos la mediana de muertes por nivel y por categoría de magnitud (menos de 6.0, de 6.0 a 6.9, "
  "de 7.0 a 7.9 y de 8.0 o más) y aplicamos Kruskal-Wallis. Si salía significativa, seguía Dunn con corrección de "
  "Bonferroni. El tamaño del efecto lo medimos con ε² = H/(n − 1).")
P("Los tres niveles fueron el resto del mundo, México completo (Oaxaca incluido) y Oaxaca. Cuando los comparamos entre "
  "sí usamos grupos excluyentes, es decir, México sin Oaxaca. Trabajamos en Python con pandas, SciPy, scikit-posthocs y "
  "Matplotlib, con α = 0.05.")

H2("Etapa 8. Evaluación")
P("Antes de usar los resultados se revisa si son de buena calidad y si de verdad contestan el problema.")
P("Hicimos tres revisiones. En la primera no nos quedamos solo con el valor p: también vimos el intervalo de "
  "confianza de cada correlación. La segunda fue un mínimo de casos. Una categoría entraba a Kruskal-Wallis solo con "
  "cinco o más sismos con muertes, y la prueba pedía por lo menos dos categorías; Oaxaca no cumplió esa condición. La tercera, un "
  "análisis de sensibilidad: repetimos la correlación dejando el registro del Chichón, usando solo sismos desde 1960 "
  "y quitando el de 1985. Aparte, comprobamos que las cifras básicas fueran las mismas del avance.")
H2("Etapa 9. Despliegue")
P("Los resultados se entregan a quienes los van a usar, en un formato que puedan aprovechar.")
P("Como es un trabajo académico, el despliegue queda como propuesta. Hay tres cosas listas para entregar. El cuaderno "
  "reproducible, que se puede volver a correr cuando la NOAA agregue eventos. Una ficha técnica de una página para las "
  "unidades de Protección Civil de Oaxaca, con la recomendación de no usar la magnitud como único criterio para "
  "priorizar. Y las figuras en formato editable. Nuestra propuesta es que el sistema estatal de protección civil "
  "cruce la magnitud con algún indicador de vulnerabilidad por municipio (el tipo de vivienda y la densidad de "
  "población, por ejemplo) al decidir dónde hacer simulacros y revisiones estructurales.")
H2("Etapa 10. Retroalimentación")
P("La experiencia de quienes usan la solución sirve para ajustarla en un nuevo ciclo.")
P("Lo que sigue sería revisar la ficha con Protección Civil después de usarla por primera vez y empezar un segundo "
  "ciclo con datos de exposición y vulnerabilidad del censo y con el catálogo completo del SSN. Ahí ya no solo "
  "describiríamos la asociación: podríamos intentar explicar las muertes.")

# =================================================================== RESULTADOS
H1("Resultados")
P(f"Al final quedaron {n(C['registros'])} sismos, {n(C['con_muertes'])} con muertes reportadas, igual que en el "
  f"avance. Del total, {n(C['por_nivel'][RM])} son del resto del mundo y {n(C['por_nivel'][MX])} de México, y de "
  f"esos, {n(C['por_nivel'][OA])} mencionan a Oaxaca en la ubicación. Presentamos los resultados por objetivo.")

H2("Objetivo 1. Características de los sismos por nivel geográfico")
P("La Tabla 2 resume las cuatro variables. Lo primero que se nota es que los sismos de México y Oaxaca son más "
  f"grandes: la mediana de magnitud es {D(MX,'Magnitud','mediana'):.1f} en México y "
  f"{D(OA,'Magnitud','mediana'):.1f} en Oaxaca, contra {D(RM,'Magnitud','mediana'):.1f} en el resto del mundo. El "
  f"{n(pct_m75_M,1)} % de los sismos mexicanos llega a magnitud 7.5 o más; en el resto, el {n(pct_m75_R,1)} %. Esto "
  "tiene que ver con cómo se arma la base. México entra sobre todo por sus grandes sismos de subducción, y de otros "
  "países entran muchos moderados por el daño que hicieron. Los sismos de México también son un poco más profundos "
  f"(mediana de {D(MX,'Profundidad (km)','mediana'):.1f} km en México y "
  f"{D(OA,'Profundidad (km)','mediana'):.0f} km en Oaxaca; en el resto del mundo, {D(RM,'Profundidad (km)','mediana'):.0f} km).")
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
      anchos=[2.0, 2.6, 1.2, 1.4, 1.8, 1.6, 1.1, 1.1, 1.0, 1.5])
P(f"Con las muertes la asimetría es enorme en los tres niveles. En el resto del mundo la mediana es de "
  f"{D(RM,'Muertes','mediana'):.0f}, pero unos cuantos desastres suben la media a {n(D(RM,'Muertes','media'))}; "
  f"el peor de todos dejó {n(D(RM,'Muertes','max'))} víctimas. En México la mediana es "
  f"{D(MX,'Muertes','mediana'):.1f} y la media, {n(D(MX,'Muertes','media'),1)}, inflada por el sismo de 1985. En "
  f"Oaxaca la mediana es {D(OA,'Muertes','mediana'):.0f}. Su máximo, {n(oax_max.muertes)} muertes, fue un sismo de "
  f"{int(oax_max.anio)} cerca de Huajuapan de León, de magnitud {oax_max.magnitud}. Tampoco es igual la parte de "
  f"sismos que reporta muertes: {n(pct[RM],1)} % en el resto del mundo, {n(pct[MX],1)} % en México y "
  f"{n(pct[OA],1)} % en Oaxaca. Como los grupos tienen tamaños muy distintos, en la Figura 2 pusimos las "
  "distribuciones en porcentaje dentro de cada nivel. Y en el mapa de la Figura 3 los epicentros del resto del mundo "
  "dibujan los bordes de las placas, mientras que los de México y Oaxaca siguen la costa del Pacífico.")
figura(2, "fig02_distribuciones.png", "Distribución de magnitud, profundidad y muertes por nivel geográfico",
       f"{FUENTE} Cada curva suma 100 % dentro de su nivel. Muertes en escala logarítmica; profundidad recortada a 300 km.")
figura(3, "fig03_mapa_epicentros.png", "Epicentros de los sismos significativos por nivel geográfico, 1900–2021",
       f"{FUENTE} México (otros estados) excluye los {n(C['por_nivel'][OA])} sismos de Oaxaca.")

H2("Objetivo 2. Asociación entre magnitud y muertes")
P(f"Este es el resultado más importante (Tabla 3 y Figura 4). En el resto del mundo la correlación sale positiva, "
  f"moderada y significativa (ρ = {r3(sR.rho)}; {fp(sR.p)}; n = {n(sR.n)}), con un intervalo de confianza angosto "
  f"({r3(sR.ic95_inf)} a {r3(sR.ic95_sup)}). En México es más fuerte (ρ = {r3(sM.rho)}; {fp(sM.p)}; "
  f"n = {int(sM.n)}), aunque con menos casos el intervalo se abre bastante ({r3(sM.ic95_inf)} a {r3(sM.ic95_sup)}). "
  f"En Oaxaca es débil y no significativa (ρ = {r3(sO.rho)}; {fp(sO.p)}; n = {int(sO.n)}), y el intervalo va de "
  f"{r3(sO.ic95_inf)} a {r3(sO.ic95_sup)}. Con solo {int(sO.n)} sismos con muertes, estos datos no permiten "
  "distinguir entre una asociación nula y una moderada.")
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
      anchos=[2.4, 3.1, 1.3, 1.4, 3.1, 1.7, 1.8])
figura(4, "fig04_dispersion_magnitud.png", "Magnitud y número de muertes por nivel geográfico",
       f"{FUENTE} Eje vertical en escala logarítmica. Solo sismos con muertes reportadas.")
P(f"Para ver que la relación no es automática basta mirar algunos casos de la base. En 1985, un sismo de magnitud "
  f"{c85.magnitud}, a {c85.profundidad_km:.0f} km de profundidad, dejó {n(c85.muertes)} muertes. En 2017, el de "
  f"Tehuantepec, de magnitud {c17a.magnitud} (el mayor de la serie mexicana, clasificado en Oaxaca), dejó "
  f"{int(c17a.muertes)}. El de Puebla-Morelos, de magnitud {c17b.magnitud}, dejó {int(c17b.muertes)} "
  f"(Tripodis, 2021). Ese año la base tiene también un sismo de magnitud {c17c.magnitud} en Oaxaca con "
  f"{int(c17c.muertes)} muertes, que coincide con la réplica de esa magnitud del 23 de septiembre cerca de Unión "
  "Hidalgo (SSN, 2017a). ¿Por qué tanta diferencia entre los dos grandes de 2017? Más que la magnitud, pesan la "
  "distancia a la zona metropolitana y el suelo blando de la capital, donde se concentraron los daños (Roeslin et al., "
  "2020).")
P("Esto coincide con la literatura. La magnitud explica una parte de la variación, pero deja mucho fuera. Un ρ "
  "de 0.378 en el resto del mundo marca una tendencia entre rangos, y aun así en la Figura 4 hay sismos de magnitud 6 "
  "con miles de muertes y otros de magnitud 8 con muy pocas. Eso es justo lo que se espera si la mortalidad depende "
  "de la población expuesta y de qué tan vulnerable es (Jaiswal y Wald, 2010; He et al., 2021). ¿Y por qué México "
  "sale más alto? Una posibilidad es que su serie es más pareja: casi todos sus sismos significativos son de "
  "subducción, en la misma costa, y afectan a ciudades parecidas.")

H2("Objetivo 3. Asociación entre profundidad y muertes")
P(f"Con la profundidad no encontramos asociación significativa en ningún nivel (Tabla 3 y Figura 5). En el resto del "
  f"mundo la correlación es casi cero (ρ = {r3(pR.rho)}; {fp(pR.p)}; n = {n(pR.n)}); en México, débil y positiva "
  f"(ρ = {r3(pM.rho)}; {fp(pM.p)}; n = {int(pM.n)}), y en Oaxaca, moderada pero no significativa "
  f"(ρ = {r3(pO.rho)}; {fp(pO.p)}; n = {int(pO.n)}). La mayoría de los sismos mortales está entre 10 y 60 km de "
  "profundidad, el rango normal de los sismos corticales y de subducción. Si la variable casi no cambia, difícilmente "
  "va a separar los saldos.")
figura(5, "fig05_dispersion_profundidad.png", "Profundidad focal y número de muertes por nivel geográfico",
       f"{FUENTE} Eje vertical logarítmico; eje horizontal lineal hasta 10 km y logarítmico después, para que se "
       "vean los sismos someros y los profundos.")
P("Este resultado hay que leerlo con cuidado. La profundidad sí influye en cuánto se siente un sismo en la superficie, pero ese "
  "efecto se mezcla con la distancia horizontal a la gente, y la base no trae ese dato. Además, sus profundidades no "
  "siempre coinciden con las de las agencias de cada país. Para el sismo del 19 de septiembre de 2017, por ejemplo, "
  f"la base registra {c17b.profundidad_km:.0f} km y el SSN reporta 57 km (SSN, 2017b). Con esa incertidumbre en la "
  "medición, cualquier correlación se debilita.")

H2("Objetivo 4. Muertes por categoría de magnitud y nivel")
P(f"En los tres niveles, la mediana de muertes crece con la categoría de magnitud (Tabla 4 y Figura 6). En el resto "
  f"del mundo va de {M(RM,'< 6.0').mediana:.0f} muertes en los sismos menores de 6.0 a {M(RM,'6.0 a 6.9').mediana:.0f}, "
  f"{M(RM,'7.0 a 7.9').mediana:.0f} y {M(RM,'≥ 8.0').mediana:.0f} en las categorías que siguen. México se parece "
  f"({M(MX,'6.0 a 6.9').mediana:g}, {M(MX,'7.0 a 7.9').mediana:g} y {M(MX,'≥ 8.0').mediana:g}), aunque no tiene "
  "ningún sismo menor de 6.0 con muertes reportadas. En Oaxaca solo hay sismos con muertes en tres categorías, y en "
  f"la de 8.0 o más hay uno nada más: el de 2017.")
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
P(f"Kruskal-Wallis encontró diferencias significativas entre categorías en el resto del mundo "
  f"(H = {kR.H:.2f}; gl = {int(kR.gl)}; {fp(kR.p)}; ε² = {kR.epsilon2:.3f}) y en México (H = {kM.H:.2f}; "
  f"gl = {int(kM.gl)}; {fp(kM.p)}; ε² = {kM.epsilon2:.3f}). Para México entraron las tres categorías que tienen al "
  "menos cinco casos (Tabla 5). A Oaxaca no se la aplicamos porque solo la de 7.0 a 7.9 llega a ese mínimo. Con Dunn "
  "y corrección de Bonferroni, en el resto del mundo todas las categorías son distintas entre sí, con una excepción: "
  f"la de 7.0 a 7.9 contra la de 8.0 o más (p = {DU(RM,'7.0 a 7.9 vs ≥ 8.0').p_bonferroni:.3f}). En México solo hay "
  f"diferencia entre los sismos de 6.0 a 6.9 y los de 8.0 o más (p = {DU(MX,'6.0 a 6.9 vs ≥ 8.0').p_bonferroni:.3f}).")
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
      anchos=[2.4, 3.4, 1.3, 2.1, 1.6, 1.3, 3.0])
P("Entre niveles el resultado cambia: no hay diferencias. Comparando grupos excluyentes (resto del mundo, México sin "
  f"Oaxaca y Oaxaca), las muertes no difieren de forma significativa (H = {kw_all.H:.2f}; {fp(kw_all.p)}). Tampoco "
  "cuando comparamos solo los sismos de 7.0 a 7.9, que es la categoría con casos suficientes en los tres grupos "
  f"(H = {kw_7.H:.2f}; {fp(kw_7.p)}; medianas de {kw_7['mediana_Resto del mundo']:g}, "
  f"{kw_7['mediana_México (otros estados)']:g} y {kw_7['mediana_Oaxaca']:g}). La Figura 7 lo resume. En los tres "
  "niveles las medianas suben con la magnitud, y en las categorías intermedias México y Oaxaca quedan por debajo del "
  "resto del mundo, pero esa diferencia no llega a ser significativa.")
figura(7, "fig07_medianas_categoria.png", "Mediana de muertes por categoría de magnitud y nivel geográfico",
       f"{FUENTE} Eje vertical logarítmico; dentro de cada barra se indica el número de sismos con muertes. Las barras "
       "con n pequeño (por ejemplo, Oaxaca en 8.0 o más, n = 1) no deben interpretarse como tendencia.")

H2("Evaluación de la robustez")
P("¿Cambian las conclusiones si movemos algunas decisiones? Poco. Si se incluyera el registro del Chichón, la "
  f"correlación de México bajaría de {r3(sM.rho)} a {r3(SE('Con el registro del Chichón', MX).rho)}. Lo excluimos "
  "porque no tiene sentido mezclar muertes de un volcán con muertes de sismos. Si usamos solo los sismos desde "
  f"1960, las correlaciones bajan un poco (ρ = {r3(SE('Desde 1960', RM).rho)} en el "
  f"resto del mundo y {r3(SE('Desde 1960', MX).rho)} en México, ambas con {fp(max(SE('Desde 1960', RM).p, SE('Desde 1960', MX).p)).replace('p = ', 'p ≤ ')}), "
  f"y Oaxaca sigue sin asociación significativa (ρ = {r3(SE('Desde 1960', OA).rho)}; {fp(SE('Desde 1960', OA).p)}). Sin el sismo de 1985, la "
  f"correlación de México casi no se mueve (ρ = {r3(SE('Sin México 1985', MX).rho)}).")
H2("Aportaciones y limitaciones")
P("Lo que aporta este trabajo es mostrar, con una base pública y pasos que cualquiera puede repetir, que «a mayor "
  "magnitud, más muertes» se cumple en promedio en el mundo y en el país, pero pierde fuerza en el estado, que es "
  "justo donde se planea la prevención. En Oaxaca, el estado con más sismos, esto sugiere no esperar a los grandes "
  "eventos para prevenir: ahí, sismos de magnitud intermedia han dejado saldos comparables o mayores.")
P("El estudio también tiene límites. La base solo trae sismos significativos, así que está cargada hacia los que tuvieron "
  "consecuencias y deja fuera los que no hicieron daño. El "
  f"{n(falt['muertes'],1)} % de los registros no reporta muertes, y esos huecos no se pueden tratar como ceros. "
  "Oaxaca tiene solo 14 sismos con muertes, muy pocos para que una prueba tenga potencia. No hay variables de "
  "exposición ni de vulnerabilidad (población cercana, tipo de vivienda, nivel de desarrollo), que según la "
  "literatura son determinantes (Kahn, 2005; Wyss et al., 2024). El registro de víctimas anterior a 1927 está "
  "incompleto (Wyss et al., 2023). Y para decidir si un sismo era de Oaxaca nos basamos en el texto de la ubicación, "
  "de modo que uno que afectó a varios estados cuenta como de Oaxaca si la menciona.")

# =================================================================== CONCLUSIONES
H1("Conclusiones")
P("¿Más magnitud significa más muertes? Sí, pero con matices. En el resto del mundo y en México la relación es "
  f"positiva y significativa, y en México es más fuerte (ρ = {r3(sM.rho)}) que en el resto del mundo "
  f"(ρ = {r3(sR.rho)}). En Oaxaca no se observa (ρ = {r3(sO.rho)}; {fp(sO.p)}), aunque con tan pocos casos no "
  "podemos decir que no exista. La profundidad no se asoció con las muertes en ningún nivel. Y las muertes sí cambian "
  "entre categorías de magnitud en el resto del mundo y en México, pero no entre niveles geográficos.")
P("Nuestra lectura es que la magnitud sirve como punto de partida para estimar qué tan grave puede ser un sismo, "
  "pero es un mal criterio si se usa sola para decidir dónde prevenir. Los dos sismos de septiembre de 2017 lo "
  "muestran: la ubicación, el suelo y las construcciones pueden pesar más que la energía que se liberó. Lo que "
  "recomendamos a los stakeholders es cruzar la magnitud con indicadores de exposición y vulnerabilidad cuando "
  "decidan prioridades, sobre todo en Oaxaca.")
P("Estos resultados tienen los límites que ya dijimos: una base cargada hacia los sismos significativos, faltantes, "
  "pocos casos en Oaxaca y ninguna variable de vulnerabilidad. Hacia adelante vemos tres caminos. Uno es sumar el "
  "censo de población y vivienda y datos de exposición por municipio, para pasar de describir las diferencias en "
  "mortalidad a explicarlas. Otro, trabajar con el catálogo completo del SSN, que incluye todos los sismos de Oaxaca "
  "y no solo los significativos. El tercero es repetir el análisis por periodos y ver si en México la mortalidad por "
  "sismo bajó después de las reformas de construcción que siguieron a 1985, como sugiere lo que ha pasado en otros "
  "países.")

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
  "de Claude Code. Claude escribió y ejecutó el código de Python del análisis (descriptivos, Spearman, "
  "Kruskal-Wallis, Dunn y sensibilidad) en el cuaderno Analisis_Final_Sismos.ipynb, que reutiliza la limpieza hecha "
  "por el equipo en el avance. También generó las figuras, buscó fuentes y redactó este documento, las diapositivas y una guía de "
  "exposición. Se usó en las etapas de enfoque analítico, comprensión de datos, preparación (solo al reutilizar el "
  "código ya aprobado), modelado, evaluación y despliegue, y en la revisión de literatura. La pregunta de "
  "investigación, los objetivos, la operacionalización, la base de datos y la limpieza vienen del protocolo y del "
  "avance del equipo, de noviembre de 2026; el equipo decidió también la extensión y la autoría.")
P("Lo generado se verificó así. El cuaderno se re-ejecutó completo sin errores, y una comprobación "
  "automática confirmó 3,482 registros y 1,348 con muertes, iguales al avance. Las 19 referencias se comprobaron una "
  "por una (DOI que resuelve, o página o PDF leídos, con autor, año y título cotejados); el registro está en "
  "fuentes_verificadas.md y se descartaron 5 fuentes que no pudieron comprobarse. Varios scripts cotejaron cada cifra "
  "del texto con las tablas del análisis y que citas y referencias cuadren una a una. Se midió el solapamiento de "
  "frases con documentos previos del equipo (1.09 %). Miguel Ángel Martínez Tlapa revisó los archivos finales "
  "y, a petición suya, Claude también revisó el estilo del texto y de las diapositivas, sin cambiar cifras ni citas.")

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
      "curación de los datos.", anchos=[3.8, 6.0, 3.6, 1.8], alinear=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT])

doc.save(SALIDA)
print("Escrito:", SALIDA)
