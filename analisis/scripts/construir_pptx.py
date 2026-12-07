# -*- coding: utf-8 -*-
"""Genera entregables/Diapositivas_Proyecto_Final_Sismos_Equipo5.pptx (16:9) con notas del orador.
Las cifras se leen de analisis/tablas (las mismas que usa el documento).
Ejecutar desde la carpeta del proyecto:  python analisis/scripts/construir_pptx.py
"""
import json, pathlib, re
import pandas as pd
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Emu, Pt, Cm

RAIZ = pathlib.Path(__file__).resolve().parents[2]
TAB = RAIZ / "analisis" / "tablas"
FIG = RAIZ / "entregables" / "figuras"
SALIDA = RAIZ / "entregables" / "Diapositivas_Proyecto_Final_Sismos_Equipo5.pptx"

C = json.loads((TAB / "cifras_clave.json").read_text(encoding="utf-8"))
sp = pd.read_csv(TAB / "t_spearman.csv"); kw = pd.read_csv(TAB / "t_kruskal_wallis.csv")
med = pd.read_csv(TAB / "t_medianas_categoria_nivel.csv"); desc = pd.read_csv(TAB / "t_descriptivos.csv")
casos = pd.read_csv(TAB / "t_casos_1985_2017.csv")
S = lambda nv, v: sp[(sp.nivel == nv) & (sp.variable == v)].iloc[0]
RM, MX, OA = "Resto del mundo", "México (total)", "Oaxaca"
sR, sM, sO = S(RM, "Magnitud"), S(MX, "Magnitud"), S(OA, "Magnitud")
pR, pM, pO = S(RM, "Profundidad"), S(MX, "Profundidad"), S(OA, "Profundidad")
kR = kw[kw.nivel == RM].iloc[0]; kM = kw[kw.nivel == MX].iloc[0]
c85 = casos[(casos.anio == 1985) & (casos.magnitud == 8.1)].iloc[0]
c17a = casos[(casos.anio == 2017) & (casos.magnitud == 8.2)].iloc[0]
c17b = casos[(casos.anio == 2017) & (casos.magnitud == 7.1)].iloc[0]
Dm = lambda nv: desc[(desc.nivel == nv) & (desc.variable == "Magnitud")].iloc[0].mediana
M = lambda nv, c: med[(med.nivel == nv) & (med.categoria == c)].iloc[0].mediana
fp = lambda p: "p < 0.001" if p < 0.001 else f"p = {p:.3f}"

TINTA = RGBColor(0x0B, 0x0B, 0x0B); TINTA2 = RGBColor(0x4A, 0x49, 0x46); FONDO = RGBColor(0xFF, 0xFF, 0xFF)
AZUL = RGBColor(0x1C, 0x5C, 0xAB); AZUL_CLARO = RGBColor(0xE8, 0xF0, 0xFB); NARANJA = RGBColor(0xB8, 0x4A, 0x1E)
VERDE = RGBColor(0x13, 0x7A, 0x55); GRIS = RGBColor(0xF2, 0xF1, 0xEE); LINEA = RGBColor(0xD9, 0xD7, 0xD1)
FUENTE = "Calibri"

prs = Presentation()
prs.slide_width, prs.slide_height = Cm(33.867), Cm(19.05)
W, H = prs.slide_width, prs.slide_height
BL = prs.slide_layouts[6]
TOTAL = 16


def caja(sl, x, y, w, h, texto="", size=20, color=TINTA, bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
         fill=None, line=None, italic=False, forma=MSO_SHAPE.RECTANGLE):
    shp = sl.shapes.add_shape(forma, x, y, w, h) if (fill or line) else sl.shapes.add_textbox(x, y, w, h)
    if fill or line:
        if fill:
            shp.fill.solid(); shp.fill.fore_color.rgb = fill
        else:
            shp.fill.background()
        if line:
            shp.line.color.rgb = line; shp.line.width = Pt(1)
        else:
            shp.line.fill.background()
        shp.shadow.inherit = False
    tf = shp.text_frame; tf.word_wrap = True; tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Cm(0.3); tf.margin_top = tf.margin_bottom = Cm(0.15)
    lineas = texto if isinstance(texto, list) else [texto]
    for i, ln in enumerate(lineas):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        partes = ln if isinstance(ln, list) else [(ln, {})]
        for t, fmt in partes:
            r = p.add_run(); r.text = t
            f = r.font; f.name = FUENTE; f.size = Pt(fmt.get("size", size)); f.bold = fmt.get("bold", bold)
            f.italic = fmt.get("italic", italic); f.color.rgb = fmt.get("color", color)
    return shp


def base(titulo, num, seccion=None):
    sl = prs.slides.add_slide(BL)
    sl.background.fill.solid(); sl.background.fill.fore_color.rgb = FONDO
    sl.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Cm(0.5), H).fill.solid()
    barra = sl.shapes[-1]; barra.fill.fore_color.rgb = AZUL; barra.line.fill.background()
    if seccion:
        caja(sl, Cm(1.6), Cm(0.9), Cm(20), Cm(0.9), seccion.upper(), size=14, color=AZUL, bold=True)
    caja(sl, Cm(1.6), Cm(1.7), Cm(30.5), Cm(2.2), titulo, size=36, bold=True)
    caja(sl, W - Cm(3), H - Cm(1.3), Cm(2.2), Cm(0.8), f"{num}", size=14, color=TINTA2, align=PP_ALIGN.RIGHT)
    return sl


def notas(sl, texto):
    sl.notes_slide.notes_text_frame.text = texto


def imagen(sl, archivo, x, y, w=None, h=None):
    return sl.shapes.add_picture(str(FIG / archivo), x, y, width=w, height=h)


def fuente(sl, texto):
    caja(sl, Cm(1.6), H - Cm(1.4), Cm(26), Cm(0.9), texto, size=13, color=TINTA2)


# 1. Carátula ----------------------------------------------------------------------------------
sl = prs.slides.add_slide(BL)
sl.background.fill.solid(); sl.background.fill.fore_color.rgb = AZUL
caja(sl, Cm(2), Cm(1.6), Cm(30), Cm(1), "UNIVERSIDAD VERACRUZANA · FACULTAD DE ESTADÍSTICA E INFORMÁTICA", size=16,
     color=FONDO, bold=True)
caja(sl, Cm(2), Cm(3.3), Cm(30), Cm(4.6), ["Magnitud y muertes por sismos significativos:",
                                            "mundo, México y Oaxaca, 1900–2021"], size=40, color=FONDO, bold=True)
caja(sl, Cm(2), Cm(8.9), Cm(30), Cm(5.2),
     ["Miguel Ángel Martínez Tlapa · Rodrigo Maldonado Vera · Bruno Martínez Amaro",
      "José Gabriel Córdoba Durán · Adriel Jesús Flores Martínez"], size=24, color=FONDO)
caja(sl, Cm(2), Cm(14.6), Cm(30), Cm(2.6),
     ["Introducción a la Ciencia de Datos · Equipo 5", "Docente: Cecilia Cruz López · Diciembre de 2026"],
     size=20, color=FONDO)
notas(sl, "Buenos días. Somos el Equipo 5 y este es nuestro proyecto final de Introducción a la Ciencia de Datos. "
          "La pregunta suena obvia: ¿un sismo más fuerte siempre deja más muertes? Para contestarla revisamos 122 años "
          "de sismos significativos, de 1900 a 2021, en tres escalas: el resto del mundo, México y Oaxaca, que es el "
          "estado que más tiembla. Primero va el problema, luego cómo usamos la metodología de IBM, después lo que "
          "encontramos y al final lo que recomendamos. Cada integrante presenta una parte.")

# 2. Contexto ------------------------------------------------------------------------------------
sl = base("Del mundo a Oaxaca", 2, "Introducción")
datos = [("≈ 90 %", "de los sismos: Cinturón de Fuego", AZUL),
         (f"{int(c85.muertes):,}", "muertes: México, 1985", NARANJA),
         ("1 de 4", "sismos mexicanos: Oaxaca", VERDE)]
for i, (num, txt, col) in enumerate(datos):
    x = Cm(1.6 + i * 10.4)
    caja(sl, x, Cm(5.2), Cm(9.6), Cm(8.6), "", fill=GRIS)
    caja(sl, x + Cm(0.5), Cm(6.0), Cm(8.6), Cm(3), num, size=60, bold=True, color=col)
    caja(sl, x + Cm(0.5), Cm(9.4), Cm(8.6), Cm(3.6), txt, size=26, color=TINTA)
fuente(sl, "Fuentes: USGS (s.f.); Tripodis (2021); N+ (2026).")
notas(sl, "Vamos de lo global a lo local. Según el Servicio Geológico de Estados Unidos, cerca del 90 por ciento de los "
          "sismos del mundo ocurre en el Cinturón de Fuego del Pacífico. México está dentro de esa franja, y el sismo "
          f"de 1985 dejó {int(c85.muertes):,} muertes según la base que usamos. Dentro del país, Oaxaca tiene cerca de "
          "uno de cada cuatro sismos, de acuerdo con los mapas del Servicio Sismológico Nacional que publicó N+. Por eso "
          "trabajamos con tres escalas: lo que pasa en el mundo no tiene por qué repetirse en Oaxaca.")

# 3. Problema y negocio ---------------------------------------------------------------------------
sl = base("Más magnitud no siempre es más muertes", 3, "Problema y negocio")
for i, (fecha, mag, muertes, col) in enumerate([("7-sep-2017", c17a.magnitud, int(c17a.muertes), AZUL),
                                                ("19-sep-2017", c17b.magnitud, int(c17b.muertes), NARANJA)]):
    x = Cm(1.6 + i * 10.2)
    caja(sl, x, Cm(4.8), Cm(9.4), Cm(6.8), "", fill=GRIS)
    caja(sl, x + Cm(0.4), Cm(5.2), Cm(8.6), Cm(1.2), fecha, size=22, color=TINTA2)
    caja(sl, x + Cm(0.4), Cm(6.5), Cm(8.6), Cm(2.2), f"M {mag}", size=60, bold=True, color=col)
    caja(sl, x + Cm(0.4), Cm(9.0), Cm(8.6), Cm(2), f"{muertes} muertes", size=34, bold=True)
caja(sl, Cm(22.4), Cm(4.8), Cm(10), Cm(6.8),
     [[("Decisión", {"bold": True, "color": AZUL})],
      [("¿Basta la magnitud para priorizar?", {"size": 28})]], size=24, fill=AZUL_CLARO)
fuente(sl, "Fuentes: Tripodis (2021); SSN (2017a, 2017b).")
notas(sl, "Aquí está el problema. En septiembre de 2017 hubo dos sismos con doce días de diferencia. El del 7, en el "
          f"golfo de Tehuantepec, fue de magnitud {c17a.magnitud} y dejó {int(c17a.muertes)} muertes. El del 19, de "
          f"magnitud {c17b.magnitud}, cerca de la Ciudad de México, dejó {int(c17b.muertes)}. El más chico causó casi "
          "cuatro veces más víctimas. Aun así, la magnitud es el primer dato que se anuncia y el que más pesa cuando "
          "pensamos en el peligro. Nuestro negocio es la gestión del riesgo sísmico, y la decisión que queremos apoyar "
          "es si la magnitud alcanza para decidir dónde prevenir o si hacen falta más indicadores.")

# 4. Stakeholders ----------------------------------------------------------------------------------
sl = base("¿A quién le sirve la respuesta?", 4, "Stakeholders")
sth = [("Protección Civil y gobiernos", "Repartir recursos"), ("Servicio Sismológico Nacional", "Magnitud bien interpretada"),
       ("Población de Oaxaca y México", "No confiarse"), ("Constructoras y aseguradoras", "Normas y primas")]
for i, (q, interes) in enumerate(sth):
    x = Cm(1.6 + (i % 2) * 15.6); y = Cm(4.8 + (i // 2) * 6.2)
    caja(sl, x, y, Cm(14.8), Cm(5.4), "", fill=GRIS)
    caja(sl, x + Cm(0.5), y + Cm(0.6), Cm(13.8), Cm(1.6), q, size=28, bold=True, color=AZUL)
    caja(sl, x + Cm(0.5), y + Cm(2.6), Cm(13.8), Cm(2.4), interes, size=26)
notas(sl, "La respuesta le sirve a cuatro grupos. Protección Civil y los gobiernos necesitan criterios para repartir "
          "un presupuesto de prevención que no alcanza para todo. Al Servicio Sismológico Nacional le conviene que la "
          "magnitud que publica se entienda bien, y no como una predicción de daños. La población de Oaxaca y de México "
          "no debería confiarse cuando se anuncia un sismo moderado. Y a las constructoras y aseguradoras les sirve "
          "saber qué explica las pérdidas, para ajustar normas de diseño, refuerzos y primas.")

# 5. Objetivos ----------------------------------------------------------------------------------------
sl = base("Objetivos", 5, "Objetivos")
caja(sl, Cm(1.6), Cm(4.4), Cm(30.5), Cm(2.6),
     [[("General: ", {"bold": True, "color": AZUL}), ("analizar la relación magnitud–muertes en mundo, México y Oaxaca (1900–2021).", {})]],
     size=26, fill=AZUL_CLARO)
objs = ["Describir los sismos", "Magnitud y muertes", "Profundidad y muertes", "Muertes por categoría"]
for i, t in enumerate(objs):
    x = Cm(1.6 + i * 7.75)
    caja(sl, x, Cm(8.2), Cm(7.2), Cm(5.6), "", fill=GRIS)
    caja(sl, x + Cm(0.4), Cm(8.6), Cm(6.4), Cm(2.2), str(i + 1), size=54, bold=True, color=AZUL)
    caja(sl, x + Cm(0.4), Cm(11.0), Cm(6.4), Cm(2.6), t, size=26, bold=True)
notas(sl, "El objetivo general es analizar la relación entre la magnitud de los sismos significativos y el número de "
          "muertes, comparando el resto del mundo, México y Oaxaca entre 1900 y 2021. Lo partimos en cuatro objetivos. "
          "Uno: describir magnitud, profundidad, intensidad y muertes en cada nivel. Dos: medir la asociación entre "
          "magnitud y muertes con la correlación de Spearman. Tres: ver si la profundidad tiene que ver con las "
          "muertes. Y cuatro: comparar las muertes entre categorías de magnitud con la prueba de Kruskal-Wallis.")

# 6. IBM ciclo -----------------------------------------------------------------------------------------
sl = base("Metodología fundamental de IBM", 6, "Metodología")
imagen(sl, "fig01_ciclo_ibm.png", Cm(1.6), Cm(3.8), h=Cm(14.0))
caja(sl, Cm(21.5), Cm(6.0), Cm(10.6), Cm(6),
     [[("10 etapas", {"bold": True, "color": AZUL, "size": 30})], [("Cíclica: volvimos atrás cuando un dato lo exigió", {})]],
     size=26)
fuente(sl, "Fuente: elaboración propia con información de Rollins (2015).")
notas(sl, "Usamos la metodología fundamental de ciencia de datos de IBM, que propuso John Rollins en 2015. Son diez "
          "etapas, desde entender el problema hasta usar y mejorar la solución. En azul están las de definir el "
          "problema; en verde, las de datos; en naranja, modelado y evaluación, y en morado, despliegue y "
          "retroalimentación. Funciona como un ciclo. Por ejemplo, al explorar los datos apareció un registro raro de "
          "Chiapas y tuvimos que regresar a la preparación para corregirlo. En las dos diapositivas que siguen "
          "contamos cómo aplicamos cada etapa.")

# 7. IBM etapas 1-5 -----------------------------------------------------------------------------------
def etapas(titulo, num, filas, nota_txt):
    sl = base(titulo, num, "Metodología aplicada")
    for i, (et, txt) in enumerate(filas):
        y = Cm(4.3 + i * 2.6)
        caja(sl, Cm(1.6), y, Cm(9.6), Cm(2.2), et, size=24, bold=True, color=FONDO, fill=AZUL, anchor=MSO_ANCHOR.MIDDLE)
        caja(sl, Cm(11.5), y, Cm(20.6), Cm(2.2), txt, size=24, fill=GRIS, anchor=MSO_ANCHOR.MIDDLE)
    notas(sl, nota_txt)


etapas("De la pregunta a los datos", 7,
       [("1. Negocio", "Priorizar la prevención"), ("2. Enfoque", "Asociación, no predicción"),
        ("3. Requisitos", "Magnitud, profundidad, muertes"), ("4. Recolección", "Kaggle ← NOAA"),
        ("5. Comprensión", "61 % sin muertes reportadas")],
       "En la comprensión del negocio definimos el problema y la decisión de prevención. Para el enfoque analítico "
       "elegimos correlación y comparación, no un modelo predictivo, porque la pregunta es de asociación y la base no "
       "trae datos de vulnerabilidad. Pedimos magnitud, profundidad, intensidad, muertes, año y ubicación. Los datos "
       "salieron del archivo de Tripodis en Kaggle, que viene de la base de sismos significativos de la NOAA. Al "
       "explorarlo vimos que el 61 por ciento de los registros no reporta muertes. Eso no quiere decir cero muertes, y lo tuvimos en cuenta en todo lo demás.")
etapas("Del análisis a la propuesta", 8,
       [("6. Preparación", "4,483 → 3,482 sismos"), ("7. Modelado", "Spearman, Kruskal-Wallis y Dunn"),
        ("8. Evaluación", "Significancia y sensibilidad"), ("9. Despliegue", "Ficha para Protección Civil"),
        ("10. Retroalimentación", "Ciclo con vulnerabilidad")],
       "En la preparación limpiamos la base; lo verán en la siguiente diapositiva. Para modelar usamos pruebas no "
       "paramétricas, porque en las muertes unos pocos casos enormes jalan todo: Spearman, Kruskal-Wallis y Dunn. En "
       "la evaluación revisamos la significancia, pedimos al menos cinco casos por categoría y probamos varios "
       "escenarios de sensibilidad. Como despliegue proponemos una ficha técnica para Protección Civil de Oaxaca y el "
       "cuaderno reproducible. Para la retroalimentación, un segundo ciclo con datos de vulnerabilidad del censo.")

# 9. Datos y limpieza ---------------------------------------------------------------------------------
sl = base("Datos y limpieza", 9, "Preparación de datos")
pasos = [("4,483", "originales"), ("3,483", "desde 1900"), (f"{C['registros']:,}", "sin el Chichón"),
         (f"{C['con_muertes']:,}", "con muertes")]
for i, (num, txt) in enumerate(pasos):
    x = Cm(1.6 + i * 7.8)
    col = AZUL if i < 3 else NARANJA
    caja(sl, x, Cm(4.8), Cm(7.0), Cm(4.6), "", fill=GRIS)
    caja(sl, x + Cm(0.3), Cm(5.1), Cm(6.4), Cm(2.2), num, size=50, bold=True, color=col, align=PP_ALIGN.CENTER)
    caja(sl, x + Cm(0.3), Cm(7.5), Cm(6.4), Cm(1.8), txt, size=22, align=PP_ALIGN.CENTER)
caja(sl, Cm(1.6), Cm(10.6), Cm(30.5), Cm(4.4),
     [[("Excluido: ", {"bold": True, "color": NARANJA}), ("Chiapas 1982 (volcán Chichón).", {})],
      [("Faltantes: ", {"bold": True, "color": AZUL}), ("vacío ≠ cero.", {})]], size=26)
fuente(sl, "Fuentes: Tripodis (2021); Tilling (2009).")
notas(sl, "Empezamos con 4,483 registros. Quitamos un duplicado y nos quedamos con los sismos desde 1900, cuando ya "
          "había sismógrafos: quedaron 3,483. Después sacamos un registro de Chiapas de 1982 con magnitud 3.5 y 1,879 "
          "muertes, porque según Tilling esas muertes fueron por la erupción del volcán Chichón, no por el sismo. La "
          f"base final tiene {C['registros']:,} sismos y {C['con_muertes']:,} reportan muertes: {C['por_nivel'][RM]:,} del "
          f"resto del mundo, {C['por_nivel'][MX]} de México y {C['por_nivel'][OA]} de Oaxaca. Las muertes vacías no "
          "las llenamos con cero, porque vacío quiere decir que no se reportó.")

# 10. Resultado 1 -------------------------------------------------------------------------------------
def resultado(num, titulo, archivo, frase, nota_txt, seccion):
    sl = base(titulo, num, seccion)
    ancho = Cm(26)
    pic = imagen(sl, archivo, 0, Cm(3.9), w=ancho)
    if pic.height > Cm(11.2):
        r = Cm(11.2) / pic.height; pic.height = Cm(11.2); pic.width = int(pic.width * r)
    pic.left = int((W - pic.width) / 2)
    caja(sl, Cm(1.6), Cm(15.3), Cm(30.5), Cm(1.9), [frase], size=24, fill=AZUL_CLARO, align=PP_ALIGN.CENTER,
         anchor=MSO_ANCHOR.MIDDLE)
    fuente(sl, "Fuente: elaboración propia con información de Tripodis (2021).")
    notas(sl, nota_txt)


resultado(10, "Objetivo 1: México y Oaxaca tienen sismos más grandes", "fig03_mapa_epicentros.png",
          [("Mediana de magnitud: ", {"bold": True, "color": AZUL}), (f"mundo {Dm(RM):.1f} · México {Dm(MX):.1f} · Oaxaca {Dm(OA):.1f}", {})],
          f"Primer objetivo. En el mapa están los {C['registros']:,} epicentros: los del resto del mundo marcan los "
          "bordes de las placas, y los de México y Oaxaca siguen la costa del Pacífico. La mediana de magnitud es "
          f"{Dm(RM):.1f} en el resto del mundo, {Dm(MX):.1f} en México y {Dm(OA):.1f} en Oaxaca; o sea, los sismos "
          "mexicanos que entran a la base son más grandes. Las muertes están muy desbalanceadas: la mayoría de los "
          "sismos deja pocas víctimas y unos cuantos dejan miles. Por eso trabajamos con medianas y pruebas de rangos.",
          "Resultados")
resultado(11, "Objetivo 2: en Oaxaca no se detecta la relación", "fig04_dispersion_magnitud.png",
          [(f"Mundo ρ = {sR.rho:.3f} · México ρ = {sM.rho:.3f} · ", {"bold": True}),
           (f"Oaxaca ρ = {sO.rho:.3f} ({fp(sO.p)}; n = {int(sO.n)})", {"bold": True, "color": NARANJA})],
          f"Este es el resultado principal. La correlación de Spearman entre magnitud y muertes es positiva y "
          f"significativa en el resto del mundo, {sR.rho:.3f}, y en México, {sM.rho:.3f}; en ambos casos el valor p es "
          f"menor que 0.001. En Oaxaca baja a {sO.rho:.3f}, con p igual a {sO.p:.2f}, y no es significativa. Cuidado: "
          f"Oaxaca solo tiene {int(sO.n)} sismos con muertes, así que no podemos decir que la relación sea cero, solo "
          "que con estos datos no se ve. Su sismo más mortal fue uno de magnitud 6.4 en 1980, no el de 8.2 de 2017.",
          "Resultados")
resultado(12, "Objetivo 3: la profundidad no se asocia", "fig05_dispersion_profundidad.png",
          [("Ninguna significativa: ", {"bold": True, "color": AZUL}),
           (f"mundo ρ = {pR.rho:.3f} · México ρ = {pM.rho:.3f} · Oaxaca ρ = {pO.rho:.3f}", {})],
          f"Tercer objetivo, la profundidad. No encontramos asociación significativa con las muertes en ningún nivel: "
          f"{pR.rho:.3f} en el resto del mundo, {pM.rho:.3f} en México y {pO.rho:.3f} en Oaxaca, todas con p mayor que "
          "0.05. La mayoría de los sismos mortales ocurre entre 10 y 60 kilómetros, así que la variable casi no cambia. "
          "Además, la base no trae la distancia a las ciudades, que es con lo que se combina la profundidad, y sus "
          "profundidades pueden no coincidir con las del Servicio Sismológico Nacional.", "Resultados")
resultado(13, "Objetivo 4: las muertes suben por categoría", "fig07_medianas_categoria.png",
          [("Kruskal-Wallis: ", {"bold": True, "color": AZUL}),
           (f"mundo {fp(kR.p)} · México {fp(kM.p)} · Oaxaca sin n suficiente", {})],
          f"Cuarto objetivo: muertes por categoría de magnitud. Las medianas suben en los tres niveles. En el resto del "
          f"mundo van de {M(RM, '< 6.0'):g} muertes en los sismos menores de 6 a {M(RM, '≥ 8.0'):g} en los de 8 o más. "
          f"Kruskal-Wallis sale significativa en el resto del mundo, con p menor que 0.001, y en México, con p igual a {kM.p:.3f}. Con Dunn "
          "vimos que en México solo hay diferencia entre los sismos de 6 a 6.9 y los de 8 o más. En Oaxaca no hicimos "
          "la prueba porque solo una categoría tiene cinco casos o más. Entre niveles no hubo diferencias "
          "significativas.", "Resultados")

# 14. Conclusiones -------------------------------------------------------------------------------------
sl = base("Conclusiones", 14, "Conclusiones")
concl = [("Sí hay relación", "en el mundo y en México"), ("No se observa", "en Oaxaca (n = 14)"),
         ("La magnitud orienta,", "pero no basta para priorizar")]
for i, (a, b) in enumerate(concl):
    x = Cm(1.6 + i * 10.4)
    caja(sl, x, Cm(5.0), Cm(9.6), Cm(8.0), "", fill=GRIS)
    caja(sl, x + Cm(0.5), Cm(5.8), Cm(8.6), Cm(2.6), a, size=34, bold=True, color=[AZUL, NARANJA, VERDE][i])
    caja(sl, x + Cm(0.5), Cm(9.4), Cm(8.6), Cm(3.2), b, size=28)
notas(sl, "Para cerrar, la respuesta a la pregunta general es sí, pero con matices. Hay una relación positiva y "
          "significativa entre magnitud y muertes en el resto del mundo y en México, y es más fuerte en México. En "
          "Oaxaca no la vemos, aunque con 14 casos no podemos afirmar que no exista. La profundidad no se asoció con "
          "las muertes. Lo que les decimos a los stakeholders es que la magnitud sirve para empezar, pero no basta para "
          "decidir dónde prevenir: hay que sumarle la ubicación, el suelo y la calidad de las construcciones.")

# 15. Limitaciones ---------------------------------------------------------------------------------------
sl = base("Limitaciones y siguiente paso", 15, "Conclusiones")
caja(sl, Cm(1.6), Cm(4.6), Cm(14.8), Cm(10.5),
     [[("Limitaciones", {"bold": True, "color": NARANJA, "size": 32})], [("Solo sismos significativos", {})],
      [("61 % sin muertes reportadas", {})], [("Oaxaca: 14 casos", {})], [("Sin datos de vulnerabilidad", {})]],
     size=28, fill=GRIS)
caja(sl, Cm(17.3), Cm(4.6), Cm(14.8), Cm(10.5),
     [[("Siguiente paso", {"bold": True, "color": VERDE, "size": 32})], [("Ficha para Protección Civil", {})],
      [("Agregar censo y exposición", {})], [("Catálogo completo del SSN", {})]],
     size=28, fill=GRIS)
notas(sl, "El estudio tiene limitaciones. La base solo incluye sismos significativos, así que deja fuera los que no "
          "hicieron daño. El 61 por ciento de los registros no reporta muertes. Oaxaca tiene solo 14 casos con "
          "muertes, y con eso las pruebas pierden fuerza. Tampoco tenemos variables de vulnerabilidad, como tipo de "
          "vivienda o población cercana. Lo que sigue sería entregar una ficha a Protección Civil, agregar datos del "
          "censo y de exposición por municipio, y usar el catálogo completo del Servicio Sismológico Nacional.")

# 16. Referencias ---------------------------------------------------------------------------------------
sl = base("Referencias", 16)
REFS = [
    "Dunn, O. J. (1964). Multiple comparisons using rank sums. *Technometrics, 6*(3), 241–252. https://doi.org/10.1080/00401706.1964.10490181",
    "Kruskal, W. H., & Wallis, W. A. (1952). Use of ranks in one-criterion variance analysis. *Journal of the American Statistical Association, 47*(260), 583–621. https://doi.org/10.1080/01621459.1952.10483441",
    "N+. (2026, 13 de julio). *Temblor en Chiapas: ¿Cuál es el estado de México en dónde más tiembla?* https://www.nmas.com.mx/sociedad/temblor-chiapas-hoy-cual-es-el-estado-en-mexico-donde-hay-mas-sismos/",
    "National Geophysical Data Center / World Data Service. (s.f.). *NCEI/WDS Global Significant Earthquake Database* [Conjunto de datos]. NOAA NCEI. https://doi.org/10.7289/V5TD9V7K",
    "Rollins, J. B. (2015). *Metodología fundamental para la ciencia de datos* [Documento técnico]. IBM Analytics. https://www.ibm.com/downloads/cas/WKK9DX51",
    "Servicio Sismológico Nacional. (2017a). *Reporte especial: Sismo de Tehuantepec (2017-09-07 23:49 Mw 8.2)*. UNAM.",
    "Servicio Sismológico Nacional. (2017b). *Reporte especial: Sismo del día 19 de septiembre de 2017, Puebla-Morelos (M 7.1)*. UNAM.",
    "Tilling, R. I. (2009). El Chichón's \"surprise\" eruption in 1982: Lessons for reducing volcano risk. *Geofísica Internacional, 48*(1), 3–19. https://doi.org/10.22201/igeof.00167169p.2009.48.1.96",
    "Tripodis, C. (2021). *Earthquakes* [Conjunto de datos]. Kaggle. https://www.kaggle.com/datasets/christostripodis/earthquakes",
    "United States Geological Survey. (s.f.). *Ring of fire* [Imagen]. https://www.usgs.gov/media/images/ringoffiregif",
]
tb = sl.shapes.add_textbox(Cm(1.6), Cm(3.9), Cm(30.5), Cm(13.6)); tf = tb.text_frame; tf.word_wrap = True
for i, ref in enumerate(REFS):
    p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
    p.space_after = Pt(3)
    for k, trozo in enumerate(re.split(r"\*", ref)):
        if not trozo:
            continue
        r = p.add_run(); r.text = trozo; r.font.size = Pt(13); r.font.name = FUENTE; r.font.color.rgb = TINTA
        r.font.italic = (k % 2 == 1)
notas(sl, "Estas son las referencias que usamos en la presentación, en formato APA 7. En el documento escrito está la "
          "lista completa, con los estudios de la revisión de literatura. Cada fuente se verificó abriendo su DOI o su "
          "página. Es todo de nuestra parte, gracias por su atención. Si tienen preguntas, cualquiera de nosotros puede "
          "contestar sobre su parte o sobre el análisis en general.")

prs.save(SALIDA)
print("Escrito:", SALIDA, "diapositivas:", len(prs.slides))
