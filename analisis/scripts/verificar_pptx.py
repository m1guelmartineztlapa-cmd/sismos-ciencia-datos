# -*- coding: utf-8 -*-
"""Verifica las diapositivas: número, 7 elementos de Eminus, palabras visibles, notas del orador,
figuras dentro de la diapositiva y cifras idénticas al documento.
Ejecutar:  python analisis/scripts/verificar_pptx.py
"""
import pathlib, re, sys
from pptx import Presentation
from docx import Document

sys.stdout.reconfigure(encoding="utf-8")
RAIZ = pathlib.Path(__file__).resolve().parents[2]
prs = Presentation(RAIZ / "entregables" / "Diapositivas_Proyecto_Final_Sismos_Equipo5.pptx")
_d = Document(RAIZ / "entregables" / "Proyecto_Final_Sismos_Equipo5.docx")
doc = "\n".join(p.text for p in _d.paragraphs) + "\n" + "\n".join(c.text for t in _d.tables for r in t.rows for c in r.cells)
W, H = prs.slide_width, prs.slide_height
res = []
ok = lambda n, c, d="": res.append((n, bool(c), d))

n = len(prs.slides)
ok("De 13 a 16 diapositivas", 13 <= n <= 16, f"{n}")
ok("Formato 16:9", abs(W / H - 16 / 9) < 0.01)
textos, notas_pal = [], []
for i, s in enumerate(prs.slides, 1):
    t = " ".join(sh.text_frame.text for sh in s.shapes if sh.has_text_frame).replace("\n", " ")
    t_sin_num = re.sub(r"\s\d{1,2}$", "", t.strip())
    textos.append(t)
    palabras = len(re.findall(r"[A-Za-zÁÉÍÓÚáéíóúñÑüρ0-9][\w.,%–\-/≈≥≠·]*", t_sin_num))
    nota = s.notes_slide.notes_text_frame.text if s.has_notes_slide else ""
    npal = len(nota.split())
    notas_pal.append(npal)
    fuera = [sh.name for sh in s.shapes if sh.left < 0 or sh.top < 0 or sh.left + sh.width > W + 10 or sh.top + sh.height > H + 10]
    es_ref = "Referencias" in t[:40]
    print(f"Diap {i:2d}: {palabras:3d} palabras visibles | notas {npal:3d} palabras | fuera de lienzo: {fuera or 'no'}")
    if not es_ref:
        ok(f"Diap {i}: unas 30 palabras visibles (≤36 contando etiqueta, título, números y fuente)", palabras <= 36 or i == 1,
           str(palabras) + (" (carátula: título, institución y 5 nombres completos son obligatorios)" if i == 1 else ""))
    ok(f"Diap {i}: notas del orador de 60 a 120 palabras", 60 <= npal <= 120, str(npal))
    ok(f"Diap {i}: ningún objeto fuera del lienzo", not fuera)
todo = "\n".join(textos)
ok("Carátula con título y los 5 nombres completos", all(x in textos[0] for x in ["Magnitud y muertes", "Miguel Ángel Martínez Tlapa",
   "Rodrigo Maldonado Vera", "Bruno Martínez Amaro", "José Gabriel Córdoba Durán", "Adriel Jesús Flores Martínez"]))
ok("Introducción con negocio y stakeholders", "Introducción" in todo.title() or "INTRODUCCIÓN" in todo and "Stakeholders".upper() in todo.upper()
   and "Decisión" in todo)
ok("Objetivos", "Objetivos" in todo and "General:" in todo)
ok("Metodología IBM con sus etapas", "Metodología fundamental de IBM" in todo and all(f"{k}." in todo for k in range(1, 11)))
ok("Resultados", sum("Objetivo" in t[:80] for t in textos) >= 4)
ok("Conclusiones", "Conclusiones" in todo)
ok("Referencias APA", "Referencias" in todo and "https://doi.org/" in todo)
cifras = set(re.findall(r"\d[\d,]*\.\d+|\d{1,3}(?:,\d{3})+", todo))
no_en_doc = sorted(c for c in cifras if c not in doc and c not in ("2017a", ))
# las cifras de las referencias (volúmenes, DOIs) se excluyen
no_en_doc = [c for c in no_en_doc if not re.search(rf"(doi|\(\d|\d\)|–){re.escape(c)}|{re.escape(c)}(–|\))", todo)]
ok("Cada cifra decimal o con miles de las diapositivas aparece igual en el docx", not no_en_doc, f"no encontradas: {no_en_doc}")
for nombre, c, d in res:
    if not c or not nombre.startswith("Diap"):
        print(("✅" if c else "❌"), nombre, ("— " + d if d else ""))
print(f"\nResumen: {sum(c for _, c, _ in res)}/{len(res)} criterios; notas: {min(notas_pal)}–{max(notas_pal)} palabras; total notas {sum(notas_pal)}")
