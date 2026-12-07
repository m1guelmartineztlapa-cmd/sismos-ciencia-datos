# -*- coding: utf-8 -*-
"""Porcentaje de 8-gramas del docx final que también aparecen en el protocolo o en el avance.
Se normaliza: minúsculas, sin acentos ni signos. Se excluyen las referencias (citas bibliográficas
idénticas son esperables y no cuentan como similitud de redacción en la revisión del equipo).
Ejecutar:  python analisis/scripts/similitud_8gramas.py
"""
import pathlib, re, sys, unicodedata
from docx import Document

sys.stdout.reconfigure(encoding="utf-8")
RAIZ = pathlib.Path(__file__).resolve().parents[2]


def texto_docx(ruta, cortar_en_referencias=False):
    d = Document(ruta)
    partes = []
    for p in d.paragraphs:
        if cortar_en_referencias and p.text.strip() in ("REFERENCIAS", "7. Referencias", "Referencias"):
            break
        partes.append(p.text)
    for t in d.tables:
        for row in t.rows:
            partes.append(" ".join(c.text for c in row.cells))
    return "\n".join(partes)


def tokens(t):
    t = unicodedata.normalize("NFD", t.lower()).encode("ascii", "ignore").decode()
    return re.findall(r"[a-z0-9]+", t)


def ngramas(tok, n=8):
    return [tuple(tok[i:i + n]) for i in range(len(tok) - n + 1)]


final = ngramas(tokens(texto_docx(RAIZ / "entregables" / "Proyecto_Final_Sismos_Equipo5.docx", True)))
fuentes = {}
for nombre in ["Protocolo_Sismos_Equipo.docx", "Avance_Proyecto_Sismos.docx"]:
    fuentes[nombre] = set(ngramas(tokens(texto_docx(RAIZ / "insumos" / nombre))))
todas = set().union(*fuentes.values())
comunes = [g for g in final if g in todas]
print(f"8-gramas del documento final (sin referencias): {len(final)}")
for nombre, s in fuentes.items():
    c = sum(1 for g in final if g in s)
    print(f"  coinciden con {nombre}: {c} ({c / len(final) * 100:.2f} %)")
print(f"Total coincidentes (con cualquiera): {len(comunes)} ({len(comunes) / len(final) * 100:.2f} %)")
vistos = []
for g in comunes:
    frase = " ".join(g)
    if not any(frase[:30] in v for v in vistos):
        vistos.append(frase)
print("\nFrases coincidentes (muestra):")
for v in vistos[:40]:
    print("  -", v)
