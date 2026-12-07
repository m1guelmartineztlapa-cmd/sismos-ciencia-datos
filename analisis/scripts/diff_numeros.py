# -*- coding: utf-8 -*-
"""Compara números, porcentajes y citas (Autor, año) entre la versión respaldada y la nueva.
Excluye del texto nuevo el apartado REPORTE DE USO DE IA. Compara además tablas y referencias.
Ejecutar:  python analisis/scripts/diff_numeros.py
"""
import pathlib, re, sys
from collections import Counter
from docx import Document

sys.stdout.reconfigure(encoding="utf-8")
RAIZ = pathlib.Path(__file__).resolve().parents[2]
ANT = pathlib.Path(sys.argv[1]) if len(sys.argv) > 1 else RAIZ / "respaldo" / "2026-12-01" / "Proyecto_Final_Sismos_Equipo5.docx"
NUE = RAIZ / "entregables" / "Proyecto_Final_Sismos_Equipo5.docx"


def partes(ruta):
    d = Document(ruta)
    pars = [p.text for p in d.paragraphs]
    if "REPORTE DE USO DE IA" in pars:
        i, j = pars.index("REPORTE DE USO DE IA"), pars.index("ANEXO")
        pars = pars[:i] + pars[j:]
    i_ref, i_anx = pars.index("REFERENCIAS"), pars.index("ANEXO")
    refs = [p for p in pars[i_ref + 1:i_anx] if p.strip()]
    celdas = [c.text for t in d.tables for r in t.rows for c in r.cells]
    return "\n".join(pars), refs, celdas


NUM = re.compile(r"\d[\d,]*(?:\.\d+)?\s?%?")
CIT1 = re.compile(r"\([^()]*?(?:\d{4}[a-z]?|s\.f\.)\)")
CIT2 = re.compile(r"[A-ZÁÉÍÓÚ][\wáéíóúñ\-]+(?: et al\.| y [A-ZÁÉÍÓÚ][\wáéíóúñ\-]+)? \(\d{4}[a-z]?\)")
(ta, ra, ca), (tn, rn, cn) = partes(ANT), partes(NUE)
fallos = 0
for nombre, rx in [("números y porcentajes", NUM), ("citas entre paréntesis", CIT1), ("citas narrativas", CIT2)]:
    a = Counter(m.group(0).strip().rstrip(",") for m in rx.finditer(ta))
    b = Counter(m.group(0).strip().rstrip(",") for m in rx.finditer(tn))
    solo_a, solo_b = a - b, b - a
    igual = not solo_a and not solo_b
    fallos += not igual
    print(("✅" if igual else "❌"), f"{nombre}: {sum(a.values())} antes / {sum(b.values())} después",
          "" if igual else f"\n   solo antes: {dict(solo_a)}\n   solo después: {dict(solo_b)}")
print(("✅" if ra == rn else "❌"), f"referencias idénticas y en el mismo orden ({len(rn)})"); fallos += ra != rn
print(("✅" if ca == cn else "❌"), f"celdas de tablas idénticas ({len(cn)})"); fallos += ca != cn
print("\nResultado:", "IDÉNTICO" if not fallos else f"{fallos} diferencias")
