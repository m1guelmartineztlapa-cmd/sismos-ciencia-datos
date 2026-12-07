# -*- coding: utf-8 -*-
"""Exporta cada diapositiva a PNG con PowerPoint (COM) para revisión visual. Uso: python analisis/scripts/render_pptx.py <carpeta_salida>"""
import pathlib, sys
import win32com.client as win32
RAIZ = pathlib.Path(__file__).resolve().parents[2]
PPTX = RAIZ / "entregables" / "Diapositivas_Proyecto_Final_Sismos_Equipo5.pptx"
out = pathlib.Path(sys.argv[1]); out.mkdir(parents=True, exist_ok=True)
app = win32.DispatchEx("PowerPoint.Application")
try:
    pres = app.Presentations.Open(str(PPTX), True, False, False)   # solo lectura, sin ventana
    for i, s in enumerate(pres.Slides, 1):
        s.Export(str(out / f"d{i:02d}.png"), "PNG", 1280, 720)
    pres.Close()
    print("Exportadas", i)
finally:
    app.Quit()
