# -*- coding: utf-8 -*-
"""Con Word (COM): convierte cada marca [[NOTA]] de los autores en una nota al pie real,
guarda el .docx, exporta el PDF y reporta el número de páginas.
Ejecutar desde la carpeta del proyecto:  python analisis/scripts/docx_postproceso.py
"""
import pathlib, sys
import win32com.client as win32

RAIZ = pathlib.Path(__file__).resolve().parents[2]
DOCX = RAIZ / "entregables" / "Proyecto_Final_Sismos_Equipo5.docx"
PDF = RAIZ / "entregables" / "Proyecto_Final_Sismos_Equipo5.pdf"
TEXTO = "Facultad de Estadística e Informática. Universidad Veracruzana. Región Xalapa"

word = win32.DispatchEx("Word.Application")
word.Visible = False
word.DisplayAlerts = 0
try:
    d = word.Documents.Open(str(DOCX))
    hechas = 0
    while True:
        rng = d.Content
        f = rng.Find
        f.ClearFormatting()
        if not f.Execute("[[NOTA]]"):
            break
        rng.Text = ""
        fn = d.Footnotes.Add(rng)
        fn.Range.Text = TEXTO
        fn.Range.Font.Name = "Times New Roman"
        fn.Range.Font.Size = 10
        fn.Range.ParagraphFormat.LineSpacingRule = 0      # sencillo
        fn.Range.ParagraphFormat.Alignment = 0            # izquierda
        hechas += 1
    d.Repaginate()
    paginas = d.ComputeStatistics(2)                     # wdStatisticPages
    d.Save()
    d.ExportAsFixedFormat(str(PDF), 17)                  # wdExportFormatPDF
    d.Close(False)
    print(f"Notas al pie: {hechas}; páginas (Word): {paginas}")
finally:
    word.Quit()
