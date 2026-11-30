"""Export one sheet to PDF using real Excel (same as File → Export → PDF), optionally setting cells first.

python excel_pdf.py <file.xlsx> <Sheet> <out.pdf> [A1=value ...]
"""
import sys, pathlib
import win32com.client as win32

path = str(pathlib.Path(sys.argv[1]).resolve())
sheet, out = sys.argv[2], str(pathlib.Path(sys.argv[3]).resolve())
xl = win32.DispatchEx("Excel.Application"); xl.Visible = False; xl.DisplayAlerts = False
try:
    wb = xl.Workbooks.Open(path, ReadOnly=True)
    ws = wb.Worksheets(sheet)
    for kv in sys.argv[4:]:
        k, v = kv.split("=", 1)
        ws.Range(k).Value = v
    xl.CalculateFull()
    ws.ExportAsFixedFormat(0, out)  # 0 = PDF, uses the sheet's print area / page setup
    print("pages:", ws.PageSetup.Pages.Count, "->", pathlib.Path(out).name)
    wb.Close(False)
finally:
    xl.Quit()
