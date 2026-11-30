"""Open a workbook in real Excel, recalculate, report formula errors, and dump key cells.

python excel_check.py <file.xlsx> [Sheet!A1 ...]
"""
import sys, pathlib
import win32com.client as win32

path = str(pathlib.Path(sys.argv[1]).resolve())
cells = sys.argv[2:]
xl = win32.DispatchEx("Excel.Application")
xl.Visible = False
xl.DisplayAlerts = False
try:
    wb = xl.Workbooks.Open(path, ReadOnly=True)
    xl.CalculateFull()
    errors = 0
    for ws in wb.Worksheets:
        used = ws.UsedRange
        vals = used.Value
        if not isinstance(vals, tuple):
            vals = ((vals,),)
        for r, row in enumerate(vals):
            for c, v in enumerate(row):
                if isinstance(v, int) and v < -2146820000:  # COM error codes (#VALUE!, #REF!, ...)
                    errors += 1
                    if errors <= 15:
                        print("ERROR", ws.Name, used.Cells(r + 1, c + 1).Address, used.Cells(r + 1, c + 1).Text)
    print("formula errors:", errors)
    for ref in cells:
        sh, a = ref.rsplit("!", 1)
        print(f"{ref} = {wb.Worksheets(sh.strip(chr(39))).Range(a).Text}")
    wb.Close(False)
finally:
    xl.Quit()
