"""Take real screenshots of worksheet ranges using Excel (CopyPicture -> chart -> PNG).

python excel_snap.py <file.xlsx> <out_dir> "Sheet!A1:M40=name" ...
"""
import sys, pathlib, time
import win32com.client as win32

path = str(pathlib.Path(sys.argv[1]).resolve())
out = pathlib.Path(sys.argv[2]).resolve()
out.mkdir(parents=True, exist_ok=True)
xl = win32.DispatchEx("Excel.Application")
xl.Visible = False
xl.DisplayAlerts = False
try:
    wb = xl.Workbooks.Open(path, ReadOnly=True)
    xl.CalculateFull()
    for spec in sys.argv[3:]:
        ref, name = spec.split("=")
        sh, a = ref.rsplit("!", 1)
        ws = wb.Worksheets(sh)
        ws.Activate()
        rng = ws.Range(a)
        for attempt in range(5):
            try:
                rng.CopyPicture(Appearance=1, Format=2)  # screen, bitmap
                break
            except Exception:
                time.sleep(0.5)
        scale = 2
        co = ws.ChartObjects().Add(0, 0, rng.Width * scale, rng.Height * scale)
        co.Activate()
        time.sleep(0.3)
        co.Chart.Paste()
        pic = co.Chart.Shapes(co.Chart.Shapes.Count)
        pic.Left, pic.Top = 0, 0
        pic.Width, pic.Height = rng.Width * scale, rng.Height * scale
        target = out / f"{name}.png"
        co.Chart.Export(str(target), "PNG")
        co.Delete()
        print("saved", target.name)
    wb.Close(False)
finally:
    xl.Quit()
