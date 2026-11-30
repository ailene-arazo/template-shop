"""Check that the Dashboard and Report filters work, using real Excel.

Changes the Period / Client filters in the SAMPLE file and compares the results
with sums computed directly in Python from the Income Log.
python ideas/template-shop/products/bir-tax-tracker/test_filters.py
"""
import pathlib, sys
import win32com.client as win32

f = pathlib.Path(__file__).resolve().parent / "dist" / "Ubewise_Freelancer_Tax_Tracker_PH_SAMPLE.xlsx"
xl = win32.DispatchEx("Excel.Application"); xl.Visible = False; xl.DisplayAlerts = False
fails = 0
try:
    wb = xl.Workbooks.Open(str(f), ReadOnly=True)
    log = wb.Worksheets("Income Log")
    rows = []
    for r in range(5, 505):
        d = log.Range(f"A{r}").Value
        if d is None:
            continue
        rows.append(dict(m=int(log.Range(f"L{r}").Value), client=log.Range(f"B{r}").Value,
                         php=log.Range(f"H{r}").Value or 0, wh=log.Range(f"I{r}").Value or 0,
                         cat=log.Range(f"D{r}").Value))

    def expect(lo, hi, client=None):
        sel = [x for x in rows if lo <= x["m"] <= hi and (client is None or x["client"] == client)]
        return round(sum(x["php"] for x in sel), 2), round(sum(x["wh"] for x in sel), 2), len(sel)

    cases = [("Full year", "All clients", 1, 12, None), ("Q2 (Apr–Jun)", "All clients", 4, 6, None),
             ("Q3 (Jul–Sep)", "Kusina Co.", 7, 9, "Kusina Co."), ("Mar", "All clients", 3, 3, None),
             ("Full year", "Brightpath Media (US)", 1, 12, "Brightpath Media (US)")]
    for sheet, pc, cc, inc_cell, wh_cell, cnt_cell in [("Dashboard", "C4", "G4", "B8", "E8", "B9"),
                                                      ("Report", "C5", "G5", "B9", "D9", "B10")]:
        ws = wb.Worksheets(sheet)
        for period, client, lo, hi, cl in cases:
            ws.Range(pc).Value = period
            ws.Range(cc).Value = client
            xl.Calculate()
            inc, wh, n = expect(lo, hi, cl)
            got_inc = round(ws.Range(inc_cell).Value, 2)
            got_wh = round(ws.Range(wh_cell).Value, 2)
            cnt = ws.Range(cnt_cell).Text
            mt = round(ws.Range("C29" if sheet == "Dashboard" else "C34").Value, 2)   # month-table total
            ok = got_inc == inc and got_wh == wh and cnt.startswith(str(n)) and mt == inc
            fails += not ok
            print(f"{'OK  ' if ok else 'FAIL'} {sheet:9} {period:14} {client:22} income {got_inc:>12,.2f} "
                  f"(expect {inc:>12,.2f}) · withheld {got_wh:>9,.2f} · {cnt} · month table {mt:,.2f}")
    wb.Close(False)
finally:
    xl.Quit()
print("ALL PASS" if not fails else f"{fails} FAILED")
sys.exit(1 if fails else 0)
