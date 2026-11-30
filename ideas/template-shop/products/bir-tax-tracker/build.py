"""Build the Ubewise Freelancer Income + BIR 8% Tax Tracker (PH).

python ideas/template-shop/products/bir-tax-tracker/build.py
Creates a blank file (for sale) and a SAMPLE file (for listing images / buyer demo) in ./dist/
"""
import sys, pathlib, datetime as dt, random
HERE = pathlib.Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent / "_shared"))
from ubewise_xlsx import *  # noqa
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment

FIRST, LAST = 5, 504                      # Income Log data rows
S, IL, QT = "Settings", "Income Log", "Quarterly Tax"
YEAR = f"{q(S)}$C$6"
TYPE = f"{q(S)}$C$7"
PURE = '"Purely self-employed"'


def rng(col):
    return f"{q(IL)}${col}${FIRST}:${col}${LAST}"


def build(sample: bool):
    wb = Workbook()
    ws0 = wb.active
    ws0.title = "Start Here"
    dash = wb.create_sheet("Dashboard")
    log = wb.create_sheet(IL)
    qt = wb.create_sheet(QT)
    cmp_ = wb.create_sheet("8% vs Graduated")
    st = wb.create_sheet(S)

    # ---------------- Settings ----------------
    base(st, {"A": 3, "B": 26, "C": 30, "D": 4, "E": 24, "F": 4, "G": 30, "H": 4, "I": 12})
    title(st, "Settings", "Fill this in first. Everything else updates automatically.", 9)
    rows = [("Your name / business", "Juana dela Cruz" if sample else None),
            ("TIN (optional)", None),
            ("Tax year", 2026 if sample else 2027),
            ("Taxpayer type", "Purely self-employed")]
    for i, (lab, val) in enumerate(rows):
        label(st, f"B{4+i}", lab, bold=True)
        inp(st[f"C{4+i}"])
        st[f"C{4+i}"] = val
    dropdown(st, '"Purely self-employed,Mixed income (also employed)"', "C7")
    label(st, "B9", "Purely self-employed: you only earn from freelancing/business. "
          "The first ₱250,000 of the year is tax-free under the 8% option.", 8, color=GRAY, wrap=True)
    label(st, "B11", "Mixed income: you ALSO have a regular job (compensation income). "
          "The 8% applies to all business income with no ₱250,000 deduction.", 8, color=GRAY, wrap=True)
    st.merge_cells("B9:C10"); st.merge_cells("B11:C12")

    for col, head, items, n in [("E", "Income categories", ["Freelance project", "Monthly retainer", "Consulting",
                                                            "Online sales", "Content / ads", "Other income"], 12),
                                ("G", "Clients", (["Brightpath Media (US)", "Kusina Co.", "Lakbay Travel PH",
                                                   "Nordlicht GmbH", "Isla Bakeshop"] if sample else []), 20),
                                ("I", "Currencies", ["PHP", "USD", "EUR", "GBP", "AUD", "SGD", "CAD", "JPY"], 10)]:
        headers(st, 4, ord(col) - 64, [head], height=20)
        for k in range(n):
            c = st[f"{col}{5+k}"]
            inp(c)
            if k < len(items):
                c.value = items[k]

    # ---------------- Income Log ----------------
    base(log, {"A": 13, "B": 24, "C": 30, "D": 19, "E": 9, "F": 13, "G": 11, "H": 15, "I": 14, "J": 15,
               "K": 6, "L": 7, "M": 7}, tab=TEAL)
    title(log, "Income Log", "One row per payment you receive. Yellow = type here, white = automatic.", 13)
    label(log, "G3", "Total this year:", 9, True, UBE).alignment = Alignment(horizontal="right")
    c = log["H3"]; c.value = f"=SUMIFS($H${FIRST}:$H${LAST},$M${FIRST}:$M${LAST},{YEAR})"
    calc(c, PESO, bold=True, color=UBE)
    c = log["I3"]; c.value = f"=SUMIFS($I${FIRST}:$I${LAST},$M${FIRST}:$M${LAST},{YEAR})"
    calc(c, PESO, bold=True, color=UBE)
    headers(log, 4, 1, ["Date received", "Client", "Description", "Category", "Currency", "Amount",
                        "Rate to ₱ (if not PHP)", "Amount in ₱", "Tax withheld by client (Form 2307)",
                        "Net received", "Qtr", "Month", "Year"], height=40)
    for r in range(FIRST, LAST + 1):
        for col, fmt in [("A", DATE), ("B", None), ("C", None), ("D", None), ("E", None),
                         ("F", MONEY), ("G", "0.0000"), ("I", PESO)]:
            inp(log[f"{col}{r}"], fmt)
        log[f"H{r}"] = f'=IF(F{r}="","",IF(OR(E{r}="",E{r}="PHP"),F{r},IF(G{r}="","",F{r}*G{r})))'
        log[f"J{r}"] = f'=IF(H{r}="","",H{r}-N(I{r}))'
        log[f"K{r}"] = f'=IF(A{r}="","",ROUNDUP(MONTH(A{r})/3,0))'
        log[f"L{r}"] = f'=IF(A{r}="","",MONTH(A{r}))'
        log[f"M{r}"] = f'=IF(A{r}="","",YEAR(A{r}))'
        for col, fmt in [("H", PESO), ("J", PESO), ("K", "0"), ("L", "0"), ("M", "0")]:
            calc(log[f"{col}{r}"], fmt)
        for col in "KLM":
            log[f"{col}{r}"].font = F(GRAY, 8)
            log[f"{col}{r}"].alignment = Alignment(horizontal="center")
    log.freeze_panes = "A5"
    dropdown(log, f"{q(S)}$E$5:$E$16", f"D{FIRST}:D{LAST}", strict=False)
    dropdown(log, f"{q(S)}$G$5:$G$24", f"B{FIRST}:B{LAST}", strict=False)
    dropdown(log, f"{q(S)}$I$5:$I$14", f"E{FIRST}:E{LAST}", strict=False)
    # warn when a foreign amount has no exchange rate
    log.conditional_formatting.add(
        f"G{FIRST}:G{LAST}",
        FormulaRule(formula=[f'AND(F{FIRST}<>"",E{FIRST}<>"",E{FIRST}<>"PHP",G{FIRST}="")'], fill=fill(CORAL)))

    if sample:
        random.seed(7)
        entries = []
        for m in range(1, 12):
            rate = round(56.2 + m * 0.18 + random.uniform(-0.4, 0.4), 2)
            entries.append((dt.date(2026, m, 5), "Brightpath Media (US)", "Monthly social media retainer",
                            "Monthly retainer", "USD", 1200, rate, None))
        local = [(2, "Kusina Co.", "Menu + brand refresh", 28000), (3, "Lakbay Travel PH", "Website copy", 18000),
                 (5, "Kusina Co.", "Product photo editing", 12500), (6, "Isla Bakeshop", "Shopee store setup", 15000),
                 (7, "Lakbay Travel PH", "Ads management (July)", 20000), (8, "Kusina Co.", "Packaging design", 30000),
                 (9, "Isla Bakeshop", "Holiday campaign", 16000), (10, "Lakbay Travel PH", "Ads management (Oct)", 20000),
                 (11, "Kusina Co.", "Annual report layout", 24000)]
        for m, cl, desc, amt in local:
            entries.append((dt.date(2026, m, 18), cl, desc, "Freelance project", "PHP", amt, None, round(amt * 0.05, 2)))
        for m, amt in [(4, 650), (9, 800)]:
            entries.append((dt.date(2026, m, 25), "Nordlicht GmbH", "Consulting call series", "Consulting", "EUR", amt,
                            round(61.5 + m * 0.2, 2), None))
        entries.sort(key=lambda e: e[0])
        for i, (d, cl, desc, cat, cur, amt, rate, wh) in enumerate(entries):
            r = FIRST + i
            for col, v in zip("ABCDEFGI", (d, cl, desc, cat, cur, amt, rate, wh)):
                log[f"{col}{r}"] = v

    # ---------------- Quarterly Tax ----------------
    base(qt, {"A": 27, "B": 13, "C": 15, "D": 16, "E": 14, "F": 15, "G": 14, "H": 15, "I": 15, "J": 15,
              "K": 14, "L": 14, "M": 20, "N": 13, "O": 14, "P": 16}, tab=YELLOW)
    title(qt, "Quarterly Tax (8% option)", "Your BIR 1701Q / 1701A numbers, worked out for you.", 16)
    label(qt, "A3", f'="Tax year "&{YEAR}&"  ·  "&{TYPE}', 10, True, UBE)
    headers(qt, 5, 1, ["Period", "BIR form", "Gross income this period", "Gross income so far (cumulative)",
                       "Less ₱250,000 (purely self-employed)", "Taxable amount", "Income tax due so far (8%)",
                       "Withheld by clients so far (2307)", "Already paid in earlier quarters",
                       "TAX TO PAY", "Excess credits", "Deadline", "Status", "Date paid", "Amount paid",
                       "Reference no."], height=52)
    periods = [("Q1 (Jan–Mar)", "1701Q", 1, "DATE({y},5,15)"), ("Q2 (Apr–Jun)", "1701Q", 2, "DATE({y},8,15)"),
               ("Q3 (Jul–Sep)", "1701Q", 3, "DATE({y},11,15)"), ("Annual (Oct–Dec + full year)", "1701A", 4, "DATE({y}+1,4,15)")]
    for i, (name, form, qn, dl) in enumerate(periods):
        r = 6 + i
        qt.row_dimensions[r].height = 24
        qt[f"A{r}"], qt[f"B{r}"] = name, form
        qt[f"C{r}"] = f"=SUMIFS({rng('H')},{rng('M')},{YEAR},{rng('K')},{qn})"
        qt[f"D{r}"] = f"=C{r}" if i == 0 else f"=D{r-1}+C{r}"
        qt[f"E{r}"] = f"=IF({TYPE}={PURE},MIN(250000,D{r}),0)"
        qt[f"F{r}"] = f"=MAX(0,D{r}-E{r})"
        qt[f"G{r}"] = f"=ROUND(F{r}*8%,2)"
        qt[f"H{r}"] = f'=SUMIFS({rng("I")},{rng("M")},{YEAR},{rng("K")},"<={qn}")'
        qt[f"I{r}"] = "=0" if i == 0 else f"=SUM($J$6:J{r-1})"
        qt[f"J{r}"] = f"=MAX(0,G{r}-H{r}-I{r})"
        qt[f"K{r}"] = f"=MAX(0,H{r}+I{r}-G{r})"
        qt[f"L{r}"] = "=" + dl.format(y=YEAR)
        for col in "AB":
            qt[f"{col}{r}"].font = F(bold=True); qt[f"{col}{r}"].border = BOX
        for col in "CDEFGHIK":
            calc(qt[f"{col}{r}"], PESO)
        calc(qt[f"J{r}"], PESO, bold=True, color=UBE)
        qt[f"J{r}"].fill = fill(UBE_L)
        calc(qt[f"L{r}"], DATE)
        for col, fmt in [("M", None), ("N", DATE), ("O", PESO), ("P", None)]:
            inp(qt[f"{col}{r}"], fmt)
        qt[f"M{r}"] = "Not yet"
        if sample and i < 3:
            paid = [0, 18109.56, 22563.36][i]
            qt[f"M{r}"] = "Filed & paid" if paid else "Filed (nothing to pay)"
            qt[f"N{r}"] = dt.date(2026, [5, 8, 11][i], [12, 14, 13][i])
            qt[f"O{r}"] = paid
            qt[f"P{r}"] = ["", "GC-2026-0814-552", "GC-2026-1113-907"][i] or None
    qt["A9"].fill = fill(SOFT)
    dropdown(qt, '"Not yet,Filed & paid,Filed (nothing to pay)"', "M6:M9")
    qt.conditional_formatting.add("M6:M9", FormulaRule(formula=['LEFT(M6,5)="Filed"'], fill=fill(TEAL)))
    qt.conditional_formatting.add("M6:M9", FormulaRule(formula=['AND(M6="Not yet",L6<TODAY())'],
                                                       fill=fill(CORAL), font=F("FFFFFF", bold=True)))
    label(qt, "A11", f'=IF(D9>3000000,"⚠ Your income is over ₱3,000,000. The 8% option is no longer allowed: '
          f'you must use graduated rates and register for VAT. Please talk to an accountant.","")', 10, True, CORAL)
    notes = ["How it works: the 8% is computed on your CUMULATIVE income for the year, then we subtract what clients "
             "withheld (Form 2307) and what you already paid in earlier quarters. That's the same method as the 1701Q.",
             "Excess credits: if withholding is more than the tax due, the extra carries over to the next quarter "
             "automatically. At year end, you can ask for a refund or a tax credit certificate.",
             "Deadlines falling on a weekend or holiday usually move to the next working day. Check BIR announcements.",
             "Remember: you must choose the 8% option in your FIRST quarter return (Q1 1701Q) of the year."]
    for i, n in enumerate(notes):
        label(qt, f"A{13+i}", "•  " + n, 9, color=GRAY)
    qt.freeze_panes = "B6"

    # ---------------- 8% vs Graduated ----------------
    cm = cmp_
    base(cm, {"A": 3, "B": 44, "C": 20, "D": 4, "E": 20}, tab=PINK)
    title(cm, "8% vs Graduated rates", "Which option costs you less tax? (estimate for the full year)", 5)
    label(cm, "B4", "Annual gross income (from your Income Log)", bold=True)
    cm["C4"] = f"={q(QT)}D9"; calc(cm["C4"], PESO)
    label(cm, "B5", "…or type an estimate to test (optional)", bold=True)
    inp(cm["C5"], PESO)
    label(cm, "B6", "Using", 9, color=GRAY)
    cm["C6"] = '=IF(C5<>"",C5,C4)'; calc(cm["C6"], PESO, bold=True, color=UBE)
    label(cm, "B8", "Expenses method for graduated rates", bold=True)
    inp(cm["C8"]); cm["C8"] = "OSD (40% of gross)"
    dropdown(cm, '"OSD (40% of gross),Itemized expenses"', "C8")
    label(cm, "B9", "Itemized expenses for the year (if itemized)", bold=True)
    inp(cm["C9"], PESO)

    headers(cm, 11, 2, ["Option A: 8% flat rate", "Amount"], height=22)
    a_rows = [("Income tax (8%)", f"=ROUND(IF({TYPE}={PURE},MAX(0,C6-250000),C6)*8%,2)"),
              ("Percentage tax", "=0"),
              ("TOTAL TAX: OPTION A", "=C12+C13")]
    headers(cm, 16, 2, ["Option B: Graduated rates", "Amount"], height=22, color=COBALT)
    t = "C19"
    grad = (f"=ROUND(IF({t}<=250000,0,IF({t}<=400000,({t}-250000)*15%,IF({t}<=800000,22500+({t}-400000)*20%,"
            f"IF({t}<=2000000,102500+({t}-800000)*25%,IF({t}<=8000000,402500+({t}-2000000)*30%,"
            f"2202500+({t}-8000000)*35%))))),2)")
    b_rows = [("Deductions (OSD or itemized)", '=IF(LEFT(C8,3)="OSD",ROUND(C6*40%,2),N(C9))'),
              ("Less: deductions", "=C17"),
              ("Taxable income", "=MAX(0,C6-C18)"),
              ("Income tax (graduated table)", grad),
              ("Percentage tax (3% of gross)", "=ROUND(C6*3%,2)"),
              ("TOTAL TAX: OPTION B", "=C20+C21")]
    for start, rows_ in [(12, a_rows), (17, b_rows)]:
        for i, (lab, f) in enumerate(rows_):
            r = start + i
            label(cm, f"B{r}", lab, bold=lab.startswith("TOTAL")).border = BOX
            cm[f"C{r}"] = f
            calc(cm[f"C{r}"], PESO, bold=lab.startswith("TOTAL"), color=UBE if lab.startswith("TOTAL") else BLACK)
    for r in (14, 22):
        cm[f"B{r}"].fill = fill(UBE_L); cm[f"C{r}"].fill = fill(UBE_L)
    cm.merge_cells("B25:E26")
    c = cm["B25"]
    c.value = ('=IF(C6=0,"Add income in the Income Log to see which option is better.",IF(C6>3000000,"Over ₱3M: the 8% option isn\'t available for you.",IF(C14<=C22,'
               '"✅ The 8% option saves you about ₱"&TEXT(C22-C14,"#,##0")&" this year.",'
               '"✅ Graduated rates save you about ₱"&TEXT(C14-C22,"#,##0")&" this year.")))')
    c.font = F(UBE, 14, True); c.fill = fill(YELLOW)
    c.alignment = Alignment(vertical="center", indent=1, wrap_text=True)
    for col in "BCDE":
        for rr in (25, 26):
            cm[f"{col}{rr}"].fill = fill(YELLOW)
    for i, n in enumerate([
            "Graduated table used: 2023-onward rates (0% up to ₱250k, then 15%/20%/25%/30%/35%).",
            "Percentage tax of 3% applies to non-VAT taxpayers on graduated rates. The 8% option replaces both.",
            "This comparison is for purely self-employed people. Mixed-income earners: compare with an accountant, "
            "because your salary changes the graduated computation.",
            "This is an estimate to help you decide. It is not tax advice."]):
        label(cm, f"B{28+i}", "•  " + n, 9, color=GRAY)

    # ---------------- Dashboard ----------------
    d = dash
    base(d, {"A": 2, **{c_: 12.5 for c_ in "BCDEFGHIJKLM"}, "N": 2}, tab=UBE)
    title(d, "Dashboard", "Your freelance income and taxes at a glance.", 14)
    label(d, "B3", f'="Tax year "&{YEAR}&IF({q(S)}$C$4<>"","  ·  "&{q(S)}$C$4,"")', 10, True, UBE)
    nd = (f"IF(TODAY()<={q(QT)}L6,{q(QT)}L6,IF(TODAY()<={q(QT)}L7,{q(QT)}L7,"
          f"IF(TODAY()<={q(QT)}L8,{q(QT)}L8,IF(TODAY()<={q(QT)}L9,{q(QT)}L9,\"\"))))")
    tiles = [
        (5, 2, "INCOME THIS YEAR", f"={q(QT)}D9", '=TEXT(COUNT(\'Income Log\'!$H$5:$H$504)," 0")&" payments logged"', PESO, UBE_L),
        (5, 5, "ESTIMATED INCOME TAX (8%)", f"={q(QT)}G9", f'="Effective rate: "&TEXT(IF({q(QT)}D9=0,0,{q(QT)}G9/{q(QT)}D9),"0.0%")', PESO, YELLOW),
        (5, 8, "WITHHELD BY CLIENTS", f"={q(QT)}H9", '="Form 2307 credits"', PESO, TEAL),
        (5, 11, "ROOM UNDER ₱3M LIMIT", f"=MAX(0,3000000-{q(QT)}D9)", '="Stay under ₱3M to keep the 8% option"', PESO, PINK),
        (9, 2, "NEXT BIR DEADLINE", f'=IF({nd}="","All done 🎉",{nd})', f'=IF({nd}="","",INDEX({q(QT)}B6:B9,MATCH({nd},{q(QT)}L6:L9,0)))', DATE, UBE_L),
        (9, 5, "TO PAY ON NEXT DEADLINE", f'=IF({nd}="",0,INDEX({q(QT)}J6:J9,MATCH({nd},{q(QT)}L6:L9,0)))', '="Based on income logged so far"', PESO, YELLOW),
        (9, 8, "8% vs GRADUATED", f"=IF('8% vs Graduated'!C14<='8% vs Graduated'!C22,\"8% wins\",\"Graduated wins\")",
         "=\"Difference: ₱\"&TEXT(ABS('8% vs Graduated'!C22-'8% vs Graduated'!C14),\"#,##0\")", None, TEAL),
        (9, 11, "NET AFTER TAX (EST.)", f"={q(QT)}D9-{q(QT)}G9", '="Income minus estimated tax"', PESO, PINK),
    ]
    for row, col, cap, val, sub, fmt, color in tiles:
        tile(d, row, col, 3, cap, val, sub, fmt, color)
    d.row_dimensions[8].height = 8

    headers(d, 13, 2, ["Month", "Gross (₱)", "Withheld (₱)", "Net (₱)"], height=22)
    months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    for i, mname in enumerate(months):
        r = 14 + i
        d[f"B{r}"] = mname; d[f"B{r}"].border = BOX; d[f"B{r}"].font = F(bold=True)
        d[f"C{r}"] = f"=SUMIFS({rng('H')},{rng('M')},{YEAR},{rng('L')},{i+1})"
        d[f"D{r}"] = f"=SUMIFS({rng('I')},{rng('M')},{YEAR},{rng('L')},{i+1})"
        d[f"E{r}"] = f"=C{r}-D{r}"
        for col in "CDE":
            calc(d[f"{col}{r}"], MONEY)
    d["B26"] = "Total"; d["B26"].font = F(UBE, bold=True)
    for col in "CDE":
        d[f"{col}26"] = f"=SUM({col}14:{col}25)"; calc(d[f"{col}26"], MONEY, bold=True, color=UBE)

    ch = BarChart()
    ch.type = "col"; ch.title = "Monthly income (₱)"; ch.style = 10; ch.legend = None
    ch.add_data(Reference(d, min_col=3, min_row=13, max_row=25), titles_from_data=True)
    ch.set_categories(Reference(d, min_col=2, min_row=14, max_row=25))
    ch.series[0].graphicalProperties.solidFill = UBE
    ch.series[0].graphicalProperties.line.solidFill = UBE
    ch.y_axis.numFmt = '#,##0'; ch.y_axis.majorGridlines = None
    ch.x_axis.delete = False; ch.y_axis.delete = False
    ch.height, ch.width = 7.2, 15.5
    d.add_chart(ch, "G13")

    headers(d, 29, 2, ["Client", "", "Income (₱)", "Share"], height=22)
    d.merge_cells("B29:C29")
    for i in range(10):
        r = 30 + i
        d.merge_cells(f"B{r}:C{r}")
        d[f"B{r}"] = f'=IF({q(S)}$G${5+i}="","",{q(S)}$G${5+i})'
        d[f"B{r}"].border = BOX
        d[f"D{r}"] = f'=IF(B{r}="","",SUMIFS({rng("H")},{rng("M")},{YEAR},{rng("B")},B{r}))'
        d[f"E{r}"] = f'=IF(OR(B{r}="",{q(QT)}$D$9=0),"",D{r}/{q(QT)}$D$9)'
        calc(d[f"D{r}"], MONEY); calc(d[f"E{r}"], "0%")
    label(d, "B41", "Clients come from the list on the Settings tab.", 8, color=GRAY, italic=True)

    # ---------------- Start Here ----------------
    start_here(
        ws0, "Freelancer Income + BIR 8% Tax Tracker",
        "Log your income. See your quarterly BIR tax instantly. Kaya mo 'yan! 💜",
        ["Go to Settings: type your name, the tax year, and choose your taxpayer type. Add your clients.",
         "Every time a client pays you, add a row in Income Log. For foreign currency, type the exchange rate on the day you received it.",
         "If a client gave you a Form 2307, type the tax they withheld. It reduces what you pay.",
         "Open Quarterly Tax to see exactly how much to pay for each 1701Q / 1701A, plus the deadline.",
         "Check Dashboard for your totals, and 8% vs Graduated to see which option saves you more."],
        ["The 8% option is for individuals whose gross sales/receipts are ₱3,000,000 or less per year.",
         "You must choose the 8% option in your first quarterly return of the year (Q1 1701Q).",
         "Purely self-employed: the first ₱250,000 of yearly income is not taxed under the 8% option.",
         "A copy with sample data is included so you can see how everything works."],
        "Disclaimer: this tracker is an estimating and record-keeping tool based on the TRAIN law rules "
        "(8% option and graduated rates). Tax rules can change. It is not tax advice and is not affiliated with the "
        "BIR. Please check with the BIR or a licensed accountant before filing.")

    for ws in wb.worksheets:
        ws.sheet_view.zoomScale = 100
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToHeight = 0
    wb.active = 0
    finish(wb)
    out = HERE / "dist" / ("Ubewise_Freelancer_Tax_Tracker_PH_SAMPLE.xlsx" if sample else "Ubewise_Freelancer_Tax_Tracker_PH.xlsx")
    out.parent.mkdir(exist_ok=True)
    wb.save(out)
    print("saved", out.name)


if __name__ == "__main__":
    build(False)
    build(True)
