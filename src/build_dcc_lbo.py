"""DCC take-private by KKR & Energy Capital Partners: reverse LBO from public information.

Question: at 6,525p and ~£4bn of debt, what does the consortium need to believe to earn
a private-equity return?

Run: python src/build_dcc_lbo.py DCC_TakePrivate_LBO.xlsx   (needs openpyxl, formulas)
The Python mirror (lbo()) computes the same model as the Excel formulas; it feeds the
sensitivity tables and is checked against the recalculated workbook by verify().
"""
import json
import sys

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

BLUE = Font(name="Arial", size=10, color="0000FF")
BLACK = Font(name="Arial", size=10)
BOLD = Font(name="Arial", size=10, bold=True)
TITLE = Font(name="Arial", size=14, bold=True)
SUB = Font(name="Arial", size=9, italic=True, color="595959")
HDR = Font(name="Arial", size=10, bold=True, color="FFFFFF")
HDR_FILL = PatternFill("solid", fgColor="1F3864")
KEY = PatternFill("solid", fgColor="FFF2CC")
TOP = Border(top=Side(style="thin"))

GBP = '#,##0;(#,##0);"-"'
GBP1 = '#,##0.0;(#,##0.0);"-"'
PCT = '0.0%;(0.0%);"-"'
MULT = '0.0"x"'
PENCE = '#,##0"p"'

S_RES = "https://www.investegate.co.uk/announcement/rns/dcc-cdi---dcc/results-for-the-year-ended-31-march-2026/9574247"
S_OFFER = "https://uk.finance.yahoo.com/news/dcc-energy-accepts-improved-5-070100298.html"
S_RNS = "https://www.investegate.co.uk/announcement/rns/dcc-energy-plc--dcc/recommended-acquisition-of-dcc-energy-plc/9687627"
S_DEBT = "https://cryptobriefing.com/banks-target-junk-bonds-dcc-buyout/"
S_MAIN = "https://www.mainsights.io/ma-news/us-investors-kkr-and-energy-capital-partners-prepare-improved-offer-for-ireland-based-energy-group-dcc-publ-at-an-ev-of-gbp-639bn"
S_FW = "https://www.financierworldwide.com/fw-news/2026/7/28/dcc-energy-taken-private-in-77bn-deal"

# --------------------------------------------------------------------------- inputs
BASE = dict(
    price=6525.0,          # p, final cash offer
    equity=5750.0,         # £m, headline equity value
    undisturbed=5380.0,    # p
    net_debt=690.5,        # £m, 31 Mar 2026, excl. lease creditors
    ebitda26=778.2,        # £m, FY26 continuing adjusted EBITDA
    ebit26=634.0,          # £m, FY26 continuing adjusted operating profit
    fees=180.0,            # £m, M&A + financing fees (assumption, ~2.8% of EV)
    tlb=1750.0, tlb_rate=0.0725,   # assumption: split of reported ~£4bn package
    hy=2250.0, hy_rate=0.0775,
    growth=0.04,           # EBITDA CAGR (FY26 adj. EBIT grew 3.6%)
    capex_pct=0.25,        # capex as % of EBITDA
    tax=0.21,
    sweep=1.0,
    exit_mult=None,        # None -> entry multiple (multiple-neutral case)
    years=5,
)

INPUT_ROWS = [  # key, label, fmt, note
    ("price", "Final cash offer (p per share)", PENCE, f"Offer terms. {S_OFFER}"),
    ("equity", "Offer equity value (£m)", GBP, f"Headline value ~£5.75bn. {S_RNS}"),
    (None, "Implied shares (m)", GBP1, "Equity value / offer price"),
    ("undisturbed", "Undisturbed share price (p)", PENCE, f"{S_OFFER}"),
    (None, "Premium to undisturbed", PCT, "Offer / undisturbed - 1"),
    ("net_debt", "Net debt excl. leases, 31 Mar 2026 (£m)", GBP1, f"FY26 results. {S_RES}"),
    (None, "Entry enterprise value (£m)", GBP, "Equity value + net debt"),
    ("ebitda26", "FY26A adjusted EBITDA, continuing (£m)", GBP1, f"FY26 results. {S_RES}"),
    (None, "Entry EV / FY26A EBITDA", MULT, "Mainsights put the earlier 6,672p proposal at 8.2x"),
    ("ebit26", "FY26A adjusted operating profit (£m)", GBP1, f"FY26 results. {S_RES}"),
    ("fees", "Transaction fees (£m)", GBP, "Assumption: ~2.8% of EV"),
    ("tlb", "Term loan B (£m)", GBP, f"Assumption: split of reported ~£4bn package. {S_DEBT}"),
    ("tlb_rate", "Term loan B cash rate", PCT, "Assumption: SONIA + ~350bp"),
    ("hy", "High-yield notes (£m)", GBP, f"Assumption. {S_DEBT}"),
    ("hy_rate", "High-yield coupon", PCT, "Assumption"),
    ("growth", "EBITDA growth p.a.", PCT, "Assumption; FY26 adj. operating profit grew 3.6%"),
    ("capex_pct", "Capex as % of EBITDA", PCT, "Assumption"),
    (None, "D&A as % of EBITDA", PCT, "FY26A (EBITDA - EBIT) / EBITDA"),
    ("tax", "Tax rate", PCT, "Assumption"),
    ("sweep", "Cash sweep to term loan", PCT, "Assumption"),
    ("exit_mult", "Exit EV / EBITDA", MULT, "Base case = entry multiple (no re-rating)"),
    ("years", "Holding period (years)", '0', "Close Q1 2027, exit FY32"),
]


def lbo(p):
    p = {**BASE, **p}
    shares = p["equity"] / p["price"] * 100
    ev = p["equity"] + p["net_debt"]
    entry_mult = ev / p["ebitda26"]
    exit_mult = p["exit_mult"] or entry_mult
    da_pct = (p["ebitda26"] - p["ebit26"]) / p["ebitda26"]
    uses = p["equity"] + p["net_debt"] + p["fees"]
    debt = p["tlb"] + p["hy"]
    sponsor = uses - debt
    ebitda = [p["ebitda26"] * (1 + p["growth"])]  # FY27E, entry year
    tlb, cash, rows = p["tlb"], 0.0, []
    for _ in range(p["years"]):
        e = ebitda[-1] * (1 + p["growth"])
        ebitda.append(e)
        ebit = e - e * da_pct
        interest = tlb * p["tlb_rate"] + p["hy"] * p["hy_rate"]
        tax = max(0.0, (ebit - interest) * p["tax"])
        fcf = e - interest - tax - e * p["capex_pct"]
        repay = min(tlb, max(0.0, fcf * p["sweep"]))
        tlb -= repay
        cash += fcf - repay
        nd = tlb + p["hy"] - cash
        rows.append(dict(ebitda=e, interest=interest, tax=tax, fcf=fcf, repay=repay,
                         tlb=tlb, cash=cash, net_debt=nd, leverage=nd / e))
    exit_ev = ebitda[-1] * exit_mult
    exit_equity = exit_ev - rows[-1]["net_debt"]
    moic = exit_equity / sponsor
    irr = moic ** (1 / p["years"]) - 1
    need20 = (sponsor * 1.2 ** p["years"] + rows[-1]["net_debt"]) / ebitda[-1]
    return dict(shares=shares, ev=ev, entry_mult=entry_mult, exit_mult=exit_mult,
                uses=uses, debt=debt, sponsor=sponsor, lev_entry=debt / ebitda[0],
                ebitda=ebitda, rows=rows, exit_ev=exit_ev, exit_equity=exit_equity,
                moic=moic, irr=irr, need20=need20,
                premium=p["price"] / p["undisturbed"] - 1)


# --------------------------------------------------------------------------- workbook
def put(ws, ref, value, font=BLACK, fmt=None, fill=None, note=None):
    c = ws[ref]
    c.value, c.font = value, font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if note:
        c.comment = Comment(note, "Model")
    return c


def hdr(ws, row, labels, col=1):
    for i, lab in enumerate(labels):
        c = ws.cell(row=row, column=col + i, value=lab)
        c.font, c.fill = HDR, HDR_FILL
        c.alignment = Alignment(horizontal="left" if i == 0 else "center")


def build_lbo(wb):
    ws = wb.active
    ws.title = "LBO"
    put(ws, "A1", "DCC take-private by KKR & Energy Capital Partners — reverse LBO", TITLE)
    put(ws, "A2", "£m unless stated. Fiscal year ends 31 March. Blue = input, black = formula. "
        "Public information only; assumptions flagged in cell comments.", SUB)

    hdr(ws, 4, ["Transaction inputs", "Value"])
    ref = {}
    r = 5
    for key, label, fmt, note in INPUT_ROWS:
        put(ws, f"A{r}", label)
        ref[label] = f"B{r}"
        if key:
            ref[key] = f"B{r}"
        r += 1
    R = ref
    formulas = {
        "Implied shares (m)": f"={R['equity']}/{R['price']}*100",
        "Premium to undisturbed": f"={R['price']}/{R['undisturbed']}-1",
        "Entry enterprise value (£m)": f"={R['equity']}+{R['net_debt']}",
        "Entry EV / FY26A EBITDA": f"={R['Entry enterprise value (£m)']}/{R['ebitda26']}",
        "D&A as % of EBITDA": f"=({R['ebitda26']}-{R['ebit26']})/{R['ebitda26']}",
    }
    for key, label, fmt, note in INPUT_ROWS:
        cell = R[label]
        if key == "exit_mult":
            put(ws, cell, f"={R['Entry EV / FY26A EBITDA']}", BLUE, fmt, KEY, note)
        elif key:
            put(ws, cell, BASE[key], BLUE, fmt, None, note)
        else:
            put(ws, cell, formulas[label], BLACK, fmt, None, note)

    # Sources & uses
    s = r + 1
    hdr(ws, s, ["Uses", "£m", "", "Sources", "£m", "x EBITDA"])
    uses = [("Purchase of equity", f"={R['equity']}"),
            ("Refinance net debt", f"={R['net_debt']}"),
            ("Fees", f"={R['fees']}")]
    for i, (lab, f) in enumerate(uses):
        put(ws, f"A{s+1+i}", lab)
        put(ws, f"B{s+1+i}", f, fmt=GBP)
    put(ws, f"A{s+4}", "Total uses", BOLD)
    put(ws, f"B{s+4}", f"=SUM(B{s+1}:B{s+3})", BOLD, GBP).border = TOP
    total_uses = f"B{s+4}"
    ent_ebitda = "C{}".format(s + 10)  # FY27E EBITDA cell, set below
    src = [("Term loan B", f"={R['tlb']}"), ("High-yield notes", f"={R['hy']}"),
           ("Sponsor equity", None)]
    for i, (lab, f) in enumerate(src):
        put(ws, f"D{s+1+i}", lab)
        if f:
            put(ws, f"E{s+1+i}", f, fmt=GBP)
    put(ws, f"E{s+3}", f"={total_uses}-E{s+1}-E{s+2}", BOLD, GBP, KEY)
    sponsor = f"E{s+3}"
    put(ws, f"D{s+4}", "Total sources", BOLD)
    put(ws, f"E{s+4}", f"=SUM(E{s+1}:E{s+3})", BOLD, GBP).border = TOP
    for i in range(3):
        put(ws, f"F{s+1+i}", f"=E{s+1+i}/{ent_ebitda}", fmt=MULT)
    put(ws, f"F{s+4}", f"=(E{s+1}+E{s+2})/{ent_ebitda}", BOLD, MULT)

    # Projections
    p0 = s + 7
    years = ["FY27E (entry)", "FY28E", "FY29E", "FY30E", "FY31E", "FY32E (exit)"]
    cols = ["C", "D", "E", "F", "G", "H"]
    hdr(ws, p0, ["Operating model & debt schedule", ""] + years)
    lines = ["Year index", "", "EBITDA", "D&A", "EBIT", "Term loan opening", "Term loan interest",
             "High-yield interest", "Total interest", "Pre-tax profit", "Tax", "Capex",
             "Free cash flow to debt", "Term loan repayment", "Term loan closing",
             "Cash on balance sheet", "Net debt", "Net debt / EBITDA"]
    row = {lab: p0 + 1 + i for i, lab in enumerate(lines) if lab}
    for lab, rr in row.items():
        put(ws, f"A{rr}", lab, BOLD if lab in ("EBITDA", "Free cash flow to debt", "Net debt") else BLACK)
    assert f"C{row['EBITDA']}" == ent_ebitda
    for i, c in enumerate(cols):
        put(ws, f"{c}{row['Year index']}", i, fmt="0")
        prev = cols[i - 1] if i else None
        e = f"{c}{row['EBITDA']}"
        put(ws, e, f"={R['ebitda26']}*(1+{R['growth']})" if i == 0 else
            f"={prev}{row['EBITDA']}*(1+{R['growth']})", fmt=GBP1)
        put(ws, f"{c}{row['D&A']}", f"={e}*{R['D&A as % of EBITDA']}", fmt=GBP1)
        put(ws, f"{c}{row['EBIT']}", f"={e}-{c}{row['D&A']}", fmt=GBP1)
        if i == 0:
            put(ws, f"{c}{row['Term loan closing']}", f"={R['tlb']}", fmt=GBP1)
            put(ws, f"{c}{row['Cash on balance sheet']}", 0, fmt=GBP1)
            put(ws, f"{c}{row['Net debt']}", f"={c}{row['Term loan closing']}+{R['hy']}-{c}{row['Cash on balance sheet']}", BOLD, GBP1)
            put(ws, f"{c}{row['Net debt / EBITDA']}", f"={c}{row['Net debt']}/{e}", fmt=MULT)
            continue
        put(ws, f"{c}{row['Term loan opening']}", f"={prev}{row['Term loan closing']}", fmt=GBP1)
        put(ws, f"{c}{row['Term loan interest']}", f"={c}{row['Term loan opening']}*{R['tlb_rate']}", fmt=GBP1)
        put(ws, f"{c}{row['High-yield interest']}", f"={R['hy']}*{R['hy_rate']}", fmt=GBP1)
        put(ws, f"{c}{row['Total interest']}", f"={c}{row['Term loan interest']}+{c}{row['High-yield interest']}", fmt=GBP1)
        put(ws, f"{c}{row['Pre-tax profit']}", f"={c}{row['EBIT']}-{c}{row['Total interest']}", fmt=GBP1)
        put(ws, f"{c}{row['Tax']}", f"=MAX(0,{c}{row['Pre-tax profit']}*{R['tax']})", fmt=GBP1)
        put(ws, f"{c}{row['Capex']}", f"={e}*{R['capex_pct']}", fmt=GBP1)
        put(ws, f"{c}{row['Free cash flow to debt']}",
            f"={e}-{c}{row['Total interest']}-{c}{row['Tax']}-{c}{row['Capex']}", BOLD, GBP1)
        put(ws, f"{c}{row['Term loan repayment']}",
            f"=MIN({c}{row['Term loan opening']},MAX(0,{c}{row['Free cash flow to debt']}*{R['sweep']}))", fmt=GBP1)
        put(ws, f"{c}{row['Term loan closing']}", f"={c}{row['Term loan opening']}-{c}{row['Term loan repayment']}", fmt=GBP1)
        put(ws, f"{c}{row['Cash on balance sheet']}",
            f"={prev}{row['Cash on balance sheet']}+{c}{row['Free cash flow to debt']}-{c}{row['Term loan repayment']}", fmt=GBP1)
        put(ws, f"{c}{row['Net debt']}",
            f"={c}{row['Term loan closing']}+{R['hy']}-{c}{row['Cash on balance sheet']}", BOLD, GBP1)
        put(ws, f"{c}{row['Net debt / EBITDA']}", f"={c}{row['Net debt']}/{e}", fmt=MULT)

    # Returns
    q = p0 + len(lines) + 3
    hdr(ws, q, ["Sponsor returns", "Value"])
    ret = [
        ("Exit EBITDA (FY32E)", f"=H{row['EBITDA']}", GBP1),
        ("Exit enterprise value", f"=B{q+1}*{R['exit_mult']}", GBP),
        ("Net debt at exit", f"=H{row['Net debt']}", GBP),
        ("Exit equity value", f"=B{q+2}-B{q+3}", GBP),
        ("Sponsor equity invested", f"={sponsor}", GBP),
        ("MOIC", f"=B{q+4}/B{q+5}", MULT),
        ("IRR", f"=B{q+6}^(1/{R['years']})-1", PCT),
        ("Exit multiple needed for a 20% IRR", f"=(B{q+5}*1.2^{R['years']}+B{q+3})/B{q+1}", MULT),
        ("Re-rating needed vs entry multiple", f"=B{q+8}-{R['Entry EV / FY26A EBITDA']}", '+0.0"x";-0.0"x"'),
    ]
    for i, (lab, f, fmt) in enumerate(ret):
        bold = lab in ("MOIC", "IRR", "Exit multiple needed for a 20% IRR")
        put(ws, f"A{q+1+i}", lab, BOLD if bold else BLACK)
        put(ws, f"B{q+1+i}", f, BOLD if bold else BLACK, fmt, KEY if bold else None)

    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 14
    for c in "CDEFGH":
        ws.column_dimensions[c].width = 15
    ws.freeze_panes = "B5"
    return dict(irr=f"B{q+7}", moic=f"B{q+6}", need20=f"B{q+8}", sponsor=sponsor,
                ev=R["Entry enterprise value (£m)"], mult=R["Entry EV / FY26A EBITDA"])


def build_sens(wb):
    ws = wb.create_sheet("Sensitivities")
    put(ws, "A1", "Sponsor IRR sensitivities", TITLE)
    put(ws, "A2", "Values computed by the same model in src/build_dcc_lbo.py (Excel data tables "
        "are not portable). Change inputs on the LBO sheet for the live case.", SUB)
    mults = [7.0, 8.0, 8.3, 9.0, 10.0, 11.0, 12.0]
    growths = [0.02, 0.03, 0.04, 0.05, 0.06]
    hdr(ws, 4, ["IRR: EBITDA growth ↓ / exit multiple →"] + [f"{m:.1f}x" for m in mults])
    grid1 = []
    for i, g in enumerate(growths):
        put(ws, f"A{5+i}", g, BOLD, PCT)
        line = []
        for j, m in enumerate(mults):
            v = lbo(dict(growth=g, exit_mult=m))["irr"]
            line.append(v)
            put(ws, ws.cell(row=5 + i, column=2 + j).coordinate, v, BLACK, PCT, KEY if v >= 0.2 else None)
        grid1.append(line)
    prices = [5800.0, 6525.0, 6797.22]
    hdr(ws, 12, ["IRR: entry price ↓ / exit multiple →"] + [f"{m:.1f}x" for m in mults])
    grid2 = []
    for i, pr in enumerate(prices):
        put(ws, f"A{13+i}", f"{pr:,.0f}p" + (" (April bid)" if pr == 5800 else " (final)" if pr == 6525 else " (incl. dividend + max CVR)"), BOLD)
        line = []
        for j, m in enumerate(mults):
            v = lbo(dict(price=pr, equity=BASE["equity"] / BASE["price"] * pr, exit_mult=m))["irr"]
            line.append(v)
            put(ws, ws.cell(row=13 + i, column=2 + j).coordinate, v, BLACK, PCT, KEY if v >= 0.2 else None)
        grid2.append(line)
    ws.column_dimensions["A"].width = 44
    for c in "BCDEFGH":
        ws.column_dimensions[c].width = 10
    return dict(mults=mults, growths=growths, grid1=grid1, prices=prices, grid2=grid2)


def build_sources(wb):
    ws = wb.create_sheet("Sources")
    put(ws, "A1", "Sources and precedent context", TITLE)
    hdr(ws, 3, ["Item", "Source"])
    items = [
        ("FY26 EBITDA £778.2m, adj. operating profit £634.0m, net debt excl. leases £690.5m", S_RES),
        ("Final offer 6,525p; April approach at 5,800p rejected; undisturbed 5,380p; Q1 2027 completion", S_OFFER),
        ("Recommended acquisition by Dragon Bidco (KKR / ECP), ~£5.75bn, up to 125p Nexora CVR", S_RNS),
        ("£3.6bn bridge (Barclays, Goldman Sachs, BNP Paribas); ~£4bn HY bonds + infrastructure loans", S_DEBT),
        ("Earlier 6,672p proposal implied EV £6.39bn, 8.2x FY26 EBITDA", S_MAIN),
        ("$7.7bn take-private; shareholder opposition reported", S_FW),
        ("Precedent: Engie / UK Power Networks, ~£10.5bn equity (Feb 2026)", "https://www.enlit.world/library/engie-to-buy-uk-power-networks-for-10bn-in-milestone-deal"),
        ("Precedent: EQT & GIC / Calisen, ~$5bn (2026)", "https://en.wikipedia.org/wiki/Calisen"),
        ("Sector context: power & utilities M&A, 2026 mid-year", "https://www.pwc.com/us/en/industries/energy-utilities-resources/library/power-utilities-deals-outlook.html"),
    ]
    for i, (a, b) in enumerate(items):
        put(ws, f"A{4+i}", a)
        put(ws, f"B{4+i}", b, SUB)
    ws.column_dimensions["A"].width = 90
    ws.column_dimensions["B"].width = 90


def verify(path, cells):
    import formulas as fx
    sol = fx.ExcelModel().loads(path).finish().calculate()
    got = {}
    for name, ref in cells.items():
        key = next(k for k in sol if k.upper().endswith(f"'[{path.split('/')[-1].upper()}]LBO'!{ref}"))
        got[name] = float(sol[key].value[0, 0])
    return got


def main(path):
    base = lbo({})
    wb = Workbook()
    cells = build_lbo(wb)
    sens = build_sens(wb)
    build_sources(wb)
    wb.save(path)
    xl = verify(path, cells)
    py = dict(irr=base["irr"], moic=base["moic"], need20=base["need20"], sponsor=base["sponsor"],
              ev=base["ev"], mult=base["entry_mult"])
    for k in py:
        assert abs(xl[k] - py[k]) < 1e-6, (k, xl[k], py[k])
    out = dict(base={k: v for k, v in base.items() if k != "rows"}, rows=base["rows"], sens=sens,
               upside=lbo(dict(exit_mult=11.0)), excel_check=xl)
    out["upside"].pop("rows")
    print(json.dumps(out, indent=1, default=float))


if __name__ == "__main__":
    main(sys.argv[1])
