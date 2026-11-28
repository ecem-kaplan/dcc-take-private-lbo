"""LinkedIn document carousel (1080x1350 PDF) for the DCC take-private analysis.

All figures come from build_dcc_lbo.lbo() so the carousel always matches the model.
Run: python src/build_dcc_carousel.py .   (needs Google Chrome)
"""
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
from build_dcc_lbo import BASE, lbo  # noqa: E402

CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"
NAVY, GOLD, INK, MUTED, LINE, RED, GREEN = "#0B1F3A", "#C9A227", "#111827", "#6B7280", "#E5E7EB", "#B42318", "#067647"

b = lbo({})
up = lbo(dict(exit_mult=11.0))
mults = [7.0, 8.0, 8.3, 9.0, 10.0, 11.0, 12.0]
growths = [0.02, 0.03, 0.04, 0.05, 0.06]
prices = [5800.0, 6525.0]
g1 = [[lbo(dict(growth=g, exit_mult=m))["irr"] for m in mults] for g in growths]
g2 = [[lbo(dict(price=p, equity=BASE["equity"] / BASE["price"] * p, exit_mult=m))["irr"] for m in mults] for p in prices]
april = lbo(dict(price=5800.0, equity=BASE["equity"] / BASE["price"] * 5800))


def pct(x, d=0):
    return f"{x*100:.{d}f}%"


def heat(v):
    if v >= 0.20:
        return f"background:{GREEN};color:#fff;font-weight:700"
    if v >= 0.15:
        return "background:#D1FADF;color:#054F31"
    return "background:#FEE4E2;color:#7A271A"


def grid(rows, row_labels, hl=None):
    head = "".join(f"<th>{m:.1f}x</th>" for m in mults)
    body = ""
    for lab, line in zip(row_labels, rows):
        cells = "".join(
            f"<td style='{heat(v)}{';outline:3px solid ' + GOLD if hl == (lab, m) else ''}'>{pct(v)}</td>"
            for v, m in zip(line, mults))
        body += f"<tr><th class='rl'>{lab}</th>{cells}</tr>"
    return f"<table class='grid'><tr><th class='rl'></th>{head}</tr>{body}</table>"


def bars():
    lev = [b["lev_entry"]] + [r["leverage"] for r in b["rows"]]
    labs = ["Entry", "FY28", "FY29", "FY30", "FY31", "FY32"]
    w, h, top = 840, 520, 5.5
    bw = w / len(lev) * 0.6
    out = ""
    for i, (v, lab) in enumerate(zip(lev, labs)):
        x = i * w / len(lev) + (w / len(lev) - bw) / 2
        bh = v / top * (h - 60)
        y = h - 40 - bh
        col = NAVY if i else GOLD
        out += (f"<rect x='{x:.0f}' y='{y:.0f}' width='{bw:.0f}' height='{bh:.0f}' rx='6' fill='{col}'/>"
                f"<text x='{x+bw/2:.0f}' y='{y-12:.0f}' text-anchor='middle' class='bv'>{v:.1f}x</text>"
                f"<text x='{x+bw/2:.0f}' y='{h-8}' text-anchor='middle' class='bl'>{lab}</text>")
    return f"<svg viewBox='0 0 {w} {h}' width='{w}' height='{h}'>{out}</svg>"


def su_bar():
    tot = b["uses"]
    parts = [("Term loan B", BASE["tlb"], NAVY), ("High-yield notes", BASE["hy"], "#33507A"),
             ("Sponsor equity", b["sponsor"], GOLD)]
    segs = "".join(f"<div style='flex:{v};background:{c}' class='seg'><b>£{v/1000:.2f}bn</b><span>{n}</span></div>"
                   for n, v, c in parts)
    uses = [("Buy the equity", BASE["equity"]), ("Refinance net debt", BASE["net_debt"]), ("Fees (est.)", BASE["fees"])]
    ul = "".join(f"<div class='row'><span>{n}</span><b>£{v:,.0f}m</b></div>" for n, v in uses)
    return (f"<div class='lbl'>SOURCES · £{tot/1000:.2f}bn</div><div class='stack'>{segs}</div>"
            f"<div class='lbl' style='margin-top:56px'>USES</div><div class='uses'>{ul}"
            f"<div class='row tot'><span>Total</span><b>£{tot:,.0f}m</b></div></div>")


SLIDES = [
    # 1 hook
    f"""<div class='tag'>DEAL TEARDOWN · ENERGY · TAKE-PRIVATE</div>
    <h1>KKR &amp; ECP paid <span class='g'>£5.75bn</span> for DCC.<br>Did the maths work?</h1>
    <p class='lead'>I rebuilt the buyout from public numbers to find out what the sponsors need to believe.</p>
    <div class='kpis'><div><b>6,525p</b><span>final offer</span></div><div><b>{b['entry_mult']:.1f}x</b><span>EV / FY26 EBITDA</span></div>
    <div><b>£4.0bn</b><span>debt package</span></div></div>
    <p class='foot'>Swipe →</p>""",
    # 2 the deal
    f"""<div class='tag'>01 · THE DEAL</div><h2>A FTSE 100 fuel &amp; LPG distributor goes private</h2>
    <div class='rows'>
    <div class='row'><span>Final cash offer</span><b>6,525p / share</b></div>
    <div class='row'><span>Rejected April approach</span><b>5,800p</b></div>
    <div class='row'><span>Premium to undisturbed 5,380p</span><b>+{pct(b['premium'])}</b></div>
    <div class='row'><span>Equity value</span><b>£5.75bn</b></div>
    <div class='row'><span>+ Net debt (excl. leases, Mar-26)</span><b>£{BASE['net_debt']:,.0f}m</b></div>
    <div class='row tot'><span>Enterprise value</span><b>£{b['ev']/1000:.2f}bn</b></div>
    <div class='row'><span>FY26 adjusted EBITDA</span><b>£{BASE['ebitda26']:,.0f}m</b></div>
    <div class='row tot'><span>Entry multiple</span><b>{b['entry_mult']:.1f}x</b></div></div>
    <p class='note'>Plus up to 125p contingent on the Nexora tech sale. Completion expected Q1 2027.</p>""",
    # 3 S&U
    f"""<div class='tag'>02 · HOW IT'S FUNDED</div><h2>{b['lev_entry']:.1f}x leverage on day one</h2>
    {su_bar()}
    <p class='note'>Reported: £3.6bn bridge from Barclays, Goldman Sachs &amp; BNP Paribas, to be refinanced with ~£4bn of high-yield bonds and infrastructure loans. Tranche split is my assumption.</p>""",
    # 4 deleveraging
    f"""<div class='tag'>03 · THE DEBT STORY</div><h2>Cash flow halves leverage in five years</h2>
    {bars()}
    <p class='note'>Net debt / EBITDA. Assumes 4% EBITDA growth, capex at 25% of EBITDA, 21% tax, 100% cash sweep to the term loan. ~£{sum(r['fcf'] for r in b['rows'])/1000:.1f}bn of debt repaid by FY32.</p>""",
    # 5 base returns
    f"""<div class='tag'>04 · BASE CASE</div><h2>Sell at the same multiple and you get…</h2>
    <div class='big'><div><b>{b['moic']:.1f}x</b><span>money multiple</span></div><div><b>{pct(b['irr'])}</b><span>IRR over 5 years</span></div></div>
    <p class='lead'>Solid, but under the ~20% most buyout funds underwrite. Debt paydown and 4% growth alone don't get you there.</p>""",
    # 6 what you need to believe
    f"""<div class='tag'>05 · WHAT YOU NEED TO BELIEVE</div><h2>A 20% IRR needs a <span class='g'>{b['need20']:.1f}x</span> exit</h2>
    {grid(g1, [pct(g) + ' growth' for g in growths], hl=('4% growth', 8.3))}
    <p class='note'>Sponsor IRR by EBITDA growth (rows) and exit EV/EBITDA (columns). Gold box = base case. Green = 20%+.</p>""",
    # 7 thesis
    f"""<div class='tag'>06 · THE REAL THESIS</div><h2>Buy a distributor.<br>Sell an energy infrastructure platform.</h2>
    <div class='big'><div><b>{b['entry_mult']:.1f}x</b><span>entry: priced as fuel distribution</span></div><div><b>11.0x</b><span>exit: priced as infrastructure</span></div></div>
    <p class='lead'>At 11x the same plan returns <b>{up['moic']:.1f}x and {pct(up['irr'])}</b>. ECP is an energy-transition investor; LPG terminals, storage and grid-adjacent services are what infrastructure buyers pay up for.</p>""",
    # 8 Fidelity
    f"""<div class='tag'>07 · WAS FIDELITY RIGHT?</div><h2>Shareholders took {pct(april['irr']-b['irr'],0)[:-1]} points of IRR off the table</h2>
    {grid(g2, ['5,800p (April)', '6,525p (final)'], hl=('6,525p (final)', 8.3))}
    <p class='lead'>Moving from 5,800p to 6,525p cut the sponsors' flat-multiple IRR from {pct(april['irr'],1)} to {pct(b['irr'],1)}. Some large holders still opposed it. If the re-rating is real, they sold it too cheap.</p>
    <p class='q'>Would you have voted for 6,525p?</p>""",
    # 9 method
    f"""<div class='tag'>METHOD &amp; SOURCES</div><h2>Built from public information</h2>
    <ul><li>FY26 results (EBITDA £778.2m, adj. EBIT £634.0m, net debt £690.5m)</li>
    <li>Offer announcements and press coverage of terms and financing</li>
    <li>Assumptions: tranche split &amp; pricing, fees, growth, capex, tax, 5-year hold</li>
    <li>Full Excel model with live formulas, sensitivities and sources: link in comments</li></ul>
    <p class='note'>Student analysis for learning purposes. Not investment advice. Not affiliated with any party to the transaction.</p>
    <div class='sig'>Ecem Kaplan<span>Warwick Business School · Energy &amp; Industrials M&amp;A</span></div>""",
]

CSS = f"""
@page {{ size: 1080px 1350px; margin: 0 }}
* {{ box-sizing: border-box }}
body {{ margin:0; font-family: 'Helvetica Neue', Helvetica, Arial, sans-serif; color:{INK} }}
.slide {{ width:1080px; height:1350px; padding:96px 110px; position:relative; page-break-after:always; overflow:hidden; background:#fff }}
.slide:first-child, .slide:nth-child(7) {{ background:{NAVY}; color:#fff }}
.slide:first-child .lead, .slide:nth-child(7) .lead {{ color:#CBD5E1 }}
.slide::after {{ content: attr(data-n); position:absolute; bottom:56px; right:110px; font-size:22px; color:{MUTED} }}
.tag {{ font-size:22px; letter-spacing:.18em; font-weight:700; color:{GOLD}; margin-bottom:40px }}
h1 {{ font-size:84px; line-height:1.05; margin:0 0 48px; letter-spacing:-.02em }}
h2 {{ font-size:60px; line-height:1.08; margin:0 0 56px; letter-spacing:-.015em }}
.g {{ color:{GOLD} }}
.lead {{ font-size:34px; line-height:1.4; color:#374151; margin:0 0 40px }}
.note {{ font-size:24px; line-height:1.45; color:{MUTED}; margin-top:40px }}
.foot {{ position:absolute; bottom:90px; left:110px; font-size:30px; color:{GOLD}; font-weight:700 }}
.kpis {{ display:flex; gap:28px; margin-top:80px }}
.kpis div {{ flex:1; border:2px solid rgba(255,255,255,.2); border-radius:18px; padding:34px 26px }}
.kpis b {{ display:block; font-size:56px }} .kpis span {{ font-size:24px; color:#CBD5E1 }}
.rows .row, .uses .row {{ display:flex; justify-content:space-between; font-size:32px; padding:20px 0; border-bottom:2px solid {LINE} }}
.row.tot {{ font-weight:700; border-bottom:3px solid {NAVY} }}
.lbl {{ font-size:22px; letter-spacing:.14em; color:{MUTED}; font-weight:700; margin-bottom:16px }}
.stack {{ display:flex; height:260px; border-radius:16px; overflow:hidden }}
.seg {{ color:#fff; padding:26px 22px; display:flex; flex-direction:column; justify-content:flex-end }}
.seg b {{ font-size:40px }} .seg span {{ font-size:22px; opacity:.9 }}
.bv {{ font: 700 30px 'Helvetica Neue', Arial; fill:{INK} }} .bl {{ font: 24px 'Helvetica Neue', Arial; fill:{MUTED} }}
.big {{ display:flex; gap:32px; margin:20px 0 56px }}
.big div {{ flex:1; background:#F3F4F6; border-radius:20px; padding:48px 36px }}
.slide:nth-child(7) .big div {{ background:rgba(255,255,255,.08) }}
.big b {{ display:block; font-size:110px; letter-spacing:-.03em; color:{NAVY} }}
.slide:nth-child(7) .big b {{ color:{GOLD} }}
.big span {{ font-size:26px; color:{MUTED} }} .slide:nth-child(7) .big span {{ color:#CBD5E1 }}
table.grid {{ border-collapse:separate; border-spacing:6px; width:100%; font-size:27px }}
.grid th {{ font-weight:600; color:{MUTED}; padding:8px }} .grid th.rl {{ text-align:left; white-space:nowrap }}
.grid td {{ text-align:center; padding:22px 4px; border-radius:10px }}
.q {{ font-size:40px; font-weight:700; color:{NAVY}; border-left:8px solid {GOLD}; padding-left:28px; margin-top:44px }}
ul {{ font-size:32px; line-height:1.5; padding-left:36px }} li {{ margin-bottom:18px }}
.sig {{ position:absolute; bottom:120px; left:110px; font-size:40px; font-weight:700 }}
.sig span {{ display:block; font-size:26px; font-weight:400; color:{MUTED} }}
"""


def main(outdir):
    out = Path(outdir)
    html = "<!doctype html><html><head><meta charset='utf-8'><style>" + CSS + "</style></head><body>"
    html += "".join(f"<section class='slide' data-n='{i+1}/{len(SLIDES)}'>{s}</section>" for i, s in enumerate(SLIDES))
    html += "</body></html>"
    hp = out / "DCC_TakePrivate_Carousel.html"
    hp.write_text(html, encoding="utf-8")
    pdf = out / "DCC_TakePrivate_Carousel.pdf"
    subprocess.run([CHROME, "--headless=new", "--disable-gpu", "--no-pdf-header-footer",
                    f"--print-to-pdf={pdf.resolve()}", hp.resolve().as_uri()], check=True,
                   capture_output=True, timeout=120)
    print(pdf)


if __name__ == "__main__":
    main(sys.argv[1])
