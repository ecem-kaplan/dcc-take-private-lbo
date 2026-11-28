# DCC take-private: did KKR & ECP's £5.75bn bid add up?

A reverse leveraged-buyout analysis of the recommended take-private of DCC plc by a KKR and Energy Capital Partners consortium (final offer 6,525p per share, announced July 2026, completion expected Q1 2027), built entirely from public information.

**The question:** at an 8.3x entry multiple and roughly £4bn of debt, what does the sponsor need to believe to earn a private-equity return?

## Key findings

| | Base case |
|---|---|
| Entry enterprise value | £6.44bn (8.3x FY26 adjusted EBITDA of £778m) |
| Day-one leverage | 4.9x FY27E EBITDA (£1.75bn term loan B + £2.25bn high-yield, assumed split) |
| Sponsor equity | £2.62bn |
| Leverage at exit (FY32E) | 2.4x |
| Returns with no multiple expansion | **2.2x MOIC / 17% IRR** |
| Exit multiple needed for a 20% IRR | **9.0x** (+0.8x re-rating) |
| Returns if sold at 11x as infrastructure | 3.2x MOIC / 26% IRR |

1. **Debt paydown and 4% growth alone don't reach a typical 20% buyout hurdle.** The flat-multiple case returns about 17%.
2. **The thesis is multiple arbitrage.** Buying DCC priced as a fuel and LPG distributor and selling it as an energy infrastructure platform is what makes the returns work.
3. **Shareholders negotiated hard.** Moving from the rejected 5,800p approach to 6,525p cut the sponsors' flat-multiple IRR from about 20% to 17%. Some shareholders still opposed the deal, arguing they were selling the re-rating option too cheaply.

## Files

| File | What it is |
|---|---|
| `DCC_TakePrivate_LBO.xlsx` | Live model: inputs (blue), sources & uses, five-year operating model, debt schedule with cash sweep, returns, IRR sensitivities, sources |
| `DCC_TakePrivate_Carousel.pdf` | Nine-slide summary of the analysis |
| `src/build_dcc_lbo.py` | Builds the workbook and checks every key Excel output against an independent Python calculation |
| `src/build_dcc_carousel.py` | Builds the carousel from the same model, so the slides always match the numbers |

To rebuild the model:

```bash
pip install -r requirements.txt
python src/build_dcc_lbo.py DCC_TakePrivate_LBO.xlsx
```

## Data and assumptions

**From public sources** (full links in the `Sources` sheet):

- FY26 (year to 31 March 2026) adjusted EBITDA of £778.2m, adjusted operating profit of £634.0m and net debt excluding leases of £690.5m, from the FY26 results.
- Offer terms: 6,525p cash, the rejected 5,800p approach, the 5,380p undisturbed price, up to 125p contingent on the Nexora disposal, and Q1 2027 completion.
- Financing as reported: a £3.6bn bridge from Barclays, Goldman Sachs and BNP Paribas, to be refinanced with roughly £4bn of high-yield bonds and infrastructure loans.

**Assumptions** (flagged in cell comments):

- Tranche split and pricing: term loan B at 7.25%, high-yield notes at 7.75%.
- Fees of £180m.
- EBITDA growth of 4% a year.
- Capex at 25% of EBITDA.
- A 21% tax rate.
- A 100% cash sweep.
- A five-year hold with exit at the end of FY32.
- The 125p contingent payment is excluded from the base case.

**Simplifications:**

- Lease liabilities are left out of net debt.
- Interest is calculated on opening balances, so there is no circularity.
- There is no management equity, dividend recapitalisation or add-on M&A.

## Disclaimer

This is a student analysis for learning purposes, based on public information and the author's own assumptions. It is not investment advice, and the author has no affiliation with DCC, KKR, Energy Capital Partners or any adviser to the transaction.

**Ecem Kaplan**, BSc Management with Finance, Warwick Business School
