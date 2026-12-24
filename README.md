# CareDx: market size and what the share price expects

Two small models of CareDx (CDNA), as of 24 December 2026:

1. **How many tests can be sold?** US transplant rejection tests (kidney, heart, lung) and HPV cancer tests (NavDx), at the schedule Medicare covers.
2. **What does the share price need?** The revenue growth that makes $82.67 a fair price, and the share of that market it takes.

Open [`CareDx-TAM.xlsx`](CareDx-TAM.xlsx) first. `TAM` is the model, `Management case` compares it with CareDx's own market figure, and `Inputs` holds the data and links. Blue cells are inputs: type over them and everything else follows.

## Result

At $82.67, revenue has to grow about **23% a year for ten years**, from $512M to about $4.1B. If tests grow at that rate:

| | 2025 | 2026E | 2030E | 2033E | 2036E |
|---|---:|---:|---:|---:|---:|
| Transplant tests Medicare's schedule covers | 692,000 | 709,000 | 763,000 | 806,000 | 852,000 |
| Transplant tests CareDx needs | 200,000 | 248,000 | 487,000 | 809,000 | 1,342,000 |
| **Share of transplant tests** | **29%** | **35%** | **64%** | **100%** | **158%** |
| Cancer tests Medicare's schedule covers | 285,000 | 291,000 | 314,000 | 333,000 | 354,000 |
| Cancer tests CareDx needs | 42,000 | 64,000 | 126,000 | 209,000 | 346,000 |
| **Share of cancer tests** | **15%** | **22%** | **40%** | **63%** | **98%** |
| Whole market at full Medicare prices ($M) | 2,806 | 2,829 | 3,569 | 4,245 | 5,047 |
| **Share of the market in dollars** | **11%** | **15%** | **28%** | **44%** | **69%** |

The share in dollars is lower because CareDx collects about $1,550 per transplant test, while Medicare's price is $2,753 or more. Many tests are paid at less, or not at all.

## CareDx's own figure: $12.5B

CareDx puts its market at [$12.5B](https://s21.q4cdn.com/505754850/files/doc_financials/2026/q1/Q1-26-Earnings-Presentation.pdf) (Q1 2026 deck, pages 18 and 20), or ["more than $12 billion"](https://www.sec.gov/Archives/edgar/data/1217234/000121723426000038/naveris-pressrelease.htm) in its July 2026 press release. It does not show the calculation. The `Management case` sheet works backwards from those totals, at full Medicare prices, to the tests they would take.

| 2026 | CareDx ($M) | Medicare's schedule ($M) | Tests CareDx's figure takes | Tests on Medicare's schedule |
|---|---:|---:|---|---|
| Transplant tests | 6,000 | 2,306 | 4.6 a year for life, for 400,000 patients | 1.8 a year on average |
| Cancer follow-up tests | 1,500 | 523 | 31 per patient | 11 per patient |
| Cancer diagnosis tests | 3,000 | 0 | 63 per cancer found | Not covered |
| **All tests** | **10,500** | **2,829** | | |
| Cell therapy, blood cancers, software, patient services | 2,000 | Not modelled | | |

The cancer rows count throat and anal cancers, the two Medicare covers. If CareDx also counts gynecologic cancers, where it only plans to offer the test, follow-up comes to 20 tests per patient.

## Price growth is set high on purpose

Every price grows **3.9% a year** from 2027: 2.5% expected CPI plus 1.4% for healthcare.

| Period (November to November) | CPI, all items | CPI, medical care | Gap |
|---|---:|---:|---:|
| 1947-2026 | 3.4% | 4.9% | +1.4 points |
| 1986-2026 | 2.8% | 4.0% | +1.2 points |
| 2006-2026 | 2.6% | 2.8% | +0.2 points |
| 2016-2026 | 3.4% | 2.4% | -1.0 points |

The model uses the 1947-2026 gap, although medical care has risen more slowly than CPI over the last ten years. CareDx's own Medicare prices have not risen lately either: AlloMap is unchanged at $3,240, and AlloSure Kidney went from $2,841 to $2,753 in 2026 (the preliminary 2027 rate is $2,840).

With flat prices, the 2036 shares are 231% of transplant tests, 144% of cancer tests and 101% of the market in dollars. To see that, set both price inputs to zero.

## How the market is built

Tests in a year = new patients in each earlier year × share whose transplant still works (or whose cancer has not come back) × tests Medicare's schedule covers at that point.

- **Patients:** national transplant registry counts, and CDC counts of HPV cancers.
- **Transplant schedule:** 6 (kidney) or 12 (heart, lung) tests in year one, 4 a year in years two and three, 1 or 2 in years four and five, plus tests when rejection is suspected.
- **Cancer schedule:** 14 tests over five years for throat cancer, 16 for anal cancer.
- **Prices:** Medicare's own, applied to every patient. Heart uses AlloMap and AlloSure together ($5,993).

It counts every covered test for every patient, whoever sells it. Real use is well below that.

## How the 23% is found

[`expectations.py`](expectations.py) turns the share price into an enterprise value and solves for the growth rate that justifies it. It needs only Python: `python expectations.py`

- **Start:** $512M, the Q4 2026 guidance midpoint times four, without revenue from older tests.
- **Free cash flow margin:** rises to 20% of revenue in five years, after tax and stock pay.
- **Discount rate:** 12.4% (5.03% ten-year Treasury + peer beta of 1.60 × 4.62% equity risk premium).
- **After ten years:** 3% growth forever.

## What to be careful with

- These are judgments, not facts: the 20% margin, patient growth, tests in years four and five, and how often rejection is suspected.
- The 23% is applied to each product. CareDx also has a transplant pharmacy and software business (about $20M of revenue in Q3 2026), which would have to grow just as fast.
- NavDx's 2025 test count is an estimate from revenue. Heart and lung transplants for 2025 are estimates.
- New uses that Medicare does not cover today are left out. They would make the market bigger.

## Sources

Links are on the `Inputs` page of the workbook. The main ones: OPTN/SRTR, UNOS, USRDS, CDC, Medicare policy L40060 and article A58376, CareDx filings, BLS price indexes through FRED ([CPIAUCNS](https://fred.stlouisfed.org/series/CPIAUCNS), [CPIMEDNS](https://fred.stlouisfed.org/series/CPIMEDNS)) and the Philadelphia Fed's Survey of Professional Forecasters.

The detailed version, with bull and bear cases and the reasoning behind each input, is in [caredx-tam-models](https://github.com/ElRroRo/caredx-tam-models). To rebuild the workbook: `pip install -r requirements.txt`, then `python build_tam.py CareDx-TAM.xlsx`.

**This is not investment advice.** Code is under the MIT License; source data belongs to its publishers.
