# Electronics Markets Quarterly Brief, Q4 2026: the chip boom is price-led, and Japan's new fab capacity arrives from late 2027 to 2028

**[Read the brief (PDF, 3 pages)](https://albt-france.github.io/electronics-markets-quarterly-brief-case-study/report/electronics_market_brief_q4_2026.pdf)** · [Workbook](excel/electronics_market_brief.xlsx) · [Data](data/)

<sub>Repository copy: [report/electronics_market_brief_q4_2026.pdf](report/electronics_market_brief_q4_2026.pdf)</sub>

A quarterly market brief written the way a markets team briefs executives at a supplier to chip makers (here, an industrial-gas supplier): **what moved in Logic, Memory, Analog and O-S-D this quarter, which fab projects in Japan matter, and how exposed each one is to delay.**
Every figure comes from a public source read on 11 December 2026 (WSTS, SEMI, SEAJ, company releases, trade press) and is cited on the page. Nothing is simulated. Independent work, not affiliated with or endorsed by any company named.

## Five key messages
1. **Read volumes in equipment, not in revenue.** WSTS puts the 2026 chip market at **USD 1.80 tn (+127%)**, with memory **+345%** on "significant increases in average selling prices"; SEMI puts 2026 equipment sales at **USD 182 bn (+35%)**. Sales grow 2.3x, equipment 1.35x.
2. **Tool spending is shifting to memory**: DRAM equipment **+65%**, NAND **+56%**, foundry and logic **+23%** in 2026 (SEMI).
3. **Japan is a small sales region but a large build site**: **3.8%** of world chip sales in 2026 (5.6% in 2025), while Japan-made equipment sales reach **JPY 6.55 tn** in fiscal 2026 (+26%, SEAJ).
4. **The memory price shock spills into displays**: Japan-made FPD equipment falls **-5%** in fiscal 2026 as IT panels move to OLED later, then rises **+27%** in fiscal 2028 (SEAJ).
5. **Schedule risk is concentrated**: of five Japan projects scored on written rules, **Rapidus IIM-1 scores 4.4 / 5** (SRAM milestone reported missed; high-end AI output reported delayed to fiscal 2028); JASM Fab 1 scores 1.4.

![Brief, page 1](docs/brief_page1.png)

## What is in the repository
| Path | Content |
|---|---|
| `report/electronics_market_brief_q4_2026.pdf` | The brief: page 1 market memo, page 2 Japan fab tracker and risk score, page 3 sources and method |
| `excel/electronics_market_brief.xlsx` | Workbook with live formulas: market shares and growth, equipment, fab tracker, risk score (yellow cells are inputs: change a weight and the ranking moves), sources |
| `data/` | Source tables as published (`market_wsts.csv`, `equipment.csv`, `japan_fabs.csv`), scoring rules and scores with a reason for each (`risk_criteria.csv`, `risk_scores.csv`), `sources.csv` |
| `data/output/` | Derived tables and `checks.csv` (36 checks: growth rates recomputed, segments add up, every score follows a written rule, every project has a source, 3 pages) |
| `src/build.py` | One script: checks, charts, workbook, PDF |

## Method
- **Market**: WSTS Autumn 2026 forecast (1 Dec 2026) by product group and region. O-S-D adds discretes, optoelectronics and sensors. Shares and indices are computed from the published values; growth rates are recomputed and match the published ones.
- **Equipment**: SEMI year-end forecast (9 Dec 2026, calendar years, USD) and SEAJ July 2026 forecast (Japanese fiscal years, JPY). The two are never added together.
- **Fab tracker**: company releases first, trade press when the company has not published; an unconfirmed report is written as "reported".
- **Risk exposure score**: five criteria (schedule 30%, technology 20%, demand 20%, funding 20%, 2026 disruption 10%), each scored 1 to 5 by a written rule applied to public facts. A reading aid, not a credit opinion.
- **Limits**: forecasts move (WSTS raised 2026 by about USD 292 bn between spring and autumn); revenue is not volume and no public source gives wafer starts by fab; the Nikkei Asia article on Rapidus is paywalled and used through its headline and a published summary; photovoltaics is not covered in this issue.

AI-assisted workflow: I used Claude, mainly to write scripts faster and to search for sources. I drove the project: I chose the questions and sources, checked every figure against the original page and wrote the conclusions.

## How to re-run
Windows, Python 3.10+, Microsoft Edge (for the PDF):
```
pip install -r requirements.txt
python src/build.py
```

## Sources
WSTS, SEMI, SEAJ, TSMC, Kioxia and Air Liquide releases; TrendForce, SemiMedia, Tom's Hardware and a summary of Nikkei Asia, Bloomberg and Jiji reporting. Full list with links and dates: [data/sources.csv](data/sources.csv) and page 3 of the brief. Figures are quoted with attribution; WSTS, SEMI and SEAJ publications remain the property of their publishers.
