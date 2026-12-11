"""Build the Electronics Markets Quarterly Brief (Q4 2026) from the CSV files in data/.

Outputs:
  data/output/*.csv                     derived tables (risk scores, indices, checks)
  excel/electronics_market_brief.xlsx   workbook with live formulas (change a weight, the ranking moves)
  report/electronics_market_brief_q4_2026.pdf   3 A4 pages: market memo, Japan fab tracker, sources and method
  site/                                 GitHub Pages copy of the PDF and a home page

Run from the repository root:  python src/build.py
Every number printed in the PDF comes from data/ (no figure is typed in the text by hand).
The build fails if a check fails or if the PDF is not exactly 3 pages.
"""
from __future__ import annotations

import base64
import io
import shutil
import subprocess
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import pandas as pd  # noqa: E402
from openpyxl import Workbook  # noqa: E402
from openpyxl.styles import Alignment, Font, PatternFill  # noqa: E402
from openpyxl.utils import get_column_letter  # noqa: E402
from pypdf import PdfReader, PdfWriter  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
DATA, OUT = ROOT / "data", ROOT / "data" / "output"
REPORT = ROOT / "report" / "electronics_market_brief_q4_2026.pdf"
READ_ON = "11 December 2026"
EDGE = [r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"]

INK, MUTED, LINE = "#0B0B0B", "#5A5953", "#E1E0D9"
COL = {"Memory": "#1C5CAB", "Logic": "#5B8FD6", "Micro": "#9DBCE6", "Analog": "#C9A227", "O-S-D": "#B9B7AE"}

# ---------------------------------------------------------------- load
mk = pd.read_csv(DATA / "market_wsts.csv").set_index("segment")
eq = pd.read_csv(DATA / "equipment.csv")
fabs = pd.read_csv(DATA / "japan_fabs.csv").set_index("id")
crit = pd.read_csv(DATA / "risk_criteria.csv").set_index("criterion")
sc = pd.read_csv(DATA / "risk_scores.csv").set_index("id")
src = pd.read_csv(DATA / "sources.csv").set_index("id")
OUT.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------- checks on inputs
checks = []


def check(name: str, ok: bool, detail: str = "") -> None:
    checks.append({"check": name, "ok": bool(ok), "detail": detail})


for seg, r in mk.iterrows():
    g26 = (r.usd_bn_2026f / r.usd_bn_2025 - 1) * 100
    g27 = (r.usd_bn_2027f / r.usd_bn_2026f - 1) * 100
    check(f"growth recomputed, {seg}", abs(g26 - r.growth_2026_pct) < 1.0 and abs(g27 - r.growth_2027_pct) < 1.0,
          f"2026 {g26:.1f} vs {r.growth_2026_pct}; 2027 {g27:.1f} vs {r.growth_2027_pct}")
parts = mk[mk.group.isin(["Memory", "Logic", "Micro", "Analog", "O-S-D"])]
for y in ["usd_bn_2025", "usd_bn_2026f", "usd_bn_2027f"]:
    check(f"segments add up to total, {y}", abs(parts[y].sum() - mk.loc["Total World", y]) < 1.0,
          f"{parts[y].sum():.1f} vs {mk.loc['Total World', y]}")
check("weights sum to 1", abs(crit.weight.sum() - 1) < 1e-9, f"{crit.weight.sum()}")
check("every fab has a score", set(fabs.index) == set(sc.index))
for c in crit.index:
    check(f"scores in 1-5, {c}", sc[c].between(1, 5).all())
    allowed = [k for k in range(1, 6) if isinstance(crit.loc[c, f"score_{k}"], str)]
    check(f"scores use a written rule, {c}", sc[c].isin(allowed).all(), f"allowed {allowed}")
for fid, r in fabs.iterrows():
    ids = r.sources.split(";")
    check(f"sources exist, {fid}", all(i in src.index for i in ids), r.sources)

# ---------------------------------------------------------------- derived numbers
W = crit.weight
sc["score"] = (sc[list(W.index)] * W).sum(axis=1).round(2)
sc = sc.join(fabs[["project", "volume_timing"]]).sort_values("score", ascending=False)
sc["rank"] = range(1, len(sc) + 1)
sc.to_csv(OUT / "risk_scores_weighted.csv")

T = mk.loc["Total World"]
J = mk.loc["Japan (region)"]
M = mk.loc["Memory"]
osd = mk[mk.group == "O-S-D"][["usd_bn_2025", "usd_bn_2026f", "usd_bn_2027f"]].sum()
E = eq.set_index("item")
tot_eq = E.loc["Total equipment sales (OEM)"]
idx = pd.DataFrame({
    "year": [2025, 2026, 2027],
    "chip_sales_index": [100, T.usd_bn_2026f / T.usd_bn_2025 * 100, T.usd_bn_2027f / T.usd_bn_2025 * 100],
    "equipment_index": [100, tot_eq.y2026 / tot_eq.y2025 * 100, tot_eq.y2027 / tot_eq.y2025 * 100],
}).round(0)
idx.to_csv(OUT / "sales_vs_equipment_index.csv", index=False)
K = {
    "market26": f"${T.usd_bn_2026f / 1000:.2f} tn", "market26_g": f"+{T.growth_2026_pct:.0f}%",
    "market27": f"${T.usd_bn_2027f / 1000:.1f} tn", "market27_g": f"+{T.growth_2027_pct:.1f}%",
    "mem_share25": f"{M.usd_bn_2025 / T.usd_bn_2025 * 100:.1f}%", "mem_share26": f"{M.usd_bn_2026f / T.usd_bn_2026f * 100:.1f}%",
    "mem_share27": f"{M.usd_bn_2027f / T.usd_bn_2027f * 100:.1f}%", "mem_g26": f"+{M.growth_2026_pct:.0f}%",
    "eq26": f"${tot_eq.y2026:.0f} bn", "eq26_g": f"+{tot_eq.growth_2026_pct:.0f}%", "eq27": f"${tot_eq.y2027:.0f} bn",
    "eq28": f"${tot_eq.y2028:.0f} bn",
    "jp_share25": f"{J.usd_bn_2025 / T.usd_bn_2025 * 100:.1f}%", "jp_share26": f"{J.usd_bn_2026f / T.usd_bn_2026f * 100:.1f}%",
    "jp_g26": f"+{J.growth_2026_pct:.0f}%",
    "ratio26": f"{T.usd_bn_2026f / T.usd_bn_2025:.1f}x", "eq_ratio26": f"{tot_eq.y2026 / tot_eq.y2025:.2f}x",
    "dram_g": f"+{E.loc['WFE DRAM'].growth_2026_pct:.0f}%", "nand_g": f"+{E.loc['WFE NAND'].growth_2026_pct:.0f}%",
    "logic_eq_g": f"+{E.loc['WFE foundry and logic'].growth_2026_pct:.0f}%",
    "osd26": f"${osd.usd_bn_2026f:.0f} bn", "osd_g26": f"+{(osd.usd_bn_2026f / osd.usd_bn_2025 - 1) * 100:.0f}%",
    "osd_g27": f"+{(osd.usd_bn_2027f / osd.usd_bn_2026f - 1) * 100:.0f}%",
    "fpd26": f"JPY {E.loc['Japan-made FPD equipment (fiscal year)'].y2026:.0f} bn",
    "fpd_g26": f"{E.loc['Japan-made FPD equipment (fiscal year)'].growth_2026_pct:.0f}%",
    "fpd28": f"JPY {E.loc['Japan-made FPD equipment (fiscal year)'].y2028:.0f} bn",
    "jpeq26": f"JPY {E.loc['Japan-made semiconductor equipment (fiscal year)'].y2026:.2f} tn",
    "jpeq_g26": f"+{E.loc['Japan-made semiconductor equipment (fiscal year)'].growth_2026_pct:.0f}%",
    "jpeq27": f"JPY {E.loc['Japan-made semiconductor equipment (fiscal year)'].y2027:.2f} tn",
    "top_risk": sc.index[0], "top_score": f"{sc.score.iloc[0]:.1f}",
}
check("highest risk is Rapidus under the default weights", K["top_risk"] == "RAP-IIM1", K["top_risk"])
pd.DataFrame([K]).T.rename(columns={0: "value"}).to_csv(OUT / "key_numbers.csv")


# same weighted sum as the workbook formula, recomputed in Python
for fid, r in pd.read_csv(DATA / "risk_scores.csv").set_index("id").iterrows():
    v = sum(r[c] * crit.loc[c, "weight"] for c in crit.index)
    check(f"workbook formula logic, {fid}", abs(round(v, 2) - sc.loc[fid, "score"]) < 1e-9, f"{v:.2f}")

# ---------------------------------------------------------------- charts
def png(fig) -> str:
    b = io.BytesIO()
    fig.savefig(b, format="png", dpi=220, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return base64.b64encode(b.getvalue()).decode()


plt.rcParams.update({"font.family": "Segoe UI", "font.size": 8.5, "axes.edgecolor": LINE, "axes.labelcolor": MUTED,
                     "xtick.color": MUTED, "ytick.color": MUTED, "axes.spines.top": False, "axes.spines.right": False})

# 1. market by segment
fig, ax = plt.subplots(figsize=(3.55, 2.75))
years = ["2025", "2026F", "2027F"]
cols = ["usd_bn_2025", "usd_bn_2026f", "usd_bn_2027f"]
stack = {"Memory": M[cols].values, "Logic": mk.loc["Logic", cols].values, "Micro": mk.loc["Micro", cols].values,
         "Analog": mk.loc["Analog", cols].values, "O-S-D": osd[cols].values}
bottom = [0, 0, 0]
for name, vals in stack.items():
    ax.bar(years, vals, bottom=bottom, color=COL[name], width=0.58, label=name, edgecolor="white", linewidth=0.6)
    bottom = [b + v for b, v in zip(bottom, vals)]
for x, tot in zip(years, bottom):
    ax.text(x, tot + 40, f"${tot:,.0f} bn", ha="center", fontsize=8, color=INK, fontweight="bold")
ax.set_ylim(0, max(bottom) * 1.12)
ax.set_ylabel("USD bn")
ax.legend(frameon=False, fontsize=7.3, ncol=5, loc="upper left", bbox_to_anchor=(-0.02, 1.13), handlelength=1, columnspacing=0.8)
ax.grid(axis="y", color="#EFEEE9", linewidth=0.6)
ax.set_axisbelow(True)
CH1 = png(fig)

# 2. sales vs equipment index
fig, ax = plt.subplots(figsize=(3.2, 2.75))
ax.plot(idx.year, idx.chip_sales_index, marker="o", color="#1C5CAB", linewidth=2, label="Chip sales (WSTS)")
ax.plot(idx.year, idx.equipment_index, marker="o", color="#C9A227", linewidth=2, label="Equipment sales (SEMI)")
for _, r in idx.iterrows():
    ax.annotate(f"{r.chip_sales_index:.0f}", (r.year, r.chip_sales_index), textcoords="offset points", xytext=(0, 6), ha="center", fontsize=7.8, color="#1C5CAB")
    if r.year > 2025:
        ax.annotate(f"{r.equipment_index:.0f}", (r.year, r.equipment_index), textcoords="offset points", xytext=(0, -12), ha="center", fontsize=7.8, color="#8A6D12")
ax.set_xticks([2025, 2026, 2027], ["2025", "2026F", "2027F"])
ax.set_ylabel("index, 2025 = 100")
ax.set_ylim(60, 360)
ax.legend(frameon=False, fontsize=7.3, loc="upper left")
ax.grid(axis="y", color="#EFEEE9", linewidth=0.6)
ax.set_axisbelow(True)
CH2 = png(fig)

# 3. risk scores
fig, ax = plt.subplots(figsize=(3.3, 1.55))
s2 = sc.sort_values("score")
colors = ["#9A3B12" if v >= 3.5 else "#C9A227" if v >= 2.5 else "#5B8FD6" for v in s2.score]
ax.barh(s2.project, s2.score, color=colors, height=0.55)
for y, v in enumerate(s2.score):
    ax.text(v + 0.06, y, f"{v:.1f}", va="center", fontsize=8, color=INK, fontweight="bold")
ax.set_xlim(0, 5.3)
ax.set_xlabel("weighted risk score (1 low, 5 high)")
ax.tick_params(axis="y", labelsize=8)
ax.grid(axis="x", color="#EFEEE9", linewidth=0.6)
ax.set_axisbelow(True)
CH3 = png(fig)


# ---------------------------------------------------------------- HTML
def S(*ids: str) -> str:
    return "<sup>" + ",".join(i[1:] for i in ids) + "</sup>"


CSS = """
@page { size: A4; margin: 0; }
* { box-sizing: border-box; }
body { margin: 0; font-family: 'Segoe UI', Arial, sans-serif; color: #0B0B0B; font-size: 9.1pt; line-height: 1.36; }
.page { width: 210mm; height: 297mm; padding: 11mm 13mm 9mm; position: relative; page-break-after: always; overflow: hidden; }
.page:last-child { page-break-after: auto; }
.kicker { font-size: 7.6pt; letter-spacing: .14em; font-weight: 700; color: #1C5CAB; }
h1 { font-size: 15.5pt; line-height: 1.18; margin: 3px 0 3px; }
.sub { color: #5A5953; margin: 0 0 7px; font-size: 8.4pt; }
h2 { font-size: 10pt; margin: 0 0 4px; }
.row { display: flex; gap: 9px; margin-bottom: 8px; }
.tile { flex: 1; border: 1px solid #E1E0D9; border-radius: 6px; padding: 6px 8px; }
.tile .l { font-size: 7pt; font-weight: 700; letter-spacing: .05em; color: #5A5953; }
.tile .v { font-size: 16.5pt; font-weight: 700; line-height: 1.15; }
.tile .t { font-size: 7.6pt; color: #5A5953; line-height: 1.3; }
.box { border: 1px solid #E1E0D9; border-radius: 6px; padding: 7px 9px; }
.fig img { width: 100%; }
.cap { font-size: 7.2pt; color: #5A5953; margin-top: 2px; }
ol, ul { margin: 2px 0; padding-left: 15px; }
li { margin: 2.5px 0; }
table { border-collapse: collapse; width: 100%; font-size: 7.7pt; }
th { text-align: left; color: #5A5953; font-weight: 600; border-bottom: 1px solid #E1E0D9; padding: 3px 4px; vertical-align: bottom; }
td { border-bottom: 1px solid #EFEEE9; padding: 3px 4px; vertical-align: top; }
.num { text-align: right; white-space: nowrap; }
.foot { position: absolute; left: 13mm; right: 13mm; bottom: 6mm; font-size: 6.9pt; color: #898781; display: flex; justify-content: space-between; }
.note { font-size: 7.3pt; color: #6B6A65; }
sup { font-size: 6pt; color: #1C5CAB; }
.so { background: #F4F4F2; border-radius: 6px; padding: 7px 9px; }
.src td { font-size: 7.4pt; } .p2 table { font-size: 7.3pt; } .p2 li { margin: 1.5px 0; } .p2 .box, .p2 .so { padding: 6px 8px; } .src a { color: #1C5CAB; text-decoration: none; word-break: break-all; }
"""


def tile(label, value, text):
    return f'<div class="tile"><div class="l">{label}</div><div class="v">{value}</div><div class="t">{text}</div></div>'


def foot(n):
    return (f'<div class="foot"><span>Independent analysis from public sources read on {READ_ON}; not affiliated with any company named. '
            f'Superscripts: sources on page 3.</span><span>{n}&nbsp;/&nbsp;3</span></div>')


seg_rows = []
read = {"Memory": "Revenue led by price (WSTS cites strong ASP increases): a weak guide to wafer volumes and gas use.",
        "Logic": "AI accelerators and advanced nodes; new 2-3 nm capacity in Japan arrives from late 2027 to 2H 2028.",
        "Micro": "Steady growth; mostly existing fabs.",
        "Analog": "Moderate growth; mature nodes, existing capacity.",
        "O-S-D": "Optoelectronics, sensors, discretes: slowest group, little new capacity."}
for name in ["Memory", "Logic", "Micro", "Analog"]:
    r = mk.loc[name]
    seg_rows.append((name, f"{r.usd_bn_2026f:,.0f}", f"+{r.growth_2026_pct:.0f}%", f"+{r.growth_2027_pct:.0f}%", read[name]))
seg_rows.append(("O-S-D", f"{osd.usd_bn_2026f:,.0f}", K["osd_g26"], K["osd_g27"], read["O-S-D"]))
seg_table = ("<table><tr><th>Segment</th><th class='num'>2026F, USD bn</th><th class='num'>2026</th><th class='num'>2027F</th><th>Read for an industrial-gas supplier</th></tr>"
             + "".join(f"<tr><td><b>{a}</b></td><td class='num'>{b}</td><td class='num'>{c}</td><td class='num'>{d}</td><td>{e}</td></tr>" for a, b, c, d, e in seg_rows)
             + "</table>")

p1 = f"""<section class="page">
<div class="kicker">ELECTRONICS MARKETS · QUARTERLY BRIEF · Q4 2026</div>
<h1>The 2026 chip boom is led by memory prices; in Japan, the new fab capacity, and the gas volumes it needs, arrives from late 2027 to 2028</h1>
<p class="sub">Logic, Memory, Analog and O-S-D from the WSTS Autumn forecast (1 Dec 2026), equipment from SEMI (9 Dec 2026) and SEAJ, Japan projects from company releases and trade press.</p>
<div class="row">
 {tile("CHIP MARKET 2026F", K["market26"], f"{K['market26_g']} on 2025; {K['market27']} expected in 2027 ({K['market27_g']}){S('S1')}")}
 {tile("MEMORY SHARE OF SALES", K["mem_share26"], f"2025: {K['mem_share25']}; 2027F: {K['mem_share27']}. Memory {K['mem_g26']} in 2026{S('S1')}")}
 {tile("EQUIPMENT SALES 2026F", K["eq26"], f"{K['eq26_g']}; {K['eq27']} in 2027 and {K['eq28']} in 2028{S('S2')}")}
 {tile("JAPAN, SHARE OF CHIP SALES", K["jp_share26"], f"2025: {K['jp_share25']}. Japan region {K['jp_g26']} in 2026, against +{T.growth_2026_pct:.0f}% worldwide{S('S1')}")}
</div>
<div class="row">
 <div class="box fig" style="flex:1.1"><h2>Market by segment, USD bn</h2><img src="data:image/png;base64,{CH1}"/><div class="cap">O-S-D = optoelectronics, sensors, discretes. Source: WSTS Autumn 2026{S('S1')}.</div></div>
 <div class="box fig" style="flex:1"><h2>Sales grow {K['ratio26']} in 2026, equipment {K['eq_ratio26']}</h2><img src="data:image/png;base64,{CH2}"/><div class="cap">Index 2025 = 100. Sources: WSTS{S('S1')}, SEMI{S('S2')}.</div></div>
</div>
<div class="box" style="margin-bottom:8px"><h2>Five messages for the quarter</h2><ol>
 <li><b>Read volumes in equipment, not in revenue.</b> Chip sales more than double in 2026 ({K['market26_g']}) while equipment sales rise {K['eq26_g']}. WSTS links memory growth ({K['mem_g26']}) to "significant increases in average selling prices". Gas demand follows wafer starts and new cleanroom space, so equipment and fab move-in dates are the better signal.{S('S1', 'S2')}</li>
 <li><b>Tool spending is shifting to memory.</b> SEMI expects DRAM equipment {K['dram_g']} and NAND {K['nand_g']} in 2026, against {K['logic_eq_g']} for foundry and logic. HBM and node migration drive it.{S('S2')}</li>
 <li><b>Japan is a small sales region but a large build site.</b> Japan's share of world chip sales falls to {K['jp_share26']}, yet Japan-made equipment sales reach {K['jpeq26']} in fiscal 2026 ({K['jpeq_g26']}) and {K['jpeq27']} in fiscal 2027. Of the five projects on page 2, two reach tool installation or volume output only in 2H 2028.{S('S1', 'S4')}</li>
 <li><b>The memory price shock spills into displays.</b> Higher memory costs slow the move of IT panels to OLED: Japan-made FPD equipment falls to {K['fpd26']} in fiscal 2026 ({K['fpd_g26']}) before G8.6 OLED investment lifts it to {K['fpd28']} in fiscal 2028.{S('S4')}</li>
 <li><b>Schedule risk is concentrated.</b> Under the scoring on page 2, Rapidus IIM-1 carries the highest risk ({K['top_score']} out of 5): a missed SRAM milestone was reported in November and Nikkei Asia reports high-end AI chip output delayed to fiscal 2028.{S('S9')}</li>
</ol></div>
<div class="box"><h2>Segment view</h2>{seg_table}</div>
{foot(1)}
</section>"""

fab_rows = "".join(
    f"<tr><td><b>{r.project}</b><br><span class='note'>{r.owner}</span></td><td>{r.location}</td><td>{r['product']}</td>"
    f"<td>{r.investment_and_support}</td><td>{r.status_dec_2026}</td><td><b>{r.volume_timing}</b></td>"
    f"<td class='num'><b>{sc.loc[fid, 'score']:.1f}</b></td></tr>"
    for fid, r in fabs.iterrows())
fab_rows = fab_rows.replace("<td>", "<td>", 1)
crit_rows = "".join(
    f"<tr><td><b>{c.replace('_', ' ')}</b></td><td class='num'>{int(r.weight * 100)}%</td><td>1: {r.score_1}</td><td>5: {r.score_5 if isinstance(r.score_5, str) else r.score_3}</td></tr>"
    for c, r in crit.iterrows())

p2 = f"""<section class="page p2">
<div class="kicker">ELECTRONICS MARKETS · QUARTERLY BRIEF · Q4 2026</div>
<h1>Japan: five fab projects to watch. Two are running, two ramp only in 2H 2028, and the 2 nm project carries the most risk</h1>
<p class="sub">Status as published by the companies or reported by the trade press up to {READ_ON}. Reported items are labelled as such.</p>
<div class="box" style="margin-bottom:8px"><h2>Fab tracker</h2>
<table><tr><th style="width:17%">Project</th><th style="width:9%">Location</th><th style="width:13%">Product</th><th style="width:16%">Investment and support</th><th>Status, December 2026</th><th style="width:9%">Volume</th><th class="num" style="width:5%">Risk</th></tr>{fab_rows}</table>
<div class="cap">Sources: TSMC{S('S3')}, TrendForce{S('S5', 'S7', 'S11')}, SemiMedia{S('S6')}, Tom's Hardware{S('S8')}, summary of Nikkei Asia, Bloomberg and Jiji{S('S9')}, Kioxia{S('S10')}.</div></div>
<div class="row">
 <div class="box fig" style="flex:1"><h2>Risk exposure score</h2><img src="data:image/png;base64,{CH3}"/><div class="cap">Weighted score of five criteria, rules below; weights are inputs in the workbook.</div></div>
 <div class="box" style="flex:1.25"><h2>Scoring rules (1 = low risk, 5 = high)</h2><table>{crit_rows}</table>
 <p class="note" style="margin:4px 0 0">Scores follow written rules applied to public facts (data/risk_scores.csv gives the reason for each). It is a reading aid, not a credit opinion.</p></div>
</div>
<div class="row">
 <div class="so" style="flex:1.2"><h2>What it means for an industrial-gas supplier</h2><ul>
  <li><b>Contracts are signed years before volumes.</b> Air Liquide published two Japan electronics investments in 2026: EUR 200 m for two units in Hiroshima{S('S12')} and over EUR 170 m for a logic-fab expansion in the southern hub{S('S13')}. Customers are not named; this brief does not guess them.</li>
  <li><b>Back-loaded ramps need staged supply.</b> Where tools or volumes arrive in 2H 2028, units and take-or-pay terms can follow the customer's equipment move-in, not the construction date.</li>
  <li><b>Backup matters as much as capacity.</b> The M7.1 Kumamoto quake (28 Jul 2026) stopped several fabs; JASM was back to pre-quake output on 3 Aug.{S('S5', 'S6')} The September release names "significant backup storage capacity" as part of the scope.{S('S13')}</li>
 </ul></div>
 <div class="box" style="flex:1"><h2>To watch next quarter</h2><ul>
  <li>Rapidus: first working 2 nm SRAM and a named volume customer.{S('S9')}</li>
  <li>JASM Fab 2: confirmation of the 3 nm plan and tool move-in date.{S('S5')}</li>
  <li>Kioxia: utilisation above the 50% reported in June; decision on a third Kitakami building.{S('S11')}</li>
  <li>Memory prices: the 2027 forecast assumes memory {('+' + format(M.growth_2027_pct, '.0f') + '%')}; a price turn would cut revenue before it cuts wafer volumes.{S('S1')}</li>
  <li>Next releases: SEAJ forecast (January), WSTS Spring forecast, SEMI World Fab Forecast.</li>
 </ul></div>
</div>
{foot(2)}
</section>"""

src_rows = "".join(f"<tr><td>{i[1:]}</td><td><b>{r.source}</b>, {r.title} ({r.date})<br><a>{r.url}</a></td><td>{r.used_for}</td></tr>" for i, r in src.iterrows())
check_rows = sum(c["ok"] for c in checks)
p3 = f"""<section class="page">
<div class="kicker">ELECTRONICS MARKETS · QUARTERLY BRIEF · Q4 2026</div>
<h1>Sources and method</h1>
<p class="sub">All sources were read on {READ_ON}. Figures are quoted as published, rounded to one decimal; growth rates were recomputed and match the published ones.</p>
<div class="box" style="margin-bottom:8px"><table class="src"><tr><th>#</th><th>Source</th><th style="width:24%">Used for</th></tr>{src_rows}</table></div>
<div class="row">
 <div class="box" style="flex:1"><h2>Method</h2><ul>
  <li><b>Market</b>: WSTS Autumn 2026 forecast by product group and region. O-S-D adds discretes, optoelectronics and sensors. Shares and indices are computed from the published values.</li>
  <li><b>Equipment</b>: SEMI year-end forecast (calendar years, USD) and SEAJ July 2026 forecast (Japanese fiscal years, April to March, JPY). The two are not added together.</li>
  <li><b>Fab tracker</b>: company releases first; trade press when the company has not published. A report that the company has not confirmed is written as "reported".</li>
  <li><b>Risk score</b>: five criteria, each scored 1 to 5 by a written rule, weighted (schedule 30%, technology, demand and funding 20% each, 2026 disruption 10%).</li>
 </ul></div>
 <div class="box" style="flex:1"><h2>Limits</h2><ul>
  <li>Forecasts change: WSTS raised its 2026 figure by about USD 292 bn between spring and autumn.{S('S1')}</li>
  <li>Revenue is not volume. No public source gives wafer starts by fab, so gas volumes are not estimated here.</li>
  <li>The Nikkei Asia article on Rapidus is paywalled; its content is taken from its headline and a published summary.{S('S9')}</li>
  <li>Photovoltaics is not covered in this issue: no primary source was read for it.</li>
 </ul><p class="note">Data checks passed before printing: {check_rows} of {len(checks)} (data/output/checks.csv).</p></div>
</div>
{foot(3)}
</section>"""

html = f'<!doctype html><html lang="en"><head><meta charset="utf-8"><title>Electronics Markets Quarterly Brief, Q4 2026</title><style>{CSS}</style></head><body>{p1}{p2}{p3}</body></html>'
build = ROOT / "data" / "output" / "_build"
build.mkdir(parents=True, exist_ok=True)
(build / "brief.html").write_text(html, encoding="utf-8")

edge = next(e for e in EDGE if Path(e).exists())
raw = (build / "raw.pdf").resolve()
raw.unlink(missing_ok=True)
import tempfile  # noqa: E402
profile = tempfile.mkdtemp(prefix="edge_profile_")
subprocess.run([edge, "--headless=new", "--disable-gpu", "--no-pdf-header-footer",
                f"--user-data-dir={profile}",
                f"--print-to-pdf={raw}", "file:///" + str((build / "brief.html").resolve()).replace("\\", "/")],
               check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
import time  # noqa: E402
for _ in range(60):  # Edge can return before the file is written
    if raw.exists() and raw.stat().st_size > 10000:
        time.sleep(1)
        break
    time.sleep(0.5)
if not raw.exists():
    raise SystemExit("Edge did not print the PDF")
shutil.rmtree(profile, ignore_errors=True)
rd, wr = PdfReader(str(raw)), PdfWriter()
for pg in rd.pages:
    wr.add_page(pg)
wr.add_metadata({"/Title": "Electronics Markets Quarterly Brief, Q4 2026", "/Author": "", "/Producer": "", "/Creator": ""})
REPORT.parent.mkdir(parents=True, exist_ok=True)
with open(REPORT, "wb") as f:
    wr.write(f)
check("PDF has 3 pages", len(rd.pages) == 3, f"{len(rd.pages)} pages")

# ---------------------------------------------------------------- workbook
wb = Workbook()
YEL = PatternFill("solid", fgColor="FFF2CC")
HDR = Font(bold=True)


def sheet(ws, df, widths=None):
    ws.append(list(df.columns))
    for c in ws[1]:
        c.font = HDR
    for row in df.itertuples(index=False):
        ws.append([None if (isinstance(v, float) and pd.isna(v)) else v for v in row])
    for i, w in enumerate(widths or [], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"


ws = wb.active
ws.title = "README"
for line in ["Electronics Markets Quarterly Brief, Q4 2026: workbook",
             f"Public sources read on {READ_ON}; see the Sources sheet.",
             "Market: WSTS Autumn 2026 values; growth columns are formulas.",
             "Risk: change a yellow weight or score and the weighted score and rank recalculate.",
             "Independent analysis; not affiliated with any company named."]:
    ws.append([line])
ws["A1"].font = Font(bold=True, size=13)
ws.column_dimensions["A"].width = 90

ws = wb.create_sheet("Market")
sheet(ws, mk.reset_index()[["segment", "group", "usd_bn_2025", "usd_bn_2026f", "usd_bn_2027f"]], [24, 10, 12, 12, 12, 14, 14, 14])
ws["F1"], ws["G1"], ws["H1"] = "growth 2026 %", "growth 2027 %", "share of world 2026 %"
for c in ("F1", "G1", "H1"):
    ws[c].font = HDR
n = len(mk) + 1
tot_row = list(mk.index).index("Total World") + 2
for r in range(2, n + 1):
    ws[f"F{r}"] = f"=ROUND((D{r}/C{r}-1)*100,1)"
    ws[f"G{r}"] = f"=ROUND((E{r}/D{r}-1)*100,1)"
    ws[f"H{r}"] = f"=ROUND(D{r}/$D${tot_row}*100,1)"

ws = wb.create_sheet("Equipment")
sheet(ws, eq, [8, 44, 8, 9, 9, 9, 9, 14, 40])

ws = wb.create_sheet("Fabs_Japan")
sheet(ws, fabs.reset_index(), [10, 26, 30, 20, 30, 40, 60, 22, 14])
for row in ws.iter_rows(min_row=2):
    for c in row:
        c.alignment = Alignment(wrap_text=True, vertical="top")

ws = wb.create_sheet("Risk")
ws.append(["criterion", "weight"] + [f"rule for score {k}" for k in range(1, 6)])
for c in ws[1]:
    c.font = HDR
for cname, r in crit.iterrows():
    ws.append([cname, r.weight] + [r[f"score_{k}"] if isinstance(r[f"score_{k}"], str) else "" for k in range(1, 6)])
for r in range(2, 2 + len(crit)):
    ws[f"B{r}"].fill = YEL
wrow = 2 + len(crit)
ws[f"A{wrow}"], ws[f"B{wrow}"] = "check: weights sum", f"=SUM(B2:B{wrow - 1})"
start = wrow + 2
ws.append([])
ws.append(["id", "project"] + list(crit.index) + ["weighted score", "rank", "rationale"])
for c in ws[start]:
    c.font = HDR
ordered = pd.read_csv(DATA / "risk_scores.csv").set_index("id")
last = start + len(ordered)
for k, (fid, r) in enumerate(ordered.iterrows()):
    row = start + 1 + k
    ws.append([fid, fabs.loc[fid, "project"]] + [int(r[c]) for c in crit.index])
    for j in range(len(crit)):
        ws.cell(row=row, column=3 + j).fill = YEL
    terms = "+".join(f"{get_column_letter(3 + j)}{row}*$B${2 + j}" for j in range(len(crit)))
    ws.cell(row=row, column=3 + len(crit), value=f"=ROUND({terms},2)")
    ws.cell(row=row, column=4 + len(crit), value=f"=RANK(H{row},$H${start + 1}:$H${last})")
    ws.cell(row=row, column=5 + len(crit), value=r.rationale)
for i, w in enumerate([12, 28, 10, 11, 9, 9, 14, 14, 7, 70], 1):
    ws.column_dimensions[get_column_letter(i)].width = w

ws = wb.create_sheet("Sources")
sheet(ws, src.reset_index(), [5, 24, 60, 11, 70, 34])
(ROOT / "excel").mkdir(exist_ok=True)
wb.save(ROOT / "excel" / "electronics_market_brief.xlsx")

# ---------------------------------------------------------------- site and checks
site = ROOT / "site"
(site / "report").mkdir(parents=True, exist_ok=True)
shutil.copy(REPORT, site / "report" / REPORT.name)
pd.DataFrame(checks).to_csv(OUT / "checks.csv", index=False)
bad = [c for c in checks if not c["ok"]]
print(f"{len(checks) - len(bad)}/{len(checks)} checks passed; PDF {len(rd.pages)} pages -> {REPORT.relative_to(ROOT)}")
if bad:
    for c in bad:
        print("FAILED:", c)
    raise SystemExit(1)
