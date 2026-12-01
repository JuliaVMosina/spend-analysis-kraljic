"""
Spend Analysis & Kraljic Category Strategy — builds the Excel model with live formulas.
Julia Mosina · 2026 · all data synthetic (NDA-safe).

Run generate_data.py first. Then run this script, then recalculate in Excel
(the formulas have no cached values until Excel opens the file).
"""
import os

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, BubbleChart, LineChart, Reference, Series
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(__file__)
P = os.path.join(HERE, "..", "data", "processed")
OUT = os.path.join(HERE, "..", "Spend_Analysis_Kraljic.xlsx")

fact = pd.read_csv(os.path.join(P, "fact_spend.csv"), parse_dates=["invoice_date"])
sup = pd.read_csv(os.path.join(P, "dim_supplier.csv"))
cat = pd.read_csv(os.path.join(P, "dim_category.csv"))
fact = fact.merge(sup[["supplier_id", "supplier_name"]], on="supplier_id").merge(
    cat[["category_id", "category"]], on="category_id").sort_values(["invoice_date", "invoice_id"])

F = "Arial"
BLUE = Font(name=F, color="0000FF")
BLACK = Font(name=F, color="000000")
GREEN = Font(name=F, color="008000")
BOLD = Font(name=F, bold=True)
GREY = Font(name=F, color="64748B")
NOTE = Font(name=F, italic=True, color="64748B")
TITLE = Font(name=F, bold=True, size=14, color="1A4A9A")
HEAD = Font(name=F, bold=True, color="FFFFFF")
HEAD_FILL = PatternFill("solid", fgColor="1A4A9A")
KEY_FILL = PatternFill("solid", fgColor="FFFF00")
TOTAL_FILL = PatternFill("solid", fgColor="E8F1F5")
THIN = Side(style="thin", color="D5DDE3")
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
EUR0 = '€#,##0;(€#,##0);-'
EURK = '€#,##0,"k";(€#,##0,"k");-'
EURM = '€#,##0.0,,"M";(€#,##0.0,,"M");-'
PCT = '0.0%;(0.0%);-'
PCT0 = '0%;(0%);-'
INT = '#,##0;(#,##0);-'
DEC = '0.00'
QUADS = ["Strategic", "Leverage", "Bottleneck", "Non-critical"]
QCOL = {"Strategic": "1A4A9A", "Leverage": "0F766E", "Bottleneck": "B91C1C", "Non-critical": "94A3B8"}

wb = Workbook()


def header(ws, row, labels):
    for i, lbl in enumerate(labels, 1):
        c = ws.cell(row=row, column=i, value=lbl)
        c.font, c.fill, c.border = HEAD, HEAD_FILL, BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 40


def setw(ws, widths):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def put(ws, ref, value, font=BLACK, fmt=None, fill=None, border=True, wrap=False):
    c = ws[ref]
    c.value = value
    c.font = font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if border:
        c.border = BOX
    if wrap:
        c.alignment = Alignment(wrap_text=True, vertical="top")
    return c


def titles(ws, title, sub):
    ws["A1"] = title; ws["A1"].font = TITLE
    ws["A2"] = sub; ws["A2"].font = NOTE


# =========================================================== Assumptions
a = wb.active
a.title = "Assumptions"
setw(a, [46, 14, 74])
titles(a, "Assumptions — edit blue cells",
       "Blue = input you can change · Black = formula · Green = link to another sheet · Yellow = key assumption")
header(a, 4, ["Assumption", "Value", "Note"])
ASSUMP = [  # key, label, value, fmt, note, key-assumption
    ("year", "Analysis year", 2025, '0', "Spend year used for the analysis; 2024 is used for growth", False),
    ("thr", "Kraljic threshold (both axes, scale 1–5)", 3, DEC, "Above = high profit impact / high supply risk", True),
    ("w_spend", "Profit impact weight: spend band", 0.7, PCT0, "Financial weight of the category", False),
    ("w_crit", "Profit impact weight: criticality", 0.3, PCT0, "Impact on the product / business if the category fails", False),
    ("w_conc", "Supply risk weight: market concentration", 0.30, PCT0, "Few capable suppliers in the market", False),
    ("w_switch", "Supply risk weight: switching cost", 0.25, PCT0, "Qualification, tooling, certification needed to change supplier", False),
    ("w_lead", "Supply risk weight: lead-time risk", 0.20, PCT0, "Long or unstable lead times, allocation", False),
    ("w_geo", "Supply risk weight: geographic risk", 0.15, PCT0, "Distance, single region, trade / logistics disruption", False),
    ("w_vol", "Supply risk weight: price volatility", 0.10, PCT0, "Commodity-driven prices (memory, freight)", False),
    ("b5", "Spend band 5 if share of spend above", 0.05, PCT, "Spend bands turn spend share into a 1–5 score", False),
    ("b4", "Spend band 4 if share of spend above", 0.025, PCT, "", False),
    ("b3", "Spend band 3 if share of spend above", 0.015, PCT, "", False),
    ("b2", "Spend band 2 if share of spend above", 0.0075, PCT, "Below = band 1", False),
    ("r_Strategic", "Savings rate: Strategic (LTA, value engineering)", 0.02, PCT, "Partnership levers, not price pressure", True),
    ("r_Leverage", "Savings rate: Leverage (tender, consolidation)", 0.06, PCT, "Competitive tender with volume bundling", True),
    ("r_Bottleneck", "Savings rate: Bottleneck (secure supply)", 0.0, PCT, "Goal is continuity, not savings", False),
    ("r_Non-critical", "Savings rate: Non-critical (simplify, fewer suppliers)", 0.04, PCT, "Catalogues, frameworks, fewer suppliers", True),
    ("mav", "Price gap of off-contract vs contract spend", 0.05, PCT, "Saving when maverick spend moves onto contracts", True),
    ("terms", "Target payment terms (days)", 60, '0', "Suppliers below target are renegotiated to this", True),
    ("tail", "Tail supplier threshold (annual spend, EUR)", 50000, EUR0, "Suppliers below this are 'tail spend'", False),
]
A = {}
for i, (key, lbl, val, fmt, note, isk) in enumerate(ASSUMP, start=5):
    put(a, f"A{i}", lbl)
    put(a, f"B{i}", val, BLUE, fmt, KEY_FILL if isk else None)
    put(a, f"C{i}", note, GREY)
    A[key] = f"Assumptions!$B${i}"

# =========================================================== Spend Data
d = wb.create_sheet("Spend Data")
setw(d, [12, 12, 7, 9, 30, 9, 30, 18, 14, 11, 10])
titles(d, "Spend data — invoice lines 2024–2025", "Synthetic invoice lines (NDA-safe). Source table for every formula in the model.")
header(d, 4, ["Invoice", "Date", "Year", "Supplier ID", "Supplier", "Cat. ID", "Category", "Business unit",
              "Amount (EUR)", "On contract", "PO backed"])
r0 = 5
for i, row in enumerate(fact.itertuples(), start=r0):
    d.cell(row=i, column=1, value=row.invoice_id)
    c = d.cell(row=i, column=2, value=row.invoice_date.date()); c.number_format = "yyyy-mm-dd"
    d.cell(row=i, column=3, value=int(row.invoice_date.year))
    d.cell(row=i, column=4, value=row.supplier_id)
    d.cell(row=i, column=5, value=row.supplier_name)
    d.cell(row=i, column=6, value=row.category_id)
    d.cell(row=i, column=7, value=row.category)
    d.cell(row=i, column=8, value=row.business_unit)
    c = d.cell(row=i, column=9, value=float(row.amount_eur)); c.number_format = '#,##0.00'
    d.cell(row=i, column=10, value=row.on_contract)
    d.cell(row=i, column=11, value=row.po_backed)
rN = r0 + len(fact) - 1
for row in d.iter_rows(min_row=r0, max_row=rN, max_col=11):
    for c in row:
        c.font = Font(name=F, size=9)
d.auto_filter.ref = f"A4:K{rN}"
D_YEAR, D_SUP, D_CAT, D_BU = (f"'Spend Data'!${c}${r0}:${c}${rN}" for c in "CDFH")
D_AMT, D_ONC, D_PO = (f"'Spend Data'!${c}${r0}:${c}${rN}" for c in "IJK")
YR = A["year"]

# =========================================================== Suppliers
s = wb.create_sheet("Suppliers")
setw(s, [9, 32, 9, 28, 11, 9, 11, 11, 15, 15, 15, 15])
titles(s, "Supplier master", "Spend by supplier and working-capital effect of moving payment terms to the target.")
header(s, 4, ["ID", "Supplier", "Cat. ID", "Category", "Country", "Region", "Payment terms (days)",
              "Framework agreement", "Spend analysis year", "Spend previous year", "Off-contract spend",
              "Working capital release"])
cname = dict(zip(cat.category_id, cat.category))
s0 = 5
for i, row in enumerate(sup.itertuples(), start=s0):
    put(s, f"A{i}", row.supplier_id); put(s, f"B{i}", row.supplier_name); put(s, f"C{i}", row.category_id)
    put(s, f"D{i}", cname[row.category_id]); put(s, f"E{i}", row.country); put(s, f"F{i}", row.region)
    put(s, f"G{i}", int(row.payment_terms_days), fmt='0'); put(s, f"H{i}", row.framework_agreement)
    put(s, f"I{i}", f"=SUMIFS({D_AMT},{D_SUP},$A{i},{D_YEAR},{YR})", fmt=EUR0)
    put(s, f"J{i}", f"=SUMIFS({D_AMT},{D_SUP},$A{i},{D_YEAR},{YR}-1)", fmt=EUR0)
    put(s, f"K{i}", f'=SUMIFS({D_AMT},{D_SUP},$A{i},{D_YEAR},{YR},{D_ONC},"No")', fmt=EUR0)
    put(s, f"L{i}", f"=IF($G{i}<{A['terms']},$I{i}*({A['terms']}-$G{i})/365,0)", fmt=EUR0)
sN = s0 + len(sup) - 1
tr = sN + 1
put(s, f"A{tr}", "Total", BOLD, fill=TOTAL_FILL)
for col in "BCDEFGH":
    put(s, f"{col}{tr}", None, fill=TOTAL_FILL)
for col in "IJKL":
    put(s, f"{col}{tr}", f"=SUM({col}{s0}:{col}{sN})", BOLD, EUR0, TOTAL_FILL)
put(s, f"G{tr}", f"=SUMPRODUCT(G{s0}:G{sN},I{s0}:I{sN})/I{tr}", BOLD, '0" d"', TOTAL_FILL)
put(s, f"H{tr}", "← spend-weighted", GREY, fill=TOTAL_FILL)
S_CAT, S_SPEND, S_WC = f"Suppliers!$C${s0}:$C${sN}", f"Suppliers!$I${s0}:$I${sN}", f"Suppliers!$L${s0}:$L${sN}"
TOTAL = f"Suppliers!$I${tr}"
s.auto_filter.ref = f"A4:L{sN}"

# =========================================================== Pareto
p = wb.create_sheet("Pareto")
setw(p, [7, 9, 32, 28, 15, 10, 12, 8])
titles(p, "Supplier Pareto (ABC)", "Suppliers ranked by spend in the analysis year. A = first 80% of spend, B = next 15%, C = last 5%.")
header(p, 4, ["Rank", "ID", "Supplier", "Category", "Spend", "Share", "Cumulative", "Class"])
f_y = fact[fact.invoice_date.dt.year == 2025]
order = f_y.groupby("supplier_id").amount_eur.sum().sort_values(ascending=False).index.tolist()
sup_i = sup.set_index("supplier_id")
p0 = 5
for i, sid in enumerate(order, start=p0):
    put(p, f"A{i}", i - p0 + 1, fmt='0'); put(p, f"B{i}", sid)
    put(p, f"C{i}", sup_i.loc[sid, "supplier_name"]); put(p, f"D{i}", cname[sup_i.loc[sid, "category_id"]])
    put(p, f"E{i}", f"=SUMIFS({D_AMT},{D_SUP},$B{i},{D_YEAR},{YR})", fmt=EUR0)
    put(p, f"F{i}", f"=E{i}/{TOTAL}", GREEN, PCT)
    put(p, f"G{i}", f"=SUM($F${p0}:F{i})", fmt=PCT)
    put(p, f"H{i}", f'=IF(G{i}-F{i}<0.8,"A",IF(G{i}-F{i}<0.95,"B","C"))')
pN = p0 + len(order) - 1
ch = BarChart(); ch.type = "col"; ch.title = "Spend by supplier and cumulative share"
ch.add_data(Reference(p, min_col=5, min_row=4, max_row=pN), titles_from_data=True)
ch.set_categories(Reference(p, min_col=1, min_row=p0, max_row=pN))
ch.y_axis.numFmt = '€#,##0,,"M"'; ch.y_axis.majorGridlines = None
ch.series[0].graphicalProperties.solidFill = "1A4A9A"; ch.series[0].graphicalProperties.line.noFill = True
ch.gapWidth = 20
ln = LineChart()
ln.add_data(Reference(p, min_col=7, min_row=4, max_row=pN), titles_from_data=True)
ln.y_axis.axId = 200; ln.y_axis.numFmt = '0%'
ln.y_axis.scaling.min = 0; ln.y_axis.scaling.max = 1; ln.y_axis.crosses = "max"
ln.series[0].graphicalProperties.line.solidFill = "E59820"; ln.series[0].graphicalProperties.line.width = 28000
ln.series[0].smooth = False
ch += ln
ch.x_axis.tickLblSkip = 10
for ax in (ch.x_axis, ch.y_axis, ln.y_axis):
    ax.delete = False
ch.roundedCorners = False; ch.legend.position = "b"; ch.legend.overlay = False; ch.title.overlay = False
ch.height, ch.width = 9, 20
p.add_chart(ch, "J4")
put(p, "J24", "Suppliers making 80% of spend", BOLD, border=False)
put(p, "N24", f'=COUNTIF(H{p0}:H{pN},"A")', GREEN, '0', border=False)
put(p, "J25", "Share of all suppliers", border=False)
put(p, "N25", f"=N24/COUNT(E{p0}:E{pN})", fmt=PCT0, border=False)
put(p, "J26", "Tail suppliers (below threshold)", border=False)
put(p, "N26", f'=COUNTIF(E{p0}:E{pN},"<"&{A["tail"]})', fmt='0', border=False)
put(p, "J27", "Tail share of spend", border=False)
put(p, "N27", f'=SUMIF(E{p0}:E{pN},"<"&{A["tail"]})/{TOTAL}', fmt=PCT, border=False)
P_N80, P_SHARE80, P_TAILN, P_TAILSH = "Pareto!$N$24", "Pareto!$N$25", "Pareto!$N$26", "Pareto!$N$27"

# =========================================================== Kraljic
k = wb.create_sheet("Kraljic")
setw(k, [7, 30, 9, 14, 9, 10, 10, 10, 10, 10, 10, 10, 10, 13, 11, 14, 13, 13, 13, 13, 13])
titles(k, "Kraljic matrix — category positioning",
       "Blue risk factors are buyer judgement (1 = low, 5 = high). Supply risk and profit impact are weighted scores 1–5; threshold from Assumptions.")
cols = ["ID", "Category", "Group", "Spend", "Share", "Suppliers", "Off-contract share",
        "Criticality", "Market concentration", "Switching cost", "Lead-time risk", "Geographic risk",
        "Price volatility", "Supply risk", "Spend band", "Profit impact", "Quadrant",
        "Savings rate", "Savings potential", "Maverick saving", "Total saving"]
header(k, 4, cols)
k0 = 5
for i, row in enumerate(cat.itertuples(), start=k0):
    put(k, f"A{i}", row.category_id); put(k, f"B{i}", row.category); put(k, f"C{i}", row.spend_group)
    put(k, f"D{i}", f"=SUMIFS({D_AMT},{D_CAT},$A{i},{D_YEAR},{YR})", fmt=EUR0)
    put(k, f"E{i}", f"=D{i}/{TOTAL}", GREEN, PCT)
    put(k, f"F{i}", f"=COUNTIF({S_CAT},$A{i})", fmt='0')
    put(k, f"G{i}", f'=IF(D{i}=0,0,SUMIFS({D_AMT},{D_CAT},$A{i},{D_YEAR},{YR},{D_ONC},"No")/D{i})', fmt=PCT0)
    for col, val in zip("HIJKLM", [row.criticality, row.market_concentration, row.switching_cost,
                                    row.lead_time_risk, row.geo_risk, row.price_volatility]):
        put(k, f"{col}{i}", int(val), BLUE, '0')
    put(k, f"N{i}", f"=I{i}*{A['w_conc']}+J{i}*{A['w_switch']}+K{i}*{A['w_lead']}+L{i}*{A['w_geo']}+M{i}*{A['w_vol']}", fmt=DEC)
    put(k, f"O{i}", f"=IF(E{i}>{A['b5']},5,IF(E{i}>{A['b4']},4,IF(E{i}>{A['b3']},3,IF(E{i}>{A['b2']},2,1))))", fmt='0')
    put(k, f"P{i}", f"=O{i}*{A['w_spend']}+H{i}*{A['w_crit']}", fmt=DEC)
    put(k, f"Q{i}", f'=IF(AND(P{i}>={A["thr"]},N{i}>={A["thr"]}),"Strategic",IF(N{i}>={A["thr"]},"Bottleneck",'
                    f'IF(P{i}>={A["thr"]},"Leverage","Non-critical")))', BOLD)
    put(k, f"R{i}", f'=IF(Q{i}="Strategic",{A["r_Strategic"]},IF(Q{i}="Leverage",{A["r_Leverage"]},'
                    f'IF(Q{i}="Bottleneck",{A["r_Bottleneck"]},{A["r_Non-critical"]})))', GREEN, PCT0)
    put(k, f"S{i}", f"=D{i}*R{i}", fmt=EUR0)
    put(k, f"T{i}", f"=D{i}*G{i}*{A['mav']}", fmt=EUR0)
    put(k, f"U{i}", f"=S{i}+T{i}", BOLD, EUR0)
kN = k0 + len(cat) - 1
kt = kN + 1
put(k, f"A{kt}", "Total", BOLD, fill=TOTAL_FILL)
for col in "BCEFGHIJKLMNOPQR":
    put(k, f"{col}{kt}", None, fill=TOTAL_FILL)
for col in "DSTU":
    put(k, f"{col}{kt}", f"=SUM({col}{k0}:{col}{kN})", BOLD, EUR0, TOTAL_FILL)
put(k, f"E{kt}", f"=SUM(E{k0}:E{kN})", BOLD, PCT, TOTAL_FILL)
put(k, f"F{kt}", f"=SUM(F{k0}:F{kN})", BOLD, '0', TOTAL_FILL)
K_Q, K_D, K_S, K_T, K_F = (f"Kraljic!${c}${k0}:${c}${kN}" for c in "QDSTF")
k.auto_filter.ref = f"A4:U{kN}"

# chart helper columns: X/Y per quadrant (NA() hides points of other quadrants)
hc = 23  # column W
put(k, f"{get_column_letter(hc)}3", "Chart helper (do not edit)", GREY, border=False)
for j, q in enumerate(QUADS):
    xc, yc = get_column_letter(hc + 2 * j), get_column_letter(hc + 2 * j + 1)
    put(k, f"{xc}4", f"{q} risk", HEAD, fill=HEAD_FILL); put(k, f"{yc}4", f"{q} impact", HEAD, fill=HEAD_FILL)
    k.column_dimensions[xc].width = 11; k.column_dimensions[yc].width = 11
    for i in range(k0, kN + 1):
        put(k, f"{xc}{i}", f'=IF($Q{i}="{q}",$N{i},NA())', GREY, DEC)
        put(k, f"{yc}{i}", f'=IF($Q{i}="{q}",$P{i},NA())', GREY, DEC)
bc = BubbleChart(); bc.style = 18
bc.title = "Kraljic matrix: supply risk (X) vs profit impact (Y), bubble = spend"
for j, q in enumerate(QUADS):
    xs = Reference(k, min_col=hc + 2 * j, min_row=k0, max_row=kN)
    ys = Reference(k, min_col=hc + 2 * j + 1, min_row=k0, max_row=kN)
    sz = Reference(k, min_col=4, min_row=k0, max_row=kN)
    ser = Series(values=ys, xvalues=xs, zvalues=sz, title=q)
    ser.graphicalProperties.solidFill = QCOL[q]
    ser.graphicalProperties.line.solidFill = "FFFFFF"
    bc.series.append(ser)
bc.bubbleScale = 45
bc.x_axis.scaling.min = 1; bc.x_axis.scaling.max = 5; bc.y_axis.scaling.min = 1; bc.y_axis.scaling.max = 5
bc.x_axis.majorUnit = 1; bc.y_axis.majorUnit = 1
bc.x_axis.crossesAt = 3; bc.y_axis.crossesAt = 3
bc.x_axis.tickLblPos = "low"; bc.y_axis.tickLblPos = "low"
bc.x_axis.majorGridlines = None; bc.y_axis.majorGridlines = None
bc.x_axis.delete = False; bc.y_axis.delete = False
bc.roundedCorners = False; bc.legend.position = "b"; bc.legend.overlay = False; bc.title.overlay = False
bc.height, bc.width = 14, 20
k.add_chart(bc, f"B{kt + 3}")
# quadrant summary next to the chart
qr = kt + 3
put(k, f"N{qr}", "Quadrant", HEAD, fill=HEAD_FILL); put(k, f"O{qr}", "Categories", HEAD, fill=HEAD_FILL)
put(k, f"P{qr}", "Spend", HEAD, fill=HEAD_FILL); put(k, f"Q{qr}", "Share", HEAD, fill=HEAD_FILL)
put(k, f"R{qr}", "Saving", HEAD, fill=HEAD_FILL)
for j, q in enumerate(QUADS, start=1):
    r = qr + j
    put(k, f"N{r}", q, BOLD)
    put(k, f"O{r}", f'=COUNTIF({K_Q},N{r})', fmt='0')
    put(k, f"P{r}", f'=SUMIF({K_Q},N{r},{K_D})', fmt=EUR0)
    put(k, f"Q{r}", f"=P{r}/{TOTAL}", fmt=PCT0)
    put(k, f"R{r}", f"=SUMIF({K_Q},N{r},Kraljic!$U${k0}:$U${kN})", fmt=EUR0)
put(k, f"N{qr + 6}", "Top-right = Strategic · bottom-right = Bottleneck · top-left = Leverage · bottom-left = Non-critical",
    NOTE, border=False)
KQ_ROW = {q: qr + j for j, q in enumerate(QUADS, start=1)}

# =========================================================== Spend Cube
c_ = wb.create_sheet("Spend Cube")
BUS = ["Operations", "R&D", "Sales & Marketing", "Admin"]
setw(c_, [7, 30, 10, 14, 14, 9, 9, 10, 12, 10] + [14] * len(BUS))
titles(c_, "Spend cube — category × year × business unit",
       "Where the money goes, how fast it grows and how much is bought outside contracts or without a PO.")
header(c_, 4, ["ID", "Category", "Group", "Spend previous year", "Spend analysis year", "Growth", "Share",
               "Suppliers", "Off-contract share", "No-PO share"] + BUS)
cat_sorted = cat.assign(_s=cat.category_id.map(f_y.groupby("category_id").amount_eur.sum())).sort_values("_s", ascending=False)
for i, row in enumerate(cat_sorted.itertuples(), start=5):
    put(c_, f"A{i}", row.category_id); put(c_, f"B{i}", row.category); put(c_, f"C{i}", row.spend_group)
    put(c_, f"D{i}", f"=SUMIFS({D_AMT},{D_CAT},$A{i},{D_YEAR},{YR}-1)", fmt=EUR0)
    put(c_, f"E{i}", f"=SUMIFS({D_AMT},{D_CAT},$A{i},{D_YEAR},{YR})", fmt=EUR0)
    put(c_, f"F{i}", f"=IF(D{i}=0,0,E{i}/D{i}-1)", fmt=PCT)
    put(c_, f"G{i}", f"=E{i}/{TOTAL}", GREEN, PCT)
    put(c_, f"H{i}", f"=COUNTIF({S_CAT},$A{i})", fmt='0')
    put(c_, f"I{i}", f'=SUMIFS({D_AMT},{D_CAT},$A{i},{D_YEAR},{YR},{D_ONC},"No")/E{i}', fmt=PCT0)
    put(c_, f"J{i}", f'=SUMIFS({D_AMT},{D_CAT},$A{i},{D_YEAR},{YR},{D_PO},"No")/E{i}', fmt=PCT0)
    for j, bu in enumerate(BUS):
        col = get_column_letter(11 + j)
        put(c_, f"{col}{i}", f'=SUMIFS({D_AMT},{D_CAT},$A{i},{D_YEAR},{YR},{D_BU},"{bu}")', fmt=EUR0)
cN = 4 + len(cat)
for r, grp in ((cN + 1, "Direct"), (cN + 2, "Indirect"), (cN + 3, "Total")):
    put(c_, f"A{r}", None, fill=TOTAL_FILL); put(c_, f"B{r}", grp, BOLD, fill=TOTAL_FILL); put(c_, f"C{r}", None, fill=TOTAL_FILL)
    for col in ["D", "E"] + [get_column_letter(11 + j) for j in range(len(BUS))]:
        f_ = (f"=SUM({col}5:{col}{cN})" if grp == "Total"
              else f'=SUMIF($C$5:$C${cN},"{grp}",{col}5:{col}{cN})')
        put(c_, f"{col}{r}", f_, BOLD, EUR0, TOTAL_FILL)
    put(c_, f"F{r}", f"=E{r}/D{r}-1", BOLD, PCT, TOTAL_FILL)
    put(c_, f"G{r}", f"=E{r}/{TOTAL}", BOLD, PCT, TOTAL_FILL)
    put(c_, f"H{r}", (f"=SUM(H5:H{cN})" if grp == "Total" else f'=SUMIF($C$5:$C${cN},"{grp}",H5:H{cN})'), BOLD, '0', TOTAL_FILL)
    yr_mask = f'{D_YEAR},{YR}' + ("" if grp == "Total" else "")
    if grp == "Total":
        put(c_, f"I{r}", f'=SUMIFS({D_AMT},{D_YEAR},{YR},{D_ONC},"No")/E{r}', BOLD, PCT0, TOTAL_FILL)
        put(c_, f"J{r}", f'=SUMIFS({D_AMT},{D_YEAR},{YR},{D_PO},"No")/E{r}', BOLD, PCT0, TOTAL_FILL)
    else:
        put(c_, f"I{r}", f'=SUMPRODUCT(($C$5:$C${cN}="{grp}")*E5:E{cN}*I5:I{cN})/E{r}', BOLD, PCT0, TOTAL_FILL)
        put(c_, f"J{r}", f'=SUMPRODUCT(($C$5:$C${cN}="{grp}")*E5:E{cN}*J5:J{cN})/E{r}', BOLD, PCT0, TOTAL_FILL)
CUBE_TOT, CUBE_IND = cN + 3, cN + 2
bar = BarChart(); bar.type = "bar"; bar.title = "Spend by category (analysis year)"
bar.add_data(Reference(c_, min_col=5, min_row=4, max_row=cN), titles_from_data=True)
bar.set_categories(Reference(c_, min_col=2, min_row=5, max_row=cN))
bar.series[0].graphicalProperties.solidFill = "1A4A9A"
bar.x_axis.scaling.orientation = "maxMin"; bar.y_axis.crosses = "max"; bar.y_axis.numFmt = '€#,##0,,"M"'; bar.y_axis.majorGridlines = None
bar.x_axis.delete = False; bar.y_axis.delete = False; bar.legend = None
bar.roundedCorners = False; bar.title.overlay = False; bar.gapWidth = 40
bar.height, bar.width = 12, 18
c_.add_chart(bar, f"B{cN + 6}")

# =========================================================== Category Strategy
g = wb.create_sheet("Category Strategy")
setw(g, [7, 30, 14, 14, 13, 90])
titles(g, "Category strategies", "Quadrant playbook and the action for each category (actions written for the base case).")
header(g, 4, ["", "Quadrant", "Goal", "", "", "Typical levers"])
g.merge_cells("C4:E4")
PLAY = [("Strategic", "Partnership & continuity",
         "Long-term agreements, joint forecasts and cost-down roadmaps, value engineering, quarterly business reviews, qualified second source where possible."),
        ("Leverage", "Use buying power",
         "Competitive tenders, volume bundling, fewer suppliers, price benchmarks, index-linked price formulas."),
        ("Bottleneck", "Secure supply",
         "Second-source qualification, buffer stock or consignment, longer contracts, redesign to standard parts, end-of-life monitoring."),
        ("Non-critical", "Simplify & cut process cost",
         "Catalogues and frameworks, fewer suppliers, PO-before-invoice rule, p-card for small items, e-procurement.")]
for i, (q, goal, lev) in enumerate(PLAY, start=5):
    put(g, f"A{i}", None)
    put(g, f"B{i}", q, Font(name=F, bold=True, color=QCOL[q]))
    put(g, f"C{i}", goal, BOLD); g.merge_cells(f"C{i}:E{i}")
    put(g, f"F{i}", lev, wrap=True); g.row_dimensions[i].height = 30
ACT = {
    "C01": "LTA with Supplier A; keep the Vietnam EMS qualified for 10–15% of volume; joint cost-down roadmap (value engineering).",
    "C02": "Allocation agreement with 6-month rolling forecast; grow second source (Supplier E) to 20–30%; buffer stock for shortage periods.",
    "C03": "Price formula linked to the DRAM market index; quarterly price reviews; qualify alternative part numbers.",
    "C04": "Re-quote with 3 suppliers (renegotiation started 2025); standardise adapters across models.",
    "C05": "Tender with 4 suppliers; keep tool ownership in our name so that switching stays possible.",
    "C06": "Bundle HD and 4K remotes into one RFQ; benchmark against 2 new suppliers.",
    "C07": "Combine cable volume into 2 suppliers; tender together with connectors.",
    "C08": "Single source: qualify a pin-compatible second module in the next hardware revision; 3-month buffer stock.",
    "C09": "End-of-life monitoring and last-time-buy plan; design an alternative into the next platform.",
    "C10": "Add to the cable tender; standard part list.",
    "C11": "Keep current suppliers; annual price review linked to the steel index.",
    "C12": "Consolidate 9 suppliers to 2; standardise box sizes; move off-contract orders to the framework.",
    "C13": "Framework with one accredited lab plus a backup lab; book test slots early in the project plan.",
    "C14": "Tender sea and air freight: 7 forwarders to 2–3 preferred; rates linked to fuel and container indices.",
    "C15": "Consolidate 12 resellers into 2 frameworks; licence audit; catalogue for standard hardware.",
    "C16": "Most spend is off contract: preferred agency list, PO-before-invoice rule, approval workflow.",
    "C17": "Rate-card framework with 3–4 firms; statement of work for every engagement.",
    "C18": "One master vendor agreement with standard rates.",
    "C19": "22 suppliers to a catalogue with 1–2 integrated suppliers; p-card for small items.",
    "C20": "Travel policy and one travel agency; stop bookings outside the agency.",
    "C21": "One e-catalogue supplier instead of 14.",
}
g0 = 11
header_row = g0 - 1
for i, lbl in enumerate(["ID", "Category", "Quadrant", "Spend", "Total saving", "Action"], 1):
    cc = g.cell(row=header_row, column=i, value=lbl)
    cc.font, cc.fill, cc.border = HEAD, HEAD_FILL, BOX
    cc.alignment = Alignment(horizontal="center", vertical="center")
for i, row in enumerate(cat.itertuples(), start=g0):
    kr = k0 + (i - g0)
    put(g, f"A{i}", row.category_id); put(g, f"B{i}", f"=Kraljic!B{kr}", GREEN)
    put(g, f"C{i}", f"=Kraljic!Q{kr}", GREEN); put(g, f"D{i}", f"=Kraljic!D{kr}", GREEN, EUR0)
    put(g, f"E{i}", f"=Kraljic!U{kr}", GREEN, EUR0); put(g, f"F{i}", ACT[row.category_id], wrap=True)
    g.row_dimensions[i].height = 28
g.auto_filter.ref = f"A{header_row}:F{g0 + len(cat) - 1}"

# =========================================================== Savings Plan
v = wb.create_sheet("Savings Plan")
setw(v, [60, 16, 15, 12, 62])
titles(v, "Savings plan", "Annual P&L savings by lever (from the Kraljic sheet) and the one-off working-capital effect.")
header(v, 4, ["Lever", "Annual saving", "% of spend", "Timing", "How"])
LEVERS = [
    ("Tender & consolidate leverage categories", f'=SUMIF({K_Q},"Leverage",{K_S})', "Q1–Q2",
     "Logistics, power supplies, plastics, remotes, IT: RFQ with volume bundling"),
    ("LTA and value engineering with strategic suppliers", f'=SUMIF({K_Q},"Strategic",{K_S})', "Q2–Q4",
     "Cost-down roadmap with EMS, chipset and memory suppliers"),
    ("Simplify non-critical categories, cut the tail", f'=SUMIF({K_Q},"Non-critical",{K_S})', "Q2–Q3",
     "Catalogues, frameworks, fewer suppliers"),
    ("Move off-contract (maverick) spend onto contracts", f"=SUM({K_T})", "Q1–Q4",
     "PO-before-invoice rule, preferred supplier lists"),
    ("Bottlenecks: secure supply (cost avoidance, not savings)", f'=SUMIF({K_Q},"Bottleneck",{K_S})', "Q1–Q4",
     "Second source and buffer stock for Wi-Fi, tuner and certification"),
]
for i, (lbl, f_, tm, how) in enumerate(LEVERS, start=5):
    put(v, f"A{i}", lbl); put(v, f"B{i}", f_, GREEN, EUR0); put(v, f"C{i}", f"=B{i}/{TOTAL}", fmt=PCT)
    put(v, f"D{i}", tm); put(v, f"E{i}", how, wrap=True)
put(v, "A10", "Total annual savings potential", BOLD, fill=TOTAL_FILL)
put(v, "B10", "=SUM(B5:B9)", BOLD, EUR0, TOTAL_FILL); put(v, "C10", f"=B10/{TOTAL}", BOLD, PCT, TOTAL_FILL)
put(v, "D10", None, fill=TOTAL_FILL); put(v, "E10", None, fill=TOTAL_FILL)
put(v, "A12", "Working capital release (one-off), terms to target", BOLD)
put(v, "B12", f"=SUM({S_WC})", GREEN, EUR0)
put(v, "C12", f'=COUNTIFS({S_SPEND},">0",Suppliers!$G${s0}:$G${sN},"<"&{A["terms"]})', fmt='0" suppliers"')
put(v, "A13", "Spend-weighted payment terms today (days)")
put(v, "B13", f"=Suppliers!G{tr}", GREEN, '0')
put(v, "A15", "Note", BOLD, border=False)
put(v, "A16", "Savings rates are planning assumptions (Assumptions sheet), not negotiated results. Working capital is "
               "cash freed once, not a yearly P&L saving.", NOTE, border=False, wrap=True)
v.merge_cells("A16:E17")

# =========================================================== Summary
m = wb.create_sheet("Summary", 0)
setw(m, [52, 18, 4, 60])
titles(m, "Spend analysis & category strategy — consumer electronics producer",
       "Synthetic data (NDA-safe), modelled on real electronics procurement · Julia Mosina · 2026")
header(m, 4, ["Key number", "Value", "", "What it means"])
KPIS = [
    ("Total spend, analysis year", f"={TOTAL}", EURM, "Direct materials and indirect categories"),
    ("Growth vs previous year", f"='Spend Cube'!F{CUBE_TOT}", PCT, "Spend grows faster than a typical price increase"),
    ("Active suppliers", f"=COUNTIF({S_SPEND},\">0\")", INT, "Across 21 categories"),
    ("Suppliers making 80% of spend", f"={P_N80}", INT, "Concentrate negotiations and supplier management here"),
    ("… as share of all suppliers", f"={P_SHARE80}", PCT0, ""),
    ("Tail suppliers (below threshold)", f"={P_TAILN}", INT, "Many suppliers, little spend → process cost"),
    ("Tail share of spend", f"={P_TAILSH}", PCT, ""),
    ("Off-contract spend, indirect categories", f"='Spend Cube'!I{CUBE_IND}", PCT0, "Maverick spend in marketing, MRO, consulting, office"),
    ("Strategic categories, share of spend", f"=Kraljic!Q{KQ_ROW['Strategic']}", PCT0, "PCBA / EMS, chipsets, memory"),
    ("Annual savings potential", "='Savings Plan'!B10", EUR0, "Planning estimate by lever (Savings Plan)"),
    ("… as % of spend", "='Savings Plan'!C10", PCT, ""),
    ("Working capital release (one-off)", "='Savings Plan'!B12", EUR0, "Payment terms moved to the target"),
]
for i, (lbl, f_, fmt, note) in enumerate(KPIS, start=5):
    put(m, f"A{i}", lbl, BOLD if not lbl.startswith("…") else BLACK)
    put(m, f"B{i}", f_, GREEN, fmt)
    put(m, f"D{i}", note, GREY)
r = 5 + len(KPIS) + 1
put(m, f"A{r}", "Recommendations", TITLE, border=False)
RECS = [
    "1. Strategic (PCBA / EMS, chipsets, memory — about 60% of spend): long-term agreements, joint forecasts and cost-down roadmaps; keep second sources qualified.",
    "2. Leverage (logistics, power supplies, plastics, remotes, IT): competitive tenders with bundled volume — the largest savings lever.",
    "3. Bottlenecks (Wi-Fi / RF modules, tuners, certification): single source — secure supply with a second source and buffer stock; savings are not the goal.",
    "4. Non-critical and tail: fewer suppliers, catalogues and a PO-before-invoice rule; a third of indirect spend is off contract today.",
    "5. Payment terms: harmonise to 60 days for suppliers below target — cash released once, without price impact.",
]
for j, txt in enumerate(RECS, start=r + 1):
    put(m, f"A{j}", txt, BLACK, border=False, wrap=True)
    m.merge_cells(f"A{j}:D{j}"); m.row_dimensions[j].height = 30

for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False
    if ws.title not in ("Summary", "Assumptions", "Category Strategy", "Savings Plan"):
        ws.freeze_panes = "C5"

wb.save(OUT)
print("saved", os.path.abspath(OUT), "rows", rN)
