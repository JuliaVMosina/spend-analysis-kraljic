"""Spend analysis: Pareto, Kraljic positioning, maverick spend, payment terms, savings.
Prints the key numbers and writes data/processed/category_kraljic.csv."""

import os

import numpy as np
import pandas as pd

P = os.path.join(os.path.dirname(__file__), "..", "data", "processed")
f = pd.read_csv(os.path.join(P, "fact_spend.csv"), parse_dates=["invoice_date"])
s = pd.read_csv(os.path.join(P, "dim_supplier.csv"))
c = pd.read_csv(os.path.join(P, "dim_category.csv"))
f25 = f[f.invoice_date.dt.year == 2025]
total = f25.amount_eur.sum()

# ---------------------------------------------------------------- Pareto
by_sup = f25.groupby("supplier_id").amount_eur.sum().sort_values(ascending=False)
cum = by_sup.cumsum() / total
n80 = int((cum < 0.80).sum() + 1)
tail = by_sup[by_sup < 50_000]
print(f"Spend 2025: EUR {total/1e6:.1f}M, suppliers {len(by_sup)}")
print(f"Pareto: {n80} suppliers ({n80/len(by_sup):.0%}) = 80% of spend; top-1 share {by_sup.iloc[0]/total:.1%}")
print(f"Tail (<50k/yr): {len(tail)} suppliers ({len(tail)/len(by_sup):.0%}) = {tail.sum()/total:.1%} of spend")

# ---------------------------------------------------------------- Kraljic
cs = f25.groupby("category_id").amount_eur.sum().rename("spend")
k = c.merge(cs, on="category_id")
k["n_suppliers"] = k.category_id.map(s.groupby("category_id").size())
share = k.spend / total
# spend band 1..5 by share of total spend: <0.75% | 0.75-1.5% | 1.5-2.5% | 2.5-5% | >5%
k["spend_score"] = np.select([share > 0.05, share > 0.025, share > 0.015, share > 0.0075], [5, 4, 3, 2], 1)
k["profit_impact"] = (0.7 * k.spend_score + 0.3 * k.criticality).round(2)
k["supply_risk"] = (0.30 * k.market_concentration + 0.25 * k.switching_cost + 0.20 * k.lead_time_risk
                    + 0.15 * k.geo_risk + 0.10 * k.price_volatility).round(2)
k["quadrant"] = np.select(
    [(k.profit_impact >= 3) & (k.supply_risk >= 3), (k.profit_impact < 3) & (k.supply_risk >= 3),
     (k.profit_impact >= 3) & (k.supply_risk < 3)],
    ["Strategic", "Bottleneck", "Leverage"], "Non-critical")
oc = f25[f25.on_contract == "No"].groupby("category_id").amount_eur.sum()
k["off_contract_share"] = (k.category_id.map(oc).fillna(0) / k.spend).round(3)
k["spend_share"] = (k.spend / total).round(4)
pd.set_option("display.width", 200)
print(k[["category", "spend", "n_suppliers", "profit_impact", "supply_risk", "quadrant",
         "off_contract_share"]].sort_values("spend", ascending=False).to_string(index=False))
print(k.groupby("quadrant").agg(categories=("category", "count"), spend=("spend", "sum"))
      .assign(share=lambda x: (x.spend / total).round(3)))

# ---------------------------------------------------------------- maverick & PO compliance
off = f25[f25.on_contract == "No"].amount_eur.sum()
print(f"Off-contract spend: EUR {off/1e6:.2f}M ({off/total:.1%}); indirect off-contract "
      f"{f25[(f25.on_contract=='No') & f25.category_id.isin(c[c.spend_group=='Indirect'].category_id)].amount_eur.sum()/f25[f25.category_id.isin(c[c.spend_group=='Indirect'].category_id)].amount_eur.sum():.1%}")
nopo = f25[f25.po_backed == "No"].amount_eur.sum()
print(f"No-PO invoices: {(f25.po_backed=='No').mean():.1%} of lines, EUR {nopo/1e6:.2f}M")

# ---------------------------------------------------------------- payment terms
m = f25.merge(s[["supplier_id", "payment_terms_days"]], on="supplier_id")
wavg = (m.amount_eur * m.payment_terms_days).sum() / total
gap = m[m.payment_terms_days < 60]
wc = (gap.amount_eur * (60 - gap.payment_terms_days) / 365).sum()
print(f"Weighted payment terms: {wavg:.0f} days; moving <60 to 60 days frees EUR {wc/1e6:.2f}M working capital "
      f"({gap.supplier_id.nunique()} suppliers, EUR {gap.amount_eur.sum()/1e6:.1f}M spend)")

# ---------------------------------------------------------------- savings by lever
RATE = {"Leverage": 0.06, "Strategic": 0.02, "Non-critical": 0.04, "Bottleneck": 0.0}
k["savings_potential"] = k.spend * k.quadrant.map(RATE)
k["maverick_savings"] = k.spend * k.off_contract_share * 0.05
print(k.groupby("quadrant")[["savings_potential", "maverick_savings"]].sum().round(0))
sav = k.savings_potential.sum() + k.maverick_savings.sum()
print(f"Total savings potential: EUR {sav/1e6:.2f}M ({sav/total:.1%} of spend)")
k.to_csv(os.path.join(P, "category_kraljic.csv"), index=False)

# ---------------------------------------------------------------- fragmentation
pk = f25[f25.category_id == "C12"].groupby("supplier_id").amount_eur.sum()
print(f"Packaging: {len(pk)} suppliers, top-1 {pk.max()/pk.sum():.0%}, spend EUR {pk.sum()/1e6:.2f}M")
yoy = f.groupby(f.invoice_date.dt.year).amount_eur.sum()
print(f"YoY spend: {yoy.to_dict()} -> {(yoy[2025]/yoy[2024]-1):.1%}")
