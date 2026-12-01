"""
Spend Analysis & Kraljic Category Strategy — Synthetic Data Generator
Julia Mosina · 2026

Context (anonymised, NDA-safe): the same consumer-electronics producer as in the
Supplier Performance Scorecard case (set-top boxes). Here we look at the WHOLE
external spend for 2024-2025: direct materials and indirect categories.

Planted stories:
  - Pareto: a few suppliers carry most of the spend; a long tail of small suppliers
  - Strategic categories (PCBA/EMS, chipsets, memory): high spend + high supply risk
  - Bottlenecks (Wi-Fi/RF modules, tuners, certification): low spend but single source
  - Leverage categories (logistics, power supplies, packaging, IT...): many suppliers,
    fragmented spend -> consolidation and tendering
  - Indirect spend off contract ("maverick"): marketing, consulting, facilities, office
  - Payment terms from 14 to 90 days -> working-capital opportunity

Output (data/processed/):
    dim_category.csv, dim_supplier.csv, dim_date.csv, fact_spend.csv
"""

import os
from datetime import date, timedelta

import numpy as np
import pandas as pd

RNG = np.random.default_rng(7)
OUT = os.path.join(os.path.dirname(__file__), "..", "data", "processed")
os.makedirs(OUT, exist_ok=True)

# --------------------------------------------------------------------------- categories
# spend_2025 in EUR M; n = number of suppliers; risk factors 1 (low) .. 5 (high)
# criticality = impact on the product / business if the category fails
# on_contract = share of spend under a framework agreement
CATS = [
    # id,  category,                         group,      spend, n, crit, conc, switch, lead, geo, volat, on_contract, growth_24_25
    ("C01", "PCBA / EMS",                     "Direct",   18.00, 2, 5, 3, 5, 3, 4, 2, 0.99, 0.06),
    ("C02", "Chipsets (SoC)",                 "Direct",    6.00, 2, 5, 5, 5, 5, 4, 3, 0.99, 0.10),
    ("C03", "Memory (DRAM / eMMC)",           "Direct",    2.20, 2, 4, 4, 3, 4, 4, 5, 0.95, 0.18),
    ("C04", "Power supplies",                 "Direct",    2.70, 3, 4, 2, 2, 2, 3, 2, 0.97, 0.02),
    ("C05", "Plastic enclosures",             "Direct",    1.60, 4, 3, 2, 3, 2, 3, 2, 0.95, 0.03),
    ("C06", "Remote controls",                "Direct",    1.50, 3, 3, 2, 2, 2, 3, 2, 0.94, 0.01),
    ("C07", "Cables",                         "Direct",    1.00, 6, 2, 1, 1, 2, 3, 3, 0.90, 0.00),
    ("C08", "Wi-Fi / RF modules",             "Direct",    0.55, 1, 5, 5, 4, 4, 4, 2, 0.98, 0.25),
    ("C09", "Tuner modules",                  "Direct",    0.40, 1, 4, 4, 4, 4, 4, 2, 0.98, -0.05),
    ("C10", "Connectors",                     "Direct",    0.50, 3, 2, 2, 2, 2, 3, 2, 0.92, 0.02),
    ("C11", "Metal parts",                    "Direct",    0.50, 2, 2, 2, 2, 1, 1, 3, 0.95, 0.00),
    ("C12", "Packaging",                      "Direct",    1.00, 9, 2, 1, 1, 1, 1, 2, 0.70, 0.04),
    ("C13", "Certification & testing",        "Direct",    0.30, 1, 5, 4, 4, 3, 2, 1, 0.90, 0.08),
    ("C14", "Logistics & freight",            "Indirect",  3.20, 7, 4, 2, 2, 2, 3, 4, 0.85, 0.07),
    ("C15", "IT hardware & software",         "Indirect",  1.40, 12, 3, 2, 2, 1, 2, 2, 0.75, 0.05),
    ("C16", "Marketing & events",             "Indirect",  1.00, 18, 2, 1, 1, 1, 1, 2, 0.50, 0.12),
    ("C17", "Consulting & services",          "Indirect",  0.80, 10, 2, 1, 2, 1, 1, 1, 0.45, 0.15),
    ("C18", "Temporary staff",                "Indirect",  0.70, 4, 2, 1, 2, 1, 1, 2, 0.80, 0.03),
    ("C19", "Facilities & maintenance (MRO)", "Indirect",  0.60, 22, 2, 1, 1, 1, 1, 2, 0.55, 0.02),
    ("C20", "Travel",                         "Indirect",  0.40, 6, 1, 1, 1, 1, 1, 3, 0.70, 0.10),
    ("C21", "Office supplies",                "Indirect",  0.15, 14, 1, 1, 1, 1, 1, 1, 0.35, 0.00),
]
cat = pd.DataFrame(CATS, columns=[
    "category_id", "category", "spend_group", "spend_2025_m", "n_suppliers", "criticality",
    "market_concentration", "switching_cost", "lead_time_risk", "geo_risk", "price_volatility",
    "on_contract_share", "growth_24_25"])

# --------------------------------------------------------------------------- suppliers
COUNTRY_POOL = {
    "Direct":   [("China", "Asia"), ("Taiwan", "Asia"), ("Malaysia", "Asia"), ("Vietnam", "Asia"),
                 ("Poland", "Europe"), ("Estonia", "Europe"), ("Finland", "Europe")],
    "Indirect": [("Finland", "Europe"), ("Finland", "Europe"), ("Finland", "Europe"),
                 ("Sweden", "Europe"), ("Estonia", "Europe"), ("Germany", "Europe")],
}
# the scorecard suppliers keep their names, so the two cases tell one story
NAMED = {
    "C01": ["Supplier A (EMS)", "EMS second source (Vietnam)"],
    "C02": ["Supplier D (Chipset)", "Supplier E (Chipset 2nd)"],
    "C04": ["Supplier C (Power)"],
    "C05": ["Supplier F (Plastics)"],
    "C06": ["Supplier I (Remotes)"],
    "C07": ["Supplier B (Cables)"],
    "C10": ["Supplier J (Connectors)"],
    "C11": ["Supplier G (Metal)"],
    "C12": ["Supplier H (Packaging)"],
}
FIXED_COUNTRY = {
    "Supplier A (EMS)": ("China", "Asia"), "EMS second source (Vietnam)": ("Vietnam", "Asia"),
    "Supplier D (Chipset)": ("Taiwan", "Asia"), "Supplier E (Chipset 2nd)": ("Taiwan", "Asia"),
    "Supplier C (Power)": ("Taiwan", "Asia"), "Supplier F (Plastics)": ("China", "Asia"),
    "Supplier I (Remotes)": ("China", "Asia"), "Supplier B (Cables)": ("China", "Asia"),
    "Supplier J (Connectors)": ("Malaysia", "Asia"), "Supplier G (Metal)": ("Poland", "Europe"),
    "Supplier H (Packaging)": ("Estonia", "Europe"),
}
# spend split inside a category: the main supplier dominates (Pareto)
SPLIT_POWER = {"C01": 4.0, "C02": 3.0, "C12": 0.9, "C16": 1.1, "C19": 1.2, "C21": 1.0, "C15": 1.4}

rows, shares = [], {}
sid = 1
for c in cat.itertuples():
    n = c.n_suppliers
    a = SPLIT_POWER.get(c.category_id, 1.8)
    w = np.array([1 / (k + 1) ** a for k in range(n)])
    w = w * RNG.uniform(0.85, 1.15, n)
    w = np.sort(w)[::-1] / w.sum()
    names = NAMED.get(c.category_id, [])
    for k in range(n):
        name = names[k] if k < len(names) else f"{c.category.split(' (')[0].split(' / ')[0].split(' &')[0]} supplier {k + 1}"
        if name in FIXED_COUNTRY:
            country, region = FIXED_COUNTRY[name]
        else:
            pool = COUNTRY_POOL[c.spend_group]
            country, region = pool[RNG.integers(len(pool))]
        if c.spend_group == "Direct":
            terms = int(RNG.choice([30, 45, 60, 90], p=[0.15, 0.25, 0.35, 0.25]))
        else:
            terms = int(RNG.choice([14, 21, 30, 45, 60], p=[0.30, 0.20, 0.35, 0.10, 0.05]))
        has_contract = k == 0 or RNG.random() < (0.8 if c.spend_group == "Direct" else 0.35)
        rows.append((f"V{sid:03d}", name, c.category_id, country, region, terms,
                     "Yes" if has_contract else "No"))
        shares[f"V{sid:03d}"] = w[k]
        sid += 1
sup = pd.DataFrame(rows, columns=["supplier_id", "supplier_name", "category_id", "country", "region",
                                  "payment_terms_days", "framework_agreement"])

# --------------------------------------------------------------------------- invoice lines
BU = {"Direct": [("Operations", 1.0)],
      "Indirect": [("Operations", 0.30), ("Sales & Marketing", 0.30), ("R&D", 0.20), ("Admin", 0.20)]}
BU_OVERRIDE = {"C16": [("Sales & Marketing", 0.85), ("Admin", 0.15)],
               "C17": [("Admin", 0.45), ("R&D", 0.35), ("Sales & Marketing", 0.20)],
               "C15": [("R&D", 0.45), ("Admin", 0.35), ("Operations", 0.20)],
               "C14": [("Operations", 0.9), ("Sales & Marketing", 0.1)]}

lines = []
inv = 100001
for s in sup.itertuples():
    c = cat.set_index("category_id").loc[s.category_id]
    for year in (2024, 2025):
        cat_spend = c.spend_2025_m * 1e6 / (1 + c.growth_24_25) if year == 2024 else c.spend_2025_m * 1e6
        total = cat_spend * shares[s.supplier_id] * RNG.uniform(0.92, 1.08)
        n_lines = int(np.clip(np.sqrt(total) / 35, 2, 160))
        amounts = RNG.lognormal(0, 0.6, n_lines)
        amounts = amounts / amounts.sum() * total
        days = RNG.integers(0, 365, n_lines)
        bus = BU_OVERRIDE.get(s.category_id, BU[c.spend_group])
        bu_names = [b[0] for b in bus]
        bu_p = np.array([b[1] for b in bus])
        # off-contract lines: more likely when the supplier has no framework agreement
        p_on = c.on_contract_share if s.framework_agreement == "Yes" else c.on_contract_share * 0.35
        for amt, d in zip(amounts, days):
            on_c = RNG.random() < min(0.995, p_on + (0.15 if s.framework_agreement == "Yes" else 0))
            lines.append((f"INV{inv}", date(year, 1, 1) + timedelta(days=int(d)), s.supplier_id,
                          s.category_id, str(RNG.choice(bu_names, p=bu_p)), round(float(amt), 2),
                          "Yes" if on_c else "No",
                          "Yes" if (on_c or RNG.random() < 0.6) else "No"))
            inv += 1
fact = pd.DataFrame(lines, columns=["invoice_id", "invoice_date", "supplier_id", "category_id",
                                    "business_unit", "amount_eur", "on_contract", "po_backed"])
fact = fact.sort_values("invoice_date").reset_index(drop=True)

# --------------------------------------------------------------------------- date dimension
d = pd.DataFrame({"date": pd.date_range("2024-01-01", "2025-12-31")})
d["year"] = d["date"].dt.year
d["quarter"] = "Q" + d["date"].dt.quarter.astype(str)
d["year_quarter"] = d["year"].astype(str) + "-" + d["quarter"]
d["month_num"] = d["date"].dt.month
d["month"] = d["date"].dt.strftime("%b")
d["year_month"] = d["date"].dt.strftime("%Y-%m")

cat.drop(columns=["spend_2025_m", "n_suppliers", "on_contract_share", "growth_24_25"]).to_csv(
    os.path.join(OUT, "dim_category.csv"), index=False)
sup.to_csv(os.path.join(OUT, "dim_supplier.csv"), index=False)
d.to_csv(os.path.join(OUT, "dim_date.csv"), index=False, date_format="%Y-%m-%d")
fact.to_csv(os.path.join(OUT, "fact_spend.csv"), index=False)
print(f"categories {len(cat)}, suppliers {len(sup)}, invoice lines {len(fact)}, "
      f"spend 2025 EUR {fact[pd.to_datetime(fact.invoice_date).dt.year == 2025].amount_eur.sum() / 1e6:.1f}M")
