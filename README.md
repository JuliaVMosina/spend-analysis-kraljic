# Spend Analysis & Kraljic Category Strategy — Excel model

Where does the money go, which categories carry supply risk, and where is the savings potential? A spend analysis of a consumer-electronics producer (set-top boxes): **€44.6M of external spend, 132 suppliers, 21 categories**, direct materials and indirect spend. The categories are positioned on a **Kraljic matrix**, each gets a strategy, and the levers add up to a savings plan.

> **Data note.** All data is synthetic (NDA-safe), modelled on real electronics procurement. It is the same company as in my [Supplier Performance Scorecard](https://github.com/JuliaVMosina/supplier-scorecard-dashboard): the scorecard suppliers appear here under the same names.

![Kraljic matrix](assets/kraljic-matrix-labelled.png)

## Key findings (analysis year 2025)
| | |
|---|---|
| Total spend | **€44.6M**, +7% vs 2024 |
| Pareto | **16 suppliers (12%)** make 80% of spend; the largest supplier alone is ~40% |
| Tail | **72 suppliers (55%)** below €50k a year — only 3% of spend, but most of the process cost |
| Off-contract spend | **33% of indirect spend** is bought outside contracts (marketing, MRO, consulting, office) |
| Strategic categories | PCBA / EMS, chipsets, memory — **60% of spend** |
| Savings potential | **~€1.57M a year (3.5%)** — tender of leverage categories is the largest lever |
| Working capital | **~€1.06M** released once by moving payment terms below 60 days to 60 |

![Summary](assets/sheet-summary.png)

## Kraljic positioning
- **Supply risk** (1–5) = weighted score of market concentration 30%, switching cost 25%, lead-time risk 20%, geographic risk 15%, price volatility 10%. The factor scores are buyer judgement (blue input cells).
- **Profit impact** (1–5) = 70% spend band (share of total spend) + 30% criticality to the product.
- Threshold 3 on both axes.

| Quadrant | Categories | Strategy |
|---|---|---|
| **Strategic** | PCBA / EMS, chipsets, memory | Partnership: LTAs, joint forecasts, cost-down roadmaps, qualified second source |
| **Leverage** | Logistics, power supplies, plastics, remote controls, IT | Use buying power: tenders, volume bundling, fewer suppliers, index-linked prices |
| **Bottleneck** | Wi-Fi / RF modules, tuners, certification | Secure supply: second source, buffer stock, end-of-life monitoring |
| **Non-critical** | Packaging, cables, marketing, MRO, travel, office… | Simplify: catalogues, frameworks, PO-before-invoice rule |

![Category strategy](assets/sheet-category-strategy.png)

## Savings plan
![Savings plan](assets/sheet-savings-plan.png)

Savings rates per quadrant are planning assumptions (editable), not negotiated results. Working capital is cash freed once, not a yearly saving.

## Workbook
| Sheet | Content |
|---|---|
| Summary | Key numbers and recommendations |
| Assumptions | Weights, thresholds, spend bands, savings rates, target payment terms (blue = editable) |
| Spend Cube | Category × year × business unit, growth, off-contract and no-PO share |
| Pareto | Suppliers ranked by spend, ABC classes, tail |
| Kraljic | Risk factors, scores, quadrant, savings per category, bubble chart |
| Category Strategy | Quadrant playbook and an action for every category |
| Savings Plan | Savings by lever, timing, working-capital release |
| Suppliers | Supplier master with payment terms and working-capital effect |
| Spend Data | ~2,500 invoice lines 2024–2025 (source for all formulas) |

All results are live formulas (SUMIFS, COUNTIF, SUMPRODUCT): change a weight, a threshold or a risk score and the quadrants, savings and charts update.

## Repository
```
Spend_Analysis_Kraljic.xlsx   the model
python/generate_data.py       synthetic data generator (seed 7)
python/build_model.py         builds the workbook with formulas (openpyxl)
python/analysis.py            the same analysis in pandas (cross-check)
python/charts.py              labelled Kraljic chart for this README
data/processed/*.csv          source tables
assets/                       charts and sheet images
```

**Tools:** Excel (formula model, scenario inputs) · Python (pandas, openpyxl, matplotlib) · Julia Mosina · 2026
