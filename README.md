# Supply Chain Performance

Power BI dashboard and procurement analysis of 100 SKUs across 5 suppliers, focused on supplier inspection quality, low-stock replenishment triage, and shipping speed versus cost. Revenue and cost figures are reported in the source file's currency units.

**Project site:** https://anilh252004-rgb.github.io/supply-chain-performance/

![Supply Chain Performance Overview dashboard screenshot](docs/images/1_overview.jpg)

## Key findings

- **Supplier quality failures concentrate in Supplier 4:** 61.0% of inspected SKUs failed quality checks (36 of 59 inspected; 41 remain pending). Supplier 4 failed 12 of 12 inspected SKUs (100.0% fail rate, 0 passed, 6 pending), compared with 31.6% at Supplier 1 (6 of 19 inspected). Supplier fail-rate differences are distinguishable from chance (permutation p = 0.003), whereas average defect rates across suppliers (1.80% to 2.67%) are too close to rank (p = 0.35).
- **27 low-stock SKUs carry 29.9% of revenue and split into three actions:** SKUs with fewer than 20 units in stock represent 172,899 of 577,605 total revenue. Only 6 passed inspection (Reorder now: 39,335; all from Supplier 1), 11 are pending inspection (Inspect first: 75,333), and 10 failed inspection (Fix quality first: 58,231, including SKU68 at 0 units in stock).
- **Longer supplier lead times are associated with higher defect rates:** SKUs with supplier lead times of 1-10 days (n = 29) average a 1.57% defect rate, versus 2.57% above 10 days (n = 71; 2.42% for 11-20 days and 2.66% for 21-30 days; r = 0.30, p = 0.002). This is an association, not proof of cause.
- **Shipping speed differs by mode, while transport cost gaps may be chance:** Road (4.7 days) and Air (5.1 days) ship faster than Rail (6.6 days) and Sea (7.1 days; p = 0.005). Transport cost differences by mode (p = 0.27) and route (p = 0.14) are not distinguishable from chance.

## Repository structure

```text
.
├── data/
│   └── supply_chain_data.csv              # Source dataset (100 SKUs, 24 columns)
├── docs/
│   ├── .nojekyll                          # Serves static site on GitHub Pages without Jekyll
│   ├── Supply_Chain_Performance_Report.docx  # Copy of the report for the site
│   ├── index.html                         # One-page project site with interactive low-stock table
│   └── images/
│       ├── 1_overview.jpg                 # Power BI Page 1: Overview
│       ├── 2_supplier_quality.jpg         # Power BI Page 2: Supplier Quality
│       └── 3_inventory_logistics.jpg      # Power BI Page 3: Inventory & Logistics
├── report/
│   ├── build_report.py                    # Report generation script
│   ├── Supply_Chain_Performance_Report.docx
│   ├── verified_figures.json              # Verified summary figures and p-values
│   └── charts/                            # Supporting report charts
├── Supply_Chain_Performance.pbix          # Single-file version, ready to open
├── Supply_Chain_Performance.pbip          # Power BI Project entry file
├── Supply_Chain_Performance.Report/       # PBIR report definition
├── Supply_Chain_Performance.SemanticModel/# TMDL star schema and 18 DAX measures
└── README.md
```

## How to open

Interactive filtering and drill-down require **Power BI Desktop** (free, Windows).

1. **Open the `.pbix` file (fastest):** Download [Supply_Chain_Performance.pbix](https://github.com/anilh252004-rgb/supply-chain-performance/raw/main/Supply_Chain_Performance.pbix) and open it directly in Power BI Desktop.
2. **Or open the `.pbip` project:** Clone this repository and open [Supply_Chain_Performance.pbip](Supply_Chain_Performance.pbip) in Power BI Desktop. The `DataFile` Power Query parameter stores an absolute file path, so update it to your local path to `data/supply_chain_data.csv` via **Home > Transform data > Edit parameters**, then apply and refresh.

## My role and AI use

This project was built with substantial help from AI tools (Claude and Google Antigravity).

- **What I did:** I chose the dataset, set the task (a Power BI dashboard and a written report in English), and directed the work.
- **What AI tools did:** They checked and analyzed the data, wrote the Power Query steps, data model and DAX measures, built the dashboard pages, and drafted the report and the site.
- **Related project:** My earlier [Q1/2027 campaign plan](https://anilh252004-rgb.github.io/procurement-supply-chain-analysis/) uses the same [public Kaggle dataset](https://www.kaggle.com/datasets/harshsingh2209/supply-chain-analysis). It selected Supplier 4 for five products, subject to sample approval. The inspection results here are a reason to keep that condition strict.

## Limitations

- **No dates:** The dataset has no order, promised, or delivery dates, so OTIF and time trends cannot be calculated.
- **Likely synthetic practice data:** Column distributions suggest a synthetic dataset rather than live operational records.
- **Revenue discrepancy:** Revenue differs from Price x Units sold by more than 5% for 97 of 100 SKUs; revenue is reported as given in the CSV.
- **Small group sizes:** With 100 SKUs total, subgroups are small (for example, Supplier 3 has 5 inspected SKUs and Sea transport has 17 SKUs).
- **Assumed column meanings:** Ambiguous headers (such as `Lead time` vs `Lead times`, `Costs` vs `Shipping costs`, and unnamed currency units) rely on explicit working assumptions.
- **41 SKUs pending inspection:** A large share of the catalog still has no final Pass or Fail result.
