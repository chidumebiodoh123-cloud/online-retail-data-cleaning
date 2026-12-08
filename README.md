# Online Retail: Data Cleaning & Financial Reconciliation

**Objective:** Audit a real-world UK e-commerce transaction workbook (**541,909 rows**), apply reversible and documented cleaning rules without altering raw values, and reconcile row counts and monetary totals to the penny.

---

## Executive Summary

Although the UCI Online Retail documentation states the dataset contains no missing values, profiling identified **1,454 missing descriptions** and **135,080 missing customer IDs (24.9%)**. The raw extract also includes **5,268 exact duplicate records** (**GBP 21,740.98**), **9,288 cancellation lines** (`InvoiceNo` prefixed with `C`), **1,336 internal inventory write-offs** recorded with negative quantities and zero unit price, and **2,903 non-merchandise lines** (postage, bank charges, Amazon fees, manual entries, and discounts) mixed directly into product transactions.

After deduplication and rule-based classification, **536,641 clean records** remain. Only exact duplicate rows were removed (and exported separately for audit); all other anomalies are preserved via explicit classification columns (`LineType`, `IsCancellation`, `InAnalysisScope`, `HasCustomerID`, `IsExtremeQty`) and linked to the source via `RawRowID`. Net merchandise revenue equals **GBP 9,771,318.16**, with customer cancellations representing **4.6%** of gross product sales (**GBP 10,247,219.32**).

---

## Data Source & Tools

- **Dataset:** Chen, D. (2015). *Online Retail* [Dataset]. UCI Machine Learning Repository. [https://doi.org/10.24432/C5BW33](https://doi.org/10.24432/C5BW33)
- **Licence:** CC BY 4.0
- **Coverage:** 01 Dec 2010 – 09 Dec 2011 (UK-based online gift retailer with significant wholesale volume)
- **Source Checksum (MD5):** `8f8e6d94ba88f976f4d8290cb2dea7fd`
- **Tech Stack:** Python (`pandas`, `numpy`, `openpyxl`), Microsoft Excel (automated audit workbook with live reconciliation formulas)

---

## Cleaning Methodology

1. **Profile Raw Data Unmodified:** Ingest `Online Retail.xlsx` strictly as `object` dtype to expose mixed Excel types (numeric vs. string `InvoiceNo` and `StockCode`, float-cast `CustomerID`, and numeric-stored `Description`).
2. **Standardize & Preserve Lineage:** Assign `RawRowID` (exact Excel row index) to every record, normalize whitespace/casing across `StockCode` and `Description`, and preserve original columns alongside standardized fields (`ProductDescription`).
3. **Separate Deduplication from Filtering:** Remove only 100% identical 8-column rows (`5,268` records) and export them to `data/clean/removed_duplicates.csv`. Retain repeated `InvoiceNo + StockCode` lines with differing quantities, prices, or timestamps.
4. **Classify Transaction Grain (`LineType`):** Tag non-product entries (`Fee / Service`, `Stock Adjustment`, `Zero-Price Item`, `Gift Voucher`, `Bad Debt Adjustment`) so merchandise KPIs remain uncontaminated while financial totals still bridge cleanly.
5. **Log & Validate:** Document every transformation in **22 audit log entries** (`CL-01` to `CL-22`) and verify **12 automated assertions** in `data/clean/_results.json` and `docs/Online_Retail_Cleaning_Report.xlsx`.

---

## Key Cleaning Decisions

| Issue | Records Affected | Rule Applied | Rationale |
|---|---:|---|---|
| Exact duplicate rows | 5,268 | Removed 2nd+ copy; exported separately | No line-number field exists; identical 8-column records treated as duplicate system entries (sensitivity check recommended if exact scan counts matter) |
| Missing `CustomerID` | 135,080 (raw) / 135,037 (clean) | Retained; flagged `HasCustomerID = False` | Cannot be reliably imputed; dropping would erase ~25% of revenue-bearing lines. Cohort/RFM queries must filter on `HasCustomerID` |
| Cancellation lines (`C` prefix) | 9,288 (raw) / 9,251 (clean) | Retained; flagged `IsCancellation = True` | Required for net revenue and return-rate reporting |
| Postage, fees & manual entries | 2,903 | Retained; tagged `LineType = 'Fee / Service'` | Represent real financial activity (**GBP -34,934.96** net) but distort unit price and top-SKU rankings if mixed with merchandise |
| Negative quantity, zero price, non-`C` | 1,336 | Tagged `Stock Adjustment`; excluded from sales scope | Descriptions (`damaged`, `check`, `thrown away`) indicate internal stock write-offs rather than customer returns |
| Extreme quantities (`\|Qty\| >= 5,000`) | 11 | Retained; flagged `IsExtremeQty = True` | Two largest entries (`74,215` and `80,995` units) are reversed within minutes by matching cancellations and net to zero |
| Casing & whitespace inconsistencies | 128,367 / 3,036 / 1,977 | Trimmed spaces; standardized `StockCode` & `Description` to uppercase | Prevents identical SKUs (`47566B` vs. `47566b`) from splitting across multiple group-by rows |

---

## Raw-to-Clean Reconciliation

| Metric | Raw File | Clean Output | Removed Duplicates |
|---|---:|---:|---:|
| Total rows | 541,909 | 536,641 | 5,268 |
| Total `Quantity × UnitPrice` (GBP) | 9,747,747.93 | 9,726,006.95 | 21,740.98 |
| Distinct `InvoiceNo` | 25,900 | 25,900 | 0 |
| Distinct `CustomerID` | 4,372 | 4,372 | 0 |
| Distinct `StockCode` | 4,070 | 3,958 | 0 *(merged 112 case variants)* |
| Cancellation rows | 9,288 | 9,251 | 37 |

**Revenue Bridge (Clean Dataset):**
- Gross Product Sales: **GBP 10,247,219.32**
- Product Cancellations: **GBP -475,901.16**
- Net Product Revenue (`Product`): **GBP 9,771,318.16**
- Non-Merchandise Lines (`Fee / Service` + `Bad Debt Adjustment` + `Gift Voucher`): **GBP -45,311.21**
- **Total Clean Value Reconciled:** **GBP 9,726,006.95** *(12/12 automated checks PASS)*

---

## Limitations

- **Partial final month:** Data ends on **09 Dec 2011**; December 2011 must not be compared against full-month totals or used in YoY December comparisons.
- **Single-retailer wholesale mix:** Findings reflect one UK gift wholesaler/retailer during 2010–2011 and do not generalize to consumer retail broadly.
- **Missing `CustomerID` pattern:** Missingness is heavily skewed (**27.2%** of UK rows vs. **3.2%** of non-UK rows), consistent with guest/unregistered checkout (unverified hypothesis).
- **SKU naming assumption:** Mapping each `StockCode` to its mode valid description assumes one code represents one product over time.

---

## Repository Structure

```text
├── data/
│   ├── raw/                                 # Raw workbook instructions (Online_Retail.xlsx excluded)
│   └── clean/
│       ├── online_retail_clean.csv.gz       # Compressed cleaned dataset (~11.4 MB)
│       ├── removed_duplicates.csv           # 5,268 extracted exact duplicate rows
│       └── _results.json                    # Full profile, 22-entry audit log, 12 QA checks
├── docs/
│   └── Online_Retail_Cleaning_Report.xlsx   # Multi-tab Excel audit & reconciliation workbook
├── scripts/
│   ├── clean_online_retail.py               # Profiling, cleaning, and reconciliation script
│   └── build_report.py                      # Generates formatted Excel audit workbook
└── README.md
```

---

## How to Reproduce

```bash
pip install pandas numpy openpyxl
python scripts/clean_online_retail.py data/raw/Online_Retail.xlsx data/clean
python scripts/build_report.py data/clean/_results.json docs/Online_Retail_Cleaning_Report.xlsx
```

To read the cleaned dataset directly in Python:

```python
import pandas as pd
df = pd.read_csv("data/clean/online_retail_clean.csv.gz")
```
