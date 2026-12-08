import json, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

RES = json.load(open(sys.argv[1]))
OUT = sys.argv[2]

F = "Arial"
HDR_FILL = PatternFill("solid", start_color="1F3864")
SUB_FILL = PatternFill("solid", start_color="D9E2F3")
NOTE_FILL = PatternFill("solid", start_color="FFF2CC")
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="top")
BLUE = Font(name=F, size=10, color="0000FF")
BLACK = Font(name=F, size=10)
BOLD = Font(name=F, size=10, bold=True)


def title(ws, text, sub=None):
    ws["A1"] = text
    ws["A1"].font = Font(name=F, size=14, bold=True, color="1F3864")
    if sub:
        ws["A2"] = sub
        ws["A2"].font = Font(name=F, size=10, italic=True, color="595959")


def header(ws, row, cols):
    for i, c in enumerate(cols, 1):
        cell = ws.cell(row=row, column=i, value=c)
        cell.font = Font(name=F, size=10, bold=True, color="FFFFFF")
        cell.fill = HDR_FILL
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        cell.border = BORDER


def widths(ws, ws_widths):
    for i, w in enumerate(ws_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def body(cell, font=BLACK, fmt=None, wrap=True):
    cell.font = font
    cell.border = BORDER
    cell.alignment = WRAP if wrap else Alignment(vertical="top")
    if fmt:
        cell.number_format = fmt


wb = Workbook()
P = RES["profile"]

# ---------------------------------------------------------------- Overview
ws = wb.active
ws.title = "Overview"
title(ws, "Online Retail - Data Cleaning Report", "Portfolio project 1 of 3: Data Cleaning (retail)")
rows = [
    ("Dataset", "Online Retail"),
    ("Source (landing page)", "https://archive.ics.uci.edu/dataset/352/online+retail"),
    ("Source (DOI)", "https://doi.org/10.24432/C5BW33"),
    ("Citation", "Chen, D. (2015). Online Retail [Dataset]. UCI Machine Learning Repository. https://doi.org/10.24432/C5BW33"),
    ("Licence", "Creative Commons Attribution 4.0 International (CC BY 4.0). Credit the source when sharing or adapting."),
    ("Description of source", "Transactions between 01/12/2010 and 09/12/2011 for a UK-based, registered, non-store online retailer that mainly sells all-occasion gifts. Many customers are wholesalers."),
    ("Raw file analysed", "Online_Retail.xlsx (sheet 'Online Retail')"),
    ("Raw file MD5 checksum", RES["md5"]),
    ("Analysis date", "03 Dec 2026"),
    ("Raw shape", f"{P['rows']:,} rows x {P['columns']} columns"),
    ("Clean shape", f"{RES['clean_rows']:,} rows x 17 columns (8 raw + 9 added); {RES['dup_rows']:,} exact duplicate rows removed to a separate file"),
    ("Currency", "Pounds sterling (GBP), per the source documentation"),
    ("Grain", "One row = one invoice line (one product on one invoice). It is NOT one row per order."),
    ("Basis of counts in the Cleaning Log", "CL-01 to CL-07 are measured on the raw rows. CL-08 onward are measured on the de-duplicated rows, so a few counts differ slightly from raw (e.g. missing CustomerID 135,080 raw vs 135,037 after de-duplication)."),
]
r = 4
for k, v in rows:
    ws.cell(row=r, column=1, value=k)
    body(ws.cell(row=r, column=1), BOLD)
    ws.cell(row=r, column=2, value=v)
    body(ws.cell(row=r, column=2))
    r += 1
r += 1
ws.cell(row=r, column=1, value="Key assumptions and limitations").font = Font(name=F, size=11, bold=True, color="1F3864")
r += 1
notes = [
    "ASSUMPTION: rows identical in all 8 business columns are duplicate system records and were removed (kept first). The file has no line number, so this cannot be proven. Removed value: GBP %s." % f"{RES['dups_value']:,.2f}",
    "ASSUMPTION: each StockCode is one product, so the most frequent description on valid sale lines is used as ProductDescription.",
    "HYPOTHESIS (unverified): missing CustomerID reflects guest/unregistered checkout. The file cannot confirm this.",
    "LIMITATION: December 2011 covers only 1-9 Dec. Do not compare it with full months.",
    "LIMITATION: the source documentation states there are no missing values; this audit found %s missing Descriptions and %s missing CustomerIDs in the raw file." % (f"{P['missing_description']:,}", f"{P['missing_customer']:,}"),
    "LIMITATION: single company, UK-centred, 2010-2011, many wholesale customers. Findings do not generalise to retail overall.",
]
for n in notes:
    ws.cell(row=r, column=1, value="-")
    ws.cell(row=r, column=2, value=n)
    body(ws.cell(row=r, column=2))
    r += 1
widths(ws, [34, 120])

# ---------------------------------------------------------------- Quality Summary
ws = wb.create_sheet("Quality Summary")
title(ws, "Data quality assessment (raw file, before any change)")
header(ws, 3, ["Metric", "Value", "Comment"])
qs = [
    ("Rows", P["rows"], "Matches the 541,909 instances stated on the UCI page."),
    ("Distinct invoices", P["distinct_invoices"], ""),
    ("Distinct stock codes", P["distinct_stockcodes"], "Includes 33 non-product codes and lower-case duplicates of existing codes."),
    ("Distinct customers", P["distinct_customers"], "Excludes rows with no CustomerID."),
    ("Distinct countries", P["distinct_countries"], "Includes 'Unspecified' and 'European Community'."),
    ("First invoice timestamp", P["date_min"], ""),
    ("Last invoice timestamp", P["date_max"], "December 2011 is a partial month."),
    ("Rows with missing Description", P["missing_description"], "All have zero price and no CustomerID."),
    ("Rows with missing CustomerID", P["missing_customer"], "About a quarter of all rows."),
    ("Cancellation rows (InvoiceNo starts with C)", P["cancellation_rows"], "All have negative Quantity."),
    ("Rows with negative Quantity", P["neg_qty_rows"], "Cancellations plus stock write-offs."),
    ("Rows with zero UnitPrice", P["zero_price_rows"], ""),
    ("Rows with negative UnitPrice", P["neg_price_rows"], "Bad-debt adjustments."),
    ("Exact duplicate rows (raw)", RES["dup_rows"], "Surplus copies; first occurrence retained."),
    ("Total Qty x UnitPrice, all raw rows (GBP)", P["gross_amount_all_rows"], "Mixes sales, returns, fees and adjustments - not a revenue figure."),
]
r = 4
for m, v, c in qs:
    ws.cell(row=r, column=1, value=m); body(ws.cell(row=r, column=1))
    ws.cell(row=r, column=2, value=v); body(ws.cell(row=r, column=2), BLUE, "#,##0.00" if isinstance(v, float) else "#,##0" if isinstance(v, int) else None)
    ws.cell(row=r, column=3, value=c); body(ws.cell(row=r, column=3))
    r += 1
rows_cell = "$B$4"  # Rows
r += 1
ws.cell(row=r, column=1, value="Missing values by column (raw)").font = Font(name=F, size=11, bold=True, color="1F3864")
r += 1
header(ws, r, ["Column", "Missing", "% of rows"])
r += 1
for m in RES["missing"]:
    ws.cell(row=r, column=1, value=m["Column"]); body(ws.cell(row=r, column=1))
    ws.cell(row=r, column=2, value=m["Missing (raw)"]); body(ws.cell(row=r, column=2), BLUE, "#,##0")
    ws.cell(row=r, column=3, value=f"=B{r}/{rows_cell}"); body(ws.cell(row=r, column=3), BLACK, "0.00%")
    r += 1
widths(ws, [46, 24, 70])

# ---------------------------------------------------------------- Cleaning Log
ws = wb.create_sheet("Cleaning Log")
title(ws, "Cleaning log", "Every action: issue, field, records affected, action, rationale. Raw data is never modified.")
cols = ["LogID", "Issue", "Field(s)", "Records affected", "Action", "Rationale", "Impact / note"]
header(ws, 4, cols)
r = 5
for e in RES["log"]:
    for i, c in enumerate(cols, 1):
        cell = ws.cell(row=r, column=i, value=e[c])
        body(cell, BLACK, "#,##0" if c == "Records affected" else None)
    r += 1
ws.freeze_panes = "A5"
widths(ws, [8, 40, 22, 14, 44, 60, 60])

# ---------------------------------------------------------------- Business Rules
ws = wb.create_sheet("Business Rules")
title(ws, "Business rules applied", "Rules are evaluated in the order shown; the first match sets LineType.")
header(ws, 4, ["Priority", "LineType", "Rule", "In analysis scope?", "Reason"])
rules = [
    (1, "Bad Debt Adjustment", "InvoiceNo starts with 'A' OR StockCode = 'B'", "No", "Accounting adjustment, not a sale."),
    (2, "Fee / Service", "StockCode in POST, DOT, M, C2, D, S, BANK CHARGES, AMAZONFEE, CRUK", "No", "Postage, manual entries, discounts, samples, carriage, bank/marketplace fees and commissions are not merchandise."),
    (3, "Gift Voucher", "StockCode starts with GIFT_", "No", "Different revenue type."),
    (4, "Stock Adjustment", "Quantity < 0 AND InvoiceNo does not start with 'C' AND UnitPrice = 0", "No", "Internal write-offs ('damaged', 'check', 'thrown away'), not customer returns."),
    (5, "Zero-Price Item", "UnitPrice = 0 (remaining rows)", "No", "No revenue; likely free stock or corrections (hypothesis)."),
    (6, "Product", "Everything else", "Yes", "Merchandise sales (Quantity > 0) and customer cancellations (InvoiceNo starts with 'C', Quantity < 0)."),
]
r = 5
for rule in rules:
    for i, v in enumerate(rule, 1):
        body(ws.cell(row=r, column=i, value=v))
    r += 1
r += 1
defs = [
    ("Gross product sales", "Sum of LineAmount where LineType = Product AND IsCancellation = False"),
    ("Product cancellations", "Sum of LineAmount where LineType = Product AND IsCancellation = True (negative)"),
    ("Net product revenue", "Gross product sales + Product cancellations"),
    ("Customer-level analysis", "Filter HasCustomerID = True. Do not impute CustomerID."),
    ("Monthly trend", "Exclude 2011-12 (partial month) or label it clearly."),
]
ws.cell(row=r, column=1, value="Metric definitions (KPI dictionary starter)").font = Font(name=F, size=11, bold=True, color="1F3864")
r += 1
header(ws, r, ["Metric", "Definition"])
r += 1
for k, v in defs:
    body(ws.cell(row=r, column=1, value=k), BOLD)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
    body(ws.cell(row=r, column=2, value=v))
    r += 1
widths(ws, [24, 24, 62, 18, 70])

# ---------------------------------------------------------------- Reconciliation
ws = wb.create_sheet("Reconciliation")
title(ws, "Reconciliation: raw vs clean", "Raw and Clean values come from the pipeline (blue = input). Check column is a live formula; 0 means reconciled.")
header(ws, 4, ["Metric", "Raw", "Clean", "Removed / merged", "Check (Raw - Clean - Removed)", "Status", "Note"])
r = 5
first = r
for x in RES["reconciliation"]:
    removed = x["Removed"]
    if x["Metric"] == "Distinct StockCode":
        removed = x["Raw"] - x["Clean"]
    money = "GBP" in x["Metric"]
    ws.cell(row=r, column=1, value=x["Metric"]); body(ws.cell(row=r, column=1))
    for col, v in ((2, x["Raw"]), (3, x["Clean"]), (4, removed)):
        ws.cell(row=r, column=col, value=v); body(ws.cell(row=r, column=col), BLUE, "#,##0.00" if money else "#,##0")
    ws.cell(row=r, column=5, value=f"=ROUND(B{r}-C{r}-D{r},2)"); body(ws.cell(row=r, column=5), BLACK, "#,##0.00" if money else "#,##0")
    ws.cell(row=r, column=6, value=f'=IF(E{r}=0,"OK","CHECK")'); body(ws.cell(row=r, column=6))
    ws.cell(row=r, column=7, value=x["Note"]); body(ws.cell(row=r, column=7))
    r += 1
last = r - 1
r += 1
ws.cell(row=r, column=1, value="Overall reconciliation status").font = BOLD
ws.cell(row=r, column=2, value=f'=IF(COUNTIF(F{first}:F{last},"OK")=ROWS(F{first}:F{last}),"ALL RECONCILED","REVIEW")')
body(ws.cell(row=r, column=2), BOLD)
r += 2

ws.cell(row=r, column=1, value="Revenue bridge (clean data, GBP)").font = Font(name=F, size=11, bold=True, color="1F3864")
r += 1
header(ws, r, ["LineType", "Rows", "Amount (GBP)", "In analysis scope?"])
r += 1
b0 = r
for x in RES["line_types"]:
    ws.cell(row=r, column=1, value=x["LineType"]); body(ws.cell(row=r, column=1))
    ws.cell(row=r, column=2, value=x["Rows"]); body(ws.cell(row=r, column=2), BLUE, "#,##0")
    ws.cell(row=r, column=3, value=x["Amount"]); body(ws.cell(row=r, column=3), BLUE, "#,##0.00;(#,##0.00);-")
    ws.cell(row=r, column=4, value="Yes" if x["LineType"] == "Product" else "No"); body(ws.cell(row=r, column=4))
    r += 1
b1 = r - 1
ws.cell(row=r, column=1, value="Total"); body(ws.cell(row=r, column=1), BOLD)
ws.cell(row=r, column=2, value=f"=SUM(B{b0}:B{b1})"); body(ws.cell(row=r, column=2), BOLD, "#,##0")
ws.cell(row=r, column=3, value=f"=SUM(C{b0}:C{b1})"); body(ws.cell(row=r, column=3), BOLD, "#,##0.00;(#,##0.00);-")
tot_row = r
r += 1
ws.cell(row=r, column=1, value="Clean total from Reconciliation table"); body(ws.cell(row=r, column=1))
ws.cell(row=r, column=3, value=f"=C{first + 1}"); body(ws.cell(row=r, column=3), BLACK, "#,##0.00")
r += 1
ws.cell(row=r, column=1, value="Difference (should be 0)"); body(ws.cell(row=r, column=1), BOLD)
ws.cell(row=r, column=3, value=f"=ROUND(C{tot_row}-C{r - 1},2)"); body(ws.cell(row=r, column=3), BOLD, "#,##0.00;(#,##0.00);0.00")
r += 2

B = RES["bridge"]
ws.cell(row=r, column=1, value="Product revenue split (clean data, GBP)").font = Font(name=F, size=11, bold=True, color="1F3864")
r += 1
header(ws, r, ["Measure", "", "Amount (GBP)"])
r += 1
g = r
ws.cell(row=r, column=1, value="Gross product sales"); body(ws.cell(row=r, column=1))
ws.cell(row=r, column=3, value=B["gross_product_sales"]); body(ws.cell(row=r, column=3), BLUE, "#,##0.00"); r += 1
ws.cell(row=r, column=1, value="Product cancellations"); body(ws.cell(row=r, column=1))
ws.cell(row=r, column=3, value=B["product_cancellations"]); body(ws.cell(row=r, column=3), BLUE, "#,##0.00;(#,##0.00)"); r += 1
ws.cell(row=r, column=1, value="Net product revenue"); body(ws.cell(row=r, column=1), BOLD)
ws.cell(row=r, column=3, value=f"=C{g}+C{g + 1}"); body(ws.cell(row=r, column=3), BOLD, "#,##0.00"); r += 1
ws.cell(row=r, column=1, value="Cancellations as % of gross product sales"); body(ws.cell(row=r, column=1))
ws.cell(row=r, column=3, value=f"=IF(C{g}=0,0,-C{g + 1}/C{g})"); body(ws.cell(row=r, column=3), BLACK, "0.0%"); r += 1
ws.cell(row=r, column=1, value="Check: net product revenue = Product row above (should be 0)"); body(ws.cell(row=r, column=1))
prod_row = b0  # Product is first (largest) row
ws.cell(row=r, column=3, value=f"=ROUND(C{g + 2}-C{prod_row},2)"); body(ws.cell(row=r, column=3), BOLD, "#,##0.00;(#,##0.00);0.00")
r += 2

ws.cell(row=r, column=1, value="Validation checks run by the pipeline").font = Font(name=F, size=11, bold=True, color="1F3864")
r += 1
header(ws, r, ["Check", "Result", "Detail"])
r += 1
for c in RES["checks"]:
    body(ws.cell(row=r, column=1, value=c["Check"]))
    body(ws.cell(row=r, column=2, value=c["Result"]), BOLD)
    body(ws.cell(row=r, column=3, value=c["Detail"]))
    r += 1
widths(ws, [58, 18, 20, 18, 22, 14, 52])

# ---------------------------------------------------------------- Data Dictionary
ws = wb.create_sheet("Data Dictionary")
title(ws, "Data dictionary: online_retail_clean.csv")
header(ws, 3, ["Column", "Type", "Origin", "Definition / derivation"])
dd = [
    ("RawRowID", "Integer", "Added", "Row number of the line in the original Excel sheet (header = row 1). Traces every clean row to the raw file."),
    ("InvoiceNo", "Text", "Raw (retyped)", "Invoice identifier. Prefix 'C' = cancellation; prefix 'A' = bad-debt adjustment."),
    ("StockCode", "Text", "Raw (standardised)", "Product/item code, upper-cased and trimmed. Includes non-product codes (see LineType)."),
    ("Description", "Text", "Raw (standardised)", "Description as recorded, trimmed, single-spaced, upper-case. May contain operational notes on adjustment lines."),
    ("ProductDescription", "Text", "Derived", "Most frequent description for the StockCode on valid sale lines; falls back to Description. 115 rows remain blank."),
    ("Quantity", "Integer", "Raw", "Units on the line. Negative on cancellations and stock write-offs."),
    ("InvoiceDate", "Datetime", "Raw", "Invoice date and time (no timezone stated in source)."),
    ("UnitPrice", "Decimal", "Raw", "Price per unit in GBP."),
    ("LineAmount", "Decimal", "Derived", "Quantity x UnitPrice, rounded to 2 dp."),
    ("CustomerID", "Text", "Raw (retyped)", "5-digit customer ID. Blank where not recorded (about 25% of raw rows)."),
    ("Country", "Text", "Raw (standardised)", "Customer country. EIRE, RSA, USA renamed; 'Unspecified' and 'European Community' unchanged."),
    ("YearMonth", "Text", "Derived", "YYYY-MM of InvoiceDate. 2011-12 is a partial month."),
    ("LineType", "Text", "Derived", "Product, Fee / Service, Gift Voucher, Stock Adjustment, Zero-Price Item, Bad Debt Adjustment (see Business Rules)."),
    ("IsCancellation", "Boolean", "Derived", "True if InvoiceNo starts with 'C'."),
    ("InAnalysisScope", "Boolean", "Derived", "True if LineType = Product. Use as the default filter for sales analysis."),
    ("HasCustomerID", "Boolean", "Derived", "True if CustomerID is present. Filter on this for customer analysis."),
    ("IsExtremeQty", "Boolean", "Derived", "True if the absolute Quantity is 5,000 or more. Retained, not removed."),
]
r = 4
for row in dd:
    for i, v in enumerate(row, 1):
        body(ws.cell(row=r, column=i, value=v))
    r += 1
widths(ws, [22, 12, 20, 110])

for s in wb.worksheets:
    s.sheet_view.showGridLines = False
wb.save(OUT)
print("saved", OUT)
