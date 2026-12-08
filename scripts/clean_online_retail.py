"""
Online Retail - Data Cleaning Pipeline
======================================
Source : Chen, D. (2015). Online Retail [Dataset]. UCI Machine Learning Repository.
         https://doi.org/10.24432/C5BW33   (CC BY 4.0)
         https://archive.ics.uci.edu/dataset/352/online+retail

Principles
  * The raw file is never modified (read-only input).
  * Nothing is deleted except exact duplicate rows, which are exported separately.
  * Questionable rows are FLAGGED and classified, not silently corrected.
  * Every action is counted and written to the cleaning log.
  * Row counts and monetary totals are reconciled before/after.

Usage:  python clean_online_retail.py <raw_xlsx> <output_dir>
"""
import sys, json, hashlib
import numpy as np
import pandas as pd

RAW_PATH = sys.argv[1] if len(sys.argv) > 1 else "Online_Retail.xlsx"
OUT_DIR = sys.argv[2] if len(sys.argv) > 2 else "."

# ----------------------------------------------------------------------------
# 0. LOAD RAW (everything as object so Excel's type inconsistencies stay visible)
# ----------------------------------------------------------------------------
raw = pd.read_excel(RAW_PATH, sheet_name="Online Retail", dtype=object)
raw.insert(0, "RawRowID", np.arange(2, len(raw) + 2))  # Excel row number (header = row 1)
md5 = hashlib.md5(open(RAW_PATH, "rb").read()).hexdigest()
N_RAW = len(raw)

log = []  # cleaning log entries


def add_log(issue, fields, n, action, rationale, impact=""):
    log.append({
        "LogID": f"CL-{len(log) + 1:02d}", "Issue": issue, "Field(s)": fields,
        "Records affected": int(n), "Action": action, "Rationale": rationale,
        "Impact / note": impact,
    })


# ----------------------------------------------------------------------------
# 1. PROFILE (before any change)
# ----------------------------------------------------------------------------
df = raw.copy()
q_raw = pd.to_numeric(df["Quantity"])
p_raw = pd.to_numeric(df["UnitPrice"])
inv_raw = df["InvoiceNo"].astype(str)
sc_raw = df["StockCode"].astype(str)
amt_raw = q_raw * p_raw

prof = {
    "rows": N_RAW, "columns": 8,
    "distinct_invoices": int(inv_raw.nunique()),
    "distinct_stockcodes": int(sc_raw.nunique()),
    "distinct_customers": int(df["CustomerID"].dropna().nunique()),
    "distinct_countries": int(df["Country"].nunique()),
    "date_min": str(pd.to_datetime(df["InvoiceDate"]).min()),
    "date_max": str(pd.to_datetime(df["InvoiceDate"]).max()),
    "missing_description": int(df["Description"].isna().sum()),
    "missing_customer": int(df["CustomerID"].isna().sum()),
    "invoiceno_int": int(df["InvoiceNo"].map(lambda x: isinstance(x, (int, np.integer))).sum()),
    "invoiceno_str": int(df["InvoiceNo"].map(lambda x: isinstance(x, str)).sum()),
    "stockcode_int": int(df["StockCode"].map(lambda x: isinstance(x, (int, np.integer))).sum()),
    "stockcode_str": int(df["StockCode"].map(lambda x: isinstance(x, str)).sum()),
    "cancellation_rows": int(inv_raw.str.startswith("C").sum()),
    "neg_qty_rows": int((q_raw < 0).sum()),
    "zero_price_rows": int((p_raw == 0).sum()),
    "neg_price_rows": int((p_raw < 0).sum()),
    "gross_amount_all_rows": round(float(amt_raw.sum()), 2),
}

# ----------------------------------------------------------------------------
# 2. TYPE CORRECTION
# ----------------------------------------------------------------------------
desc_numeric = df["Description"].map(lambda x: isinstance(x, (int, float, np.integer)) and not pd.isna(x))
desc_numeric_val = df.loc[desc_numeric, "Description"].tolist()

df["InvoiceNo"] = inv_raw.str.strip()
df["StockCode"] = sc_raw.str.strip()
df["Quantity"] = q_raw.astype("int64")
df["UnitPrice"] = p_raw.astype("float64")
df["InvoiceDate"] = pd.to_datetime(df["InvoiceDate"], errors="coerce")
assert df["InvoiceDate"].notna().all(), "Unparseable dates found"
df["CustomerID"] = pd.to_numeric(df["CustomerID"], errors="coerce").astype("Int64").astype("string")

add_log("Mixed data types in identifier columns (InvoiceNo, StockCode)",
        "InvoiceNo, StockCode", prof["invoiceno_str"] + prof["stockcode_str"],
        "Cast both columns to text.",
        "Identifiers are labels, not quantities. Excel stored purely numeric codes as numbers and codes with letters as text, "
        "which breaks joins and sorting. Cancellation prefix 'C' and codes such as 85123A require text.",
        f"InvoiceNo: {prof['invoiceno_int']:,} numeric / {prof['invoiceno_str']:,} text. "
        f"StockCode: {prof['stockcode_int']:,} numeric / {prof['stockcode_str']:,} text.")
add_log("CustomerID stored as decimal because of blanks", "CustomerID", prof["missing_customer"],
        "Cast to whole-number text; blanks kept as missing (not imputed).",
        "A customer ID is a label. Decimal storage (17850.0) would break joins to a customer table in SQL/Power BI.")
if desc_numeric.any():
    add_log("Description stored as a number", "Description", desc_numeric.sum(),
            "Cast to text.", "Free-text field must be text.", f"Value(s) found: {desc_numeric_val}")

# ----------------------------------------------------------------------------
# 3. TEXT STANDARDISATION
# ----------------------------------------------------------------------------
desc0 = df["Description"].astype("string")
ws_trail = int((desc0.dropna() != desc0.dropna().str.rstrip()).sum())
ws_lead = int((desc0.dropna() != desc0.dropna().str.lstrip()).sum())
ws_double = int(desc0.dropna().str.contains(r"\s{2,}").sum())
not_upper = int((desc0.dropna().str.strip() != desc0.dropna().str.strip().str.upper()).sum())

desc1 = desc0.str.replace(r"\s+", " ", regex=True).str.strip()
n_ws_changed = int((desc1.dropna() != desc0.dropna()).sum())
desc2 = desc1.str.upper()
desc2 = desc2.mask(desc2 == "", pd.NA)
n_case_changed = int((desc2.dropna() != desc1.dropna()).sum())
df["Description"] = desc2

add_log("Leading/trailing/repeated spaces in Description", "Description", n_ws_changed,
        "Trimmed and collapsed repeated spaces.",
        "Invisible whitespace makes identical products look different in group-bys and joins.",
        f"Trailing: {ws_trail:,}; leading: {ws_lead:,}; repeated internal spaces: {ws_double:,} (rows can overlap).")
add_log("Inconsistent letter case in Description", "Description", n_case_changed,
        "Converted to upper case (the dominant convention in the file).",
        "Mixed case (e.g. 'Manual', 'check', 'damaged') splits otherwise identical labels.",
        "Original text remains in the raw file; RawRowID links every clean row back to it.")

sc_before = df["StockCode"]
sc_after = sc_before.str.upper()
n_sc_case = int((sc_before != sc_after).sum())
codes_lower = int(sc_before[sc_before != sc_after].nunique())
merged_codes = int(sc_before.nunique() - sc_after.nunique())
df["StockCode"] = sc_after
add_log("Lower-case variants of StockCode", "StockCode", n_sc_case,
        "Converted to upper case.",
        "The same product appeared as e.g. '47566B' and '47566b', which fragments product-level totals.",
        f"{codes_lower} lower-case codes affected; distinct StockCodes fell by {merged_codes} (these existed in both forms).")

# ----------------------------------------------------------------------------
# 4. EXACT DUPLICATES (after standardisation)
# ----------------------------------------------------------------------------
key_cols = ["InvoiceNo", "StockCode", "Description", "Quantity", "InvoiceDate", "UnitPrice", "CustomerID", "Country"]
dup_mask = df.duplicated(subset=key_cols, keep="first")
dups = df[dup_mask].copy()
raw_dup_count = int(raw.drop(columns="RawRowID").duplicated().sum())
dups_value = round(float((dups["Quantity"] * dups["UnitPrice"]).sum()), 2)
df = df[~dup_mask].copy()
add_log("Exact duplicate rows (all 8 business columns identical)", "All", len(dups),
        "Removed the 2nd+ copy; kept the first. Removed rows exported to removed_duplicates.csv.",
        "The file has no line-number column, so identical lines cannot be proven to be separate scans of the same item. "
        "Treated as duplicate system records. ASSUMPTION - run a sensitivity check if exact line counts matter.",
        f"Raw duplicate count before standardisation: {raw_dup_count:,}. Surplus value removed (Qty x Price): GBP {dups_value:,.2f}. "
        "Repeated InvoiceNo+StockCode with DIFFERENT quantity/price/time were NOT removed.")

# ----------------------------------------------------------------------------
# 5. COUNTRY STANDARDISATION
# ----------------------------------------------------------------------------
country_map = {"EIRE": "Ireland", "RSA": "South Africa", "USA": "United States"}
n_country = int(df["Country"].isin(country_map).sum())
n_unspec = int((df["Country"] == "Unspecified").sum())
n_ec = int((df["Country"] == "European Community").sum())
df["Country"] = df["Country"].replace(country_map)
add_log("Non-standard country names", "Country", n_country,
        "Renamed EIRE->Ireland, RSA->South Africa, USA->United States.",
        "Aligns labels with standard country names so the field joins to reference/geo tables.",
        f"'Unspecified' ({n_unspec:,} rows) and 'European Community' ({n_ec:,} rows) left as-is: they cannot be resolved to a country without "
        "assumptions. Filter them out of country-level maps.")

multi_country = df.dropna(subset=["CustomerID"]).groupby("CustomerID")["Country"].nunique()
n_multi_cust = int((multi_country > 1).sum())
add_log("Customers recorded in more than one country", "CustomerID, Country",
        int(df["CustomerID"].isin(multi_country[multi_country > 1].index).sum()),
        "Reported only - no change.", "Could be genuine (shipping to different countries) or an ID collision. Cannot be resolved from this file.",
        f"{n_multi_cust} customers affected, all in non-UK markets.")

# ----------------------------------------------------------------------------
# 6. LINE CLASSIFICATION AND FLAGS
# ----------------------------------------------------------------------------
df["IsCancellation"] = df["InvoiceNo"].str.startswith("C")
fee_codes = {"POST", "DOT", "M", "C2", "D", "S", "BANK CHARGES", "AMAZONFEE", "CRUK"}
is_fee = df["StockCode"].isin(fee_codes)
is_voucher = df["StockCode"].str.startswith("GIFT_")
is_baddebt = df["InvoiceNo"].str.startswith("A") | (df["StockCode"] == "B")
is_stock_adj = (df["Quantity"] < 0) & ~df["IsCancellation"] & (df["UnitPrice"] == 0)
is_zero_price = (df["UnitPrice"] == 0) & ~is_stock_adj

df["LineType"] = np.select(
    [is_baddebt, is_fee, is_voucher, is_stock_adj, is_zero_price],
    ["Bad Debt Adjustment", "Fee / Service", "Gift Voucher", "Stock Adjustment", "Zero-Price Item"],
    default="Product")
df["InAnalysisScope"] = df["LineType"].eq("Product")
df["HasCustomerID"] = df["CustomerID"].notna()
df["IsExtremeQty"] = df["Quantity"].abs() >= 5000
df["LineAmount"] = (df["Quantity"] * df["UnitPrice"]).round(2)

lt = df["LineType"].value_counts()
lt_amt = df.groupby("LineType")["LineAmount"].sum().round(2)

add_log("Cancellation invoices (InvoiceNo starts with 'C')", "InvoiceNo, Quantity", int(df["IsCancellation"].sum()),
        "Flagged IsCancellation; kept with negative quantity.",
        "Needed to compute net revenue and return rates. Verified every C-invoice line has negative quantity.",
        "Gross sales = non-cancellation Product lines; net = gross + cancellations.")
add_log("Non-product lines mixed with product sales (postage, manual entries, fees, discounts, samples, bank charges, Amazon fees)",
        "StockCode", int(is_fee.sum()),
        "Classified as LineType = 'Fee / Service' (codes: " + ", ".join(sorted(fee_codes)) + ").",
        "These are not merchandise. Including them would distort product revenue, average price and product rankings. Kept, not deleted, because they carry real financial value.",
        f"Net value of this group: GBP {lt_amt.get('Fee / Service', 0):,.2f}.")
add_log("Gift vouchers", "StockCode", int(is_voucher.sum()), "Classified as LineType = 'Gift Voucher'.",
        "Vouchers are a different revenue type from merchandise.")
add_log("Bad-debt adjustment lines (invoice prefix 'A', StockCode 'B', negative unit price)", "InvoiceNo, StockCode, UnitPrice",
        int(is_baddebt.sum()), "Classified as LineType = 'Bad Debt Adjustment'; excluded from analysis scope.",
        "Accounting adjustments, not sales. They are the only rows with a negative UnitPrice.",
        f"Net value: GBP {lt_amt.get('Bad Debt Adjustment', 0):,.2f}.")
add_log("Negative quantity without a cancellation invoice, zero price (stock write-offs)", "Quantity, UnitPrice, Description",
        int(is_stock_adj.sum()), "Classified as LineType = 'Stock Adjustment'; excluded from analysis scope.",
        "Descriptions such as 'damaged', 'check', 'thrown away' show internal inventory write-offs, not customer returns. Counting them as returns would overstate return rates.",
        "All have no CustomerID.")
add_log("Zero-price positive-quantity lines", "UnitPrice", int((df["LineType"] == "Zero-Price Item").sum()),
        "Classified as LineType = 'Zero-Price Item'; excluded from analysis scope.",
        "Likely stock corrections, samples or free items. They add units but no revenue and would deflate average price.",
        "Cannot be confirmed from the file - hypothesis only.")
n_extreme = int(df["IsExtremeQty"].sum())
add_log("Extreme quantities (|Quantity| >= 5,000)", "Quantity", n_extreme,
        "Flagged IsExtremeQty; retained.",
        "Outliers are not removed just because they are large. Two of them (74,215 and 80,995 units) are reversed within minutes by an equal and opposite cancellation by the same customer, so they net to zero. The rest are write-offs or large one-offs.",
        "Check results with and without these rows if you report averages.")
multi_ts = df.groupby("InvoiceNo")["InvoiceDate"].nunique()
n_multi_ts = int((multi_ts > 1).sum())
add_log("Invoices with more than one timestamp", "InvoiceDate", n_multi_ts,
        "Reported only - no change.", "Timestamps differ by at most one minute within an invoice, which is consistent with processing time and does not affect any metric.")

# ----------------------------------------------------------------------------
# 7. MISSING VALUES
# ----------------------------------------------------------------------------
miss_cust = int(df["CustomerID"].isna().sum())
uk = df["Country"] == "United Kingdom"
miss_uk = float(df.loc[uk, "CustomerID"].isna().mean())
miss_non_uk = float(df.loc[~uk, "CustomerID"].isna().mean())
add_log("Missing CustomerID", "CustomerID", miss_cust,
        "Retained as missing; added HasCustomerID flag. Not imputed.",
        "An ID cannot be inferred. Dropping these rows would remove about a quarter of the data and bias revenue. Customer-level analysis (RFM, retention) must filter on HasCustomerID.",
        f"Missingness is not random: {miss_uk:.1%} of UK lines vs {miss_non_uk:.1%} of non-UK lines. A possible explanation is guest/unregistered checkout - unverified hypothesis.")

# canonical description per StockCode from valid sale lines (qty>0, price>0, not cancel)
valid = df[(df["Quantity"] > 0) & (df["UnitPrice"] > 0) & ~df["IsCancellation"] & df["Description"].notna()]
canon = (valid.groupby(["StockCode", "Description"]).size().reset_index(name="n")
         .sort_values(["StockCode", "n", "Description"], ascending=[True, False, True])
         .drop_duplicates("StockCode").set_index("StockCode")["Description"])
n_codes_variants = int((valid.groupby("StockCode")["Description"].nunique() > 1).sum())
desc_before = df["Description"].copy()
df["ProductDescription"] = df["StockCode"].map(canon)
df["ProductDescription"] = df["ProductDescription"].fillna(df["Description"])
n_filled = int((desc_before.isna() & df["ProductDescription"].notna()).sum())
n_still_missing = int(df["ProductDescription"].isna().sum())
n_desc_changed = int((desc_before.notna() & (df["ProductDescription"] != desc_before)).sum())

add_log("Missing Description", "Description", int(desc_before.isna().sum()),
        "Created ProductDescription: filled from the StockCode's most frequent description where available.",
        "Descriptions are recoverable from the StockCode. Original Description column kept untouched.",
        f"{n_filled:,} filled; {n_still_missing:,} remain blank (no valid sale exists for that StockCode). "
        "All missing-description rows have zero price and no customer, which suggests they are internal stock records.")
add_log("Several different descriptions for one StockCode", "Description, StockCode", n_desc_changed,
        "ProductDescription = most frequent description among valid sale lines for that StockCode.",
        "Many variants are internal notes typed over the product name (e.g. 'check', 'wet/rusty'). Using one canonical name makes product-level reporting consistent.",
        f"{n_codes_variants} StockCodes had more than one description on valid sale lines. ASSUMPTION: a code is one product; genuine product renames over time would be masked.")

# ----------------------------------------------------------------------------
# 8. DATE VALIDATION AND DERIVED FIELDS
# ----------------------------------------------------------------------------
df["YearMonth"] = df["InvoiceDate"].dt.strftime("%Y-%m")
add_log("Date validation", "InvoiceDate", len(df), "Validated - no change.",
        "All timestamps parse as valid dates within 01 Dec 2010 - 09 Dec 2011, matching the source documentation.",
        "LIMITATION: December 2011 is a partial month (ends 9 Dec). Do not compare it with full months or compute YoY for December.")
add_log("Derived fields", "LineAmount, YearMonth, LineType, flags", len(df),
        "Added LineAmount (Quantity x UnitPrice, 2 dp), YearMonth, LineType, IsCancellation, InAnalysisScope, HasCustomerID, IsExtremeQty, ProductDescription, RawRowID.",
        "Supports revenue analysis and traceability back to the raw file.",
        "Raw columns are preserved; RawRowID = the row number in the original Excel sheet.")

# ----------------------------------------------------------------------------
# 9. VALIDATION CHECKS (must all pass)
# ----------------------------------------------------------------------------
checks = []


def chk(name, ok, detail=""):
    checks.append({"Check": name, "Result": "PASS" if ok else "FAIL", "Detail": detail})
    assert ok, f"Validation failed: {name} {detail}"


chk("Row balance: raw = clean + removed duplicates", N_RAW == len(df) + len(dups), f"{N_RAW:,} = {len(df):,} + {len(dups):,}")
chk("No exact duplicate rows remain", not df.duplicated(subset=key_cols).any())
chk("No missing InvoiceNo / StockCode / Quantity / UnitPrice / InvoiceDate / Country",
    df[["InvoiceNo", "StockCode", "Quantity", "UnitPrice", "InvoiceDate", "Country"]].notna().all().all())
chk("Every cancellation line has negative Quantity", bool((df.loc[df["IsCancellation"], "Quantity"] < 0).all()))
chk("No negative quantity on non-cancellation Product lines", bool((df.loc[df["InAnalysisScope"] & ~df["IsCancellation"], "Quantity"] > 0).all()))
chk("No zero or negative price in analysis scope", bool((df.loc[df["InAnalysisScope"], "UnitPrice"] > 0).all()))
chk("Every line has exactly one LineType", df["LineType"].notna().all())
chk("RawRowID is unique", df["RawRowID"].is_unique)
chk("Invoice count unchanged by deduplication", df["InvoiceNo"].nunique() == prof["distinct_invoices"],
    f"{df['InvoiceNo'].nunique():,} vs {prof['distinct_invoices']:,}")
total_clean = round(float(df["LineAmount"].sum()), 2)
chk("Monetary reconciliation: raw total = clean total + removed duplicates",
    abs(prof["gross_amount_all_rows"] - (total_clean + dups_value)) < 0.05,
    f"{prof['gross_amount_all_rows']:,.2f} = {total_clean:,.2f} + {dups_value:,.2f}")
# netted pairs
big = df[df["Quantity"].abs().isin([74215, 80995])]
chk("Extreme +/- pairs net to zero", abs(big["LineAmount"].sum()) < 0.01, f"net {big['LineAmount'].sum():.2f}")

# ----------------------------------------------------------------------------
# 10. RECONCILIATION TABLE
# ----------------------------------------------------------------------------
def rec_row(metric, raw_v, clean_v, removed_v, note=""):
    return {"Metric": metric, "Raw": raw_v, "Clean": clean_v, "Removed": removed_v, "Note": note}


rec = [
    rec_row("Rows", N_RAW, len(df), len(dups), "Only exact duplicates removed"),
    rec_row("Total LineAmount, all lines (GBP)", prof["gross_amount_all_rows"], total_clean, dups_value, "Qty x UnitPrice"),
    rec_row("Distinct InvoiceNo", prof["distinct_invoices"], int(df["InvoiceNo"].nunique()), 0, "No invoice lost"),
    rec_row("Distinct CustomerID", prof["distinct_customers"], int(df["CustomerID"].nunique()), 0, "No customer lost"),
    rec_row("Distinct StockCode", prof["distinct_stockcodes"], int(df["StockCode"].nunique()), 0,
            "Fall = upper-casing merged case variants (not row removal)"),
]
raw_cancel_rows = prof["cancellation_rows"]
rec.append(rec_row("Cancellation rows", raw_cancel_rows, int(df["IsCancellation"].sum()), int(dups["InvoiceNo"].str.startswith("C").sum())))

# Revenue bridge (clean data)
prod = df[df["InAnalysisScope"]]
gross_sales = round(float(prod.loc[~prod["IsCancellation"], "LineAmount"].sum()), 2)
returns = round(float(prod.loc[prod["IsCancellation"], "LineAmount"].sum()), 2)
bridge = {
    "gross_product_sales": gross_sales, "product_cancellations": returns,
    "net_product_revenue": round(gross_sales + returns, 2),
    "other_lines_by_type": {k: float(v) for k, v in lt_amt.items() if k != "Product"},
    "total_clean": total_clean,
}
chk("Revenue bridge: Product net + other line types = clean total",
    abs(bridge["net_product_revenue"] + sum(bridge["other_lines_by_type"].values()) - total_clean) < 0.05)

# ----------------------------------------------------------------------------
# 11. EXPORT
# ----------------------------------------------------------------------------
out_cols = ["RawRowID", "InvoiceNo", "StockCode", "Description", "ProductDescription", "Quantity", "InvoiceDate", "UnitPrice",
            "LineAmount", "CustomerID", "Country", "YearMonth", "LineType", "IsCancellation", "InAnalysisScope",
            "HasCustomerID", "IsExtremeQty"]
df = df.sort_values("RawRowID")[out_cols]
df.to_csv(f"{OUT_DIR}/online_retail_clean.csv", index=False, date_format="%Y-%m-%d %H:%M:%S")
dups.sort_values("RawRowID")[["RawRowID"] + key_cols].to_csv(f"{OUT_DIR}/removed_duplicates.csv", index=False,
                                                              date_format="%Y-%m-%d %H:%M:%S")

# Summary tables used by the report
lt_tbl = (df.groupby("LineType").agg(Rows=("LineType", "size"), Amount=("LineAmount", "sum")).round(2)
          .reset_index().sort_values("Rows", ascending=False))
miss_tbl = pd.DataFrame({
    "Column": raw.columns[1:],
    "Missing (raw)": [int(raw[c].isna().sum()) for c in raw.columns[1:]],
})
miss_tbl["% missing"] = (miss_tbl["Missing (raw)"] / N_RAW).round(4)

res = {
    "md5": md5, "profile": prof, "log": log, "checks": checks, "reconciliation": rec, "bridge": bridge,
    "line_types": lt_tbl.to_dict("records"), "missing": miss_tbl.to_dict("records"),
    "clean_rows": len(df), "dup_rows": len(dups), "dups_value": dups_value,
    "date_min_clean": str(df["InvoiceDate"].min()), "date_max_clean": str(df["InvoiceDate"].max()),
    "miss_uk": miss_uk, "miss_non_uk": miss_non_uk,
}
json.dump(res, open(f"{OUT_DIR}/_results.json", "w"), indent=2, default=str)
print(json.dumps({k: res[k] for k in ["clean_rows", "dup_rows", "dups_value", "bridge"]}, indent=2, default=str))
for c in checks:
    print(c["Result"], "-", c["Check"], c["Detail"])
