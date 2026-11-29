"""
Data Cleaning & Reporting Automation
------------------------------------
One command takes a messy orders file and produces:
  - a clean dataset (CSV)
  - a cleaning log that records every fix
  - an Excel report with summary tables and charts
  - an HTML report with KPIs and visual summaries

Run:  python clean_and_report.py
      python clean_and_report.py --input path/to/your_file.csv
"""
import argparse
import base64
import difflib
import re
from datetime import datetime
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

BASE = Path(__file__).parent
DATA_DIR, OUT_DIR, IMG_DIR = BASE / "data", BASE / "reports", BASE / "images"
for d in (DATA_DIR, OUT_DIR, IMG_DIR):
    d.mkdir(exist_ok=True)

REGIONS = ["North", "South", "East", "West"]
CATEGORIES = ["Electronics", "Furniture", "Stationery", "Accessories"]
STATUSES = ["Paid", "Pending", "Refunded"]
PLACEHOLDERS = {"", "n/a", "na", "none", "null", "nan", "-", "--", "not available", "unknown"}
PALETTE = ["#0f766e", "#e08a1e", "#3b6fb6", "#b4467a", "#7a8b3c"]


# ===============================================================
# 0. Sample data: a deliberately messy file, created only if missing.
#    Use --input to run the same pipeline on your own file.
# ===============================================================
def make_messy_data(n=500, seed=11):
    rng = np.random.default_rng(seed)
    products = [("Laptop", "Electronics", 52000), ("Smartphone", "Electronics", 24000),
                ("Headphones", "Electronics", 3500), ("Office Chair", "Furniture", 7800),
                ("Standing Desk", "Furniture", 16500), ("Bookshelf", "Furniture", 5200),
                ("Notebook Pack", "Stationery", 450), ("Pen Set", "Stationery", 320),
                ("Backpack", "Accessories", 1800), ("Water Bottle", "Accessories", 650)]
    first = ["Aarav", "Priya", "Rohan", "Sneha", "Vikram", "Ananya", "Karan", "Neha", "Arjun", "Meera", "Rahul", "Pooja"]
    last = ["Sharma", "Verma", "Gupta", "Singh", "Mehta", "Kapoor", "Joshi", "Nair", "Reddy", "Iyer"]
    region_v = {"North": ["North", "north", "NORTH ", " north", "N", "Nrth"], "South": ["South", "south", "SOUTH", "S", "Souht"],
                "East": ["East", "east", "EAST ", "E"], "West": ["West", "west", "WEST", " West", "W"]}
    cat_v = {"Electronics": ["Electronics", "electronics", "ELECTRONICS", "Electronic", "Electronics "],
             "Furniture": ["Furniture", "furniture", "FURNITURE", "Furnitures"],
             "Stationery": ["Stationery", "stationary", "STATIONERY"],
             "Accessories": ["Accessories", "accessories", "Accessory"]}
    stat_v = {"Paid": ["Paid", "paid", "PAID", "Paid "], "Pending": ["Pending", "pending", "Pend"], "Refunded": ["Refunded", "refunded", "REFUNDED"]}
    month_w = np.array([6, 6, 7, 7, 8, 8, 8, 9, 10, 12, 16, 18], float)
    rows = []
    for i in range(n):
        p = products[rng.integers(len(products))]
        m = rng.choice(12, p=month_w / month_w.sum()) + 1
        d = datetime(2025, m, int(rng.integers(1, 28)))
        d_str = rng.choice([d.strftime("%Y-%m-%d"), d.strftime("%d/%m/%Y"), d.strftime("%B %d, %Y")], p=[.5, .3, .2])
        fn, ln = rng.choice(first), rng.choice(last)
        name = rng.choice([f"{fn} {ln}", f"{fn.upper()} {ln.upper()}", f"  {fn.lower()} {ln.lower()} ", f"{fn} {ln} "])
        email = f"{fn}.{ln}@mail.com".lower()
        r = rng.random()
        email = "" if r < .06 else email.replace("@", "#") if r < .11 else email.upper() if r < .3 else email
        price = p[2] * rng.uniform(.95, 1.05)
        price_s = rng.choice([f"₹{price:,.2f}", f"Rs. {price:.0f}", f"{price:.2f}"], p=[.4, .2, .4])
        price_s = "N/A" if rng.random() < .04 else price_s
        qty = int(rng.integers(1, 6) * (3 if p[2] < 1000 else 1))
        qty_s = "" if rng.random() < .03 else str(-qty) if rng.random() < .02 else str(qty)
        status = "" if rng.random() < .03 else rng.choice(stat_v[rng.choice(STATUSES, p=[.8, .12, .08])])
        rows.append([f"ORD-{1001 + i}", "Not available" if rng.random() < .01 else d_str,
                     "" if rng.random() < .02 else name, email, rng.choice(region_v[rng.choice(REGIONS)]),
                     rng.choice(cat_v[p[1]]), p[0], qty_s, price_s, status])
    df = pd.DataFrame(rows, columns=["Order_ID", "Order_Date", "Customer_Name", "Email", "Region",
                                     "Category", "Product", "Quantity", "Unit_Price", "Payment_Status"])
    dup_exact = df.sample(25, random_state=1)
    dup_id = df.sample(8, random_state=2).copy()
    dup_id["Customer_Name"] = dup_id["Customer_Name"].str.upper()
    return pd.concat([df, dup_exact, dup_id]).sample(frac=1, random_state=3).reset_index(drop=True)


# ===============================================================
# 1. Cleaning helpers
# ===============================================================
LOG = []


def note(step, issue, count, action):
    LOG.append({"Step": step, "Issue found": issue, "Rows affected": int(count), "Action taken": action})


def standardize(series, canon, aliases=None):
    """Map messy text to a canonical value: aliases first, then closest match."""
    aliases = aliases or {}
    lookup = {c.lower(): c for c in canon}

    def fix(v):
        if pd.isna(v):
            return np.nan
        key = re.sub(r"[^a-z]", "", str(v).lower())
        if key in lookup:
            return lookup[key]
        if key in aliases:
            return aliases[key]
        m = difflib.get_close_matches(key, list(lookup), n=1, cutoff=0.7)
        return lookup[m[0]] if m else np.nan
    return series.map(fix)


def parse_date(v):
    if pd.isna(v):
        return pd.NaT
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%B %d, %Y", "%d-%m-%Y", "%b %d, %Y"):
        try:
            return datetime.strptime(str(v), fmt)
        except ValueError:
            continue
    return pd.NaT


def to_number(v):
    if pd.isna(v):
        return np.nan
    m = re.search(r"\d[\d,]*\.?\d*", str(v))
    return float(m.group().replace(",", "")) if m else np.nan


# ===============================================================
# 2. Cleaning pipeline
# ===============================================================
def clean(raw):
    df = raw.copy()
    n0 = len(df)

    # a) whitespace and placeholder text
    text_cols = list(df.columns)  # every column arrives as text
    before = df[text_cols].copy()
    for c in text_cols:
        df[c] = df[c].astype("string").str.strip().str.replace(r"\s+", " ", regex=True)
    spaces = int((before.fillna("").astype(str) != df[text_cols].fillna("").astype(str)).any(axis=1).sum())
    note("Text", "Extra spaces before/after text", spaces, "Trimmed whitespace")
    ph = df[text_cols].apply(lambda s: s.str.lower().isin(PLACEHOLDERS)).sum().sum()
    for c in text_cols:
        df[c] = df[c].mask(df[c].str.lower().isin(PLACEHOLDERS))
    note("Text", "Placeholder values (N/A, blank, Not available)", ph, "Converted to proper missing values")

    # b) inconsistent categories
    for col, canon, alias in [("Region", REGIONS, {"n": "North", "s": "South", "e": "East", "w": "West"}),
                              ("Category", CATEGORIES, {}), ("Payment_Status", STATUSES, {"pend": "Pending"})]:
        fixed = standardize(df[col], canon, alias)
        changed = int(((df[col] != fixed) & df[col].notna() & fixed.notna()).sum())
        unmatched = int((df[col].notna() & fixed.isna()).sum())
        df[col] = fixed
        note("Consistency", f"Inconsistent spelling/case in {col}", changed, f"Standardized to {', '.join(canon)}")
        if unmatched:
            note("Consistency", f"Unrecognised {col} values", unmatched, "Set to missing")

    # c) names and emails
    names = df["Customer_Name"]
    df["Customer_Name"] = names.str.title()
    note("Consistency", "Customer names in mixed case", int((names.notna() & (names != df["Customer_Name"])).sum()), "Converted to Title Case")
    emails = df["Email"].str.lower()
    changed_email = int((df["Email"].notna() & (df["Email"] != emails)).sum())
    df["Email"] = emails
    note("Consistency", "Emails in capital letters", changed_email, "Converted to lowercase")
    valid = df["Email"].str.match(r"^[\w.+-]+@[\w-]+\.[\w.]+$", na=False)
    invalid = int((df["Email"].notna() & ~valid).sum())
    df.loc[~valid, "Email"] = np.nan
    note("Validation", "Invalid email addresses", invalid, "Set to missing")

    # d) dates
    parsed = df["Order_Date"].map(parse_date)
    iso = df["Order_Date"].astype(str).str.match(r"^\d{4}-\d{2}-\d{2}$")
    non_iso = int((parsed.notna() & ~iso).sum())
    df["Order_Date"] = pd.to_datetime(parsed)
    note("Format", "Dates in different formats", non_iso, "Converted to one format (YYYY-MM-DD)")

    # e) numbers
    price_raw = df["Unit_Price"]
    df["Unit_Price"] = price_raw.map(to_number)
    note("Format", "Prices with symbols (₹, Rs.) or commas", int(price_raw.notna().sum() - pd.to_numeric(price_raw, errors="coerce").notna().sum()), "Converted to plain numbers")
    df["Quantity"] = pd.to_numeric(df["Quantity"], errors="coerce")
    neg = int((df["Quantity"] <= 0).sum())
    df.loc[df["Quantity"] <= 0, "Quantity"] = np.nan
    note("Validation", "Negative or zero quantities", neg, "Treated as invalid and set to missing")

    # f) duplicates (after standardising, so near-duplicates match)
    d1 = int(df.duplicated().sum())
    df = df.drop_duplicates()
    note("Duplicates", "Exact duplicate rows", d1, "Removed")
    d2 = int(df.duplicated(subset="Order_ID").sum())
    df = df.drop_duplicates(subset="Order_ID", keep="first")
    note("Duplicates", "Same Order_ID repeated", d2, "Kept the first, removed the rest")

    # g) missing values
    no_date = int(df["Order_Date"].isna().sum())
    df = df.dropna(subset=["Order_Date", "Order_ID"])
    note("Missing", "Orders with no usable date", no_date, "Removed (cannot be reported on)")
    for col, fill in [("Unit_Price", "median price of the same product"), ("Quantity", "median quantity of the same product")]:
        miss = int(df[col].isna().sum())
        med = df.groupby("Product")[col].transform("median")
        df[col] = df[col].fillna(med).fillna(df[col].median())
        if col == "Quantity":
            df[col] = df[col].round().clip(lower=1).astype(int)
        note("Missing", f"Missing {col}", miss, f"Filled with {fill}")
    for col in ["Customer_Name", "Email", "Region", "Payment_Status"]:
        miss = int(df[col].isna().sum())
        df[col] = df[col].fillna("Unknown")
        note("Missing", f"Missing {col}", miss, "Filled with 'Unknown'")

    # h) derived columns
    df["Revenue"] = (df["Quantity"] * df["Unit_Price"]).round(2)
    df["Net_Revenue"] = np.where(df["Payment_Status"] == "Refunded", 0, df["Revenue"])
    df["Month"] = df["Order_Date"].dt.to_period("M").astype(str)
    df = df.sort_values("Order_Date").reset_index(drop=True)
    df["Order_Date"] = df["Order_Date"].dt.strftime("%Y-%m-%d")
    note("Result", f"Rows before: {n0}", 0, f"Rows after cleaning: {len(df)} (removed {n0 - len(df)})")
    return df


# ===============================================================
# 3. Summaries and charts
# ===============================================================
def build_summaries(df):
    s = {}
    s["kpis"] = {
        "Total orders": f"{len(df):,}",
        "Net revenue": f"₹{df['Net_Revenue'].sum():,.0f}",
        "Average order value": f"₹{df['Net_Revenue'].mean():,.0f}",
        "Units sold": f"{df['Quantity'].sum():,}",
        "Refunded orders": f"{(df['Payment_Status'] == 'Refunded').sum()} ({(df['Payment_Status'] == 'Refunded').mean():.1%})",
        "Top region": df.groupby("Region")["Net_Revenue"].sum().idxmax(),
        "Top category": df.groupby("Category")["Net_Revenue"].sum().idxmax(),
        "Best month": df.groupby("Month")["Net_Revenue"].sum().idxmax(),
    }
    s["monthly"] = df.groupby("Month").agg(Orders=("Order_ID", "count"), Net_Revenue=("Net_Revenue", "sum")).round(0).reset_index()
    s["region"] = df.groupby("Region").agg(Orders=("Order_ID", "count"), Net_Revenue=("Net_Revenue", "sum")).round(0).sort_values("Net_Revenue", ascending=False).reset_index()
    s["category"] = df.groupby("Category").agg(Orders=("Order_ID", "count"), Net_Revenue=("Net_Revenue", "sum")).round(0).sort_values("Net_Revenue", ascending=False).reset_index()
    s["products"] = df.groupby("Product").agg(Units=("Quantity", "sum"), Net_Revenue=("Net_Revenue", "sum")).round(0).sort_values("Net_Revenue", ascending=False).reset_index()
    s["status"] = df["Payment_Status"].value_counts().rename_axis("Payment_Status").reset_index(name="Orders")
    return s


def lakh(v, _=None):
    return f"₹{v / 100000:.0f}L" if v >= 100000 else f"₹{v / 1000:.0f}k"


def make_charts(s, log):
    paths = {}

    def save(name):
        plt.tight_layout()
        p = IMG_DIR / name
        plt.savefig(p, dpi=140)
        plt.close()
        paths[name] = p

    m = s["monthly"]
    plt.figure(figsize=(9, 3.8))
    plt.plot(m["Month"], m["Net_Revenue"], marker="o", color=PALETTE[0], lw=2)
    plt.fill_between(range(len(m)), m["Net_Revenue"], color=PALETTE[0], alpha=.12)
    plt.xticks(rotation=45, fontsize=8)
    plt.gca().yaxis.set_major_formatter(plt.FuncFormatter(lakh))
    plt.title("Net revenue by month")
    save("1_monthly_revenue.png")

    plt.figure(figsize=(5.5, 3.8))
    c = s["category"]
    plt.bar(c["Category"], c["Net_Revenue"], color=PALETTE[:len(c)])
    plt.gca().yaxis.set_major_formatter(plt.FuncFormatter(lakh))
    plt.title("Net revenue by category")
    save("2_category_revenue.png")

    plt.figure(figsize=(5.5, 3.8))
    r = s["region"]
    plt.bar(r["Region"], r["Net_Revenue"], color=PALETTE[2])
    plt.gca().yaxis.set_major_formatter(plt.FuncFormatter(lakh))
    plt.title("Net revenue by region")
    save("3_region_revenue.png")

    plt.figure(figsize=(7, 3.8))
    p = s["products"].head(5).iloc[::-1]
    plt.barh(p["Product"], p["Net_Revenue"], color=PALETTE[1])
    plt.gca().xaxis.set_major_formatter(plt.FuncFormatter(lakh))
    plt.title("Top 5 products by net revenue")
    save("4_top_products.png")

    issues = log[(log["Rows affected"] > 0) & (log["Step"] != "Result")].sort_values("Rows affected")
    plt.figure(figsize=(8, 5.2))
    plt.barh(issues["Issue found"].str.slice(0, 48), issues["Rows affected"], color=PALETTE[3])
    plt.xlabel("Rows affected")
    plt.title("Data quality problems found and fixed")
    plt.yticks(fontsize=8)
    save("5_issues_fixed.png")
    return paths


# ===============================================================
# 4. Reports
# ===============================================================
def write_excel(df, s, log, paths, out):
    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        sheets = {"By Month": s["monthly"], "By Region": s["region"], "By Category": s["category"],
                  "Top Products": s["products"], "Cleaned Data": df, "Cleaning Log": log}
        for name, d in sheets.items():
            d.to_excel(xw, sheet_name=name, index=False)
        wb = xw.book
        ws = wb.create_sheet("Summary", 0)
        ws["A1"], ws["A1"].font = "Sales Report (auto-generated)", Font(size=16, bold=True)
        ws["A2"] = f"Created {datetime.now():%d %b %Y, %H:%M} from {len(df)} clean orders"
        ws["A2"].font = Font(color="666666")
        for i, (k, v) in enumerate(s["kpis"].items(), start=4):
            ws.cell(i, 1, k).font = Font(bold=True)
            ws.cell(i, 2, v)
        ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 24, 22
        for img_name, anchor in [("1_monthly_revenue.png", "D1"), ("2_category_revenue.png", "D21"), ("3_region_revenue.png", "L21")]:
            img = XLImage(str(paths[img_name]))
            img.width, img.height = img.width * .55, img.height * .55
            ws.add_image(img, anchor)
        head = PatternFill("solid", fgColor="0F766E")
        for w in wb.worksheets:
            if w.title == "Summary":
                continue
            for cell in w[1]:
                cell.fill, cell.font, cell.alignment = head, Font(bold=True, color="FFFFFF"), Alignment(horizontal="center")
            w.freeze_panes = "A2"
            w.auto_filter.ref = w.dimensions
            for col in w.columns:
                width = max(len(str(c.value)) if c.value is not None else 0 for c in list(col)[:200])
                w.column_dimensions[get_column_letter(col[0].column)].width = min(max(width + 2, 10), 55)
            for cell in w[1]:
                if "Revenue" in str(cell.value) or cell.value == "Unit_Price":
                    for c in w[get_column_letter(cell.column)][1:]:
                        c.number_format = "#,##0.00"


def img64(p):
    return "data:image/png;base64," + base64.b64encode(Path(p).read_bytes()).decode()


def write_html(df, s, log, paths, out):
    kpis = "".join(f"<div class='k'><span>{k}</span><b>{v}</b></div>" for k, v in s["kpis"].items())
    imgs = lambda *n: "".join(f"<img src='{img64(paths[x])}' alt='{x}'>" for x in n)
    html = f"""<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Sales Report</title><style>
body{{font-family:'Segoe UI',system-ui,sans-serif;margin:0;background:#f3f6f8;color:#14232e;line-height:1.5}}
main{{max-width:1100px;margin:auto;padding:24px 16px 48px}}h1{{margin:0}}h2{{margin-top:32px}}
.sub{{color:#5d6e7a}}.kpis{{display:grid;grid-template-columns:repeat(auto-fit,minmax(190px,1fr));gap:12px;margin-top:16px}}
.k{{background:#fff;border:1px solid #dbe3e8;border-radius:8px;padding:12px 14px}}.k span{{display:block;color:#5d6e7a;font-size:.85rem}}.k b{{font-size:1.25rem}}
.charts{{display:flex;flex-wrap:wrap;gap:12px}}.charts img{{max-width:100%;background:#fff;border:1px solid #dbe3e8;border-radius:8px}}
table{{border-collapse:collapse;background:#fff;width:100%;font-size:.9rem}}th,td{{border:1px solid #dbe3e8;padding:6px 10px;text-align:left}}th{{background:#0f766e;color:#fff}}
.scroll{{overflow-x:auto}}</style></head><body><main>
<h1>Sales Report</h1><p class="sub">Generated automatically on {datetime.now():%d %b %Y, %H:%M}</p>
<div class="kpis">{kpis}</div>
<h2>Visual summary</h2><div class="charts">{imgs("1_monthly_revenue.png", "2_category_revenue.png", "3_region_revenue.png", "4_top_products.png")}</div>
<h2>Data cleaning summary</h2><div class="charts">{imgs("5_issues_fixed.png")}</div>
<div class="scroll">{log.to_html(index=False, border=0)}</div>
<h2>Top products</h2><div class="scroll">{s["products"].to_html(index=False, border=0)}</div>
</main></body></html>"""
    Path(out).write_text(html, encoding="utf-8")


# ===============================================================
# 5. Run everything
# ===============================================================
if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Clean a messy orders file and generate reports.")
    ap.add_argument("--input", default=str(DATA_DIR / "orders_raw.csv"))
    args = ap.parse_args()
    src = Path(args.input)
    if not src.exists() and src.name == "orders_raw.csv":
        make_messy_data().to_csv(src, index=False)
        print(f"Created sample messy data: {src}")

    raw = pd.read_csv(src, dtype=str, keep_default_na=False)
    print(f"Loaded {len(raw)} rows from {src.name}")
    df = clean(raw.replace("", np.nan))
    log = pd.DataFrame(LOG)
    print(log.to_string(index=False), "\n")

    df.drop(columns="Month").to_csv(DATA_DIR / "orders_clean.csv", index=False)
    log.to_csv(OUT_DIR / "cleaning_log.csv", index=False)
    s = build_summaries(df)
    paths = make_charts(s, log)
    write_excel(df, s, log, paths, OUT_DIR / "sales_report.xlsx")
    write_html(df, s, log, paths, OUT_DIR / "sales_report.html")
    print("KPIs:", s["kpis"])
    print("\nDone. Open reports/sales_report.xlsx and reports/sales_report.html")
