"""Retail analytics tool for Unit 24.
Python handles orchestration and analysis; SQLite SQL performs aggregation.
Input: UCI Online Retail II workbook (.xlsx), with one or two worksheets.
"""
from __future__ import annotations
import argparse, json, logging, sqlite3, sys
from pathlib import Path
import pandas as pd
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from scipy.stats import mannwhitneyu

REQUIRED = ["Invoice", "StockCode", "Description", "Quantity",
            "InvoiceDate", "Price", "Customer ID", "Country"]

def configure_logging(output: Path) -> None:
    output.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(filename=output / "analysis.log", level=logging.INFO,
                        format="%(asctime)s %(levelname)s %(message)s",
                        force=True)

def load_workbook(path: Path) -> pd.DataFrame:
    if not path.exists():
        raise FileNotFoundError(f"Dataset not found: {path}")
    if path.suffix.lower() not in {".xlsx", ".xls"}:
        raise ValueError("Input must be an Excel workbook (.xlsx or .xls).")
    sheets = pd.read_excel(path, sheet_name=None)
    if not sheets:
        raise ValueError("Workbook contains no worksheets.")
    frames = []
    for name, frame in sheets.items():
        if frame.empty:
            logging.warning("Skipping empty worksheet: %s", name)
            continue
        frame = frame.rename(columns={
            "InvoiceNo":"Invoice", "StockCode":"StockCode",
            "Description":"Description", "Quantity":"Quantity",
            "InvoiceDate":"InvoiceDate", "UnitPrice":"Price",
            "CustomerID":"Customer ID", "Country":"Country"
        })
        frames.append(frame)
    if not frames:
        raise ValueError("No non-empty worksheets found.")
    data = pd.concat(frames, ignore_index=True)
    missing = [c for c in REQUIRED if c not in data.columns]
    if missing:
        raise ValueError(f"Missing required columns: {missing}")
    return data[REQUIRED].copy()

def clean_data(raw: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, dict]:
    """Return valid line records, cancellation records, and a cleaning audit."""
    df = raw.copy()
    start_rows = len(df)
    df["Invoice"] = df["Invoice"].astype("string").str.strip()
    df["StockCode"] = df["StockCode"].astype("string").str.strip()
    df["Description"] = df["Description"].astype("string").str.strip()
    df["Country"] = df["Country"].astype("string").str.strip()
    df["Quantity"] = pd.to_numeric(df["Quantity"], errors="coerce")
    df["Price"] = pd.to_numeric(df["Price"], errors="coerce")
    df["InvoiceDate"] = pd.to_datetime(df["InvoiceDate"], errors="coerce")
    exact_dupes = int(df.duplicated().sum())
    df = df.drop_duplicates().copy()
    invalid_date = int(df["InvoiceDate"].isna().sum())
    invalid_qty = int(df["Quantity"].isna().sum())
    invalid_price = int(df["Price"].isna().sum())
    df = df.dropna(subset=["Invoice", "StockCode", "Quantity", "Price",
                           "InvoiceDate", "Country"]).copy()
    df["is_cancelled"] = df["Invoice"].str.upper().str.startswith("C")
    cancellations = df[df["is_cancelled"]].copy()
    # Keep cancellations separately. Positive sales require positive quantity and price.
    return_lines = df[(~df["is_cancelled"]) & (df["Quantity"] < 0)].copy()
    sales = df[(~df["is_cancelled"]) & (df["Quantity"] > 0) &
               (df["Price"] > 0)].copy()
    sales["Revenue"] = sales["Quantity"] * sales["Price"]
    sales["InvoiceMonth"] = sales["InvoiceDate"].dt.to_period("M").astype(str)
    sales["InvoiceYear"] = sales["InvoiceDate"].dt.year
    sales["InvoiceQuarter"] = sales["InvoiceDate"].dt.to_period("Q").astype(str)
    sales["Customer ID"] = sales["Customer ID"].astype("string").str.strip()
    audit = {
        "raw_rows": start_rows, "exact_duplicates_removed": exact_dupes,
        "invalid_dates_before_drop": invalid_date,
        "invalid_quantities_before_drop": invalid_qty,
        "invalid_prices_before_drop": invalid_price,
        "rows_after_dedup_and_required_validation": int(len(df)),
        "cancellation_lines": int(len(cancellations)),
        "negative_quantity_return_or_adjustment_lines": int(len(return_lines)),
        "valid_positive_sales_lines": int(len(sales)),
        "missing_customer_ids_in_sales": int(sales["Customer ID"].isna().sum()),
        "sales_rows_excluded_from_revenue": int(start_rows-len(sales))
    }
    return sales, cancellations, audit

def load_sqlite(sales: pd.DataFrame, db_path: Path) -> None:
    db_path.parent.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(db_path)
    try:
        sales.to_sql("sales", con, if_exists="replace", index=False)
        con.execute("CREATE INDEX IF NOT EXISTS idx_sales_date ON sales(InvoiceDate)")
        con.execute("CREATE INDEX IF NOT EXISTS idx_sales_country ON sales(Country)")
        con.execute("CREATE INDEX IF NOT EXISTS idx_sales_product ON sales(StockCode)")
        con.execute("CREATE INDEX IF NOT EXISTS idx_sales_invoice ON sales(Invoice)")
        con.commit()
    finally:
        con.close()

def sql_df(db_path: Path, query: str) -> pd.DataFrame:
    con = sqlite3.connect(db_path)
    try:
        return pd.read_sql_query(query, con)
    finally:
        con.close()

def run_analytics(sales: pd.DataFrame, cancellations: pd.DataFrame,
                  db_path: Path, output: Path) -> dict:
    output.mkdir(parents=True, exist_ok=True)
    monthly = sql_df(db_path, """
        SELECT InvoiceMonth AS month, SUM(Revenue) AS revenue,
               COUNT(DISTINCT Invoice) AS invoices,
               SUM(Quantity) AS units
        FROM sales GROUP BY InvoiceMonth ORDER BY InvoiceMonth
    """)
    products = sql_df(db_path, """
        SELECT StockCode AS stock_code, MAX(Description) AS product,
               SUM(Revenue) AS revenue, SUM(Quantity) AS units,
               COUNT(DISTINCT Invoice) AS invoices
        FROM sales GROUP BY StockCode ORDER BY revenue DESC LIMIT 20
    """)
    countries = sql_df(db_path, """
        SELECT Country AS country, SUM(Revenue) AS revenue,
               COUNT(DISTINCT Invoice) AS invoices,
               COUNT(DISTINCT "Customer ID") AS customers
        FROM sales GROUP BY Country ORDER BY revenue DESC
    """)
    canc = cancellations.copy()
    if len(canc):
        canc["Quantity"] = pd.to_numeric(canc["Quantity"], errors="coerce")
        cancelled_products = (canc.groupby(["StockCode","Description"], dropna=False)
                              .agg(cancellation_lines=("Invoice","size"),
                                   cancelled_units=("Quantity","sum"))
                              .reset_index().sort_values("cancellation_lines", ascending=False)
                              .head(20))
    else:
        cancelled_products = pd.DataFrame(columns=["StockCode","Description",
                                                    "cancellation_lines","cancelled_units"])
    # Invoice-level order values; only identifiable customers for segmentation.
    order_values = (sales.groupby(["Invoice","Customer ID","Country"], dropna=False)
                    .agg(order_value=("Revenue","sum"),
                         invoice_date=("InvoiceDate","min"))
                    .reset_index())
    order_values.to_csv(output/"invoice_values.csv", index=False)
    # RFM uses customer-linked positive sales. Reference date is one day after last sale.
    identified = sales.dropna(subset=["Customer ID"]).copy()
    if len(identified):
        last_date = identified["InvoiceDate"].max() + pd.Timedelta(days=1)
        rfm = (identified.groupby("Customer ID")
               .agg(Recency=("InvoiceDate", lambda x: (last_date-x.max()).days),
                    Frequency=("Invoice","nunique"),
                    Monetary=("Revenue","sum"))
               .reset_index())
        # Quintile scores; duplicates can occur in skewed distributions, so rank first.
        for metric, col, ascending in [("Recency", "R", True),
                                               ("Frequency", "F", True),
                                               ("Monetary", "M", True)]:
            ranks = rfm[metric].rank(method="first", ascending=ascending)
            # Small test datasets may contain fewer than five customers.
            # Use as many quantile bands as observations; a single customer gets midpoint 3.
            bands = min(5, len(rfm))
            if bands == 1:
                rfm[col] = 3
            else:
                scores = list(range(1, bands + 1))
                if col == "R":
                    scores = list(range(bands, 0, -1))
                rfm[col] = pd.qcut(ranks, bands, labels=scores).astype(int)
        rfm["RFM_Score"] = rfm[["R","F","M"]].astype(str).agg("".join, axis=1)
        rfm["Segment"] = np.select(
            [(rfm["R"]>=4)&(rfm["F"]>=4)&(rfm["M"]>=4),
             (rfm["R"]>=3)&(rfm["F"]>=3),
             (rfm["R"]<=2)&(rfm["F"]>=3),
             (rfm["R"]<=2)&(rfm["F"]<=2)],
            ["Champions","Loyal customers","At risk","Low engagement"],
            default="Potential/regular")
    else:
        rfm = pd.DataFrame(columns=["Customer ID","Recency","Frequency","Monetary",
                                    "R","F","M","RFM_Score","Segment"])
    # Compare invoice value for UK vs non-UK invoices. Welch-style robust alternative:
    # Mann-Whitney U tests distributional difference; it is not literally a test of means.
    uk = order_values.loc[order_values["Country"].eq("United Kingdom"),"order_value"].dropna()
    non_uk = order_values.loc[~order_values["Country"].eq("United Kingdom"),"order_value"].dropna()
    if len(uk) >= 2 and len(non_uk) >= 2:
        stat, pval = mannwhitneyu(uk, non_uk, alternative="two-sided")
        test = {"test":"Mann-Whitney U (two-sided)", "group_1":"United Kingdom",
                "group_1_n":int(len(uk)), "group_1_mean":float(uk.mean()),
                "group_2":"Non-United Kingdom", "group_2_n":int(len(non_uk)),
                "group_2_mean":float(non_uk.mean()), "U_statistic":float(stat),
                "p_value":float(pval),
                "interpretation":"Evidence of a distributional difference at alpha=0.05"
                if pval < .05 else "No evidence of a distributional difference at alpha=0.05"}
    else:
        test = {"test":"Mann-Whitney U (two-sided)", "status":"Insufficient observations"}
    tables = {"monthly_sales":monthly, "top_products":products,
              "country_sales":countries, "cancelled_products":cancelled_products,
              "rfm":rfm}
    for name, frame in tables.items():
        frame.to_csv(output/f"{name}.csv", index=False)
    (output/"hypothesis_test.json").write_text(json.dumps(test, indent=2), encoding="utf-8")
    # Charts
    if not monthly.empty:
        fig, ax = plt.subplots(figsize=(11,5))
        ax.plot(monthly["month"], monthly["revenue"], marker="o")
        ax.set(title="Monthly sales revenue", xlabel="Month", ylabel="Revenue (£)")
        ax.tick_params(axis="x", rotation=70); fig.tight_layout()
        fig.savefig(output/"monthly_revenue.png", dpi=160); plt.close(fig)
    if not products.empty:
        chart = products.head(10).sort_values("revenue")
        fig, ax = plt.subplots(figsize=(9,6))
        ax.barh(chart["product"].astype(str), chart["revenue"])
        ax.set(title="Top 10 products by revenue", xlabel="Revenue (£)")
        fig.tight_layout(); fig.savefig(output/"top_products.png", dpi=160); plt.close(fig)
    if not countries.empty:
        chart = countries.head(10).sort_values("revenue")
        fig, ax = plt.subplots(figsize=(9,6))
        ax.barh(chart["country"], chart["revenue"])
        ax.set(title="Top 10 countries by revenue", xlabel="Revenue (£)")
        fig.tight_layout(); fig.savefig(output/"country_revenue.png", dpi=160); plt.close(fig)
    if not rfm.empty:
        seg = rfm["Segment"].value_counts()
        fig, ax = plt.subplots(figsize=(9,5))
        ax.bar(seg.index.astype(str), seg.values)
        ax.set(title="Customer segments", ylabel="Customers")
        ax.tick_params(axis="x", rotation=25); fig.tight_layout()
        fig.savefig(output/"customer_segments.png", dpi=160); plt.close(fig)
    summary = {
        "sales_rows":int(len(sales)), "unique_invoices":int(sales["Invoice"].nunique()),
        "unique_products":int(sales["StockCode"].nunique()),
        "countries":int(sales["Country"].nunique()),
        "total_revenue":float(sales["Revenue"].sum()),
        "identified_customers":int(sales["Customer ID"].nunique()),
        "cancellation_lines":int(len(cancellations)),
        "date_min":str(sales["InvoiceDate"].min()),
        "date_max":str(sales["InvoiceDate"].max()),
        "hypothesis_test":test
    }
    (output/"summary.json").write_text(json.dumps(summary, indent=2), encoding="utf-8")
    return {"summary":summary, "audit":None, "test":test}

def main():
    parser = argparse.ArgumentParser(description="Retail sales analysis using Python and SQL.")
    parser.add_argument("--input", required=True, help="Path to UCI Online Retail II Excel workbook")
    parser.add_argument("--output", default="outputs", help="Output directory")
    args = parser.parse_args()
    out = Path(args.output); configure_logging(out)
    try:
        raw = load_workbook(Path(args.input))
        sales, cancellations, audit = clean_data(raw)
        (out/"cleaning_audit.json").write_text(json.dumps(audit, indent=2), encoding="utf-8")
        db = out/"retail.sqlite"
        load_sqlite(sales, db)
        results = run_analytics(sales, cancellations, db, out)
        results["audit"] = audit
        logging.info("Analysis complete: %s", results["summary"])
        print(json.dumps(results, indent=2, default=str))
    except Exception:
        logging.exception("Analysis failed")
        raise

if __name__ == "__main__":
    main()
