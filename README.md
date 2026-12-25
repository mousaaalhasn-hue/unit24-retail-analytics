# Unit 24 Retail Analytics Tool

## Purpose
A reproducible retail analytics application for the fictional Emirates Retail Group scenario. Python controls ingestion, validation, RFM and chart generation. SQLite SQL performs grouped sales aggregation. The example source data is UCI Online Retail II (Chen, 2012), licensed CC BY 4.0.

## 1. Obtain the dataset
Download `online_retail_II.xlsx` from the [UCI dataset page](https://archive.ics.uci.edu/dataset/502/online+retail+ii). Place it at `data/raw/online_retail_II.xlsx`. Do not rename source columns. The workbook is not bundled because it is a third-party dataset and is approximately 43.5 MB.

## 2. Install
Python 3.10+ recommended.
```bash
python -m venv .venv
# Windows: .venv\Scripts\activate
# macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt
```

## 3. Run
```bash
python -m src.retail_analysis --input data/raw/online_retail_II.xlsx --output outputs
```
The program reads all non-empty workbook sheets, validates required fields, removes exact duplicate rows, separates cancellation invoices, retains valid positive sales lines, stores sales in SQLite and creates CSV tables, JSON audit/summary files and PNG charts.

## 4. Test
```bash
python -m unittest discover -s tests -v
```
The included unit tests use controlled synthetic fixtures. The package also includes a small two-sheet synthetic Excel workbook at `data/test_fixture/synthetic_online_retail.xlsx` for a reproducible end-to-end demonstration. This fixture is not the UCI dataset and its figures must never be presented as findings about the UCI retailer or Emirates Retail Group. The official UCI workbook still requires a separate full-data run.

## 5. Outputs
- `cleaning_audit.json`: measured row counts and validation losses
- `summary.json`: dataset-level metrics
- `monthly_sales.csv`, `top_products.csv`, `country_sales.csv`
- `cancelled_products.csv`, `rfm.csv`, `invoice_values.csv`
- `hypothesis_test.json`
- `monthly_revenue.png`, `top_products.png`, `country_revenue.png`, `customer_segments.png`
- `retail.sqlite`, `analysis.log`

## Interpretation notes
Revenue is calculated as `Quantity * Price` for positive quantities and positive unit prices, excluding cancellation invoices. Returns/negative-quantity lines are not treated as positive revenue. Cancellation lines are analysed separately using invoice identifiers beginning with C. RFM excludes records with missing Customer ID. The reference date for recency is one day after the latest timestamp in the analysed data. Customer segments are heuristic labels based on quintile scores and should be reviewed with business stakeholders.

The hypothesis test compares invoice-value distributions for UK and non-UK invoices using a two-sided Mann–Whitney U test. This is a distribution/rank test, not a direct test of equality of means. Means are reported descriptively. Alpha is 0.05; statistical significance does not imply commercial importance or causation.

## Limitations
The source data is historical, UK retailer data, not Emirates Retail Group data. Currency is GBP, country/customer coverage is source-specific, and the dataset ends in 2011. Missing Customer IDs limit customer-level analysis. Cancellation codes are proxies for cancelled invoices; negative quantities may also represent returns and should be separately examined before operational decisions. No claim is made that this historic dataset predicts present-day GCC/European demand.

## Verification evidence in this package

- `docs/test_plan.csv` records observed outcomes for controlled unit and integration tests.
- `docs/data_pipeline.mmd` contains the data-flow diagram source.
- `evidence/synthetic_run/` contains outputs from a two-sheet synthetic workbook run.
- `evidence/synthetic_run_terminal.json` contains the captured CLI result for that synthetic run.
- The official UCI workbook end-to-end test remains NOT RUN until the original workbook is downloaded and executed locally.
