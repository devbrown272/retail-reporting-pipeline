import pandas as pd
import numpy as np
import os
import logging
from datetime import datetime

# ── Setup ──────────────────────────────────────────────────────────────────────
# Create output folder if it doesn't exist
os.makedirs('output', exist_ok=True)

# Logging writes every run to pipeline_log.txt so errors are always traceable
logging.basicConfig(
    filename='pipeline_log.txt',
    level=logging.INFO,
    format='%(asctime)s — %(levelname)s — %(message)s'
)


# ── Step 1: Load ───────────────────────────────────────────────────────────────
def load_data(filepath):
    """Read the source Excel and parse date columns."""
    df = pd.read_excel(filepath, parse_dates=['Order Date'])
    logging.info(f"Loaded {len(df):,} rows from '{filepath}'")
    print(f"  [load]     {len(df):,} rows loaded")
    return df


# ── Step 2: Validate ───────────────────────────────────────────────────────────
def validate(df):
    """
    Run data quality checks before any transformation.
    Logs warnings and returns a list of issues found.
    If critical issues exist the pipeline stops before producing bad output.
    """
    issues = []

    if df.shape[0] == 0:
        issues.append("CRITICAL — dataset is empty")

    null_sales = df['Sales'].isnull().sum()
    if null_sales > 0:
        issues.append(f"WARNING — {null_sales} null value(s) in Sales column")

    neg_sales = df['Sales'].lt(0).sum()
    if neg_sales > 0:
        issues.append(f"WARNING — {neg_sales} negative Sales value(s) found")

    null_dates = df['Order Date'].isnull().sum()
    if null_dates > 0:
        issues.append(f"WARNING — {null_dates} unparseable date(s) in Order Date")

    if issues:
        for issue in issues:
            logging.warning(issue)
            print(f"  [validate] {issue}")
    else:
        logging.info("Validation passed — no issues found")
        print("  [validate] All checks passed")

    # Stop the pipeline if a critical issue is found
    critical = [i for i in issues if i.startswith("CRITICAL")]
    if critical:
        raise ValueError(f"Pipeline stopped: {critical[0]}")

    return issues


# ── Step 3: Transform ──────────────────────────────────────────────────────────
def transform(df):
    """
    Add time columns and build a summary aggregation by
    Year / Region / Category — the standard retail reporting grain.
    """
    df = df.copy()
    df['Year']  = df['Order Date'].dt.year
    df['Month'] = df['Order Date'].dt.month

    summary = (
        df.groupby(['Year', 'Region', 'Category'])
        .agg(
            Total_Sales   = ('Sales',    'sum'),
            Order_Count   = ('Order ID', 'nunique'),
            Avg_Order_Value = ('Sales',  'mean'),
            Total_Profit  = ('Profit',   'sum'),
            Profit_Margin = ('Profit',   lambda x: x.sum() / df.loc[x.index, 'Sales'].sum() * 100)
        )
        .reset_index()
        .round(2)
    )

    logging.info(f"Transform complete — {len(summary)} summary rows produced")
    print(f"  [transform] {len(summary)} summary rows produced")
    return summary


# ── Step 4: YoY Comps ──────────────────────────────────────────────────────────
def yoy_comps(summary):
    """
    Pivot the summary to show each year as a column, then calculate
    year-over-year sales change as both a dollar variance and a percentage.
    This is the comp sales metric field leaders look at every week.
    """
    pivot = summary.pivot_table(
        index=['Region', 'Category'],
        columns='Year',
        values='Total_Sales'
    ).reset_index()

    years = sorted(summary['Year'].unique())

    if len(years) >= 2:
        prior_yr, curr_yr = years[-2], years[-1]
        pivot['YoY_Variance_$']   = (pivot[curr_yr] - pivot[prior_yr]).round(2)
        pivot['YoY_Variance_%']   = ((pivot[curr_yr] - pivot[prior_yr]) / pivot[prior_yr] * 100).round(1)
        pivot['Trend']            = pivot['YoY_Variance_%'].apply(
            lambda x: 'UP' if x > 0 else ('FLAT' if x == 0 else 'DOWN')
        )
        logging.info(f"YoY comps calculated between {prior_yr} and {curr_yr}")
        print(f"  [yoy]      Comps calculated: {prior_yr} vs {curr_yr}")
    else:
        print("  [yoy]      Only one year of data — comps skipped")
        logging.warning("Only one year present — YoY comps not calculated")

    return pivot


# ── Step 5: Monthly Trend ──────────────────────────────────────────────────────
def monthly_trend(df):
    """
    Build a monthly sales trend table — useful for spotting seasonality
    and communicating performance patterns to field leadership.
    """
    df = df.copy()
    df['Year']  = df['Order Date'].dt.year
    df['Month'] = df['Order Date'].dt.to_period('M').astype(str)

    trend = (
        df.groupby(['Month', 'Region'])
        .agg(Monthly_Sales=('Sales', 'sum'))
        .reset_index()
        .round(2)
    )

    logging.info("Monthly trend table built")
    print(f"  [trend]    {len(trend)} monthly-region rows produced")
    return trend


# ── Step 6: Export ─────────────────────────────────────────────────────────────
def export(summary, comps, trend, output_path):
    """
    Write all three tables to separate sheets in a single Excel workbook.
    Each sheet is ready to connect to Tableau or share directly.
    """
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        summary.to_excel(writer, sheet_name='Summary',       index=False)
        comps.to_excel(  writer, sheet_name='YoY Comps',     index=False)
        trend.to_excel(  writer, sheet_name='Monthly Trend', index=False)

    logging.info(f"Report exported to '{output_path}'")
    print(f"  [export]   Report saved → {output_path}")


# ── Main Runner ────────────────────────────────────────────────────────────────
def run(filepath='superstore.xls'):
    print("\n── Retail Reporting Pipeline ──────────────────────")
    logging.info("═══ Pipeline run started ═══")
    start = datetime.now()

    try:
        df      = load_data(filepath)
        issues  = validate(df)
        summary = transform(df)
        comps   = yoy_comps(summary)
        trend   = monthly_trend(df)

        timestamp   = start.strftime('%Y%m%d_%H%M')
        output_path = f'output/sales_report_{timestamp}.xlsx'
        export(summary, comps, trend, output_path)

        elapsed = round((datetime.now() - start).total_seconds(), 2)
        logging.info(f"═══ Pipeline complete in {elapsed}s ═══")
        print(f"\n── Complete in {elapsed}s ──────────────────────────\n")

    except Exception as e:
        logging.error(f"Pipeline failed: {e}")
        print(f"\n  [ERROR]    Pipeline failed: {e}\n")
        raise


if __name__ == '__main__':
    run()