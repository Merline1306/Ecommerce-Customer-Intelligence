# E-Commerce Customer Behaviour & Business Intelligence

An end-to-end analytics portfolio project examining customer purchasing behaviour, product performance, conversion and retention using the Google Merchandise Store's obfuscated GA4 sample data.

## Business objective

Identify commercially valuable customer segments, understand the shopping journey, and propose evidence-based opportunities to improve repeat purchasing, average order value and conversion.

## Data source

- [Google Analytics sample e-commerce dataset in BigQuery](https://developers.google.com/analytics/bigquery/web-ecommerce-demo-dataset)
- Dataset: `bigquery-public-data.ga4_obfuscated_sample_ecommerce.events_*`
- Observation window: 2020-11-01 to 2021-01-31.
- Historical, obfuscated sample, not a live transaction feed. Customer IDs are pseudonymous browser/user identifiers, not necessarily unique people.

## Key results

The following full-period KPIs are recorded in the project's Excel Executive Dashboard. The figures describe the full historical observation window.

| Metric | Value |
|---|---:|
| Recorded purchase revenue | $306,678 |
| Orders | 4,436 |
| Purchasing customer IDs | 3,692 |
| Average order value | $69.13 |
| Sessions | 360,128 |
| Session conversion rate | 1.35% |
| Repeat purchase rate | 11.81% |
| Session-level cart abandonment rate | 81.25% |

Average order value uses orders with valid recorded revenue. Repeat purchase rate is measured within the observation period. Cart abandonment is defined as sessions with cart additions and no purchase in that session.

## Analytical workflow

```mermaid
flowchart LR
    A[Google BigQuery] --> B[SQL extraction]
    B --> C[Python cleaning and validation]
    C --> D[EDA and business KPIs]
    C --> E[RFM and K-means]
    C --> F[Statistical analysis]
    D --> G[Excel BI]
    E --> G
    F --> G
    G --> H[Power BI report]
```

## Methods

- Extract transaction, product, event and session data using SQL and nested GA4 records.
- Validate identifiers, deduplicate orders, flag invalid revenue and reconcile item-level revenue.
- Analyze revenue, products, acquisition sources, devices and shopping funnels.
- Construct RFM features and compare rule-based segments with K-means clusters, using log transformation, scaling, silhouette scores and PCA visualization.
- Examine first-observed-purchase cohorts and repeat purchasing.
- Apply exploratory hypothesis tests, effect sizes, Holm correction and customer-level bootstrap confidence intervals.
- Develop interactive Excel dashboards using PivotTables, PivotCharts, slicers, timelines and KPI formulas. Build a six-page Power BI report using Power Query, a shared-dimension data model, DAX measures and interactive visualizations.

## Dashboard pages

1. Executive overview
2. Product intelligence
3. Customer intelligence (historical segmentation snapshot)
4. Customer retention
5. Conversion and sessions
6. Statistical and business insights

Dashboard screenshots are stored in `screenshots/` when available.

## Business recommendations

- Investigate checkout friction and test improvements, given the observed session-level cart abandonment rate.
- Evaluate second-purchase and loyalty campaigns to improve the observed repeat purchase rate.
- Tailor proposed campaigns using RFM segments and validate their effectiveness using controlled experiments.

These are proposed actions, not demonstrated causal effects or guaranteed improvements.

## Technology stack

Python, SQL, Google BigQuery, Pandas, NumPy, Matplotlib, Seaborn, Plotly, scikit-learn, SciPy, statsmodels, XlsxWriter, Microsoft Excel, pywin32, Power BI, Power Query M, DAX, TMSL and PBIR.

## Reproduce the project

1. Authenticate to Google Cloud in Colab and run the extraction notebook with your own Google Cloud project ID.
2. Run the cleaning, EDA, segmentation, statistical and Excel reporting notebooks in sequence, saving the generated data packages.
3. On Windows with desktop Excel installed, install `pywin32` and run the interactive Excel generator and, if needed, the timeline repair script.
4. Run the Power BI generator beside the generated workbook: `python 09_PowerBI_Dashboard_Generator_FullColor.py --output PowerBI_FullColor`.
5. Open the generated `.pbip` in Power BI Desktop, refresh, reconcile KPIs, and save the final report.

Large workbooks, raw datasets, data packages, model binaries and local Power BI caches are deliberately excluded from the public repository. The notebooks and generators describe the reproducible pipeline. Review all code, notebook cells and screenshots for credentials and local personal information before publishing.

## Limitations

The analysis covers only three months of historical obfuscated data. Cohort dates represent first observed purchases, not proven customer acquisition dates. RFM monetary values are observed spending, not customer lifetime value; at-risk segments are heuristics, not confirmed churn. Statistical tests are exploratory, and observational associations do not establish causation. Profit and marketing ROI cannot be established without cost information. Historical segmentation, cohort and funnel outputs are fixed snapshots rather than dynamically recomputed analyses.
