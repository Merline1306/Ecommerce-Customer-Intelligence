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

## Interactive dashboards

| Dashboard | File | Features |
|---|---|---|
| Excel | [Download workbook](excel/Ecommerce_Customer_Intelligence_Interactive_Repaired.xlsx) | KPI formulas, PivotTables, PivotCharts, slicers and date timeline |
| Power BI | [Download report](powerbi/Ecommerce_Customer_Intelligence.pbix) | Six pages, 33 DAX measures, 12 relationships and 88 visuals (including slicers) |
| Business report | [Read analysis report](reports/Ecommerce_Business_Analysis_Report.pdf) | Findings, statistical evidence, recommendations and limitations |

Open the downloaded files in Microsoft Excel Desktop and Power BI Desktop respectively. The report contains imported data; refreshing requires access to the source workbook and may require updating its local path.

## Dashboard previews

### 1. Executive Overview
![Executive Overview](screenshots/1.png)

### 2. Product Intelligence
![Product Intelligence](screenshots/2.png)

### 3. Customer Intelligence
![Customer Intelligence](screenshots/3.png)

### 4. Customer Retention
![Customer Retention](screenshots/4.png)

### 5. Conversion and Sessions
![Conversion and Sessions](screenshots/5.png)

### 6. Statistical and Business Insights
![Statistical and Business Insights](screenshots/6.png)

## Selected findings

- December revenue was $157,859, compared with $92,422 in November and $56,397 in January. January declined 64.27% from December; three months do not establish seasonality.
- Apparel accounted for $143,904 (46.94%) of valid item-level revenue. Google Zip Hoodie F/C led product revenue at $10,320.
- The United States contributed $135,022 in recorded purchase revenue. The top 20% of purchasing IDs with valid revenue contributed 53.15%.
- The rule-based At Risk segment contained 1,172 IDs and contributed $186,779 (60.90%) of historical revenue. This is a heuristic classification, not a prediction of churn.
- K-means produced two clusters: 427 IDs averaging $177.08 in observed spending and 3,265 IDs averaging $70.77. Cluster labels are descriptive.
- November's first-observed-purchase cohort retained 6.96% in month 1 and 0.90% in month 2; December's month-1 retention was 2.03%. Future unobserved cells are blank.
- The ordered funnel recorded 15,167 sessions reaching cart addition, 5,416 reaching checkout and 2,834 reaching purchase in sequence. The 4,848 sessions with any purchase event are a different metric.

## Statistical evidence

| Exploratory test | Holm-adjusted p-value | Finding |
|---|---:|---|
| First-session device conversion (chi-square) | 0.2380 | Insufficient evidence of association |
| Repeat vs one-time customer AOV (Mann–Whitney U) | 0.6078 | Insufficient evidence of distributional difference |
| Single-device customer AOV (Kruskal–Wallis) | 0.6316 | Insufficient evidence of distributional difference |
| Engagement vs first-session conversion (Spearman) | Below displayed numerical precision | Positive associations, rho 0.137–0.197 |

Customer-level bootstrap 95% intervals: AOV $66.54–$71.68; session conversion 1.31%–1.39%; repeat purchase rate 10.81%–12.87%. These quantify sampling uncertainty under the resampling assumptions, not all sources of bias. Engagement is retrospective and does not establish causality.

## Business recommendations

- Investigate checkout friction and test improvements, given the observed session-level cart abandonment rate.
- Evaluate second-purchase and loyalty campaigns to improve the observed repeat purchase rate.
- Tailor proposed campaigns using RFM segments and validate their effectiveness using controlled experiments.

These are proposed actions, not demonstrated causal effects or guaranteed improvements.

## Technology stack

Python, SQL, Google BigQuery, Pandas, NumPy, Matplotlib, Seaborn, Plotly, scikit-learn, SciPy, statsmodels, XlsxWriter, Microsoft Excel, pywin32, Power BI, Power Query M, DAX, TMSL and PBIR.

## Repository structure

```text
notebooks/    Six notebooks, from SQL extraction to Excel reporting
scripts/      Supporting Python scripts for dashboard development
excel/        Final interactive Excel workbook
powerbi/      Final Power BI report (.pbix)
screenshots/  Six report-page previews
reports/      Business analysis report
```

## Reproduce the project

1. Authenticate to Google Cloud in Colab and run the extraction notebook with your own Google Cloud project ID.
2. Run the cleaning, EDA, segmentation, statistical and Excel reporting notebooks in sequence, saving the generated data packages.
3. On Windows with desktop Excel installed, install `pywin32` and run the interactive Excel generator and, if needed, the timeline repair script.
4. Run the Power BI generator beside the generated workbook: `python 09_PowerBI_Dashboard_Generator_FullColor.py --output PowerBI_FullColor`.
5. Open the generated `.pbip` in Power BI Desktop, refresh, reconcile KPIs, and save the final report.

The final Excel and Power BI files are included. Raw data packages, intermediate files, model binaries and local Power BI caches are not required for viewing the dashboard files. Review all code, notebook cells and screenshots for credentials and local personal information before publishing.

## Limitations

The analysis covers only three months of historical obfuscated data. Cohort dates represent first observed purchases, not proven customer acquisition dates. RFM monetary values are observed spending, not customer lifetime value; at-risk segments are heuristics, not confirmed churn. Statistical tests are exploratory, and observational associations do not establish causation. Profit and marketing ROI cannot be established without cost information. Historical segmentation, cohort and funnel outputs are fixed snapshots rather than dynamically recomputed analyses.

The current report includes a subcategory chart dominated by Unknown values, a repeat-customer chart labelled as a repeat/non-repeat view despite being grouped by device, and a repeated confidence-interval table. These are presentation issues to address in a future revision; effect-size statistics from different tests should be interpreted separately.
