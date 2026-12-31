# Emergency Department Visits

**How does visit frequency vary by age group and residence?**

[Open the interactive dashboard](https://ellieephan.github.io/Healthcare-ED-Utilization/) · [Download Excel](Dashboard.xlsx?raw=true) · [View summary data](summary.csv)

[![Who visits most often? — 336 emergency visits](overview.svg)](https://ellieephan.github.io/Retail-Margin-Lab/studio.html#Healthcare)

**[Explore all seven dashboards](https://ellieephan.github.io/Retail-Margin-Lab/studio.html#Healthcare)** · Expand any comparison below to stay on GitHub.

<details>
<summary><b>All</b> · 336 emergency visits</summary>

Age | Visits per patient | Patients | Visits
--- | ---: | ---: | ---:
Under 25 | 1.6 | 35 | 56
25 to 64 | 1.36 | 114 | 155
65+ | 1.33 | 94 | 125

144 of 243 patients had at least one visit over 12 months. Aggregate sample only.

</details>

<details>
<summary><b>Rural</b> · 150 emergency visits</summary>

Age | Visits per patient | Patients | Visits
--- | ---: | ---: | ---:
Under 25 | 1.41 | 17 | 24
25 to 64 | 1.29 | 55 | 71
65+ | 1.25 | 44 | 55

61 of 116 patients had at least one visit over 12 months. Aggregate sample only.

</details>

<details>
<summary><b>Urban</b> · 186 emergency visits</summary>

Age | Visits per patient | Patients | Visits
--- | ---: | ---: | ---:
Under 25 | 1.78 | 18 | 32
25 to 64 | 1.42 | 59 | 84
65+ | 1.4 | 50 | 70

83 of 127 patients had at least one visit over 12 months. Aggregate sample only.

</details>

The 243 patients recorded **336 emergency visits**. The 25–64 group had the most visits (155), while the under-25 group had the highest average (1.60 per patient). Use counts to describe volume and averages to compare groups of different sizes.


## Explore the data

The sample covers the previous 12 months. Two records aged 65 had no age band in the original formula. Both now count in 65+. Six aggregate cells cover all 243 patients. These comparisons describe this sample only.

Use the web filters to compare selections and download the visible breakdown. In Excel 365, choose a **residence** in **Dashboard B5**. SUMIFS calculates the totals and XLOOKUP displays the selection label. The chart tracks patients by age group. The workbook opens without macros.

## Optional Excel automation

The source files below are separate from the .xlsx workbook. They have been reviewed as text and have not been run in desktop Excel.

1. Open a copy of Dashboard.xlsx in Excel for Windows with Power Query. Save as an Excel Macro-Enabled Workbook (.xlsm).
2. Review [PortfolioReport.bas](PortfolioReport.bas). In the VBA editor, import the module into this copy. Run **BuildReport** once. It creates a local Power Query and a PivotTable on the Analysis sheet. No external data source is required.
3. Change values in the existing SourceData rows without resizing the table. Run **RefreshReport** to update the query and pivot. They cover all rows. Dashboard B5 filters only the dashboard.
4. Run **ExportDashboard** to choose a PDF destination for the current view.

For a macro-free query, paste [Summary.pq](Summary.pq) into a blank query’s Advanced Editor and load it to a new sheet. Records = Patients, Measure = ED visits, Eligible = Any ED visit. Ratios use summed counts.

## Project credit

I grouped the original assignment records by residence and age before publishing. Each group contains at least 17 patients. The public files contain no patient IDs, individual ages or row-level records.

Yen (Ellie) Phan • Individual Assignment 2
