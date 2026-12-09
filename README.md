# Profit Analysis of Three Hospital Projects in Power BI

A two-page Power BI report on the revenues, costs and profit margins of three hospital projects run by ProCare Solutions, the company in a university business case, over fiscal years 2020 to 2022. I loaded and cleaned the case company's accounting extracts with Power Query, built a data model around a project table and a date table and wrote DAX measures for profit, gross margin, net profit margin and cost margin.

This was a course project for the Business Analytics course at the University of Padova. The data is a teaching case, not real client data. It was submitted as a group project; I did the analysis and the dashboard.

## Questions

1. How did profit margins change from 2020 to 2022 for each hospital project, and which project performs best?
2. Do revenues rise with the number of patients treated?
3. Which cost categories drive the changes in margin, and where should costs be controlled?

## Data

The case provided five files. They are **not included in this repository** because the course material is marked confidential. Only aggregate results appear here.

| Source file | Content | Size |
|---|---|---|
| Revenues.xlsx | Revenue journal entries by project | 6,402 rows |
| Costs.xlsx | Cost journal entries by project, 12 financial statement categories | 20,679 rows |
| Patients Detail.xlsx | Average daily patients and operating days per project and year | 3 projects x 3 years |
| Project Detail.xlsx | Project name, ID, specialization, city | 3 rows |
| Date.csv | Calendar | 2,192 days (2019 to 2024) |

The three projects are Sacred Heart Hospital (general hospital, Chicago), Cleveland Clinic (knee and hip replacement, Cleveland) and UCLA Medical Centre (plastic surgery, Los Angeles).

## Methods

- **Power Query:** removed the report headers above each table, promoted the real header row, set data types and US date formats, filled down blank labels in the revenue file, dropped an empty column, split the cost category codes ("006:Materials") into a clean label, and split costs into cost of goods sold (materials) and operating expenses (all other categories). The patient table was unpivoted from one column per year into one row per project and year. Details: [docs/power_query.md](docs/power_query.md).
- **Data model:** a project table and a date table filter the revenue, cost and patient tables. Details and the relationship list: [docs/measures_and_model.md](docs/measures_and_model.md).
- **DAX measures:** Total Revenues, Total Costs, Profit, Net Profit Margin = (revenues - all costs) / revenues, Gross Margin = (revenues - materials) / revenues, Cost Margin = costs / revenues, and yearly patients = average daily patients x operating days. Costs are stored as negative numbers, so some measures are multiplied by -1 for charts. All DAX code: [docs/measures_and_model.md](docs/measures_and_model.md).

## Main results

- **Profit margin over 2020 to 2022:** UCLA Medical Centre 43.4%, Cleveland Clinic 40.6%, Sacred Heart Hospital 36.6%.
- **Sacred Heart Hospital** had the highest net profit margin in 2020 (62.4%) but fell to 21.7% in 2022, as costs grew faster than revenue. Its gross margin fell from 95.2% to 91.3%. External service providers drove the cost increase in 2021; in 2022 materials and other cost lines rose.
- **Cleveland Clinic** raised its net profit margin by about 10 percentage points, as revenue grew faster than costs.
- **UCLA Medical Centre** was stable: net profit margin between about 42% and 44%, gross margin between about 92% and 96%.
- **Patients and revenue:** revenue rose with patient numbers at Cleveland Clinic and UCLA Medical Centre. At Sacred Heart Hospital, patient numbers fell each year while revenue rose overall, so more patients did not mean more revenue there (three yearly points per project, so this is a pattern, not a statistical test). These figures come from the data by project; the scatter chart on page 1 plots them against total revenue instead (see below).
- **Costs:** external service providers are the largest cost category for every project; their cost margin peaked in 2021. The materials cost margin fell in 2021 and rose in 2022, most for Sacred Heart Hospital (about +5 percentage points).
- **Recommendation:** control external service and materials costs at Sacred Heart Hospital, and consider moderate price increases where demand is steady, such as UCLA Medical Centre.

## Report pages

### 1. Revenues and Profit

![Revenues and Profit page](figures/revenues_and_profit.png)

- Slicers for fiscal year and project.
- Table: total revenues, total costs, gross margin, profit and net profit margin for each project.
- Column chart "Evolution of Profit Margin": net profit margin per project, one column per year.
- Combo chart "Total Revenues and Profit Margin": revenue per year split by project (columns) with net profit margin (line).
- Scatter chart "Total Revenues and Yearly Patients": one point per project and year. Known error: the vertical axis shows the total revenue of all three projects in that year, not the revenue of the project, because the project in the legend does not filter revenue.
- Cards: total revenues, net profit margin, total yearly patients.

### 2. Costs

![Costs page](figures/costs.png)

- Slicers for fiscal year, project and financial statement item (cost category).
- Combo chart "Relation Between Costs and Revenues": cost of goods sold and operating expenses (columns) against revenues (line) for each project.
- Column chart "Financial Statement Costs Analysis": costs by category and year, one panel per project (filtered to four categories).
- Line chart "Cost Margin": costs as a share of revenue per project and year. With the category slicer it shows the margin for one category, for example materials or external service providers.

### Data model

![Data model](figures/data_model.png)

## Tools

Power BI Desktop (Power Query M, DAX), Excel.

## Repository structure

```
README.md
docs/
  power_query.md         Power Query steps and full M code for each table
  measures_and_model.md  Tables, relationships, DAX measures and known limitations
figures/                 Screenshots of the report pages and the data model
.gitignore
```

The .pbix file and the source data are not included (see Data).

## How to read this work

1. Read the Main results above.
2. Look at the screenshots in `figures/` to see how the dashboard presents the numbers.
3. For the technical work, read `docs/power_query.md` (data cleaning) and `docs/measures_and_model.md` (model and DAX). The second file also lists known limitations of the model.
