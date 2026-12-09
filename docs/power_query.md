# Power Query: data preparation

This file documents the seven Power Query (M) queries in the report. The M code is reproduced exactly as it is in the .pbix file, except that the local folder path is replaced by the placeholder `<data folder>`. The source files themselves are not published (course data marked confidential).

## Overview

| Query | Source | What it produces |
|---|---|---|
| Revenues | Revenues.xlsx | All revenue entries (6,402 rows), one revenue category ("Services") |
| Costs | Costs.xlsx | All cost entries (20,679 rows), 12 cost categories |
| COGS | Costs.xlsx | Cost entries in the "Materials" category only (cost of goods sold) |
| Operating Expenses | Costs.xlsx | Cost entries in every category except "Materials" |
| Patients | Patients Detail.xlsx | One row per project and fiscal year (9 rows) |
| Detail | Project Detail.xlsx | One row per project (3 rows): name, ID, specialization, city |
| Date | Date.csv | One row per day, 1 January 2019 to 31 December 2024 |

COGS and Operating Expenses together contain the same rows as Costs. Costs is used for total cost, profit and cost margin; COGS and Operating Expenses are used for gross margin and for the cost split on the Costs page.

## Common problems in the source files

- **Report headers above the table.** The Excel extracts start with several title lines (company name, report name, period, extraction date) and empty rows before the real header row. Each query skips these rows and then promotes the header row.
- **Blank labels in the revenue file.** In Revenues.xlsx only the first row of each block has the Item, Item Description and Financial Statement Item filled in. The query fills these down.
- **Coded category labels.** Cost categories look like `006:Materials`. The queries split on `:`, drop the numeric code and keep the label.
- **Empty column.** The `CdC` column is empty in both journals and is removed.
- **Dates.** Dates are converted with the `en-US` locale so that month/day order is read correctly.
- **Wide patient table.** Patient figures come with one column per year. The query unpivots them into one row per project and year.
- **Sign convention.** Costs are stored as negative numbers and revenues as positive numbers. The queries keep this; the DAX measures handle it (see [measures_and_model.md](measures_and_model.md)).

## Revenues

Steps: read the "Revenues" sheet, promote the first line, skip 7 title rows, promote the real header row, set types (whole numbers for year and month, date, text, number), fill down Item, Item Description and Financial Statement Item, remove the empty `CdC` column, set the date with the `en-US` locale, and set Values to the currency type.

```m
let
    Source = Excel.Workbook(File.Contents("<data folder>\Revenues.xlsx"), null, true),
    Revenues_Sheet = Source{[Item="Revenues",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Revenues_Sheet, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"ProCare Solutions", type any}, {"Column2", type text}, {"Column3", type any}, {"Column4", type text}, {"Column5", type text}, {"Column6", type text}, {"Column7", type text}, {"Column8", type text}, {"Column9", type text}, {"Column10", type text}, {"Column11", type any}}),
    #"Removed Top Rows" = Table.Skip(#"Changed Type",7),
    #"Promoted Headers1" = Table.PromoteHeaders(#"Removed Top Rows", [PromoteAllScalars=true]),
    #"Changed Type1" = Table.TransformColumnTypes(#"Promoted Headers1",{{"Fiscal Year", Int64.Type}, {"Month", Int64.Type}, {"Invoice Registration Date", type date}, {"Cost Center", type text}, {"Item", type text}, {"JE Reference", type text}, {"Item Description", type text}, {"Financial Statement Item", type text}, {"Project Name", type text}, {"CdC", type text}, {"Values", type number}}),
    #"Filled Down" = Table.FillDown(#"Changed Type1",{"Item", "Item Description", "Financial Statement Item"}),
    #"Removed Columns" = Table.RemoveColumns(#"Filled Down",{"CdC"}),
    #"Changed Type2" = Table.TransformColumnTypes(#"Removed Columns",{{"Invoice Registration Date", type date}}),
    #"Changed Type with Locale" = Table.TransformColumnTypes(#"Changed Type2", {{"Invoice Registration Date", type date}}, "en-US"),
    #"Changed Type3" = Table.TransformColumnTypes(#"Changed Type with Locale",{{"Values", Currency.Type}})
in
    #"Changed Type3"
```

## Costs

Steps: same header handling as Revenues, remove `CdC`, set Values to currency, split "Financial Statement Item" on `:` into code and label, drop the code, set the date with the `en-US` locale, and rename the label column back to "Financial Statement Item". The `Filtered Rows` step (`each true`) keeps every row; it is left over from editing and has no effect.

```m
let
    Source = Excel.Workbook(File.Contents("<data folder>\Costs.xlsx"), null, true),
    Costs_Sheet = Source{[Item="Costs",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Costs_Sheet, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"ProCare Solutions", type any}, {"Column2", type text}, {"Column3", type any}, {"Column4", type text}, {"Column5", type text}, {"Column6", type text}, {"Column7", type text}, {"Column8", type text}, {"Column9", type text}, {"Column10", type text}, {"Column11", type any}}),
    #"Removed Top Rows" = Table.Skip(#"Changed Type",7),
    #"Promoted Headers1" = Table.PromoteHeaders(#"Removed Top Rows", [PromoteAllScalars=true]),
    #"Changed Type1" = Table.TransformColumnTypes(#"Promoted Headers1",{{"Fiscal Year", Int64.Type}, {"Month", Int64.Type}, {"Invoice Registration Date", type date}, {"Cost Center", type text}, {"Item", type text}, {"JE Reference", type text}, {"Item Description", type text}, {"Financial Statement Item", type text}, {"Project Name", type text}, {"CdC", type text}, {"Values", type number}}),
    #"Removed Columns" = Table.RemoveColumns(#"Changed Type1",{"CdC"}),
    #"Filtered Rows" = Table.SelectRows(#"Removed Columns", each true),
    #"Changed Type2" = Table.TransformColumnTypes(#"Filtered Rows",{{"Values", Currency.Type}}),
    #"Split Column by Delimiter" = Table.SplitColumn(#"Changed Type2", "Financial Statement Item", Splitter.SplitTextByDelimiter(":", QuoteStyle.Csv), {"Financial Statement Item.1", "Financial Statement Item.2"}),
    #"Changed Type3" = Table.TransformColumnTypes(#"Split Column by Delimiter",{{"Financial Statement Item.1", Int64.Type}, {"Financial Statement Item.2", type text}}),
    #"Removed Columns1" = Table.RemoveColumns(#"Changed Type3",{"Financial Statement Item.1"}),
    #"Changed Type with Locale" = Table.TransformColumnTypes(#"Removed Columns1", {{"Invoice Registration Date", type date}}, "en-US"),
    #"Renamed Columns" = Table.RenameColumns(#"Changed Type with Locale",{{"Financial Statement Item.2", "Financial Statement Item"}})
in
    #"Renamed Columns"
```

## COGS

A copy of the Costs query with one extra step at the end: keep only rows where Financial Statement Item is "Materials". In this case, materials are treated as the cost of goods sold.

```m
let
    Source = Excel.Workbook(File.Contents("<data folder>\Costs.xlsx"), null, true),
    Costs_Sheet = Source{[Item="Costs",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Costs_Sheet, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"ProCare Solutions", type any}, {"Column2", type text}, {"Column3", type any}, {"Column4", type text}, {"Column5", type text}, {"Column6", type text}, {"Column7", type text}, {"Column8", type text}, {"Column9", type text}, {"Column10", type text}, {"Column11", type any}}),
    #"Removed Top Rows" = Table.Skip(#"Changed Type",7),
    #"Promoted Headers1" = Table.PromoteHeaders(#"Removed Top Rows", [PromoteAllScalars=true]),
    #"Changed Type1" = Table.TransformColumnTypes(#"Promoted Headers1",{{"Fiscal Year", Int64.Type}, {"Month", Int64.Type}, {"Invoice Registration Date", type date}, {"Cost Center", type text}, {"Item", type text}, {"JE Reference", type text}, {"Item Description", type text}, {"Financial Statement Item", type text}, {"Project Name", type text}, {"CdC", type text}, {"Values", type number}}),
    #"Removed Columns" = Table.RemoveColumns(#"Changed Type1",{"CdC"}),
    #"Filtered Rows" = Table.SelectRows(#"Removed Columns", each true),
    #"Changed Type2" = Table.TransformColumnTypes(#"Filtered Rows",{{"Values", Currency.Type}}),
    #"Split Column by Delimiter" = Table.SplitColumn(#"Changed Type2", "Financial Statement Item", Splitter.SplitTextByDelimiter(":", QuoteStyle.Csv), {"Financial Statement Item.1", "Financial Statement Item.2"}),
    #"Changed Type3" = Table.TransformColumnTypes(#"Split Column by Delimiter",{{"Financial Statement Item.1", Int64.Type}, {"Financial Statement Item.2", type text}}),
    #"Removed Columns1" = Table.RemoveColumns(#"Changed Type3",{"Financial Statement Item.1"}),
    #"Changed Type with Locale" = Table.TransformColumnTypes(#"Removed Columns1", {{"Invoice Registration Date", type date}}, "en-US"),
    #"Renamed Columns" = Table.RenameColumns(#"Changed Type with Locale",{{"Financial Statement Item.2", "Financial Statement Item"}}),
    #"Filtered Rows1" = Table.SelectRows(#"Renamed Columns", each ([Financial Statement Item] = "Materials"))
in
    #"Filtered Rows1"
```

## Operating Expenses

A copy of the Costs query that keeps every row where Financial Statement Item is not "Materials", then sets Fiscal Year to a whole number.

```m
let
    Source = Excel.Workbook(File.Contents("<data folder>\Costs.xlsx"), null, true),
    Costs_Sheet = Source{[Item="Costs",Kind="Sheet"]}[Data],
    #"Promoted Headers" = Table.PromoteHeaders(Costs_Sheet, [PromoteAllScalars=true]),
    #"Changed Type" = Table.TransformColumnTypes(#"Promoted Headers",{{"ProCare Solutions", type any}, {"Column2", type text}, {"Column3", type any}, {"Column4", type text}, {"Column5", type text}, {"Column6", type text}, {"Column7", type text}, {"Column8", type text}, {"Column9", type text}, {"Column10", type text}, {"Column11", type any}}),
    #"Removed Top Rows" = Table.Skip(#"Changed Type",7),
    #"Promoted Headers1" = Table.PromoteHeaders(#"Removed Top Rows", [PromoteAllScalars=true]),
    #"Changed Type1" = Table.TransformColumnTypes(#"Promoted Headers1",{{"Fiscal Year", Int64.Type}, {"Month", Int64.Type}, {"Invoice Registration Date", type date}, {"Cost Center", type text}, {"Item", type text}, {"JE Reference", type text}, {"Item Description", type text}, {"Financial Statement Item", type text}, {"Project Name", type text}, {"CdC", type text}, {"Values", type number}}),
    #"Removed Columns" = Table.RemoveColumns(#"Changed Type1",{"CdC"}),
    #"Filtered Rows" = Table.SelectRows(#"Removed Columns", each true),
    #"Changed Type2" = Table.TransformColumnTypes(#"Filtered Rows",{{"Values", Currency.Type}}),
    #"Split Column by Delimiter" = Table.SplitColumn(#"Changed Type2", "Financial Statement Item", Splitter.SplitTextByDelimiter(":", QuoteStyle.Csv), {"Financial Statement Item.1", "Financial Statement Item.2"}),
    #"Changed Type3" = Table.TransformColumnTypes(#"Split Column by Delimiter",{{"Financial Statement Item.1", Int64.Type}, {"Financial Statement Item.2", type text}}),
    #"Removed Columns1" = Table.RemoveColumns(#"Changed Type3",{"Financial Statement Item.1"}),
    #"Changed Type with Locale" = Table.TransformColumnTypes(#"Removed Columns1", {{"Invoice Registration Date", type date}}, "en-US"),
    #"Renamed Columns" = Table.RenameColumns(#"Changed Type with Locale",{{"Financial Statement Item.2", "Financial Statement Item"}}),
    #"Filtered Rows1" = Table.SelectRows(#"Renamed Columns", each ([Financial Statement Item] <> "Materials")),
    #"Changed Type4" = Table.TransformColumnTypes(#"Filtered Rows1",{{"Fiscal Year", Int64.Type}})
in
    #"Changed Type4"
```

## Patients

The source sheet has one row per project, with average daily patients for 2020, 2021 and 2022 and the number of operating days for each year.

Steps: skip 7 title rows, promote headers, set types, rename the year columns to "Yearly Patients 2020" and so on, merge with the Detail query on Project ID to bring in the project name, unpivot the three patient columns into rows, split the column names on spaces to extract the fiscal year, and keep the operating days. The patient value column is renamed "Average Yearly Patients"; it holds average **daily** patients. The query also adds and then removes a "Yearly Patients" column; the final yearly figure is a DAX calculated column instead (average daily patients x operating days, see [measures_and_model.md](measures_and_model.md)).

Note: the query keeps only the "Numbers of operating days (2020)" column (renamed "Numbers of operating days") and removes the 2021 and 2022 columns, so the 2020 value is used for every year. In this data set each project has the same number of operating days in all three years, so the results are not affected, but the query would give wrong yearly patient numbers if the days differed between years.

```m
let
    Source = Excel.Workbook(File.Contents("<data folder>\Patients Detail.xlsx"), null, true),
    Patients_Sheet = Source{[Item="Patients",Kind="Sheet"]}[Data],
    #"Removed Top Rows" = Table.Skip(Patients_Sheet,7),
    #"Promoted Headers1" = Table.PromoteHeaders(#"Removed Top Rows", [PromoteAllScalars=true]),
    #"Changed Type1" = Table.TransformColumnTypes(#"Promoted Headers1",{{"Project ID", type text}, {"2020", Int64.Type}, {"2021", Int64.Type}, {"2022", Int64.Type}, {"Numbers of operating days (2020)", Int64.Type}, {"Numbers of operating days (2021)", Int64.Type}, {"Numbers of operating days (2022)", Int64.Type}}),
    #"Renamed Columns" = Table.RenameColumns(#"Changed Type1",{{"2020", "Yearly Patients 2020"}, {"2021", "Yearly Patients 2021"}, {"2022", "Yearly Patients 2022"}}),
    #"Merged Queries" = Table.NestedJoin(#"Renamed Columns", {"Project ID"}, Detail, {"Project ID"}, "Detail", JoinKind.LeftOuter),
    #"Expanded Detail" = Table.ExpandTableColumn(#"Merged Queries", "Detail", {"Project name"}, {"Detail.Project name"}),
    #"Reordered Columns" = Table.ReorderColumns(#"Expanded Detail",{"Project ID", "Detail.Project name", "Yearly Patients 2020", "Yearly Patients 2021", "Yearly Patients 2022", "Numbers of operating days (2020)", "Numbers of operating days (2021)", "Numbers of operating days (2022)"}),
    #"Renamed Columns1" = Table.RenameColumns(#"Reordered Columns",{{"Detail.Project name", "Project name"}}),
    #"Unpivoted Columns" = Table.UnpivotOtherColumns(#"Renamed Columns1", {"Project ID", "Project name", "Numbers of operating days (2020)", "Numbers of operating days (2021)", "Numbers of operating days (2022)"}, "Attribute", "Value"),
    #"Changed Type2" = Table.TransformColumnTypes(#"Unpivoted Columns",{{"Value", type number}}),
    #"Renamed Columns2" = Table.RenameColumns(#"Changed Type2",{{"Attribute", "Yearly Patients"}}),
    #"Split Column by Delimiter" = Table.SplitColumn(#"Renamed Columns2", "Yearly Patients", Splitter.SplitTextByDelimiter(" ", QuoteStyle.Csv), {"Yearly Patients.1", "Yearly Patients.2", "Yearly Patients.3"}),
    #"Changed Type3" = Table.TransformColumnTypes(#"Split Column by Delimiter",{{"Yearly Patients.1", type text}, {"Yearly Patients.2", type text}, {"Yearly Patients.3", Int64.Type}}),
    #"Removed Columns" = Table.RemoveColumns(#"Changed Type3",{"Yearly Patients.2", "Yearly Patients.1"}),
    #"Renamed Columns3" = Table.RenameColumns(#"Removed Columns",{{"Yearly Patients.3", "Fiscal Year"}}),
    #"Changed Type4" = Table.TransformColumnTypes(#"Renamed Columns3",{{"Fiscal Year", Int64.Type}}),
    #"Renamed Columns4" = Table.RenameColumns(#"Changed Type4",{{"Value", "Yearly Patients"}, {"Numbers of operating days (2020)", "Numbers of operating days"}}),
    #"Removed Columns1" = Table.RemoveColumns(#"Renamed Columns4",{"Numbers of operating days (2021)", "Numbers of operating days (2022)"}),
    #"Reordered Columns1" = Table.ReorderColumns(#"Removed Columns1",{"Project ID", "Project name", "Fiscal Year", "Numbers of operating days", "Yearly Patients"}),
    #"Renamed Columns5" = Table.RenameColumns(#"Reordered Columns1",{{"Yearly Patients", "Average Yearly Patients"}}),
    #"Changed Type5" = Table.TransformColumnTypes(#"Renamed Columns5",{{"Average Yearly Patients", Int64.Type}}),
    #"Added Custom" = Table.AddColumn(#"Changed Type5", "Yearly Patients", each [Numbers of operating days]*[Average Yearly Patients]),
    #"Removed Columns2" = Table.RemoveColumns(#"Added Custom",{"Yearly Patients"})
in
    #"Removed Columns2"
```

## Detail

Steps: set all columns to text, skip 3 title rows, promote headers, set types and remove the "State" column (the city is kept).

```m
let
    Source = Excel.Workbook(File.Contents("<data folder>\Project Detail.xlsx"), null, true),
    Detail_Sheet = Source{[Item="Detail",Kind="Sheet"]}[Data],
    #"Changed Type" = Table.TransformColumnTypes(Detail_Sheet,{{"Column1", type text}, {"Column2", type text}, {"Column3", type text}, {"Column4", type text}, {"Column5", type text}}),
    #"Removed Top Rows" = Table.Skip(#"Changed Type",3),
    #"Promoted Headers" = Table.PromoteHeaders(#"Removed Top Rows", [PromoteAllScalars=true]),
    #"Changed Type1" = Table.TransformColumnTypes(#"Promoted Headers",{{"Project name", type text}, {"Project ID", type text}, {"Specialization", type text}, {"City", type text}, {"State", type text}}),
    #"Removed Columns" = Table.RemoveColumns(#"Changed Type1",{"State"})
in
    #"Removed Columns"
```

## Date

Steps: read the CSV (one column, semicolon delimiter), promote headers, parse the text dates with the `en-US` locale (month/day/year). Year, month and quarter columns are inserted and then removed again; the Year column used in the model is a DAX calculated column.

```m
let
    Source = Csv.Document(File.Contents("<data folder>\Date.csv"),[Delimiter=";", Columns=1, Encoding=1252, QuoteStyle=QuoteStyle.None]),
    #"Changed Type" = Table.TransformColumnTypes(Source,{{"Column1", type text}}),
    #"Promoted Headers" = Table.PromoteHeaders(#"Changed Type", [PromoteAllScalars=true]),
    #"Changed Type with Locale" = Table.TransformColumnTypes(#"Promoted Headers", {{"Date", type text}}, "en-US"),
    #"Changed Type with Locale1" = Table.TransformColumnTypes(#"Changed Type with Locale", {{"Date", type date}}, "en-US"),
    #"Inserted Year" = Table.AddColumn(#"Changed Type with Locale1", "Year", each Date.Year([Date]), Int64.Type),
    #"Inserted Month" = Table.AddColumn(#"Inserted Year", "Month", each Date.Month([Date]), Int64.Type),
    #"Inserted Quarter" = Table.AddColumn(#"Inserted Month", "Quarter", each Date.QuarterOfYear([Date]), Int64.Type),
    #"Removed Columns" = Table.RemoveColumns(#"Inserted Quarter",{"Quarter", "Month", "Year"}),
    #"Changed Type with Locale2" = Table.TransformColumnTypes(#"Removed Columns", {{"Date", type date}}, "en-US")
in
    #"Changed Type with Locale2"
```
