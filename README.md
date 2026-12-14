# Bike Sales Dashboard

An interactive Microsoft Excel workbook that cleans a 1,026-row customer dataset into 1,000 unique records and analyzes bicycle purchasing patterns across income, gender, commute distance, and age brackets.

![Bike Sales Dashboard preview](dashboard_screenshot.png)

The screenshot above shows the unfiltered dashboard across all 1,000 unique customer records. Currency values in the image render with period thousands separators (for example, `$53.440` for `$53,440`) because of system locale settings in Excel.

## Background

The workbook starts from a raw customer table (`bike_buyers`) with demographic attributes, commuting distance, and a binary purchase outcome (`Purchased Bike`: `Yes` or `No`). Raw records include 26 exact duplicate rows and abbreviated categorical values (`M`/`S` for marital status, `F`/`M` for gender, and `10+ Miles` for long commutes), which are cleaned in a separate worksheet before building PivotTables and charts.

## Objectives

- Remove duplicate customer records and standardize categorical labels for reporting.
- Group continuous customer ages (25 to 89) into discrete brackets using Excel formulas.
- Compare average income between buyers and non-buyers across genders.
- Measure purchase counts across commute distance ranges and age brackets.
- Provide interactive filtering across marital status, education level, and region from a single dashboard sheet.

## Features

Data cleaning and preparation live on the `working sheet` tab, leaving the original `bike_buyers` tab intact:

- Removes 26 exact duplicate rows, bringing 1,026 raw rows down to 1,000 unique customer IDs (`11000` to `29447`).
- Expands `Marital Status` (`M`, `S`) to `Married` and `Single` (under column header `Marrital Status`), `Gender` (`F`, `M`) to `Female` and `Male`, and `10+ Miles` to `More Than 10 Miles`.
- Reformats `Income` (`$10,000` to `$170,000`) from `"$"#,##0.00` to `"$"#,##0`.
- Adds an `Age Brackets` column (`M2:M1001`) using a nested `IF` formula:

```excel
=IF(L2>55,"Old",(IF(L2>=31,"Middle Age",(IF(L2<31,"Adolescent","Invalid")))))
```

Three PivotTables on the `pivot table` tab share one PivotCache referencing `'working sheet'!A1:N1001`, feeding three PivotCharts on the `dashboard` tab:

- Avg Income Per Purchase: clustered column chart with an embedded data table comparing average income by gender and purchase status.
- Distance per Customer: line chart plotting buyer and non-buyer counts across five commute distance ranges.
- Customer Age Brackets: line chart plotting buyer and non-buyer counts across the three derived age brackets.

Three Slicers on the left side of `dashboard` (`Marrital Status`, `Education`, and `Region`) filter all three PivotTables and charts at the same time.

## Technology stack

- Microsoft Excel (`.xlsx`, Office Open XML format saved in Excel version `16.0300`)
- Native Excel features: nested `IF` formulas, AutoFilter ranges, shared PivotCache, PivotTables, PivotCharts, and Slicers

No scripts, VBA macros, Power Query connections, or external packages are used.

## Repository structure

```text
Bike-Sales-Dashboard/
├── Excel Project - Bike Sales Dashboard.xlsx   # 4-sheet Excel workbook
├── dashboard_screenshot.png                    # Unfiltered dashboard preview (1632x1048 PNG)
└── README.md                                   # Project documentation
```

Worksheets inside [`Excel Project - Bike Sales Dashboard.xlsx`](Excel%20Project%20-%20Bike%20Sales%20Dashboard.xlsx):

1. `bike_buyers`: raw dataset with 1,026 rows and 13 columns (`A1:M1027`).
2. `working sheet`: cleaned dataset with 1,000 unique rows and 14 columns (`A1:N1001`), including the `Age Brackets` formula column.
3. `pivot table`: three PivotTables (`A3:D7`, `A19:D26`, `A38:D43`) and three working PivotCharts.
4. `dashboard`: presentation sheet with the title banner, three PivotCharts, and three connected Slicers (opens as the active tab).

## Setup

No installation or build step is required.

1. Clone the repository or download the files directly:

```bash
git clone https://github.com/aldiansyahbs/bike-sales-dashboard.git
```

2. Open `Excel Project - Bike Sales Dashboard.xlsx` in Microsoft Excel on desktop (Excel 2010 or newer is required for PivotTable Slicers).

Third-party spreadsheet applications such as Google Sheets, LibreOffice Calc, or Apple Numbers may alter PivotChart styling or disable Excel Slicer interactivity.

## Usage

1. Opening the workbook lands directly on the `dashboard` sheet.
2. Select one or more options in the `Marrital Status`, `Education`, or `Region` slicers on the left to filter all three charts together.
3. Click the clear-filter icon in the top-right corner of any slicer to reset that filter.
4. Switch to `bike_buyers`, `working sheet`, or `pivot table` to inspect the raw data, formulas, and aggregation tables.
5. If you edit rows in `working sheet`, select Data > Refresh All in Excel to update the PivotCache and dashboard charts.

## Results

Across the 1,000 unique customer records (all slicers unfiltered), 481 customers purchased a bike (`48.1%`) and 519 did not (`51.9%`).

### Average income by gender and purchase status

| Gender | No | Yes | Overall average |
| --- | ---: | ---: | ---: |
| Female | $53,440 | $55,774 | $54,581 |
| Male | $56,208 | $60,124 | $58,063 |
| Grand total | $54,875 | $57,963 | $56,360 |

Buyers have a higher average income than non-buyers for both female (`+$2,334`) and male (`+$3,916`) customers.

### Purchases by commute distance

| Commute distance | No | Yes | Total | Purchase rate |
| --- | ---: | ---: | ---: | ---: |
| 0-1 Miles | 166 | 200 | 366 | 54.6% |
| 1-2 Miles | 92 | 77 | 169 | 45.6% |
| 2-5 Miles | 67 | 95 | 162 | 58.6% |
| 5-10 Miles | 116 | 76 | 192 | 39.6% |
| More Than 10 Miles | 78 | 33 | 111 | 29.7% |
| Grand total | 519 | 481 | 1,000 | 48.1% |

Purchase rates are highest for commutes of `2-5 Miles` (`58.6%`) and `0-1 Miles` (`54.6%`), and lowest for `More Than 10 Miles` (`29.7%`).

### Purchases by age bracket

| Age bracket | Age range in data | No | Yes | Total | Purchase rate |
| --- | --- | ---: | ---: | ---: | ---: |
| Adolescent | 25 to 30 | 71 | 39 | 110 | 35.5% |
| Middle Age | 31 to 55 | 331 | 388 | 719 | 54.0% |
| Old | 56 to 89 | 117 | 54 | 171 | 31.6% |
| Grand total | 25 to 89 | 519 | 481 | 1,000 | 48.1% |

Customers in the `Middle Age` bracket account for 71.9% of the dataset and have the highest purchase rate (`54.0%`).

## Limitations

- The column header in `working sheet!B1` and the corresponding slicer label are spelled `Marrital Status` instead of `Marital Status`.
- The `Age Brackets` formula assigns ages 25 to 30 to the `Adolescent` label because the threshold is `< 31`.
- `working sheet` is a static cleaned copy of `bike_buyers`, so edits to the raw sheet do not flow into the cleaned table automatically, and PivotTables require a manual refresh after data changes.
- Four columns present in the dataset (`Children`, `Occupation`, `Home Owner`, and `Cars`) are not included in any PivotTable, chart, or slicer.
- `Distance per Customer` and `Customer Age Brackets` plot discrete categories as line charts and omit Y-axis titles (`Customer Age Brackets` also omits an X-axis title).
- Working charts on `pivot table` duplicate the three charts on `dashboard`, and the PivotCache retains an unused `10+ Miles` entry from before relabeling.
- As a binary `.xlsx` file, workbook edits cannot be diffed line by line in Git, and full interactive filtering depends on desktop Microsoft Excel.

## Future improvements

- Fix the `Marrital Status` typo in `working sheet`, refresh the PivotCache, and clear stale cache items.
- Rename the `< 31` age bracket (for example, to `Young Adult` or `Under 31`) so the label matches the actual 25 to 30 age range.
- Replace the manual copy-and-clean step with Power Query so updates to `bike_buyers` refresh downstream tables automatically.
- Add charts or slicers for the unused columns (`Occupation`, `Home Owner`, `Cars`, and `Children`).
- Switch the categorical commute distance and age bracket line charts to column or bar charts with complete axis titles.

## Author

Aldiansyah Bintang ([@aldiansyahbs](https://github.com/aldiansyahbs))
