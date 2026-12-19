# Production Analysis Dashboard | Microsoft Excel

Download the workbook and open it in Microsoft Excel Desktop to explore the dashboard. Place the workbook and this README in the same GitHub repository directory for the link to work.

## Problem Statement

This interactive Excel dashboard enables manufacturing and production teams to analyze production volumes, aggregate production expenditure, average cost per unit and the distribution of production assignments among managers.

It helps stakeholders identify product categories that account for the highest production costs, monitor variations in monthly production output, compare the number of tasks associated with each manager, and investigate cost differences across product categories.

The dashboard addresses the following questions:

- Which product types account for the highest and lowest total production costs?
- Which product has the highest average production cost per unit?
- How are recorded production tasks distributed among managers?
- How does production volume change by month?
- How do these results vary by region, gender, quarter and age group?

These insights support further cost investigation, resource planning and operational monitoring. Profitability, product quality and labor productivity cannot be assessed directly because the workbook does not contain revenue, defects, labor hours or production capacity.

## Tools & Technologies Used

- Microsoft Excel
- Excel formulas and nested IF functions
- Data filtering and calculated columns
- PivotTables and aggregation functions
- PivotCharts (3D column, bar, line and pie charts)
- Date grouping (years, quarters and months)
- Slicers and PivotTable report connections
- Interactive dashboard design

The project is implemented entirely in Excel. It uses native Excel formulas and PivotTable aggregations rather than Power BI or DAX measures.

## Dataset Overview

The **Production Dataset** worksheet contains the source data and formula-based calculated columns.

| Attribute | Value |
|---|---:|
| Production records | 120 |
| Unique production IDs | 120 |
| Dataset columns | 11 |
| Original data fields | 9 |
| Calculated fields | 2 |
| Product types | 4 |
| Regions | 4 |
| Managers | 10 |
| Earliest production date | 22 September 2023 |
| Latest production date | 14 September 2024 |
| Months represented | 13 |

Each row represents one production record identified by a unique ProductionID. The four product categories are Automobiles, Electronics, Furniture and Machinery.

### Data Dictionary

| Column | Field | Description |
|---|---|---|
| A | ProductionID | Unique production-record identifier |
| B | ProductionDate | Date of the production record |
| C | Region | East, North, South or West |
| D | Manager | Manager associated with the production record |
| E | ProductType | Product category |
| F | UnitsProduced | Units produced within the record |
| G | TotalCost | Total production cost of the record |
| H | Gender | Female, Male or Unknown, as recorded |
| I | Actual Age | Age associated with the record |
| J | Cost per Unit | Calculated cost per unit produced |
| K | Age Group | Calculated age classification |

The dataset does not specify currency, so monetary figures are shown without an assumed currency symbol.

## Workbook Structure

| Worksheet | Purpose |
|---|---|
| Dashboard | Consolidated dashboard with four PivotCharts and four slicers |
| 3D Column Chart | PivotTable and chart for total cost by product type |
| 3D Bar Chart | PivotTable and chart for task count by manager |
| 3D Line Chart | PivotTable and chart for units produced by year/month |
| 3D Pie Chart | PivotTable and chart for average cost per unit by product type |
| Production Dataset | Production records and formula-based calculated fields |

There are four analytical visualizations, each with an individual worksheet chart and a corresponding chart on the dashboard (eight chart objects total).

## Steps Followed

### Step 1: Prepare the Dataset

- Organize the production records in a single worksheet with clearly defined column headers.
- Use the source range **Production Dataset!A1:K121** for PivotTable analysis.
- Apply AutoFilter to the dataset.
- Ensure numeric fields are available for aggregation and date fields are suitable for chronological grouping.

### Step 2: Validate the Data

The following checks were performed on the supplied workbook:

- All 120 ProductionID values are unique.
- No empty values exist across the 11 populated dataset columns.
- UnitsProduced ranges from 32 to 666, meaning all original cost-per-unit formulas have positive denominators.
- Actual Age ranges from 25 to 57.
- Gender includes 11 records explicitly categorized as Unknown; these are not blank values.
- All 120 cost-per-unit formulas and all 120 age-group formulas were verified against their source inputs.
- PivotTable totals reconcile with the source records.

These checks describe the supplied workbook, not an independently verified history of earlier cleaning steps.

### Step 3: Calculate Production Cost per Unit

The Cost per Unit calculated column was created in column J.

**Original Excel formula in cell J2:**

~~~excel
=G2/F2
~~~

Where:

- G2 = TotalCost
- F2 = UnitsProduced

The formula was filled down through J121.

For the first production record:

~~~excel
=22288/412
~~~

**Result: 54.10** (rounded to two decimal places).

This calculation enables the comparison of unit-level costs between production records with different production volumes.

Optional improvement for future records that may have zero units produced:

~~~excel
=IF(F2>0,G2/F2,"")
~~~

This is a suggested enhancement, not the formula stored in the submitted workbook. Cost per unit is undefined for a zero-unit production record.

### Step 4: Create Age Groups Using the Nested IF Function

A categorical field was created in column K using the Actual Age field.

**Original Excel formula in cell K2:**

~~~excel
=IF(I2<=35,"A1",IF(I2<=45,"A2","A3"))
~~~

The formula was filled down through K121.

| Age group | Classification | Records |
|---|---|---:|
| A1 | Age 35 or below | 53 |
| A2 | Age above 35 and at most 45 | 42 |
| A3 | Age above 45 | 25 |

The first condition is evaluated before the second. An age of 35 belongs to A1, and an age of 45 belongs to A2.

This calculated field is also used as an interactive dashboard slicer.

### Step 5: Create PivotTables

Four PivotTables summarize the production dataset. They share the same underlying source range and PivotCache, supporting synchronized filters.

| PivotTable | Rows | Values | Aggregation |
|---|---|---|---|
| PivotTable1 | ProductType | TotalCost | SUM |
| PivotTable2 | Manager | ProductionID | COUNT |
| PivotTable3 | Years (ProductionDate), Months (ProductionDate) | UnitsProduced | SUM |
| PivotTable4 | ProductType | Cost per Unit | AVERAGE |

Each PivotTable is placed on its corresponding chart worksheet.

### Step 6: Group Production Dates

ProductionDate is grouped by years, quarters and months:

- Years and months form the chronological hierarchy for production trends.
- Quarters are used as a slicer.
- Year grouping differentiates months with the same name across different years.

The dataset begins partway through September 2023 and ends partway through September 2024. Annual subtotals are therefore partial-year totals.

### Step 7: Create the PivotCharts

The following four chart types were created from the PivotTables:

1. 3D clustered column chart
2. 3D clustered horizontal bar chart
3. 3D line chart
4. 3D pie chart

Each chart is documented in detail in the Visualizations section.

### Step 8: Build the Dashboard

- Assemble the four PivotCharts on the Dashboard worksheet.
- Add the production dashboard title.
- Hide worksheet gridlines to improve presentation.
- Retain the original data and PivotTables on supporting worksheets.

### Step 9: Add Interactive Slicers and Report Connections

Four slicers were added to the dashboard:

- Region
- Gender
- Quarters (ProductionDate)
- Age Group

Each slicer cache references all four PivotTables. Therefore, selections are designed to filter the four charts together.

### Step 10: Validate the Dashboard

The saved PivotTable results and chart caches were reconciled against the original production records, verifying the category totals, record counts, monthly trends and average costs.

## Key Formulas & Analytical Metrics

The formulas below illustrate equivalent full-dataset calculations. The actual dashboard uses the PivotTable aggregations described above, rather than standalone KPI cards. Only the two calculated-column formulas documented in Steps 3 and 4 are original worksheet formulas; the following are explanatory equivalents or additional summary checks.

### 1. Total Production Records

~~~excel
=COUNT('Production Dataset'!A2:A121)
~~~

**Result: 120 records**

Counts numeric ProductionID values. Because the supplied IDs are all unique, this also equals the number of unique production records.

### 2. Total Units Produced

~~~excel
=SUM('Production Dataset'!F2:F121)
~~~

**Result: 34,727 units**

Measures total production output across the reporting period.

### 3. Total Production Cost

~~~excel
=SUM('Production Dataset'!G2:G121)
~~~

**Result: 3,371,078**

Measures total expenditure across all recorded production activities.

### 4. Average Production Cost per Unit (Record-Level Mean)

~~~excel
=AVERAGE('Production Dataset'!J2:J121)
~~~

**Result: 132.39**

This matches the grand total in the average cost-per-unit PivotTable. Every production record receives equal weight, regardless of its output volume.

### 5. Weighted Production Cost per Unit (Additional Metric)

~~~excel
=SUM('Production Dataset'!G2:G121)/SUM('Production Dataset'!F2:F121)
~~~

**Result: 97.07**

This divides aggregate expenditure by aggregate production output. Unlike the simple average, it weights each production record according to the number of units produced.

The weighted metric is an additional analytical check, not the aggregation used in the existing pie chart.

### 6. Total Production Cost by Product Type

For example, Automobiles:

~~~excel
=SUMIF('Production Dataset'!E2:E121,"Automobiles",'Production Dataset'!G2:G121)
~~~

**Result: 1,152,805**

The corresponding PivotTable groups SUM of TotalCost by ProductType.

### 7. Number of Tasks by Manager

For example, Nancy Grey:

~~~excel
=COUNTIF('Production Dataset'!D2:D121,"Nancy Grey")
~~~

**Result: 37 tasks**

The original PivotTable counts ProductionID grouped by Manager. These counts represent production records, not work hours or units produced.

### 8. Total Production Units by Month

For example, November 2023:

~~~excel
=SUMIFS('Production Dataset'!F2:F121,
        'Production Dataset'!B2:B121,">="&DATE(2023,11,1),
        'Production Dataset'!B2:B121,"<"&DATE(2023,12,1))
~~~

**Result: 4,803 units**

The actual line-chart PivotTable uses grouped production dates rather than a separate SUMIFS formula for every month.

### 9. Average Production Cost per Unit by Product Type

For example, Furniture:

~~~excel
=AVERAGEIF('Production Dataset'!E2:E121,"Furniture",'Production Dataset'!J2:J121)
~~~

**Result: 180.44**

The actual PivotTable groups AVERAGE of Cost per Unit by ProductType.

### 10. Product Contribution to Total Production Cost (Additional Analysis)

For example, Automobiles:

~~~excel
=SUMIF('Production Dataset'!E2:E121,"Automobiles",'Production Dataset'!G2:G121)
/SUM('Production Dataset'!G2:G121)
~~~

**Result: 34.20%** when formatted as a percentage.

This metric is a cost-share calculation, not the existing average cost-per-unit pie chart.

## Visualizations

### [1] Total Production Cost by Product Type

**Visual used:** 3D clustered column chart

**Source worksheet:** 3D Column Chart

**PivotTable configuration:**

- Axis (categories): ProductType
- Values: SUM of TotalCost
- PivotTable range: A3:B8

| Product type | Total production cost | Percentage of total cost |
|---|---:|---:|
| Automobiles | 1,152,805 | 34.20% |
| Electronics | 604,575 | 17.93% |
| Furniture | 703,282 | 20.86% |
| Machinery | 910,416 | 27.01% |
| **Total** | **3,371,078** | **100.00%** |

**Purpose:** Identify product categories that account for the largest proportion of production expenditure.

The vertical columns facilitate comparison of aggregate production costs across product types.

**Insight:** Automobiles have the highest total cost, followed by Machinery. Electronics has the lowest aggregate cost. Higher total cost may reflect higher production volume, so the result should be interpreted alongside per-unit costs.

### [2] Number of Tasks by Managers

**Visual used:** 3D clustered horizontal bar chart

**Source worksheet:** 3D Bar Chart

**PivotTable configuration:**

- Axis (categories): Manager
- Values: COUNT of ProductionID
- PivotTable range: A3:B14

| Manager | Number of tasks |
|---|---:|
| Andrew Blue | 10 |
| Chris Green | 6 |
| David White | 6 |
| Emily Davis | 6 |
| Jane Smith | 18 |
| John Doe | 13 |
| Laura Black | 8 |
| Mike Brown | 11 |
| Nancy Grey | 37 |
| Sarah Lee | 5 |
| **Total** | **120** |

**Purpose:** Compare the distribution of production assignments among managers.

The horizontal bar chart accommodates manager names while allowing quick comparison of recorded task counts.

**Insight:** Nancy Grey has the highest task count (37), accounting for approximately 30.83% of all records. Sarah Lee has the lowest task count (5).

Task count is not a direct measure of efficiency, hours worked or labor productivity because production volumes and task complexity may vary.

### [3] Total Units Produced by Year/Month

**Visual used:** 3D line chart

**Source worksheet:** 3D Line Chart

**PivotTable configuration:**

- Category axis: Years (ProductionDate), Months (ProductionDate)
- Values: SUM of UnitsProduced
- PivotTable range: A3:B19

| Year | Month | Units produced |
|---:|---|---:|
| 2023 | September | 771 |
| 2023 | October | 3,103 |
| 2023 | November | 4,803 |
| 2023 | December | 2,494 |
| 2024 | January | 3,026 |
| 2024 | February | 4,127 |
| 2024 | March | 3,875 |
| 2024 | April | 1,528 |
| 2024 | May | 1,684 |
| 2024 | June | 3,537 |
| 2024 | July | 1,536 |
| 2024 | August | 2,864 |
| 2024 | September | 1,379 |
| **Total** | | **34,727** |

**Purpose:** Monitor production fluctuations over time and identify peaks and troughs.

The year/month hierarchy preserves the chronological order of the plotted periods.

**Insights:**

- November 2023 recorded the highest production volume of 4,803 units.
- February 2024 recorded the observed 2024 peak of 4,127 units.
- September 2023 recorded 771 units, but the dataset begins on 22 September, so the period is incomplete.
- April 2024 recorded 1,528 units, the lowest volume among the complete calendar months in the reporting window.

| Reporting period | Total units produced |
|---|---:|
| 2023 observed months | 11,171 |
| 2024 observed months | 23,556 |

The observed year totals cover unequal partial-year periods and should not be interpreted as annual growth without aligning periods.

### [4] Average Production Cost per Unit by Product Type

**Visual used:** 3D pie chart

**Source worksheet:** 3D Pie Chart

**PivotTable configuration:**

- Categories / slices: ProductType
- Values: AVERAGE of Cost per Unit
- PivotTable range: A3:B8

| Product type | Average production cost per unit |
|---|---:|
| Automobiles | 140.87 |
| Electronics | 108.37 |
| Furniture | 180.44 |
| Machinery | 108.98 |
| **Overall record-level average** | **132.39** |

**Purpose:** Compare average per-unit costs across product types.

**Insight:** Furniture has the highest average per-unit cost (180.44), while Electronics has the lowest (108.37). Electronics and Machinery have similar mean unit costs.

**Interpretation note:** The pie slices represent proportions of the sum of category averages, not shares of total production expenditure. Category averages are non-additive. A 2D bar or column chart would support clearer comparison, but the existing 3D pie chart is documented as created.

The overall average is computed across the 120 source records; it is not the simple average of the four category means.

## Slicers & Interactivity

| Slicer | Values / grouping | Analytical purpose |
|---|---|---|
| Region | East, North, South, West | Filter production records geographically |
| Gender | Female, Male, Unknown | Segment by recorded gender categories |
| Quarters (ProductionDate) | Quarter 1 through Quarter 4 | Investigate quarterly production patterns |
| Age Group | A1, A2, A3 | Filter records by age classification |

Each slicer is connected to PivotTable1, PivotTable2, PivotTable3 and PivotTable4 through saved report connections.

For example, selecting West in Region and A1 in Age Group allows the user to explore the matching production records across all four visualizations.

The Quarter slicer groups by quarter number. A selected quarter may include records from more than one year; the time-series chart provides the year context.

## Dashboard Snapshot

<img width="873" height="486" alt="image" src="https://github.com/user-attachments/assets/9d8f1a9a-4485-4008-b7ba-8459c4473d6b" />

## Snapshot 1

<img width="1366" height="768" alt="image" src="https://github.com/user-attachments/assets/952b0d92-4fdf-4104-b477-d3d489995b62" />

## Snapshot 2

<img width="1366" height="768" alt="image" src="https://github.com/user-attachments/assets/7a5e46bd-9943-4629-ae68-2765918e9288" />

## Snapshot 3

<img width="1366" height="768" alt="image" src="https://github.com/user-attachments/assets/b2a595ad-9e7e-4034-9a12-aaf40fe32f13" />

## Snapshot 4

<img width="1366" height="768" alt="image" src="https://github.com/user-attachments/assets/02a80dd4-3312-46f8-886f-631b6939f0b6" />

## Data Snapshot 

<img width="1366" height="768" alt="image" src="https://github.com/user-attachments/assets/52c247c6-bbb0-44ee-8683-30d8128897e1" />

## Insights

A single interactive dashboard with four PivotCharts and four slicers was assembled in Microsoft Excel. The following inferences are based on the complete, unfiltered dataset.

### [1] Overall Production Performance

| Metric | Result |
|---|---:|
| Total production records | 120 |
| Total units produced | 34,727 |
| Total production cost | 3,371,078 |
| Average record-level cost per unit | 132.39 |
| Weighted cost per unit | 97.07 |

These are analytical summary figures, not separate cards in the existing dashboard.

### [2] Product Category Analysis

| Product | Production records | Units produced | Total cost |
|---|---:|---:|---:|
| Automobiles | 46 | 13,137 | 1,152,805 |
| Electronics | 25 | 6,907 | 604,575 |
| Furniture | 19 | 5,274 | 703,282 |
| Machinery | 30 | 9,409 | 910,416 |
| **Total** | **120** | **34,727** | **3,371,078** |

Automobiles contribute the highest production volume and highest total expenditure. Furniture has the lowest total production volume among categories but the highest average cost per unit.

Differences may reflect production complexity, material costs or production scale; the dataset does not establish the cause.

### [3] Regional Distribution

| Region | Production records |
|---|---:|
| West | 55 |
| North | 28 |
| East | 19 |
| South | 18 |

West contains 55 of the 120 production records (45.83%). These counts describe recorded production activities rather than regional demand or productivity.

### [4] Gender Distribution

| Gender | Production records |
|---|---:|
| Female | 56 |
| Male | 53 |
| Unknown | 11 |

Female and Male records have similar counts. Unknown is retained as a distinct category. These are record-level counts, not unique-person headcounts.

### [5] Age Group Distribution

| Age group | Records | Percentage |
|---|---:|---:|
| A1 (35 or below) | 53 | 44.17% |
| A2 (above 35 through 45) | 42 | 35.00% |
| A3 (above 45) | 25 | 20.83% |

The largest recorded age group is A1. These figures describe production records, not necessarily unique employees.

## How to Use the Dashboard

1. Download and open the workbook in Microsoft Excel Desktop.
2. Navigate to the Dashboard worksheet.
3. Select values from the slicers to filter the analysis.
4. Use slicer multi-selection to compare several categories.
5. Clear filters to restore the complete dataset.
6. Explore the individual chart worksheets to inspect the underlying PivotTables.
7. If adding rows, extend the fixed PivotTable source range or convert the source into a structured Excel Table and update the PivotTable source.
8. Refresh the PivotTables using **Data > Refresh All**.

The current fixed range ends at row 121. Refreshing alone may not include records added below that range. Alternative spreadsheet applications and browser previews may not fully support native slicers.

## Skills Demonstrated

- Excel data preparation and validation
- Calculated columns and arithmetic formulas
- Nested IF functions
- PivotTable SUM, COUNT and AVERAGE aggregations
- Date grouping and time-series analysis
- 3D PivotChart development
- Interactive slicers and report connections
- Production cost and workload analysis
- Dashboard design and data storytelling
- Reconciliation of source data and report metrics

## Future Enhancements

- Use a structured Excel Table as the PivotTable source to accommodate new production records.
- Add dedicated KPI cards for production volume, total cost and weighted unit cost.
- Compare weighted and simple average unit costs.
- Consider 2D visuals for more precise category comparisons.
- Add production targets, defect rates or labor-hour data when available.
- Add matching-period year-over-year comparisons and a year slicer.

## Repository Structure

~~~text
Production-Analysis-Dashboard/
├── README.md
├── Production Analysis Dashboard.xlsx
└── Screenshots/
    └── Production_Analysis_Dashboard.png 
~~~

The screenshot is a placeholder for an image to be uploaded separately.

## Conclusion

This project demonstrates how Excel can transform a structured production dataset into an interactive analytics dashboard.

By combining calculated columns, PivotTables, four chart types and synchronized slicers, the dashboard enables the analysis of production volumes, aggregate expenditure, task distribution and average unit costs across different operational dimensions.

---

**Author:** Preetham Chinthakindi

**Tools:** Microsoft Excel | Excel Formulas | PivotTables | PivotCharts | Slicers | Data Analysis
