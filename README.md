# Commercial Sales & Customer Insights Dashboard — End-to-End Excel Business Intelligence Architecture

> **Executive Summary:** A production-grade **Microsoft Excel Business Intelligence (BI)** solution engineered to transform fragmented, raw transactional order files and master lookup tables into a governed **Star Schema Data Model**, multi-dimensional **Pivot Table** analytical views, and an **Interactive Commercial Sales & Customer Insights Dashboard**. Across **19,594 orders** and **300 customers**, the model consolidates **$101,146,137** in total sales revenue and **108,120 units** sold across five regional markets and five product categories.

---

## Table of Contents

1. [Business Context & Analytical Objectives](#1-business-context--analytical-objectives)
2. [End-to-End BI Architecture & Data Pipeline](#2-end-to-end-bi-architecture--data-pipeline)
3. [Stage 1: Data Engineering, Cleansing & Transformation (Power Query / M)](#3-stage-1-data-engineering-cleansing--transformation-power-query--m)
   - [3.1 Customers Dimension Cleansing (`Customers.csv`)](#31-customers-dimension-cleansing-customerscsv)
   - [3.2 Products Dimension Cleansing (`Products.csv`)](#32-products-dimension-cleansing-productscsv)
   - [3.3 Orders Fact Consolidation & Defensive Date Parsing (`Orders/*.csv`)](#33-orders-fact-consolidation--defensive-date-parsing-orderscsv)
4. [Stage 2: Semantic Modeling & Star Schema Design (Power Pivot)](#4-stage-2-semantic-modeling--star-schema-design-power-pivot)
5. [Stage 3: Multi-Dimensional Analytical Layer (Pivot Tables)](#5-stage-3-multi-dimensional-analytical-layer-pivot-tables)
6. [Stage 4: Executive Dashboard Design & Interactive Controls](#6-stage-4-executive-dashboard-design--interactive-controls)
7. [Key Commercial Findings & Strategic Insights](#7-key-commercial-findings--strategic-insights)
8. [Data Quality Governance, Edge Cases & Limitations](#8-data-quality-governance-edge-cases--limitations)
9. [Repository Structure & Reproducibility Guide](#9-repository-structure--reproducibility-guide)

---

## 1. Business Context & Analytical Objectives

Commercial and retail leadership frequently face a classic analytical bottleneck: transactional sales data arrives in separate periodic extracts with inconsistent formatting, embedded string anomalies, and ambiguous date representations, while customer and product master attributes live in separate files. Without a unified semantic layer, reporting becomes slow, error-prone, and disconnected from operational reality.

This project was designed and built to establish a **single source of truth** in Excel capable of answering core commercial questions rapidly and reliably:

* **Revenue & Volume Scale:** What are the exact enterprise totals for sales revenue, unit volume, active customer count, and order volume once dirty records and anomalies are handled?
* **Geographic Performance:** Which regions drive unit volume versus monetary revenue, and where do regional gaps exist?
* **Seasonality & Cadence:** How does revenue trend across the calendar year and quarters, and which months represent peak commercial demand?
* **Product Portfolio Dynamics:** Which products act as primary revenue engines versus high-volume/low-ticket or lower-revenue contributors across categories?
* **Customer Value Concentration:** Who are the highest-contributing customers by both revenue and quantity, and how do individual order quantities compare against total spend?

---

## 2. End-to-End BI Architecture & Data Pipeline

Rather than applying ad-hoc manual formulas directly onto raw spreadsheets—a practice that breaks easily upon refresh and obscures auditability—the solution separates **Ingestion & Cleansing**, **Semantic Modeling**, **Aggregation**, and **Presentation**:

```text
+-----------------------------------------------------------------------------------+
|                        RAW SOURCE DATA LAYER (CSV / FOLDER)                       |
|  * Orders Folder (Orders/*.csv)   * Customers.csv          * Products.csv         |
+-----------------------------------------+-----------------------------------------+
                                          |
                                          v
+-----------------------------------------------------------------------------------+
|                  STAGE 1: POWER QUERY (M) ETL & DATA HYGIENE                      |
|  * Automated folder ingestion & custom file transformation                        |
|  * Error row removal, null/blank filtering & surrogate key generation (orderID)   |
|  * Text trimming, proper casing, whitespace stripping & name splitting (名字/姓名) |
|  * Text-to-numeric price remediation ("Two Hundred" -> 200 -> Currency)           |
|  * Multi-delimiter date parsing, filename month extraction & en-GB date casting   |
+-----------------------------------------+-----------------------------------------+
                                          |
                                          v
+-----------------------------------------------------------------------------------+
|                STAGE 2: POWER PIVOT SEMANTIC LAYER (STAR SCHEMA)                  |
|  * Fact Table: Orders (orderID, CustomerID, ProductID, Quantity, 新的日期)         |
|  * Dimension Tables: Products, Customers, Calendar (with Date Hierarchy)          |
|  * Explicit DAX Measures: [Total Sales], [Total Quantity],                        |
|    [Total Customers], [Total Orders]                                              |
+-----------------------------------------+-----------------------------------------+
                                          |
                                          v
+-----------------------------------------------------------------------------------+
|               STAGE 3: PIVOT TABLE AGGREGATION & CROSS-TABULATION                 |
|  * Regional Volume & Revenue matrices    * Monthly & Calendar hierarchy rollups   |
|  * Top 5 & Lowest 5 Product rankings     * Customer-level Quantity & Sales tables |
+-----------------------------------------+-----------------------------------------+
                                          |
                                          v
+-----------------------------------------------------------------------------------+
|             STAGE 4: EXECUTIVE DASHBOARD & INTERACTIVE EXPERIENCE                 |
|  * KPI Summary Banner ($101,146,137 | 108,120 Units | 300 Customers | 19,594)     |
|  * Regional Pie & Donut visuals | Customer Combo Chart | Monthly Trend Line       |
|  * Top 5 & Lowest 5 Overlapping Bar Charts | Month, Category, Region & Timeline   |
+-----------------------------------------------------------------------------------+
```

---

## 3. Stage 1: Data Engineering, Cleansing & Transformation (Power Query / M)

A hallmark of senior-level analytics is **defensive data engineering**: assuming raw exports contain structural noise, inconsistent casing, mixed delimiters, corrupted types, and missing values, and encoding every fix as a repeatable, auditable Power Query step.

### 3.1 Customers Dimension Cleansing (`Customers.csv`)
Raw customer records were loaded from `C:\Data AN. SIS\Customers.csv` (`Delimiter=","`, `Columns=3`, `Encoding=1252`) and passed through a deterministic cleansing pipeline:

1. **Header Promotion & Base Typing:** Promoted the first row to column headers and typed `CustomerID` as `Int64.Type` and `CustomerName` / `Region` as `type text`.
2. **String Normalization on Names:** Applied `Text.Proper` followed by `Text.Trim` to `CustomerName` to standardize capitalization and strip leading or trailing spaces.
3. **Name Component Splitting:** Split `CustomerName` on the space delimiter (`Splitter.SplitTextByEachDelimiter({" "}, QuoteStyle.Csv, false)`) into `CustomerName.1` and `CustomerName.2`, then renamed them to `名字` (First Name) and `姓名` (Last Name) to support granular customer identification.
4. **Region Standardization:** Removed embedded spaces in `Region` using `Replacer.ReplaceText`, applied `Text.Proper` for consistent casing, and executed `Text.Trim` so regional labels join cleanly without duplicate category keys caused by hidden spaces.

### 3.2 Products Dimension Cleansing (`Products.csv`)
Raw product catalog data was ingested from `C:\Data AN. SIS\Products.csv` (`Columns=4`, `Encoding=1252`) and hardened for financial calculations:

1. **Header & Schema Enforcement:** Promoted headers and set `ProductID` to `Int64.Type`, `ProductName` and `Category` to `type text`, and initially read `Price` as `type text` to prevent premature conversion errors before text remediation.
2. **Attribute Standardization:** Applied `Text.Trim` and `Text.Proper` to both `ProductName` and `Category` so product titles and category labels (*Books, Clothing, Electronics, Furniture, Toys*) remain uniform across filters and charts.
3. **Price Anomaly Remediation & Currency Casting:** Replaced the spelled-out price string `"Two Hundred"` with `"200"` in the `Price` column (`Replacer.ReplaceText`), then converted `Price` to `Currency.Type` so monetary calculations execute accurately with currency precision.

### 3.3 Orders Fact Consolidation & Defensive Date Parsing (`Orders/*.csv`)
Transactional order files residing in `C:\Data AN. SIS\Orders-20261114T113209Z-1-001\Orders` presented multi-file and multi-format date challenges that required multi-step M logic:

1. **Automated Multi-File Append:** Used `Folder.Files` to read all files in the target directory, filtered out hidden system files (`[Attributes]?[Hidden]? <> true`), invoked the custom `Transform File` function on file `[Content]`, retained `Source.Name` and expanded the tabular contents across columns (`Column1`–`Column5`).
2. **Header Promotion & Error/Null Filtering:** Promoted headers, typed key numeric columns (`OrderID`, `CustomerID`, `ProductID`, `Quantity` as `Int64.Type` and the first/filename column as `type text`), removed rows with errors on `OrderID` (`Table.RemoveRowsWithErrors`), and filtered out null or empty strings in `ProductID` and `Quantity`.
3. **Surrogate Key Creation:** Removed the legacy `OrderID` column and added a sequential 1-based index column (`Table.AddIndexColumn(..., "Index", 1, 1, Int64.Type)`), renaming it to `orderID` to guarantee a clean, unambiguous row identifier in the fact table.
4. **Multi-Rule Date Reconstruction (`新的日期`):**
   * Replaced `/` separators with `-` in `OrderDate` and split the string into three parts (`OrderDate.1`, `OrderDate.2`, `OrderDate.3`), casting them to `Int64.Type`.
   * **Year Extraction (`Year`):** Added a conditional column evaluating `if [OrderDate.1] > 31 then [OrderDate.1] else if [OrderDate.3] > 31 then [OrderDate.3] else "没有"` to identify the 4-digit year regardless of position.
   * **Month Extraction (`Month`):** Extracted the month token from the source file naming convention (e.g., `Orders_01.csv`) via `Text.BetweenDelimiters([Orders_01.csv], "_", ".")` and cast it to `Int64.Type`.
   * **Day Resolution (`Day`):** Added custom logic testing candidate components `< 31` that do not match the extracted `Month` value (`[OrderDate.1]`, `[OrderDate.2]`, `[OrderDate.3]`), falling back to `[Month]` only when no distinct day candidate is present.
   * **Date Assembly & Locale Enforcement:** Combined `Year`, `Month`, and `Day` with `/` separators into `新的日期`, cast it to `type date`, removed intermediate helper columns (`Year`, `Month`, `Day`), and applied explicit `en-GB` locale conversion (`Table.TransformColumnTypes(..., {{"新的日期", type date}}, "en-GB")`).

---

## 4. Stage 2: Semantic Modeling & Star Schema Design (Power Pivot)

In the **Power Pivot** model, data is organized into a clean **Star Schema** centered on the `Orders` fact table surrounded by descriptive dimension tables:
<img width="1524" height="1252" alt="image" src="https://github.com/user-attachments/assets/2f3285e1-ae23-45e9-a87a-dea2be1ec206" />
 
| Table Name | Role in Model | Key Columns & Attributes | Measures / Hierarchies | Relationship to Fact (`Orders`) |
| :--- | :--- | :--- | :--- | :--- |
| **`Orders`** | Fact Table | `orderID`, `CustomerID`, `ProductID`, `Quantity`, `新的日期`, `新的日期 (Month Index)`, `新的日期 (Month)` | `[Total Quantity]`, `[Total Sales]`, `[Total Customers]`, `[Total Orders]` | Central fact table receiving filter context |
| **`Products`** | Dimension Table | `ProductID` (Key), `ProductName`, `Category`, `Price` | — | One-to-Many (`1 : *`) on `ProductID` |
| **`Customers`** | Dimension Table | `CustomerID` (Key), `名字`, `姓名`, `Region` | — | One-to-Many (`1 : *`) on `CustomerID` |
| **`Calendar`** | Dimension Table | `Date` (Key), `Year`, `Month Number`, `Month`, `MMM-YYYY`, `Day Of Week Number`, `Day Of Week` | `Date Hierarchy` (*Year* $\rightarrow$ *Month* $\rightarrow$ *DateColumn*) | One-to-Many (`1 : *`) on `Calendar[Date]` $\leftrightarrow$ `Orders[新的日期]` |

### Why This Schema Matters Analytically
* **Separation of Facts and Dimensions:** Isolating `Quantity` and transactional foreign keys in `Orders` while keeping descriptive attributes in `Products`, `Customers`, and `Calendar` prevents redundant string storage and ensures clean filter propagation.
* **Dedicated Calendar Dimension & Hierarchy:** A structured `Calendar` table with explicit month ordering (`Month Number` / `Month Index`), `MMM-YYYY` labels, weekday attributes, and a *Year > Month > Date* hierarchy enables consistent time intelligence and chronological sorting rather than alphabetical month sorting (`Apr`, `Aug`, `Dec`...).
* **Measure-Driven Reporting:** Centralizing core KPIs as explicit DAX measures (`[Total Sales]`, `[Total Quantity]`, `[Total Customers]`, `[Total Orders]`) ensures every Pivot Table and chart evaluates identical business logic under slicer and timeline filters.

---

## 5. Stage 3: Multi-Dimensional Analytical Layer (Pivot Tables)

Six dedicated Pivot Tables were constructed on top of the Power Pivot model to validate numbers, inspect granular rankings, and feed the visual layer:
<img width="1000" height="982" alt="image" src="https://github.com/user-attachments/assets/d47c1a65-4f48-460f-aad5-8e3a6bba2dea" />

### 5.1 Regional Quantity Sold (`Total Quantity` by `Region`)
* **Mansoura:** `22,439` units
* **Aswan:** `22,022` units
* **Giza:** `21,893` units
* **Cairo:** `21,778` units
* **Alexandria:** `19,988` units
* **Grand Total:** **`108,120` units**

### 5.2 Regional Sales Revenue (`Total Sales` by `Region`)
* **Mansoura:** `$21,037,095`
* **Aswan:** `$20,575,149`
* **Cairo:** `$20,452,389`
* **Giza:** `$20,412,093`
* **Alexandria:** `$18,669,412`
* **Grand Total:** **`$101,146,137.40`** (displayed as **`$101,146,137`** on the executive KPI card)

### 5.3 Monthly Sales Revenue Trajectory (`Jan` – `Dec`)
Monthly revenue across the twelve-month cycle demonstrates consistent high-volume performance across every month, peaking in spring/late-spring:

| Month | Monthly Sales | Month | Monthly Sales |
| :--- | :--- | :--- | :--- |
| **Jan** | `$8,439,874` | **Jul** | `$8,476,095` |
| **Feb** | `$8,309,926` | **Aug** | `$8,449,705` |
| **Mar** | `$8,377,834` | **Sep** | `$8,374,160` |
| **Apr** | `$8,625,377` | **Oct** | `$8,389,598` |
| **May** | `$8,659,916` | **Nov** | `$8,324,892` |
| **Jun** | `$8,397,646` | **Dec** | `$8,321,113` |

### 5.4 Top 5 Products by Sales Revenue
| Rank | Product | Total Sales | Total Quantity |
| :---: | :--- | ---: | ---: |
| **1** | **Doll** | `$8,153,849` | `4,119` |
| **2** | **Shirt** | `$7,208,851` | `4,234` |
| **3** | **Pants** | `$6,569,491` | `4,460` |
| **4** | **Tablet** | `$6,350,650` | `4,637` |
| **5** | **Shoes** | `$6,329,504` | `4,448` |

### 5.5 Lowest 5 Products by Sales Revenue
| Rank (Lowest) | Product | Total Sales | Total Quantity |
| :---: | :--- | ---: | ---: |
| **1 (Lowest)** | **Sofa** | `$263,715` | `4,208` |
| **2** | **Headphones** | `$888,800` | `4,444` |
| **3** | **Chair** | `$1,926,887` | `4,402` |
| **4** | **Notebook** | `$1,975,390` | `4,308` |
| **5** | **Lego** | `$2,064,848` | `4,163` |

### 5.6 Customer-Level Performance Breakdown (`CustomerID` & `名字`)
A granular customer Pivot Table tracks individual customer performance across `CustomerID`, `名字`, `Total Quantity`, and `Total Sales`, surfacing top contributors such as:
* **Ahmed (`171`):** `$520,408` (`493` units)
* **Hussein (`111`):** `$493,480` (`489` units)
* **Mohamed (`275`):** `$488,826` (`435` units)
* **Mona (`207`):** `$476,985` (`518` units)
* **Yassin (`118`):** `$474,575` (`467` units)
* **Omar (`113`):** `$472,264` (`512` units)

---

## 6. Stage 4: Executive Dashboard Design & Interactive Controls

The **Commercial Sales & Customer Insights Dashboard** brings all layers together into a single executive canvas designed for rapid visual scanning and dynamic slicing:
<img width="1024" height="453" alt="image" src="https://github.com/user-attachments/assets/77e4488a-46c2-4b52-80d0-13358681167c" />

* **Top KPI Banner:** Highlights **Total Sales: `$101,146,137`**, **Total Quantity: `108,120`**, **Total Customers: `300`**, and **Total Orders: `19,594`** alongside visual icons for quick executive takeaway.
* **Regional Distribution Visuals:**
  * **Total Quantity Sold by Region (3D Pie Chart):** Shows balanced volume distribution across regions (~19%–21% share each, led by *Mansoura* at 21% / `22,439` units and *Alexandria* at 19% / `19,988` units).
  * **Sales Revenue by Region (Donut Chart):** Displays revenue share and dollar magnitudes across cities (*Mansoura* `$21.0M`, *Aswan* `$20.6M`, *Cairo* `$20.5M`, *Giza* `$20.4M`, *Alexandria* `$18.7M`).
* **Total Sales and Quantity by Customer (Combo Chart):** Pairs vertical bar series (`Total Sales`) with a line overlay (`Total Quantity`) so stakeholders can compare high-spend customers against order volume simultaneously.
* **Monthly Sales Trend (Line Chart):** Tracks monthly revenue from `Jan` to `Dec`, clearly illustrating the climb into **May (`$8,660K`)** and subsequent seasonal moderation through the second half of the year.
* **Top 5 & Lowest 5 Products by Sales Revenue (Overlapping Horizontal Bar Charts):** Contrasts revenue performance against unit quantity side by side for both top-earning products (led by *Doll* at `$8.15M`) and lower-revenue products (led at the bottom by *Sofa* at `$263.7K`).
* **Interactive Slicers & Timeline Panel:** Equipped with slicers for **Month** (`Jan`–`Dec`), **Category** (*Books, Clothing, Electronics, Furniture, Toys*), and **Region** (*Alexandria, Aswan, Cairo, Giza, Mansoura*), plus a **Timeline** control supporting `Quarters` (`Q1`–`Q4`) and `Periods` filtering.

---

## 7. Key Commercial Findings & Strategic Insights

1. **Broad Geographic Parity with Mansoura Leading Both Volume & Revenue:** Regional revenue ranges tightly between `$18.67M` (*Alexandria*) and `$21.04M` (*Mansoura*), a spread of roughly `11.3%` from lowest to highest. *Mansoura* ranks #1 in both unit volume (`22,439`) and revenue (`$21.04M`), while *Alexandria* trails slightly in both metrics (`19,988` units; `$18.67M`), signaling an opportunity for targeted promotional push in Alexandria.
2. **Spring Peak in Monthly Revenue:** Revenue climbs from `$8.44M` in January to a peak of `$8.66M` in **May** (`+2.6%` vs. January and `+4.1%` above the December trough of `$8.32M`). Inventory planning and campaign budgets can be front-loaded ahead of Q2 peak demand.
3. **Unit Price & Margin Divergence Between Top and Bottom Revenue Items:** Unit volumes across the featured top and bottom products sit in a relatively narrow band (~`4,119` to `4,637` units), yet revenue spans from `$8.15M` (*Doll*) down to `$263.7K` (*Sofa*). This highlights how unit price structure—rather than raw unit count alone—drives top-line revenue ranking.
4. **High-Volume vs. High-Revenue Customer Nuances:** Comparing `Total Sales` and `Total Quantity` across customers shows that the highest unit count in the top customer view is not always the highest dollar total (for example, *Mona (`207`)* posts `518` units at `$476,985`, whereas *Ahmed (`171`)* generates `$520,408` across `493` units), supporting tailored retention and basket-building strategies.

---

## 8. Data Quality Governance, Edge Cases & Limitations

* **Non-Standard Price Strings:** Encountered text-formatted pricing (`"Two Hundred"`) inside `Products.csv`; remediated in Power Query prior to `Currency.Type` conversion so numeric aggregation never fails.
* **Heterogeneous Date Formats & Missing/Ambiguous Day Values:** Handled mixed `/` and `-` delimiters and varying component ordering by combining positional year detection (`> 31`), filename-derived month extraction, and conditional day resolution (`< 31`). Note that in the fallback branch of the day expression, if no distinct day component `< 31` differs from `[Month]`, the formula falls back to `[Month]`—an intentional safeguard worth auditing if new source files introduce unusual date strings.
* **Duplicate First Names (`名字`) Across Customers:** Because multiple customers share common first names (such as multiple customers named *Mona* or *Omar* across different `CustomerID` keys), analysis should always anchor on `CustomerID` (and include `姓名` / full customer context) rather than relying on first name alone.
* **Hardcoded Local File Paths:** Power Query queries currently reference local paths under `C:\Data AN. SIS\...`; users running the workbook on another machine should update the source path in **Data > Queries & Connections** before refreshing.

---

## 9. Repository Structure & Reproducibility Guide

```text
commercial-sales-customer-insights-excel-bi/
├── README.md                 # Comprehensive project documentation & BI architecture guide
├── DashBoard.txt             # Complete Power Query (M) applied steps for Customers, Products & Orders
├── DashBoard.png             # Full view of the Commercial Sales & Customer Insights Dashboard
├── Star.s.png                # Power Pivot Star Schema & DAX measures relationship diagram
└── <Workbook_Name>.xlsx      # Excel workbook containing Power Query, Power Pivot model, Pivot Tables & Dashboard
```

### How to Reproduce & Refresh
1. **Download / Clone:** Clone the repository or download the project files to your local machine.
2. **Prepare Source Data:** Ensure `Customers.csv`, `Products.csv`, and the `Orders` folder are accessible locally, and update the source paths in **Power Query (`Data > Queries & Connections`)** if your directory path differs from `C:\Data AN. SIS\...`.
3. **Refresh Data & Model:** Open the Excel workbook and select **Data > Refresh All** to re-execute Power Query transformations, rebuild the Power Pivot Star Schema relationships and DAX measures, and update all Pivot Tables and dashboard visuals.
