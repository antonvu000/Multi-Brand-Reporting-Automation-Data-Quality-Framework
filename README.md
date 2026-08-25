# Multi-Brand Reporting Automation & Data Quality Framework

---

## 📂 Portfolio Demonstration

This repository documents a sanitized reconstruction of a production reporting automation framework designed for multi-brand digital marketing reporting.

The original solution processed large volumes of attribution, revenue, retention, and media performance data through a combination of:

- Power Query
- Excel
- Pivot Tables
- VBA
- Master Data
- Validation Controls
- Historical Data Preservation
- Internal Python Reporting Automation

### Notes

To protect client and company confidentiality:

- Client names, campaign names, internal identifiers, and business data have been anonymized or replaced with dummy examples.
- Screenshots and sample structures are provided only to demonstrate the reporting architecture and technical approach.
- The original production data and internal Python reporting macro are not included.
- Internal company systems and proprietary data sources have been generalized where appropriate.
- Business impact and workflow design described in this repository are based on the original production implementation.

---

# Business Context

The reporting operation supported digital marketing campaigns across multiple brands and media platforms.

The workflow used two separate business data sources with different roles.

**Adjust** was the attribution source used for detailed post-install reporting at the following grain:

```text
Install Date
× Media / Network
× Campaign
× Ad Group
× Operating System
× Days after Install
```

The four core measures taken from Adjust were:

```text
Retained Users
Revenue
Revenue Total
Cohort Size
```

These measures were used for revenue, cohort, retention, and historical-data checks across different `Days after Install` periods.

A separate internal company dashboard, referred to here as **CAD**, supplied two conversion measures:

```text
Evaluated Conversions
SDK Conversions (SDK CV)
```

The source ownership is therefore:

```text
Adjust
├── Retained Users
├── Revenue
├── Revenue Total
└── Cohort Size

CAD
├── Evaluated Conversions
└── SDK Conversions (SDK CV)
```

For Meta, X, and UAC, historical Campaign or Ad Group information in **Adjust** could become unavailable or be replaced with values such as **Unknown** after approximately 90 days.

This created an important data-quality problem:

```text
Historical Adjust Data
Campaign / Ad Group detail available
              │
              ▼
      Source retention window
              │
              ▼
Historical Ad Group values become Unknown
              │
              ▼
Latest extraction loses previously valid detail
              │
              ▼
Historical reporting becomes incomplete
```

Simply refreshing the latest Adjust data could therefore overwrite previously valid historical information.

At the same time, the workflow had to process large monthly datasets covering multiple months and, for some brands, several years of campaign history.

A single reporting cycle could involve millions of rows across monthly historical datasets, together with complex Power Query transformations, extensive Excel formulas, Pivot Tables, master-data mappings, and validation logic. Some individual raw source files were already hundreds of megabytes in size, making it impractical to load and process the full reporting history in a single Excel workbook.

Processing the entire reporting history in one workbook was not operationally feasible due to Excel row limits, workbook size, refresh performance, and the complexity of the transformation and validation logic.

---

# Overview

The reporting workflow was redesigned as a **multi-stage reporting data pipeline** using Power Query, Excel, Pivot Tables, VBA, master data, validation controls, historical-data preservation logic, and Python-based report generation.

Instead of treating all metrics as if they came from one source, the workflow separates:

- Previous validated Adjust data
- Current Adjust data
- Missing-data detection for Meta / X / UAC
- Historical fallback logic
- Campaign / Ad Group / Media master data
- Monthly processed Adjust data
- Revenue processing
- Retention / cohort processing
- CAD conversion data
- CAD-based reconciliation
- Operational QA
- Final data consolidation

The final validated dataset is then passed into an internal Python reporting macro that generates standardized reports.

Most recurring data preparation and QA work intentionally remained visible inside Excel and Power Query so reporting specialists could:

- Inspect intermediate datasets
- Understand transformation logic
- Refresh queries independently
- Review Pivot Tables
- Identify missing historical Adjust data
- Compare output against CAD dashboard values
- Troubleshoot reporting issues
- Maintain the workflow without advanced programming knowledge

Python remained responsible for final standardized report generation, while Power Query, Excel, Pivot Tables, and VBA handled the maintainable processing and quality-control layers.

---

# Design Principles

The framework was designed around six principles:

- Preserve previously validated historical data when newer source data loses required detail.
- Use the latest available source whenever the latest data remains valid.
- Separate transformation, master data, validation, and report generation.
- Partition large historical datasets into manageable monthly processing units.
- Keep operational logic transparent and maintainable for reporting specialists.
- Detect data-quality problems before running the final reporting automation.

---

# Why This Approach

Technically, much of the transformation logic could have been implemented entirely in Python.

However, the reporting workflow was operated by specialists whose primary expertise was reporting rather than software development.

Moving the entire workflow into Python would have introduced a different operational problem:

```text
Complex Python Pipeline
        ↓
Few operators understand the logic
        ↓
Higher dependency on developers
        ↓
Harder troubleshooting
        ↓
Higher long-term maintenance risk
```

Instead, the solution used:

```text
Power Query
+
Excel
+
Pivot Tables
+
VBA
+
Master Data
+
Validation Sheets
```

This allowed reporting specialists to inspect input and output data directly, understand how metrics were processed, and identify problems before generating the final reports.

Python was retained where it provided the most value: standardized report generation.

The objective was therefore not to maximize technical complexity.

The objective was to build a reporting system that was:

- Reliable
- Transparent
- Maintainable
- Scalable
- Auditable
- Operable by the reporting team

---

# Overall Architecture

```text
                       Adjust Attribution Source
                                │
                                ▼
                     Internal Python Extract
                                │
                                ▼
                      ② Current Adjust Data
                                │
                    ┌───────────┴───────────┐
                    │                       │
                    ▼                       ▼
         ① Previous Adjust Data      _Missing Data Check
          Validated history          Meta / X / UAC only
                    │                       │
                    └───────────┬───────────┘
                                ▼
                     Latest-Valid-Data Logic
                                │
                   ┌────────────┴────────────┐
                   │                         │
             Current data valid        Historical data missing
                   │                         │
                   ▼                         ▼
            Use current value        Use previous valid value
                   │                         │
                   └────────────┬────────────┘
                                ▼
                     ④ Processed Adjust Data
                                │
                     ┌──────────┴──────────┐
                     │                     │
                     ▼                     ▼
              ⑤ Revenue Data       ⑥ Retention Data
                                           ▲
                                           │
                                  ③ CAD_Raw_Data
                                Evaluated CV / SDK CV
                                           │
                                           ▼
                                    Validation / QA
                                           │
                                           ▼
                         Final Consolidated Workbook.xlsx
                                           │
                                           ▼
                              Internal Python Macro
                                           │
                                           ▼
                              Standardized Client Report
```

![Overall_Architecture](screenshots/01_Overall_Architecture.png)

`_Master Data` supplies centralized Media / Campaign / Ad Group mapping and standardization across the processing layers.

The historical fallback logic uses **only** `① Previous Adjust Data` and `② Current Adjust Data`. `③ CAD_Raw_Data` is not part of the historical missing-data comparison.

---

# Data Lifecycle

One of the key design features is that the reporting process is **cyclical rather than one-time**.

At the end of every reporting cycle, the validated monthly datasets produced in:

```text
④ Processed Adjust Data
```

become the historical reference datasets in:

```text
① Previous Adjust Data
```

for the next reporting cycle.

![Data_Lifecycle](screenshots/02_Data_Lifecycle.png)

Therefore:

```text
Reporting Cycle N

② Current Adjust Data
        +
① Previous Adjust Data
        ↓
Missing Data Detection
        ↓
Latest-Valid-Data Logic
        ↓
④ Processed Adjust Data
        │
        │
        ▼
Validated Monthly History
        │
        │
        ▼

Reporting Cycle N+1

① Previous Adjust Data
```

Or more simply:

```text
Cycle N
④ Processed Adjust Data
        │
        ▼
Cycle N+1
① Previous Adjust Data
```

This creates a **rolling validated historical dataset**.

Each new reporting cycle therefore compares the latest extraction against the most recently validated historical version instead of blindly trusting the newest upstream data.

---

# Reporting Layers

## Layer 1 — Previous Validated Historical Data

```text
Previous Reporting Cycle

↓

④ Processed Adjust Data

↓

Next Reporting Cycle

↓

① Previous Adjust Data
```

![Layer_1](screenshots/03_Layer_1.png)

The Previous Adjust Data folder contains the validated monthly datasets generated during the preceding reporting cycle.

These files serve as the historical reference for the next refresh.

Their primary purposes are:

- Preserve previously valid historical attribution dimensions
- Provide fallback values when newer Adjust data becomes incomplete, such as when historical Ad Group values are replaced with **"Unknown"**
- Enable current-versus-previous comparison
- Maintain reporting continuity across refresh cycles

Rather than retaining every historical extraction indefinitely inside one workbook, the workflow carries forward the latest validated version of each monthly dataset.

---

## Layer 2 — Current Attribution Data

```text
Adjust

↓

Internal Python Extraction

↓

② Current Adjust Data
```

Reporting specialists run an internal Python process that retrieves the latest Adjust data.

The resulting output is stored in the `② Current Adjust Data` folder.

![Layer_2](screenshots/03_Layer_2.png)

The data contains dimensions such as:

- Install Date
- Media / Network
- Campaign
- Ad Group
- Operating System
- Days after Install

and four core Adjust measures:

```text
Retained Users
Revenue
Revenue Total
Cohort Size
```

`Evaluated Conversions` and `SDK Conversions (SDK CV)` do **not** come from this Adjust dataset in this workflow; they come from `③ CAD_Raw_Data`.

The latest Adjust extraction represents the newest available source state.

However, newer does not automatically mean more complete.

For Meta, X, and UAC, the latest data must first pass historical-data validation before it replaces previously validated records.

---

# Layer 3 — Missing Data Detection

![Layer_3](screenshots/04_Layer_3_missingcheck.png)

Certain historical Adjust records for Meta, X, and UAC can lose Campaign / Ad Group detail after the source retention window.

The historical check therefore applies specifically to:

```text
Meta
X
UAC
```

For example:

```text
Previously Valid Adjust Data

Media       Campaign       Ad Group
Meta        Campaign_A     ADG_01
X           Campaign_B     ADG_02
UAC         Campaign_C     UAC_V1
```

may later become:

```text
Latest Adjust Data

Media       Campaign       Ad Group
Meta        Campaign_A     Unknown
X           Campaign_B     Unknown
UAC         Campaign_C     Unknown
```

The `_Missing Data Check` layer compares `① Previous Adjust Data` with `② Current Adjust Data`.

The check uses the four Adjust measures:

```text
Retained Users
Revenue
Revenue Total
Cohort Size
```

Conceptually:

```text
① Previous Adjust Data
          │
          ├──────────────┐
          │              │
          ▼              ▼
Historical Reference   ② Current Adjust Data
          │              │
          └──────┬───────┘
                 ▼
             Compare
                 │
                 ▼
      Meta / X / UAC Missing Check
                 │
                 ▼
            Missing Flag
```

![Layer_3_missing_flag](screenshots/04_Layer_3_missing_flag.png)

If the latest Adjust history becomes incomplete, the workflow preserves the previous valid record instead of overwriting it.

`③ CAD_Raw_Data` is not used in this historical missing-data comparison.

---

# Historical Data Preservation Logic

The core business rule follows a **latest-valid-data** principle.

```text
Is the latest record still valid?
               │
        ┌──────┴──────┐
        │             │
       YES            NO
        │             │
        ▼             ▼
Use Current Data   Missing Data
                      │
                      ▼
             Use Previous Valid Data
```

The rule can be summarized as:

> Use the latest available data when it remains valid. If the latest source loses required historical detail, retain the previously validated data.

Conceptually:

```text
Latest Valid Data Wins
          ↓
Unless the latest source loses required detail
          ↓
Then retain the previous validated record
```

This prevents historical reports from degrading simply because upstream attribution dimensions change over time.

---

## Why Historical Preservation Matters

Without this control, newer Adjust extracts could replace previously valid Campaign / Ad Group detail with `Unknown`. The framework instead retains the latest valid historical record, keeping downstream reporting stable.

---

# Layer 4 — Campaign / Ad Group / Media Master Data

The reporting framework includes a centralized master workbook for campaign and media standardization.

```text
Campaign
    +
Ad Group
    +
Media
    ↓
Master Data
    ↓
Standardized Reporting Dimensions
```

![Layer_4](screenshots/05_Layer_4.png)

![Layer_4_master_table](screenshots/05_Layer_4_master_table.png)

The master controls:

- Media names
- Campaign names
- Ad Group names
- Reporting categories
- Media standardization
- Campaign classification
- Platform-specific mappings

For example, several campaign or Ad Group variations may belong to the same broader reporting category:

```text
Raw Values

UAC_V1
UAC_V2
UAC_V3

↓

Master Mapping

↓

Standardized Media / Campaign Category
```

These variations may represent different campaign configurations or testing structures while still belonging to the same standardized reporting category.

Centralizing these mappings prevents classification logic from being repeatedly embedded across multiple workbooks.

---

# Layer 5 — Processed Adjust Data

The processing layer combines:

```text
① Previous Adjust Data
        +
② Current Adjust Data
        +
Missing Data Flags
        ↓
④ Processed Adjust Data
```

![Layer_4](screenshots/06_Layer_5.png)

![Processed_Adjust_Data_1](screenshots/06_Layer_5_Processed_Adjust_Data_1.png)

![Processed_Adjust_Data_2](screenshots/06_Layer_5_Processed_Adjust_Data_2.png)

Media are separated based on whether they are affected by the historical-data issue.

```text
Media Classification
        │
        ├─────────────────┐
        │                 │
        ▼                 ▼
Meta / X / UAC       Other Media
        │                 │
        ▼                 ▼
Missing Check       Current Data
        │
   ┌────┴────┐
   │         │
Valid     Missing
   │         │
   ▼         ▼
Current   Previous
Data      Valid Data
   │         │
   └────┬────┘
        ▼
Processed Monthly Dataset
```

Because historical attribution data can become very large, this processing is separated into monthly workbooks.

Each month can therefore be refreshed, validated, and troubleshooted independently.

---

# Layer 6 — Revenue Processing

The `⑤ Revenue Data` layer uses `④ Processed Adjust Data` to prepare revenue-related post-install reporting.

```text
④ Processed Adjust Data

↓

⑤ Revenue Data
```

The Revenue layer is driven by Adjust-based measures, especially:

```text
Revenue
Revenue Total
```

together with dimensions such as:

```text
Install Date
Media / Network
Campaign
Ad Group
Operating System
Days after Install
```

This allows downstream reports to analyze revenue across different post-install periods.

```text
Install Cohort
      │
      ├── Day 1 Revenue
      ├── Day 7 Revenue
      ├── Day 14 Revenue
      ├── Day 28 Revenue
      └── Later Revenue
```

![Revenue_Processing](screenshots/07_Layer_6_Revenue_Processing.png)

Each monthly Revenue workbook is designed as both a **processing layer and an operational control layer**.

It contains:

- Power Query transformations
- Processed Adjust data
- Master-data mappings
- Dynamic array formulas
- Pivot Tables
- Master-data gap detection
- Duplicate checks
- CAD reconciliation
- Validation formulas
- Conditional formatting
- VBA-based refresh controls
- Operational check sheets

---

## Master Data Gap Detection

The workbook automatically checks whether newly appearing Campaign or Ad Group values from the source data are missing from `_Master Data/MASTER_Table.xlsx`.

```text
Current Source Data
        │
        ▼
Campaign / Ad Group Values
        │
        │ Compare
        ▼
MASTER_Table.xlsx
        │
   ┌────┴────┐
   │         │
Found      Missing
   │         │
   ▼         ▼
  OK      Display Missing Values
             │
             ▼
      Specialist Copy / Paste
             │
             ▼
       Update Master Data
```

![Master_Data_Gap_Detection](screenshots/07_Layer_6_Master_Data_Gap_Detection.png)

Instead of requiring specialists to manually inspect the source data repeatedly, the workbook surfaces only the unmapped Campaign / Ad Group values that require action.

The specialist can then add the missing values directly to the master table and refresh the workbook.

This converts master-data maintenance from a manual search process into an **exception-based workflow**.

---

## Dynamic Formula Expansion

Because the number of records changes after each data refresh, validation formulas were designed to expand automatically with the refreshed dataset.

Array formulas and dynamic range logic are used throughout the workbook so specialists do not need to manually copy formulas after every refresh.

```text
Power Query Refresh
        │
        ▼
Row Count Changes
        │
        ▼
Dynamic Formula Range
        │
        ▼
Formulas Automatically Extend
        │
        ▼
Validation Remains Complete
```

Date ranges are also generated dynamically.

![Dynamic_Formula_Expansion](screenshots/07_Layer_6_Dynamic_Formula_Expansion.png)

For example, the starting date is derived from the minimum date available in the refreshed Adjust data, and subsequent dates are generated automatically from that value.

```text
MIN(Adjust Date)
        │
        ▼
Dynamic Start Date
        │
        ▼
Sequential Date Range
        │
        ▼
Reporting / Validation Logic
```

This reduces the risk of formulas or validation ranges covering only part of a newly refreshed dataset.

---

## Duplicate Detection

The workbook includes dedicated duplicate checks to detect unexpected duplicate records after transformation or refresh.

```text
Processed Data
      │
      ▼
Duplicate Check
      │
  ┌───┴───┐
  │       │
None    Found
  │       │
  ▼       ▼
 OK     Review
```

![Duplicate_Detection](screenshots/07_Layer_6_Duplicate_Detection.png)

Duplicate validation is integrated into the workbook rather than being performed as a separate manual task.

---

## Automated Query and Pivot Refresh

Revenue workbooks contain multiple Power Query outputs and Pivot Tables used for processing and validation.

Refreshing these components individually creates the risk that a specialist refreshes the source data but forgets to refresh one or more validation Pivot Tables.

To reduce this operational risk, a VBA button was added to orchestrate the refresh process.

```text
Specialist
    │
    ▼
VBA Refresh Button
    │
    ├──► Refresh Power Query
    │
    └──► Refresh Pivot Tables
              │
              ▼
       Validation Updated
```

![VBA_Refresh](screenshots/07_Layer_6_VBA_Refresh.png)

This provides a single operational refresh action and reduces the possibility of validation being performed against stale Pivot Table results.

---

## Integrated Validation Control Panel

The workbook contains a dedicated check area that summarizes whether key processing steps have been completed successfully.

Controls include checks for:

```text
CAD Data
Adjust Data
Master Data Updates
Reporting Month / Date
Pivot Refresh
Duplicate Records
Revenue Validation
```

Status indicators such as:

```text
RAW_OK
OK
TRUE
FALSE
```

together with conditional formatting make exceptions immediately visible to the specialist.

```text
GREEN
→ Check passed

RED
→ Action required
```

![Validation_Control_Panel](screenshots/07_Layer_6_Validation_Control_Panel.png)

The master-data check is also linked to the missing Campaign / Ad Group detection logic, allowing the workbook to identify whether unresolved mappings still exist before the reporting process continues.

---

## CAD Reconciliation

CAD dashboard data is used as an independent control source for selected reporting checks.

The workbook compares reporting results against CAD values through Pivot Tables and validation formulas.

```text
⑤ Revenue Data
      │
      ▼
Reporting Pivot
      │
      │ Compare
      ▼
③ CAD_Raw_Data
      │
      ▼
Variance / Status Check
```

![CAD_Reconciliation](screenshots/07_Layer_6_CAD_Reconciliation.png)

Because Adjust and CAD can have different historical windows and source behavior, the objective is not necessarily to force every historical value to match exactly.

Instead, the checks help specialists identify:

- Unexpected differences
- Missing data
- Abnormal decreases
- Incorrect master mappings
- Stale Pivot Tables
- Incomplete refreshes
- Processing errors

---

## Monthly Processing Strategy

Because of the data volume and workbook complexity, each month is maintained as a separate processing workbook.

The complete reporting history can contain **millions of rows across monthly datasets**, while individual source files can already reach hundreds of megabytes.

Combining the full history, complex formulas, Power Query transformations, Pivot Tables, mappings, and validation logic into a single Excel workbook would not be operationally practical.

When a new reporting month is required:

```text
Existing Monthly Template
        │
        ▼
Duplicate Workbook
        │
        ▼
Update Month
        │
        ▼
Refresh Power Query
        │
        ▼
Dynamic Formulas Extend
        │
        ▼
Refresh All Pivots via VBA
        │
        ▼
Detect Missing Master Data
        │
        ▼
Run Duplicate / CAD / Data Checks
        │
        ▼
Review Validation Status
        │
        ▼
Revenue Data Ready
```

This design minimizes repetitive manual operations while keeping the transformation and validation logic transparent to reporting specialists.

---

# Layer 7 — Retention Processing

The `⑥ Retention Data` layer follows the same reusable, self-validating design as the Revenue layer. Shared controls—master-data gap detection, dynamic formulas, duplicate checks, VBA refresh controls, and visual QA—are therefore not repeated here.

![Retention_Processing](screenshots/08_Layer_7_Retention_Processing.png)

The key difference is the metric mix:

```text
④ Processed Adjust Data
├── Retained Users
└── Cohort Size

③ CAD_Raw_Data
├── Evaluated Conversions
└── SDK Conversions (SDK CV)

           ↓

⑥ Retention Data
```

Adjust-based cohort measures are evaluated across `Days after Install`. CAD conversion measures remain source-distinct while being incorporated where required for Retention reporting.

![Retention_Processing_2](screenshots/08_Layer_7_Retention_Processing_2.png)

The result is a reusable monthly processing workbook in which specialists mainly review exceptions and validation status rather than rebuilding calculations manually.

---

# Layer 8 — CAD Data and Performance Reference

The framework uses the internal CAD system in **two distinct ways**:

```text
Internal CAD System
        │
        ├──► CAD Raw Data
        │        │
        │        ▼
        │   ③ CAD_Raw_Data
        │        │
        │        ▼
        │   Reporting Metrics
        │
        └──► CAD Performance UI
                 │
                 ▼
          Copy Displayed Values
                 │
                 ▼
          Validation / Reconciliation
```

![Layer_8_CAD_Performance_Reference](screenshots/09_Layer_8_CAD_Performance_Reference.png)

Although both originate from CAD, they serve different purposes in the workflow.

---

## 1. CAD Raw Data — Reporting Data Source

The `③ CAD_Raw_Data` folder contains raw data extracted from the internal CAD system.

This data is used as an **actual reporting data source**, rather than only as a validation reference.

CAD Raw Data supplies conversion metrics such as:

```text
Evaluated Conversions
SDK Conversions (SDK CV)
```

These metrics are used primarily in the `⑥ Retention Data` processing layer.

```text
③ CAD_Raw_Data
        │
        ├── Evaluated Conversions
        └── SDK Conversions
                 │
                 ▼
          ⑥ Retention Data
```

These CAD-based conversion metrics are separate from the Adjust-based historical measures:

```text
Retained Users
Revenue
Revenue Total
Cohort Size
```

Therefore, `③ CAD_Raw_Data` is **not involved in the Previous-versus-Current Adjust comparison or the historical fallback logic for Meta, X, and UAC**.

---

## 2. CAD Performance UI — Validation / Reconciliation Reference

Separately from `③ CAD_Raw_Data`, performance values displayed in the **CAD dashboard UI** are used as an independent operational reference for validation.

During monthly processing, specialists copy the relevant performance values displayed in CAD and paste them into the workbook's validation area.

```text
CAD Performance UI
        │
        ▼
Copy Displayed Performance Values
        │
        ▼
Paste into Validation Area
        │
        ▼
Compare with Reporting Pivot Results
        │
        ▼
Variance / Status Check
```

This provides a quick reconciliation control before the monthly workbook is finalized.

The purpose is not to use the CAD UI as another transformation source, but to provide an **independent checkpoint against the performance values visible to reporting users**.

Validation formulas, Pivot Tables, and conditional formatting make discrepancies immediately visible to specialists.

```text
CAD Performance UI
        │
        │
        │ Compare
        ▼
Reporting / Pivot Output
        │
        ▼
Validation Status
   ┌────┴────┐
   │         │
  OK      Review
```

This separation is important:

```text
③ CAD_Raw_Data
→ Reporting Data Source
→ Evaluated Conversions / SDK CV

CAD Performance UI
→ Validation Reference
→ Reconciliation / QA
```

Together, these two uses of CAD provide both the required reporting metrics and an additional operational control before downstream consolidation.

---

# Layer 11 — Final Consolidated Dataset

After Revenue and Retention monthly workbooks are refreshed and validated, they are consolidated into a final workbook.

```text
⑤ Revenue
     +
⑥ Retention
     ↓
Final Consolidated Workbook
```

![Layer_11](screenshots/10_Layer_11.png)

The workbook contains the prepared input required by the downstream reporting automation together with final QA mechanisms.

Typical components include:

- Revenue data
- Retention data
- Validation sheets
- Pivot-based checks
- OS-level checks
- Reconciliation controls
- Manual review areas

This workbook acts as the controlled interface between data preparation and report generation.

---

# Final Reporting Automation

Once the final dataset passes validation:

```text
Validated Consolidated Workbook

↓

Internal Python Macro Input Folder

↓

Python Reporting Automation

↓

Standardized Client Report
```

The internal Python macro is responsible for generating the standardized reporting output.

Separating data preparation from report generation keeps the Python automation lighter and easier to operate.

Instead of requiring the macro to perform:

- Historical comparison
- Missing-data recovery
- Master-data mapping
- Monthly transformations
- Reconciliation
- Operational validation

it receives a prepared and validated standardized dataset.

---

# End-to-End Reporting Cycle

The complete workflow can be summarized as follows:

```text
1. Load ① Previous Adjust Data
                  │
                  ▼
2. Extract ② Current Adjust Data
                  │
                  ▼
3. Compare Previous vs Current for Meta / X / UAC
                  │
                  ▼
4. Check Retained Users / Revenue / Revenue Total / Cohort Size
                  │
                  ▼
5. Flag incomplete historical Adjust records
                  │
                  ▼
6. Apply latest-valid-data logic
                  │
                  ▼
7. Generate ④ Processed Adjust Data
                  │
                  ▼
8. Refresh ⑤ Revenue Data workbooks
                  │
                  ▼
9. Load / paste ③ CAD_Raw_Data
                  │
                  ▼
10. Refresh ⑥ Retention Data workbooks
                  │
                  ▼
11. Refresh all validation Pivot Tables
                  │
                  ▼
12. Reconcile reporting output against CAD
                  │
                  ▼
13. Run Master / Duplicate / Filter checks
                  │
                  ▼
14. Review Conditional Formatting & QA status
                  │
                  ▼
15. Consolidate Revenue + Retention data
                  │
                  ▼
16. Run final QA
                  │
                  ▼
17. Send Final Consolidated Workbook to Python macro
                  │
                  ▼
18. Generate standardized reports
                  │
                  ▼
19. Carry ④ Processed Adjust Data forward
    as ① Previous Adjust Data for the next cycle
```

The final step closes the Adjust historical loop:

```text
Current Cycle
④ Processed Adjust Data

↓

Next Cycle
① Previous Adjust Data
```

---

# Data Grain

The Adjust workflow operates primarily around the following dimensions:

```text
Install Date
Media / Network
Campaign
Ad Group
Operating System
Days after Install
```

Adjust measures:

```text
Retained Users
Revenue
Revenue Total
Cohort Size
```

CAD measures:

```text
Evaluated Conversions
SDK Conversions (SDK CV)
```

`Days after Install` provides the post-install time dimension used for cohort, retention, and revenue analysis.

Conceptually:

```text
Install Cohort
      │
      ├── Day 1
      ├── Day 7
      ├── Day 14
      ├── Day 28
      ├── Day 30
      └── Later Days
             │
             ├── Retained Users
             ├── Revenue
             ├── Revenue Total
             └── Cohort Size
```

CAD conversion metrics are incorporated separately rather than being presented as Adjust measures.

---

# Business Impact

- Reduced report preparation time from approximately **3 days to around 3 hours per specialist** by redesigning the reporting workflow with Power Query, reusable monthly processing templates, master data, validation controls, and automated report preparation.

- Created a reusable reporting framework that was later applied across **12 brands**, reducing duplicated reporting development and maintenance effort.

- Preserved historical attribution detail when upstream platform data became incomplete by implementing current-versus-previous comparison and latest-valid-data recovery logic.

- Prevented previously valid Campaign and Ad Group information from being overwritten by incomplete newer source data.

- Improved reporting reliability through multiple layers of data-quality control, including historical validation, CAD reconciliation, master-data checks, duplicate checks, and Pivot-based validation.

- Reduced the risk of stale validation results by implementing VBA-based Pivot refresh automation across workbooks containing multiple Pivot Tables.

- Improved operational usability through conditional formatting and visual status indicators that allowed specialists to identify validation failures without manually reviewing every calculation.

- Standardized Campaign, Ad Group, and Media classifications through centralized master data rather than maintaining reporting logic independently across multiple workbooks.

- Improved scalability by processing large historical attribution datasets in monthly partitions instead of continuously refreshing the entire reporting history.

- Reduced technical dependency by keeping operational transformation and validation logic in Power Query, Excel, Pivot Tables, and VBA that reporting specialists could understand and maintain.

- Created a clear separation between data preparation and report generation, allowing the internal Python macro to focus on standardized report output rather than complex historical-data processing.

- The framework was reused across multiple brands and supported the reporting operation for one of the company's highest-value client relationships.

---

# Key Skills Demonstrated

This project demonstrates practical experience in:

- Business Intelligence
- Reporting Architecture
- Reporting Workflow Design
- Power Query
- Excel Automation
- VBA
- Pivot Tables
- Data Transformation
- Data Quality
- Data Validation
- Data Reconciliation
- Master Data Management
- Historical Data Preservation
- Large Dataset Processing
- Reporting Standardization
- Process Optimization
- Operational BI
- Python Integration
- User-Oriented Solution Design

---

# Technical Components

```text
Power Query
├── Folder-based ingestion
├── Monthly data processing
├── Data combination
├── Media classification
├── Master-data joins
├── Current / previous Adjust comparison
├── Missing-data processing
└── Final consolidation

Excel
├── Intermediate data tables
├── Business rules
├── Validation formulas
├── Check sheets
└── Operational review

Pivot Tables
├── Revenue validation
├── Retention validation
├── CAD reconciliation
├── Monthly comparison
└── QA

VBA
└── Refresh multiple validation Pivot Tables

Conditional Formatting
├── Pass / fail indicators
├── Warning indicators
└── Visual QA controls

Master Data
├── Media mapping
├── Campaign mapping
├── Ad Group mapping
└── Reporting categorization

Adjust
├── Retained Users
├── Revenue
├── Revenue Total
└── Cohort Size

CAD
├── Evaluated Conversions
└── SDK Conversions (SDK CV)

Python
├── Adjust data extraction
└── Standardized report generation
```

---

# Portfolio Repository Structure

```text
multi-brand-reporting-automation/
│
├── _Master Data/
├── _Missing Data Check/
├── ① Previous Adjust Data/
├── ② Current Adjust Data/
├── ③ CAD_Raw_Data/
├── ④ Processed Adjust Data/
├── ⑤ Revenue Data/
├── ⑥ Retention Data/
│
├── Final Consolidated Workbook.xlsx
├── README.md
│
├── screenshots/

```

---

# Confidentiality

This repository is intended to demonstrate the architecture and problem-solving approach behind a real-world reporting automation project.

Production datasets, client information, proprietary company systems, internal macros, credentials, and confidential business information are not included.

Any sample data used in this portfolio is synthetic or anonymized.

The portfolio focuses on the **reporting architecture, historical-data preservation strategy, transformation logic, validation design, and operational maintainability** rather than reproducing the original production environment.

---
