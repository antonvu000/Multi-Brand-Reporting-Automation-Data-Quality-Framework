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
                                  評価CV / SDK CV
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

`Evaluated Conversions (評価CV)` and `SDK Conversions (SDK CV)` do **not** come from this Adjust dataset in this workflow; they come from `③ CAD_Raw_Data`.

The latest Adjust extraction represents the newest available source state.

However, newer does not automatically mean more complete.

For Meta, X, and UAC, the latest data must first pass historical-data validation before it replaces previously validated records.

---

# Layer 3 — Missing Data Detection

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

Without this mechanism:

```text
Initial Historical Report
Campaign / Ad Group available
            ↓
90+ Days Later
            ↓
Source dimension becomes Unknown
            ↓
Latest data replaces historical data
            ↓
Previously valid detail disappears
            ↓
Revenue / Retention reporting becomes incomplete
```

With the framework:

```text
Previously Validated Data
            ↓
Stored as historical reference
            ↓
Latest source becomes incomplete
            ↓
Missing Data Detection
            ↓
Previous valid record retained
            ↓
Historical reporting remains stable
```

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

Each monthly Revenue workbook contains a combination of:

- Power Query
- Processed Adjust data
- Master mappings
- Formulas
- Pivot Tables
- Validation logic
- Check sheets

Because of the data volume, each month is maintained as a separate processing workbook.

When a new reporting month is required:

```text
Existing Monthly Template

↓

Duplicate Workbook

↓

Update Month Filter

↓

Refresh Power Query

↓

Refresh Pivot Tables

↓

Run Validation
```

---

# Layer 7 — Retention Processing

The `⑥ Retention Data` layer supports post-install retention and cohort reporting.

Adjust supplies the cohort measures:

```text
Retained Users
Cohort Size
```

which are evaluated across `Days after Install`.

For example:

```text
Retention Rate
=
Retained Users
/
Cohort Size
```

The workflow also incorporates conversion measures from CAD:

```text
Evaluated Conversions (評価CV)
SDK Conversions (SDK CV)
```

The source split is therefore:

```text
④ Processed Adjust Data
├── Retained Users
└── Cohort Size

③ CAD_Raw_Data
├── Evaluated Conversions (評価CV)
└── SDK Conversions (SDK CV)

           ↓

⑥ Retention Data
```

This keeps the Adjust-based cohort measures and CAD-based conversion measures clearly separated while combining them where required for reporting and validation.

Like the Revenue layer, each monthly Retention workbook contains:

- Power Query
- Source data
- Master mappings
- Calculation logic
- Pivot Tables
- Validation sheets

---

# Layer 8 — CAD Reference Data

The `③ CAD_Raw_Data` folder contains data taken from the internal CAD dashboard.

The operational process is:

```text
Internal CAD Dashboard UI

↓

Copy Displayed Data

↓

Paste into ③ CAD_Raw_Data

↓

Use in Retention Processing and QA
```

CAD has two roles in this framework.

## 1. Source of Conversion Metrics

CAD supplies:

```text
Evaluated Conversions (評価CV)
SDK Conversions (SDK CV)
```

These metrics are separate from the four Adjust measures and are not part of the historical Meta / X / UAC fallback comparison.

## 2. Validation / Reconciliation Source

CAD values are also used as control totals for checking whether Pivot Table results and reporting outputs are reasonably aligned with the internal dashboard.

```text
Reporting / Pivot Output
          │
          │ Compare
          ▼
③ CAD_Raw_Data
```

This gives reporting specialists a second reference point before finalizing the reporting input.

---

# Layer 9 — Data Reconciliation

The reconciliation process compares reporting output against CAD values where comparison is meaningful.

```text
Processed Reporting Data
        │
        ▼
Pivot Totals
        │
        │ Compare
        ▼
③ CAD_Raw_Data
```

Not every media platform can be expected to reconcile perfectly because Adjust and CAD can have different historical windows and source behavior.

For Meta, X, and UAC in particular, older Adjust history may be preserved through the previous-data fallback mechanism.

Therefore, validation focuses on identifying:

- Unexpected differences
- Abnormal decreases
- Missing data
- Incorrect mappings
- Stale Pivot Tables
- Processing errors

rather than blindly requiring every value to match.

The historical missing-data decision itself is still based only on previous-versus-current Adjust data.

---

# Historical Consistency Validation

Historical preservation introduces another important validation rule.

If the latest source loses historical information:

```text
Previous Valid Historical Value
              ↓
Latest Source Becomes Incomplete
              ↓
Previous Value Retained
```

Therefore, historical values should not unexpectedly decrease simply because upstream detail has disappeared.

The validation process checks whether values remain consistent with previously validated history or change in an explainable direction.

This helps distinguish between:

```text
Legitimate Data Update
        vs
Historical Data Loss
        vs
Processing Error
```

---

# Layer 10 — Operational QA Controls

The framework contains multiple validation mechanisms because data correctness depends not only on transformation logic but also on how the workbook is operated.

A typical QA flow is:

```text
Refresh Power Query
        ↓
Refresh Pivot Tables
        ↓
Validate CAD Reference Data
        ↓
Check Master Data
        ↓
Check Month / Filter
        ↓
Check Duplicates
        ↓
Review Status Indicators
        ↓
Report Ready
```

---

## Pivot Table Refresh Control

The reporting workbooks contain multiple Pivot Tables used for reconciliation.

This creates an operational risk:

```text
Source Data Refreshed
        ↓
One Pivot Table Not Refreshed
        ↓
Validation Uses Stale Data
        ↓
Incorrect QA Result
```

To reduce this risk, a VBA control was added to refresh all relevant Pivot Tables together.

```text
Refresh All Pivots
        ↓
All Validation Pivots Updated
        ↓
QA Uses Latest Data
```

This reduced dependency on specialists remembering to refresh each Pivot Table individually.

---

## Visual QA with Conditional Formatting

Validation sheets use visual status indicators and conditional formatting to make data-quality problems immediately visible.

For example:

```text
RAW_OK
OK
TRUE
FALSE
```

can be visually represented as:

```text
GREEN
→ Validation passed

RED
→ Investigation required

YELLOW / WARNING
→ Review required
```

Instead of requiring specialists to manually inspect every calculation, the workbook surfaces abnormal conditions visually.

This turns the validation workbook into an operational control panel rather than a passive spreadsheet.

---

# Multi-Layer Validation Strategy

Validation occurs throughout the workflow rather than only after the final report is generated.

The framework contains three major QA layers.

## 1. Historical Adjust Data Quality

```text
① Previous Adjust Data
       vs
② Current Adjust Data

↓

Meta / X / UAC Missing Data Check

↓

Historical Preservation
```

Measures checked:

```text
Retained Users
Revenue
Revenue Total
Cohort Size
```

Purpose:

Prevent previously valid Adjust history from being overwritten by incomplete newer data.

---

## 2. CAD Metric & Reconciliation Check

```text
③ CAD_Raw_Data
├── Evaluated Conversions (評価CV)
└── SDK Conversions (SDK CV)

↓

Retention / Reporting Processing

↓

Pivot / Formula Checks
```

Purpose:

Provide CAD conversion metrics and a separate reference source for checking reporting results.

---

## 3. Operational QA

```text
Power Query Refresh
Pivot Refresh
Master Update
Month / Filter Check
Duplicate Check
Conditional Formatting
Status Indicators
```

Purpose:

Prevent operational mistakes during recurring report preparation.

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

# Folder-Based Data Flow

```text
_Master Data
│
│ Media / Campaign / Ad Group mapping
│
├──────────────────────────────────────────────┐
│                                              │
│                                              ▼
│                                Revenue / Retention Processing
│
① Previous Adjust Data ───────┐
                              │
② Current Adjust Data ────────┼────► _Missing Data Check
                              │          Meta / X / UAC
                              │          4 Adjust measures
                              │
                              └──────────────┬───────────────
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
                                               評価CV / SDK CV
                                  │                     │
                                  └──────────┬──────────┘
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
                                  Standardized Reports


Next Reporting Cycle:

④ Processed Adjust Data
          │
          ▼
① Previous Adjust Data
```

The source roles are intentionally separate:

```text
Adjust Historical Check:
① Previous Adjust Data
        +
② Current Adjust Data
        ↓
Retained Users / Revenue / Revenue Total / Cohort Size

CAD:
③ CAD_Raw_Data
        ↓
Evaluated Conversions (評価CV) / SDK Conversions (SDK CV)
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
Evaluated Conversions (評価CV)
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

# Handling Large Data Volumes

A major architectural constraint was the size and complexity of the historical reporting data.

The workflow could involve **millions of rows across multiple monthly datasets**, with individual raw CSV files reaching hundreds of megabytes.

In addition to the raw data volume, each reporting workbook contained:

- Power Query transformations
- Multiple business rules
- Extensive Excel formulas
- Master-data mappings
- Pivot Tables
- Validation logic
- Historical-data comparison
- Revenue / Retention calculations

Loading and processing the complete reporting history in a single Excel workbook was therefore not practical.

```text
All Historical Data
        ↓
Millions of Rows
        +
Complex Transformation Logic
        ↓
Single Excel Workbook
        ↓
Row / Memory / Refresh Constraints
        ↓
Slow or Unstable Processing
        ↓
Difficult Troubleshooting
```

The workflow therefore partitions processing by month:

```text
April
May
June
July
August
...

↓

Independent Monthly Processing

↓

Final Consolidation
```

This provides several advantages:

- Avoids Excel row-limit and memory constraints
- Reduces refresh scope
- Improves workbook stability
- Makes troubleshooting easier
- Allows historical validation by month
- Supports reusable monthly templates
- Reduces operational risk

---

# Master-Data-Driven Standardization

Master data separates reporting configuration from transformation logic.

```text
Raw Media
Raw Campaign
Raw Ad Group
        ↓
Master Mapping
        ↓
Standardized Reporting Dimensions
```

This allows reporting classifications to be maintained centrally rather than repeatedly embedded into individual reports.

The master-data approach improves:

- Consistency
- Reusability
- Maintainability
- Media categorization
- Campaign governance
- Ad Group governance

---

# Why Power Query + Excel + Pivot Tables + VBA

The technology choice was based on both the data problem and the people operating the system.

Reporting specialists were already familiar with:

- Excel
- Pivot Tables
- Filters
- Formulas
- Workbook structures
- Reporting metrics

Power Query provided a transformation layer that could handle significantly more complex data preparation while remaining accessible through Excel.

Pivot Tables provided transparent reconciliation.

VBA removed repetitive operational risks such as manually refreshing many validation pivots.

```text
Power Query
        ↓
Repeatable Data Transformation

Excel
        ↓
Inspectable Intermediate Data

Pivot Tables
        ↓
Transparent Reconciliation

VBA
        ↓
Operational Automation

Conditional Formatting
        ↓
Visual QA

Python
        ↓
Standardized Report Generation
```

This division of responsibility reduced the risk of creating a reporting system that only its original developer could maintain.

---

# Maintainability Strategy

The workflow intentionally separates responsibilities:

```text
Data Extraction
      ↓
Historical Preservation
      ↓
Master Data
      ↓
Monthly Transformation
      ↓
Revenue / Retention Processing
      ↓
Independent Reconciliation
      ↓
Operational QA
      ↓
Consolidation
      ↓
Report Generation
```

When a problem occurs, specialists can identify the affected layer instead of troubleshooting one large black-box automation.

For example:

```text
Missing Campaign Mapping
        ↓
Check Master Data

Historical Detail Disappears
        ↓
Check Missing Data Logic

Unexpected Metric Difference
        ↓
Check CAD Reconciliation

Validation Shows Old Values
        ↓
Refresh Pivot Tables

Incorrect Final Input
        ↓
Check Revenue / Retention Consolidation
```

---

# Operational Scalability

The architecture was designed for repeated reporting cycles without requiring the process to be redesigned.

For a new month:

```text
Duplicate Monthly Template
        ↓
Update Month Filter
        ↓
Refresh Power Query
        ↓
Refresh Pivot Tables
        ↓
Run Validation
        ↓
Include in Consolidation
```

For a new campaign or Ad Group:

```text
Update Master Data
        ↓
Refresh
        ↓
Existing Logic Reused
```

For the next reporting cycle:

```text
Current Processed Data
        ↓
Becomes Previous Data
        ↓
Compare with New Current Data
        ↓
Existing Historical Logic Reused
```

---

# Design Philosophy

The framework follows a consistent architecture:

```text
Source Data

↓

Transformation

↓

Master Data

↓

Historical Preservation

↓

Revenue / Retention Processing

↓

Independent Reconciliation

↓

Operational Validation

↓

Standardized Input

↓

Automation

↓

Report
```

The objective was not simply to automate Excel operations.

The objective was to create a reporting system where:

- Historical data remains reliable.
- The latest source does not automatically overwrite better historical data.
- Business mappings are centralized.
- Intermediate data remains transparent.
- Large datasets can be processed in manageable partitions.
- Errors are detected before report generation.
- Reporting specialists can operate and troubleshoot the workflow.
- Python receives clean and validated input.
- The system can continue operating without depending on its original developer.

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
- Cohort Analysis
- Retention Analysis
- Revenue Analysis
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
├── Evaluated Conversions (評価CV)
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
│   ├── 01_folder_structure.png
│   ├── 02_missing_data_check.png
│   ├── 03_previous_current_comparison.png
│   ├── 04_processed_adjust_data.png
│   ├── 05_master_data.png
│   ├── 06_revenue_processing.png
│   ├── 07_retention_processing.png
│   ├── 08_cad_data.png
│   ├── 09_validation_checks.png
│   ├── 10_vba_pivot_refresh.png
│   ├── 11_conditional_formatting.png
│   └── 12_final_consolidated_workbook.png
│
└── sample-data/
    ├── dummy_adjust_data.csv
    └── dummy_cad_data.csv
```

---

# Confidentiality

This repository is intended to demonstrate the architecture and problem-solving approach behind a real-world reporting automation project.

Production datasets, client information, proprietary company systems, internal macros, credentials, and confidential business information are not included.

Any sample data used in this portfolio is synthetic or anonymized.

The portfolio focuses on the **reporting architecture, historical-data preservation strategy, transformation logic, validation design, and operational maintainability** rather than reproducing the original production environment.

---

# Notes

This project demonstrates how a complex reporting workflow can be automated without turning the operational process into a black box.

The solution combines:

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
Historical Data Preservation
+
Data Reconciliation
+
Python Automation
```

while keeping the recurring workflow understandable for reporting specialists.

A key architectural principle is that the **newest data is not automatically considered the best historical data**.

Instead, the framework preserves the **latest valid version** of historical information and carries that validated dataset forward into the next reporting cycle.

This keeps historical Adjust data reliable while preserving clear source ownership: Adjust supplies Retained Users, Revenue, Revenue Total, and Cohort Size, while CAD supplies Evaluated Conversions (評価CV) and SDK Conversions (SDK CV).