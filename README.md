# IPF Raw Powerlifting Analysis (Excel)

An Excel project analysing **~390,000 IPF-affiliated raw, full-power (squat/bench/deadlift) competition entries from 2019 onwards**, taken from the OpenIPF dataset. The workbook uses Power Query to clean the data, formulas and PivotTables to analyse it, an interactive dashboard to present it, and Power Pivot/DAX measures to go further.

To try it quickly, point Change Source at data/sample.csv (5,000 rows). Note that it's a demo only: the rows are consecutive, so results won't match the full dataset.

> Built as part of my portfolio while working toward a data analyst / data science role. Powerlifting is one of my hobbies, so I chose a topic I know well, which helped me spot when the data didn't look right.

---

## Dashboard

![Dashboard screenshot](Images/dashboard.png)

- **Average total by weight class**: column chart.
- **Top 10 superheavy lifters (best total)**: bar chart, one row per lifter
- **Filters:** Sex, Federation and Date (timeline). Select **IPF** in the Federation filter to see international meets only, or a national federation (e.g. BP) to compare.

--- 
## Workflow
 
```mermaid
flowchart TD
    A[OpenIPF CSV<br/>320 MB, too big to open in excel] --> B[Power Query<br/>Filter, set types, add columns]
    B --> C[tblLifters<br/>~390k cleaned rows]
    C --> D[Formulas<br/>XLOOKUP, FILTER, SORT]
    C --> E[PivotTables<br/>Averages, top 10s]
    C --> F[Power Pivot<br/>DAX measures]
    E --> G[Dashboard<br/>Charts and slicers]
    D --> H[GitHub repo<br/>Workbook and README]
    G --> H
    F --> H
```
 
---
## Data

- **Source:** [OpenIPF](https://openpowerlifting.gitlab.io/opl-csv/bulk-csv.html) bulk CSV export (exported 20/09/2026)
- **Raw file:** ~320 MB, too large to open directly in Excel
- **Scope after filtering:** Raw equipment, SBD events, IPF parent federation, meets from 1 Jan 2019 onwards, weight class recorded
- **Rows loaded:** ~390,000 entries (~158,000 unique lifters)
- **Not included in this repo:** the raw CSV. Download it from OpenIPF and see [How to use](#how-to-use).

---

## What's in the workbook

| Sheet | What it does |
|---|---|
| `Data` | Cleaned table `tblLifters`, loaded from Power Query |
| `analysis` | Formula work on **all IPF-affiliated meets**: COUNTIFS, AVERAGEIFS, MAXIFS, XLOOKUP, and FILTER/SORT/TAKE top-10 lists for men and women |
| `pivot 1` | PivotTables behind the dashboard: average total by weight class, and the top 10 superheavy lifters |
| `Dashboard` | Interactive charts with Sex, Federation and Date filters |
| `DAX` | Data Model pivot with DAX measures |

---

## Data cleaning (Power Query)

All of these steps are recorded in Power Query, so the whole clean re-runs with **Data → Refresh All**.

1. **Promoted headers manually and set every data type by hand.** Automatic type detection guessed `WeightClassKg` was a number and silently dropped the `+` from superheavy classes like `120+`.
2. **Kept the relevant columns** (name, sex, event, equipment, age, bodyweight, weight class, best lifts, total, place, Dots, federation, parent federation, date)
3. **Filtered at source** to Event = SBD, Equipment = Raw, ParentFederation = IPF and Date ≥ 01/01/2019, so Power Query reads the full file but only loads what's needed
4. **`is_superheavy`**: conditional column flagging classes ending in `+`
5. **`weight_class_kg`**: numeric weight class (`+` removed)
6. **`place` / `place_status`**: split numeric placings from status codes (DQ, G, NS, DD) using a type change and Replace Errors, plus a custom M column
7. **`total_kg_check`**: custom M column flagging rows where `TotalKg` ≠ squat + bench + deadlift (uses `List.Sum` to handle missing lifts, with a 0.005 kg tolerance for rounding)
8. **`class_label`**: display label (`84`, `84+`, `120+`) for charts; rows with no weight class removed

---

## Key findings

1. **Superheavies out-total the class below on average (international IPF meets, 2019+).** The 120+ men average **770 kg** vs **745 kg** at 120, and the 84+ women average **472 kg** vs **436 kg** at 84.
2. **Superheavies compete most often (all IPF-affiliated federations, 2019–2026).** Meets per lifter over the period: **84+ (2.32)**, **120+ (2.24)**, **76 (2.16)**. Across all classes, lifters averaged about **2.5 meets each** (390,173 entries from 158,108 lifters). This is higher than any single class because lifters move between classes. *Why* superheavies return more often isn't clear from this data yet.
3. **Top raw totals in international IPF competition since 2019:** **Jesus Olivares (1,153.5 kg)** for men (120+) and **Brittany Schlater (756.5 kg)** for women (84+).


---

## Data quality issues found

Checking the data before trusting it changed the results significantly:

- **Sample bias:** an early 5,000-row sample, taken from consecutive rows, came from only a few meets. It showed 120+ men averaging *less* than 120 men. Using the full dataset corrected this.
- **Tiny groups:** some "averages" (e.g. 760 kg at 82.5 kg) came from a single lifter. I added counts alongside every average to catch this.
- **Mixed events:** bench-only meets were dragging women's averages down until I filtered to SBD.
- **Historic weight classes:** the IPF changed its classes in 2011 and again in 2019 (e.g. women's 72 kg → 69/76 kg), so I limited the data to 2019 onwards. Some early-2019 meets still used 72 kg.
- **Federation scope:** in this data, "IPF" as a federation means international meets only. National meets are listed under their own federation (e.g. BP), and ParentFederation identifies IPF affiliation.
- **Non-standard classes:** national federations include unusual classes (e.g. 49 kg, or "-93" recorded as text). These are flagged for review.
- **Entries vs lifters:** row counts measure *meets*, not *people*, so I used a DAX `DISTINCTCOUNT` measure to count unique lifters.
- **Excel limits:** the build ran out of memory in 32-bit Excel. Switching to 64-bit Excel and filtering in Power Query before loading fixed this.

---

## DAX measures

```DAX
Avg Total        = AVERAGE(tblLifters[TotalKg])
Entries          = COUNTROWS(tblLifters)
Lifters          = DISTINCTCOUNT(tblLifters[Name])
Meets per Lifter = DIVIDE([Entries], [Lifters])
```

---

## Skills demonstrated

- **Power Query:** filtering large files at source, manual data typing, conditional and custom columns (M), error handling, refreshable pipelines
- **Formulas:** COUNTIFS, AVERAGEIFS, MAXIFS, XLOOKUP, structured references, dynamic arrays (FILTER, SORT, TAKE)
- **PivotTables:** value field settings, Top N filters, slicers, timelines, report connections
- **Data visualisation:** an interactive dashboard; bar axes start at zero so differences aren't exaggerated
- **Power Pivot / DAX:** Data Model, measures, DISTINCTCOUNT, DIVIDE
- **Analytical judgement:** sample bias, small-n outliers, like-for-like comparisons, scope consistency

---

## How to use

1. Download the OpenIPF CSV from the [OpenPowerlifting bulk CSV page](https://openpowerlifting.gitlab.io/opl-csv/bulk-csv.html).
2. Open the workbook (64-bit Excel recommended) and go to **Data → Get Data → Data Source Settings**.
3. Select the existing source, click **Change Source**, and point it to your downloaded CSV.
4. Click **Data → Refresh All**.

---

## Next steps

- Meets per lifter **per year**, to check the COVID dip and recovery
- Clean up the non-standard weight classes
- Rebuild the dashboard in **Power BI** using the same DAX measures
- Connect it to my OpenPowerlifting MySQL data warehouse project

---

## Data licence

The OpenPowerlifting data is contributed to the public domain, with all copyright and related rights waived.

This project uses data from the OpenPowerlifting project, https://www.openpowerlifting.org. You may download a copy of the data at https://gitlab.com/openpowerlifting/opl-data.

*Author: Joe Ngosa · [LinkedIn](https://www.linkedin.com/in/joengosa/) · [GitHub](https://github.com/JNgosa)*
