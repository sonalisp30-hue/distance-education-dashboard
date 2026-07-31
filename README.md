# Distance Education Enrollment Dashboard

An Excel dashboard analyzing U.S. school district (LEA) participation in distance education, built from the U.S. Department of Education's Office for Civil Rights (CRDC) Distance Education Enrollment dataset.

## What's in this project

- **`data/Distance_Education.csv`** — raw source data (17,604 school districts across 52 states/territories).
- **`output/Distance_Education_Dashboard.xlsx`** — the finished dashboard workbook.
- **`scripts/build_dashboard.py`** — Python script (pandas + openpyxl) that generates the workbook from the raw CSV.

## Dashboard contents

The workbook has three sheets:

1. **Dashboard** — KPI cards (total districts, % offering distance ed, total enrollment, % female, % LEP), a Top 15 States by enrollment bar chart, a Top 15 States by % offering bar chart, and a national race/ethnicity breakdown pie chart.
2. **State Summary** — all 52 states/territories with district counts, enrollment by gender and race/ethnicity, LEP and IDEA (disability) enrollment, and derived percentages. All values are computed with live formulas (SUMIFS, COUNTIFS, INDEX/MATCH) that reference the raw data, so the sheet recalculates automatically if the source data changes.
3. **Raw Data** — the original dataset, formatted as an Excel table. A note on the sheet explains that `-9` means "not applicable" (the district does not offer distance education).

## Key findings

- Only about **35%** of U.S. school districts reported offering distance education.
- **Texas, California, and Georgia** have the highest total distance-education enrollments.
- **Puerto Rico and Hawaii** report 100% of districts offering distance education, likely due to their centralized, state-run school systems.

## Regenerating the dashboard

```bash
pip install pandas openpyxl
python scripts/build_dashboard.py
```

This reads `data/Distance_Education.csv` and writes a fresh copy of the workbook.

## Source

U.S. Department of Education, Office for Civil Rights (OCR), Civil Rights Data Collection (CRDC) — Distance Education Enrollment by Local Education Agency (LEA).
