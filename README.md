# NimbusFlow: SaaS Subscription & Churn Analytics (Excel)

An Excel analysis of a subscription business: clean a messy customer file, then measure MRR, churn, ARPU, customer value and cohort retention, and show it on a dashboard with filters.

> **Data note:** the dataset is simulated (2,870 raw rows, 2,800 unique customers) and contains deliberate errors. The project shows the analysis process; the numbers are not from a real company. The source data has no currency, so money is shown as plain numbers.

![Dashboard](docs/dashboard.png)

> **How this was built:** with AI assistance. AI tools (such as Claude, ChatGPT or Gemini) helped with the code, formulas, data and documentation. Author: Salil Gokhale.

## Problem
A subscription company needs to know how healthy its customer base is: how much recurring revenue it earns, how many customers it loses, which customers and channels matter most, and how long new customers stay. The raw export could not be used as it was: duplicate customers, dates in three formats, impossible values and conflicting statuses.

## What I did
1. **Cleaned the data** (14 issue types, listed with counts in the `Data_Quality_Log` sheet). The raw sheet is kept untouched.
2. **Added calculated columns in Excel:** cohort month, tenure in months, churn flag, MRR contribution, LTV to date and value segment.
3. **Built summary tables with formulas** (`COUNTIFS`, `SUMIFS`, `AVERAGEIFS`): by plan, by acquisition channel, by value segment, and country by industry.
4. **Built a cohort retention grid** by signup month, with a colour scale.
5. **Built the dashboard:** six KPI cards controlled by Plan and Country drop-downs, four charts and four insight lines that update from the data.

## Key findings
| Finding | Number |
|---|---|
| Unique customers / active / churned / in trial | 2,800 / 1,998 / 566 / 236 |
| Monthly recurring revenue (MRR) | 73,950 |
| ARPU (MRR per paying active customer) | 38.74 |
| Churn rate = churned / (active + churned) | 22.1% |
| Free Trial plan churn rate | 52.2% (Pro 21.7%, Basic 18.9%, Enterprise 16.1%) |
| Highest churn channel | Social Media 25.5% (lowest: Organic Search 20.0%) |
| Enterprise share | 11% of active customers, 36% of MRR |
| High Value segment | 16% of customers, 40% of MRR |
| Average cohort retention | 94% at month 6, 87% at month 12 |

The biggest signal is the Free Trial plan: more than half of those customers leave. The channel differences are small (20.0% to 25.5%, with 200 to 770 customers per channel), so they are a lead to check, not proof.

## Data cleaning highlights
- **Duplicates:** 70 repeated CustomerIDs. They are not exact copies (date formats and letter case differ), so Excel's *Remove Duplicates* on all columns finds none. The data was standardised first, then one row per customer was kept and blanks were filled from the other row.
- **Dates:** 1,978 signup dates were text in three formats. 307 slash dates could be read as dd/mm or mm/dd; dd/mm was assumed unless it put signup after the customer's churn or last-active date.
- **Status conflicts:** 22 customers were Active but had a ChurnDate. For 20 of them the customer was active after that date, so the churn date was removed instead of changing the status.
- **Other fixes:** 32 negative prices, 149 blank prices, 28 logins of 9999, and blanks in channel, payment method, industry and company size (set to "Unknown").

## Definitions
- **MRR:** sum of monthly price for customers with Status = Active.
- **Churn rate:** churned / (active + churned). Trial customers are left out.
- **ARPU:** MRR / active customers who pay more than 0.
- **LTV to date:** monthly price x months subscribed so far. It is revenue earned, not a forecast.
- **Cohort retention at month N:** share of a signup-month cohort still subscribed after N months. A cell is blank when the cohort is too recent to measure that month, so recent customers are not counted as lost.

Inputs (snapshot date 31-Dec-2025, LTV thresholds) are in blue on the `About` sheet.

## Limitations
- Simulated data, no currency.
- Cleaning and the workbook layout were done with Python scripts (`scripts/`). All metrics, summaries, the cohort grid and the dashboard are live Excel formulas.
- About 300 signup dates are ambiguous between dd/mm and mm/dd, so some customers may sit in a neighbouring cohort month.
- The dashboard filters are drop-down lists, not pivot slicers.
- LTV to date does not predict future value, and cohorts from late 2025 have little history.

## Workbook sheets
`Dashboard` · `About` · `Plan_Summary` · `Channel_Summary` · `Segment_Summary` · `Country_Industry` · `Cohort_Retention` · `Data_Quality_Log` · `Cleaned_Data` · `Raw_Data`

## Rebuild it
```bash
pip install -r requirements.txt
python scripts/clean_data.py        # writes data/cleaned_data.csv and data/cleaning_log.json
python scripts/build_workbook.py    # writes NimbusFlow_Churn_Analytics.xlsx
```
Open the `.xlsx` in Excel; formulas calculate on load.

**Tools:** Excel (formulas, conditional formatting, charts, data validation), Python (pandas, openpyxl)
