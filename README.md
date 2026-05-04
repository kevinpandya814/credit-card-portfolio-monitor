# Credit Card Portfolio Risk Monitor
**Advanced Excel | Power Query · Power Pivot · DAX · Solver LP · VBA**
 
An end-to-end credit risk reporting system built entirely in Excel — from raw data ingestion through data modelling, KPI governance, financial optimisation, and executive dashboard delivery.
 
Built to demonstrate the reporting and analytical skills relevant to BI Analyst and Reporting Analyst roles in financial services.
 
---
 
## What This Project Does
 
Models a $80M credit card portfolio across 500 customers and 24 months. Surfaces delinquency risk, utilisation concentration, and collections optimisation through a fully connected, slicer-driven executive dashboard — with zero hardcoded values anywhere in the reporting layer.
 
---
 
## Architecture
 
```
3 CSV Source Files
        │
        ▼
Power Query (ETL Layer)
  · Data type enforcement
  · Cross-table merge (risk tier into fact)
  · Connection-only load to Data Model
        │
        ▼
Power Pivot Data Model (Star Schema)
  dim_customers ──(1:*)── fact_transactions ──(1:*)── dim_calendar
        │
        ▼
DAX Measure Library (8 measures)
  · Total Portfolio Balance
  · Delinquency Rate
  · Average Utilization Rate
  · MoM Balance Change
  · At-Risk Portfolio Balance & %
  · Avg Days Past Due (delinquent only)
  · Collections Recovery Potential
        │
        ├──► Analysis Sheet (Dynamic Arrays)
        │      · Risk tier summary — AVERAGEIF, COUNTIFS
        │      · Monthly trend table — SUMIF, COUNTIFS
        │      · Utilization band distribution
        │      · Customer lookup — XLOOKUP
        │
        ├──► Solver Sheet (LP Optimisation)
        │      · Collections budget allocation — Simplex LP
        │      · SUMPRODUCT objective function
        │      · BINDING/SLACK constraint monitor
        │      · Scenario Manager — 3 named scenarios
        │
        └──► Dashboard Sheet (Executive Layer)
               · 4 CUBEVALUE KPI cards
               · PivotChart trend line
               · Risk tier PivotTable + connected slicer
               · Utilization heatmap
               · RAG status banner
               · VBA one-click refresh macro
```
 
---
 
## Key Findings (from synthetic portfolio data)
 
| Metric | Value | Implication |
|---|---|---|
| Total Portfolio Balance | $80,028,854 | Base for all concentration analysis |
| Overall Delinquency Rate | 8.34% | MONITOR threshold — between 8–15% |
| At-Risk Portfolio % | 38.63% | Tier 3+4 customers hold 39% of total balance |
| Avg Utilization — Critical Tier | 84.90% | Near credit limit — highest loss exposure |
| Optimised Recovery vs Equal Split | $30,100 vs $20,500 | 46% improvement via LP optimisation |
 
**The concentration finding:** Tier 3 and Tier 4 customers represent only 25% of the customer base but hold 38.63% of total portfolio balance. In a real portfolio review, this number triggers executive escalation and collections reallocation.
 
---
 
## Excel Skills Demonstrated
 
| Skill | Where Applied |
|---|---|
| Power Query — data type enforcement, cross-table merge | ETL layer |
| Power Pivot — star schema, relationship management | Data Model |
| DAX — CALCULATE, DATEADD, DIVIDE, VAR, FILTER | 8 measures |
| CUBEVALUE | KPI cards on dashboard |
| Dynamic arrays — XLOOKUP, UNIQUE, SORT, FILTER | Analysis sheet |
| SUMPRODUCT | Solver objective function |
| Solver (Simplex LP) | Collections budget optimisation |
| Scenario Manager | 3-scenario stress test |
| PivotChart + connected slicer | Dashboard interactivity |
| Conditional formatting — data bars, color scales, icon sets | Analysis + dashboard |
| VBA — RefreshAll, CalculateUntilAsyncQueriesDone | One-click refresh macro |
 
---
 
## Solver Optimisation — Collections Budget Allocation
 
**Problem:** Allocate a $50,000/month collections budget across 4 risk tiers to maximise recovered balance.
 
**Method:** Simplex Linear Programming via Excel Solver.
 
**Constraints:**
- Total allocation ≤ $50,000
- Minimum $5,000 per tier (no tier ignored)
- No negative allocations
**Result:**
 
| Tier | Equal Split | Optimised | Recovery Rate |
|---|---|---|---|
| Low Risk | $12,500 | $5,000 | 12% |
| Medium Risk | $12,500 | $5,000 | 28% |
| High Risk | $12,500 | $5,000 | 51% |
| Critical | $12,500 | $35,000 | 73% |
| **Recovered Balance** | **$20,500** | **$30,100** | **+46%** |
 
Simplex LP concentrates available budget toward the highest recovery rate tier while respecting minimum floor constraints — a $9,600 improvement over naive equal-split allocation.
 
---
 
## Data
 
Synthetic dataset generated via Python (`generate_portfolio_data.py`). No real customer data.
 
- 500 customers across 4 risk tiers
- 24 months of monthly transaction records (Jan 2023 – Dec 2024)
- 12,000 fact rows total
- Risk tier distribution: 47% Low / 31% Medium / 14% High / 8% Critical
- Delinquency rates calibrated per tier: 2% / 6% / 18% / 40%
The data generator is included in the repo. Rerunning it and refreshing Power Query connections updates the entire workbook end-to-end.
 
---
 
## File Structure
 
```
credit-card-portfolio-monitor/
│
├── Credit_Card_Portfolio_Monitor.xlsm   ← Main workbook
├── generate_portfolio_data.py           ← Synthetic data generator
├── data/
│   ├── fact_transactions.csv            ← 12,000 rows
│   ├── dim_customers.csv                ← 500 rows
│   └── dim_calendar.csv                 ← 731 rows
└── README.md
```
 
---
 
## How to Use
 
1. Clone the repo
2. Place all 3 CSVs in a `data/` folder in the same directory as the workbook
3. Open `Credit_Card_Portfolio_Monitor.xlsm` — enable macros when prompted
4. If Power Query paths break: Data → Queries & Connections → right-click each query → Edit → update the file path
5. Click **⟳ Refresh** on the dashboard to reload all data
To regenerate data with a different random seed:
```bash
python generate_portfolio_data.py
```
Then click Refresh in Excel.
 
---
 
## Technical Environment
 
- Microsoft Excel 365 (Power Query, Power Pivot, and dynamic arrays required)
- Python 3.x with pandas and numpy (data generation only)
- Excel Add-ins required: Power Pivot, Solver
---
 
## Relevance to Financial Services Roles
 
| Domain | Application in This Project |
|---|---|
| Credit Risk | Delinquency rate, DPD, utilisation concentration, at-risk exposure |
| Collections | LP budget optimisation, recovery rate modelling, scenario stress testing |
| BI Reporting | Star schema, DAX measures, slicer-driven dashboard, CUBEVALUE KPI cards |
| Data Governance | Metric definitions enforced at model layer, no hardcoded values in reporting |
| Audit Readiness | All KPIs traceable from dashboard → DAX measure → Power Query → source CSV |
 
---