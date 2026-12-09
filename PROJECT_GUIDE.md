# Vendor Operations Intelligence Dashboard: Project Guide

A vendor-performance analytics project on **simulated** marketplace data: 1,000 vendors, 30,352 orders, 26 weeks (29 Dec 2025 to 28 Jun 2026).
Stack: Python (data + validation), Excel (formula-driven reporting), SQL (equivalent queries), Power BI (interactive dashboard).

## 1. The business problem

A marketplace relies on ~1,000 vendors to fulfil orders. Operations wants to know:

1. Which vendors are reliable, and which are hurting the customer experience (late orders, complaints)?
2. Which vendors matter most commercially?
3. Where do the two collide, i.e. high-value vendors performing badly? Fix those first.
4. How are KPIs moving week to week, and what needs attention *this* week?

## 2. Files

| File | Purpose |
|---|---|
| `build_project.py` | Generates data, validates in pandas, exports CSVs, builds the Excel workbook |
| `Vendor_Ops_Intelligence_Dashboard.xlsx` | Dashboard, Scorecard, Pareto, Weekly_KPI, Assumptions, Orders, README. Everything is a live formula |
| `data/orders.csv` | Fact table (order level) |
| `data/vendors.csv` | Vendor master |
| `data/vendor_scorecard.csv` | Pandas scorecard (use as the Power BI vendor dimension) |
| `data/weekly_kpi.csv` | Weekly KPI table (use to reconcile Power BI) |

## 3. Data model

**Orders** (one row per order): `Order_ID, Vendor_ID, Order_Date, Turnaround_Hrs, Revenue_INR, Complaint (0/1)`
**Vendors** (one row per vendor): `Vendor_ID, Vendor_Name, Category, City`

Derived: `SLA_Breach = 1 if Turnaround_Hrs > 48`, `Week_Start = Monday of the order week`.

The data is generated with hidden vendor quality, heavy-tailed order values (so a Pareto shape emerges), a category effect (Furniture is slower), a busy-season slowdown in mid-March, and ~4% of vendors that deteriorate in the last six weeks. The analysis never sees the hidden quality. It has to recover it from the metrics.

## 4. Method

**Vendor scorecard** (per vendor): orders, revenue, avg turnaround, SLA breach %, complaints per 100 orders.

**Composite score (0 to 100, higher is better)**
`Score = 0.40 x SLA_score + 0.30 x TAT_score + 0.30 x Complaint_score`
Each component = `100 x (1 - percentile rank)` of the metric across vendors. Percentile ranks put three metrics with different units on one scale and stop outliers dominating. Weights are inputs on the `Assumptions` sheet.

**Bands:** Top (>= 70), Mid, Low (< 30). Vendors with fewer than 10 orders are "Insufficient data".

**Pareto segmentation:** rank vendors by revenue, compute cumulative revenue share. Class A = first 80%, B = next 15%, C = last 5%.

**Action grid (value class x band)**

| | Top | Mid | Low |
|---|---|---|---|
| **A** | Strategic partner: protect & grow | Monitor | **Escalate: high revenue at risk** |
| **B** | Strategic partner: protect & grow | Monitor | Improvement plan (SLA review) |
| **C** | Nurture: grow volume | Monitor | Review for offboarding |

**Weekly KPI tracking:** orders, revenue, SLA breach %, avg turnaround, complaints per 100, week-over-week change, and a status (On track / Watch / ALERT) based on how many of the three KPIs breach target (10% breach, 36 hrs, 4 complaints per 100).

**Deterioration flag:** recent 6-week breach % exceeds overall breach % by 15 points or more, with at least 5 recent orders.

## 5. Findings (from the simulated data)

- Overall: SLA breach **6.8%**, avg turnaround **33.8 hrs**, **2.9** complaints per 100 orders, revenue **INR 12.47 Cr**.
- Revenue is concentrated: **242 vendors (24.2%)** generate 80% of revenue. The top 20% generate 75.8%.
- **197 vendors are Low band**, holding **INR 2.47 Cr (19.8%)** of revenue.
- **51 Class A vendors are Low band**, holding **INR 1.89 Cr (15.2% of total revenue)**. This is the priority escalation list. The Dashboard lists the top 10.
- Weekly tracker: breach % jumped from a ~6% baseline to **12.6% (week of 16 Mar)** and **11.1% (23 Mar)**, both flagged ALERT, then recovered.
- **23 vendors** are flagged as deteriorating in the last 6 weeks.

## 6. How it was validated

The Excel formulas were recalculated and compared with an independent pandas pipeline: zero formula errors across 83,107 formulas, orders/revenue/breach/TAT/complaints identical, and **0 mismatches** on band, value class, recommended action and trend flag for all 1,000 vendors. Weekly KPIs match to floating-point precision.

## 7. Refreshing weekly

- **Excel:** paste new orders under the last row of `Orders`, fill down `Week_Start` and `SLA_Breach`, copy the last row of `Weekly_KPI` down. Formulas cover 5,000 spare rows.
- **Python:** replace `generate()` with a real extract (SQL query or CSV export) and re-run. The CSVs refresh.
- **Power BI:** point the model at the `data/` folder (Get Data > Folder) and use scheduled refresh in the Power BI Service.

## 8. SQL equivalent (SQLite syntax)

```sql
CREATE TABLE orders (order_id TEXT, vendor_id TEXT, order_date TEXT,
                     turnaround_hrs REAL, revenue_inr REAL, complaint INTEGER);
-- .mode csv
-- .import --skip 1 data/orders.csv orders

-- 1. Vendor scorecard + composite score + Pareto class
WITH vendor_kpi AS (
  SELECT vendor_id,
         COUNT(*)                                                   AS orders,
         SUM(revenue_inr)                                           AS revenue,
         AVG(turnaround_hrs)                                        AS avg_tat,
         AVG(CASE WHEN turnaround_hrs > 48 THEN 1.0 ELSE 0.0 END)   AS sla_breach_pct,
         100.0 * AVG(complaint)                                     AS complaints_per_100
  FROM orders
  GROUP BY vendor_id
), scored AS (
  SELECT *,
         100 * ( 0.40 * (1 - PERCENT_RANK() OVER (ORDER BY sla_breach_pct))
               + 0.30 * (1 - PERCENT_RANK() OVER (ORDER BY avg_tat))
               + 0.30 * (1 - PERCENT_RANK() OVER (ORDER BY complaints_per_100)) ) AS composite_score,
         SUM(revenue) OVER (ORDER BY revenue DESC) * 1.0 / SUM(revenue) OVER ()    AS cum_revenue_share
  FROM vendor_kpi
)
SELECT *,
       CASE WHEN composite_score >= 70 THEN 'Top'
            WHEN composite_score < 30  THEN 'Low' ELSE 'Mid' END AS band,
       CASE WHEN cum_revenue_share <= 0.80 THEN 'A'
            WHEN cum_revenue_share <= 0.95 THEN 'B' ELSE 'C' END AS value_class
FROM scored;

-- 2. Weekly KPIs (week starts Monday)
SELECT date(order_date, '-6 days', 'weekday 1')                              AS week_start,
       COUNT(*)                                                              AS orders,
       SUM(revenue_inr)                                                      AS revenue,
       AVG(CASE WHEN turnaround_hrs > 48 THEN 1.0 ELSE 0.0 END)              AS sla_breach_pct,
       AVG(turnaround_hrs)                                                   AS avg_tat,
       100.0 * AVG(complaint)                                                AS complaints_per_100
FROM orders
GROUP BY 1
ORDER BY 1;
```

## 9. Power BI build

I can't produce a `.pbix` file here, so this is the build recipe. Reconcile your visuals against `data/weekly_kpi.csv` and `data/vendor_scorecard.csv` when you finish.

**Load:** Get Data > Text/CSV for `orders.csv` and `vendor_scorecard.csv`. In Power Query, set `Order_Date` to Date, then add a custom column:
`SLA_Breach = if [Turnaround_Hrs] > 48 then 1 else 0`

**Model:** rename the scorecard query `Vendors`. Create a `Calendar` table (Modeling > New table):

```DAX
Calendar =
ADDCOLUMNS (
    CALENDAR ( DATE ( 2025, 12, 29 ), DATE ( 2026, 6, 28 ) ),
    "Week Start", [Date] - WEEKDAY ( [Date], 3 )
)
```

Mark it as a date table. Relationships (single direction):
`Vendors[Vendor_ID] 1 -> * Orders[Vendor_ID]` and `Calendar[Date] 1 -> * Orders[Order_Date]`.

**Measures:**

```DAX
Orders = COUNTROWS ( Orders )
Revenue = SUM ( Orders[Revenue_INR] )
SLA Breach % = DIVIDE ( SUM ( Orders[SLA_Breach] ), [Orders] )
Avg TAT (hrs) = AVERAGE ( Orders[Turnaround_Hrs] )
Complaints per 100 = DIVIDE ( SUM ( Orders[Complaint] ), [Orders] ) * 100

Target SLA Breach % = 0.10
Target TAT (hrs) = 36
Target Complaints per 100 = 4

SLA Breach % LW =
CALCULATE ( [SLA Breach %], DATEADD ( 'Calendar'[Date], -7, DAY ) )

SLA Breach WoW (pp) = [SLA Breach %] - [SLA Breach % LW]

KPIs Off Target =
IF ( [SLA Breach %] > [Target SLA Breach %], 1, 0 )
    + IF ( [Avg TAT (hrs)] > [Target TAT (hrs)], 1, 0 )
    + IF ( [Complaints per 100] > [Target Complaints per 100], 1, 0 )

Weekly Status =
SWITCH ( [KPIs Off Target], 0, "On track", 1, "Watch", "ALERT" )

Cumulative Revenue % =
VAR CurrentRevenue = [Revenue]
VAR VendorRevenue =
    ADDCOLUMNS ( ALLSELECTED ( Vendors[Vendor_ID] ), "@Rev", [Revenue] )
VAR CumRevenue =
    SUMX ( FILTER ( VendorRevenue, [@Rev] >= CurrentRevenue ), [@Rev] )
VAR TotalRevenue = SUMX ( VendorRevenue, [@Rev] )
RETURN DIVIDE ( CumRevenue, TotalRevenue )

Pareto Class =
SWITCH (
    TRUE (),
    [Cumulative Revenue %] <= 0.80, "A",
    [Cumulative Revenue %] <= 0.95, "B",
    "C"
)

Revenue at Risk = CALCULATE ( [Revenue], Vendors[Performance_Band] = "Low" )
Revenue at Risk % = DIVIDE ( [Revenue at Risk], [Revenue] )
```

`Vendors[Value_Class]` and `Vendors[Performance_Band]` are static columns from Python and can be used in slicers and axes. `Pareto Class` is the dynamic version that responds to slicers, and it works in tables and conditional formatting but not as an axis.

**Pages**

1. **Executive Summary:** cards (Revenue, SLA Breach %, Avg TAT, Complaints per 100, Revenue at Risk %), weekly SLA breach line with a target reference line, class x band matrix, Category and City slicers.
2. **Vendor Scorecard:** table of Vendor, Orders, Revenue, SLA Breach %, Avg TAT, Complaints per 100, Composite Score, Band, Action. Add a colour scale on score, data bars on revenue, and red/green formatting on Band.
3. **Pareto:** Top-N (50 to 100) vendors as columns by revenue plus a line for `Cumulative Revenue %`, with a Value_Class slicer.
4. **Weekly Tracker:** weekly table (orders, revenue, breach %, WoW pp, status) with conditional formatting on Status, plus line charts for breach % and complaints per 100.

## 10. Likely interview questions

- **Why percentile ranks, not raw weighted metrics?** Metrics have different units and skews. Ranks put them on one scale and resist outliers. The cost is that ranks are relative: a vendor can score "Low" in a good cohort.
- **How did you pick the weights?** I assumed 40/30/30, with SLA breach weighted highest as the most direct service failure. They are inputs on the Assumptions sheet, and a real version would calibrate them with the business or against churn/repeat-order data.
- **Why is the data simulated, and is that a weakness?** It lets me control the ground truth (e.g. planted deteriorating vendors and a March slowdown) and check that the pipeline recovers it. The thresholds are assumptions, so I'd say so up front and swap in real data via the same pipeline.
- **How do you avoid flagging vendors on noise?** A minimum order count for scoring, and a minimum order count in the recent window. The recent-window flag is still a prompt to investigate, not a verdict, because the samples are small.
- **How did you validate the dashboard?** I reconciled the Excel formulas against an independent pandas implementation: 0 mismatches on band, class and action.
- **What would you do next?** Use real cost/margin data to rank vendors by profit rather than revenue, test whether breach rate predicts churn, and add category-specific SLAs.
