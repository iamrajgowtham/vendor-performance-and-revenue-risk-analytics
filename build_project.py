"""
Vendor Operations Intelligence Dashboard - end-to-end build script
===================================================================
Run:  python build_project.py

What it does
  1. Generates a SYNTHETIC but realistic dataset: 1,000 vendors, ~30K orders, 26 weeks.
  2. Computes the vendor scorecard, Pareto segmentation and weekly KPIs in pandas
     (this is the "source of truth" used to cross-check the Excel formulas).
  3. Exports CSVs in /data  (these are what Power BI loads).
  4. Builds a formula-driven Excel workbook (Dashboard, Scorecard, Pareto, Weekly_KPI,
     Assumptions, Orders, README). Change an input on 'Assumptions' and everything recalculates.

After running, recalculate the workbook once so cached values exist:
  python /mnt/skills/public/xlsx/scripts/recalc.py Vendor_Ops_Intelligence_Dashboard.xlsx 900
(or just open it in Excel - it recalculates on load).
"""
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference, ScatterChart, Series
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).parent
DATA = HERE / "data"
DATA.mkdir(exist_ok=True)

# ----------------------------------------------------------------------------
# 0. Parameters (the same values are written to the 'Assumptions' sheet)
# ----------------------------------------------------------------------------
SEED = 42
N_VENDORS = 1000
TARGET_ORDERS = 30000
N_WEEKS = 26
START = pd.Timestamp("2025-12-29")  # a Monday
SLA_HRS = 48
W_SLA, W_TAT, W_CMP = 0.40, 0.30, 0.30
LOW_CUT, TOP_CUT = 30, 70
MIN_ORDERS = 10
CLASS_A, CLASS_B = 0.80, 0.95
T_SLA, T_TAT, T_CMP = 0.10, 36, 4
RECENT_WEEKS, RECENT_MIN_ORDERS, DETERIORATION_PP = 6, 5, 0.15


# ----------------------------------------------------------------------------
# 1. Synthetic data generation
# ----------------------------------------------------------------------------
def generate():
    rng = np.random.default_rng(SEED)

    prefixes = ["Apex", "Bright", "Crown", "Delta", "Eagle", "Falcon", "Globe", "Harbor", "Iris", "Jade",
                "Kite", "Lotus", "Metro", "Nova", "Orbit", "Prime", "Quest", "Royal", "Summit", "Titan",
                "Unity", "Vista", "Wave", "Zenith", "Amber", "Blue", "Cedar", "Dawn", "Ember", "Frost",
                "Granite", "Horizon", "Indus", "Jupiter", "Kesari", "Lakshmi", "Maple", "Neel", "Oasis", "Pearl"]
    nouns = ["Cargo", "Fresh", "Home", "Style", "Tech", "Mart", "Hub", "Gear", "Works", "Source", "Link",
             "Direct", "Select", "Plus", "Point", "Square", "Basket", "Depot", "Line", "Supply", "Choice",
             "Edge", "Pulse", "Nest", "Bridge"]
    suffixes = ["Traders", "Enterprises", "Supplies", "Distributors"]
    combos = rng.choice(len(prefixes) * len(nouns) * len(suffixes), N_VENDORS, replace=False)
    names = [f"{prefixes[c // (len(nouns) * len(suffixes))]} "
             f"{nouns[(c // len(suffixes)) % len(nouns)]} {suffixes[c % len(suffixes)]}" for c in combos]

    cats = ["Electronics", "Home & Kitchen", "Fashion", "Grocery", "Beauty", "Furniture"]
    cat_p = [0.22, 0.20, 0.20, 0.18, 0.12, 0.08]
    cat_mult = {"Electronics": 1.00, "Home & Kitchen": 1.08, "Fashion": 0.95, "Grocery": 0.85,
                "Beauty": 0.92, "Furniture": 1.20}
    cities = ["Delhi NCR", "Mumbai", "Bengaluru", "Hyderabad", "Chennai", "Kolkata", "Pune", "Ahmedabad"]
    city_p = [0.20, 0.18, 0.17, 0.12, 0.10, 0.08, 0.08, 0.07]

    vendors = pd.DataFrame({
        "Vendor_ID": [f"V{i:04d}" for i in range(1, N_VENDORS + 1)],
        "Vendor_Name": names,
        "Category": rng.choice(cats, N_VENDORS, p=cat_p),
        "City": rng.choice(cities, N_VENDORS, p=city_p),
    })

    quality = rng.beta(4, 2.2, N_VENDORS)                # latent vendor quality (hidden from analysis)
    deteriorating = rng.random(N_VENDORS) < 0.04         # ~4% of vendors slip in the last weeks
    vol_w = rng.lognormal(0, 0.6, N_VENDORS)             # order-volume heterogeneity
    n_orders = np.maximum(MIN_ORDERS, rng.poisson(TARGET_ORDERS * vol_w / vol_w.sum()))
    aov = rng.lognormal(np.log(1500), 1.4, N_VENDORS)    # heavy-tailed order value -> Pareto shape

    vi = np.repeat(np.arange(N_VENDORS), n_orders)
    m = len(vi)
    day = rng.integers(0, 7 * N_WEEKS, m)
    week = day // 7

    q_eff = quality[vi] - 0.30 * (deteriorating[vi] & (week >= N_WEEKS - RECENT_WEEKS))
    q_eff = np.clip(q_eff, 0.02, 1.0)
    cat_arr = vendors["Category"].to_numpy()[vi]
    mult = np.array([cat_mult[c] for c in cat_arr])
    shock = np.where((week == 11) | (week == 12), 1.10, 1.0)   # a busy-season slowdown in the weekly trend
    tat = SLA_HRS * (0.55 + 0.40 * (1 - q_eff)) * mult * shock * rng.lognormal(0, 0.22, m)
    tat = np.round(np.maximum(tat, 2.0), 1)
    breach = tat > SLA_HRS
    complaint = rng.random(m) < (0.008 + 0.04 * (1 - q_eff) + 0.10 * breach)
    revenue = np.round(aov[vi] * rng.lognormal(0, 0.35, m), 2)

    orders = pd.DataFrame({
        "Vendor_ID": vendors["Vendor_ID"].to_numpy()[vi],
        "Order_Date": START + pd.to_timedelta(day, unit="D"),
        "Turnaround_Hrs": tat,
        "Revenue_INR": revenue,
        "Complaint": complaint.astype(int),
    }).sort_values(["Order_Date", "Vendor_ID"], kind="stable").reset_index(drop=True)
    orders.insert(0, "Order_ID", [f"ORD{i:06d}" for i in range(1, len(orders) + 1)])
    return vendors, orders


# ----------------------------------------------------------------------------
# 2. pandas analysis (source of truth for cross-checking the Excel formulas)
# ----------------------------------------------------------------------------
def pct_rank(s):
    """Same definition as Excel PERCENTRANK for values inside the array: (#values below x) / (n-1)."""
    return (s.rank(method="min") - 1) / (len(s) - 1)


def analyse(vendors, orders):
    o = orders.copy()
    o["Week_Start"] = o["Order_Date"] - pd.to_timedelta(o["Order_Date"].dt.weekday, unit="D")
    o["SLA_Breach"] = (o["Turnaround_Hrs"] > SLA_HRS).astype(int)

    g = o.groupby("Vendor_ID")
    sc = vendors.set_index("Vendor_ID").copy()
    sc["Orders"] = g.size()
    sc["Revenue_INR"] = g["Revenue_INR"].sum()
    sc["Avg_TAT_Hrs"] = g["Turnaround_Hrs"].mean()
    sc["SLA_Breach_Pct"] = g["SLA_Breach"].mean()
    sc["Complaints_per_100"] = g["Complaint"].mean() * 100

    sc["SLA_Score"] = 100 * (1 - pct_rank(sc["SLA_Breach_Pct"]))
    sc["TAT_Score"] = 100 * (1 - pct_rank(sc["Avg_TAT_Hrs"]))
    sc["Complaint_Score"] = 100 * (1 - pct_rank(sc["Complaints_per_100"]))
    sc["Composite_Score"] = W_SLA * sc["SLA_Score"] + W_TAT * sc["TAT_Score"] + W_CMP * sc["Complaint_Score"]
    sc["Performance_Band"] = np.where(sc["Orders"] < MIN_ORDERS, "Insufficient data",
                              np.where(sc["Composite_Score"] >= TOP_CUT, "Top",
                              np.where(sc["Composite_Score"] < LOW_CUT, "Low", "Mid")))

    total_rev = sc["Revenue_INR"].sum()
    desc = sc["Revenue_INR"].sort_values(ascending=False)
    cum = desc.cumsum() / total_rev
    sc["Cum_Revenue_Share"] = cum.reindex(sc.index)
    sc["Value_Class"] = np.where(sc["Cum_Revenue_Share"] <= CLASS_A, "A",
                         np.where(sc["Cum_Revenue_Share"] <= CLASS_B, "B", "C"))

    last_day = o["Order_Date"].max()
    recent_start = last_day - pd.Timedelta(days=7 * RECENT_WEEKS - 1)
    rec = o[o["Order_Date"] >= recent_start].groupby("Vendor_ID")
    sc["Recent_Orders"] = rec.size().reindex(sc.index).fillna(0).astype(int)
    sc["Recent_SLA_Breach_Pct"] = rec["SLA_Breach"].mean().reindex(sc.index).fillna(0)
    sc["Trend_Flag"] = np.where((sc["Recent_Orders"] >= RECENT_MIN_ORDERS) &
                                (sc["Recent_SLA_Breach_Pct"] - sc["SLA_Breach_Pct"] >= DETERIORATION_PP),
                                "Deteriorating", "")

    def action(r):
        b, c = r["Performance_Band"], r["Value_Class"]
        if b == "Insufficient data": return "Collect more data"
        if b == "Low": return {"A": "Escalate - high revenue at risk", "B": "Improvement plan (SLA review)",
                               "C": "Review for offboarding"}[c]
        if b == "Top": return "Nurture - grow volume" if c == "C" else "Strategic partner - protect & grow"
        return "Monitor"
    sc["Recommended_Action"] = sc.apply(action, axis=1)
    sc["Revenue_at_Risk_INR"] = np.where(sc["Performance_Band"] == "Low", sc["Revenue_INR"], 0.0)

    wk = o.groupby("Week_Start").agg(Orders=("Order_ID", "size"), Revenue_INR=("Revenue_INR", "sum"),
                                     SLA_Breach_Pct=("SLA_Breach", "mean"), Avg_TAT_Hrs=("Turnaround_Hrs", "mean"),
                                     Complaints_per_100=("Complaint", lambda s: s.mean() * 100)).reset_index()
    wk["Revenue_WoW_Pct"] = wk["Revenue_INR"].pct_change()
    wk["SLA_Breach_WoW_pp"] = wk["SLA_Breach_Pct"].diff()
    wk["KPIs_Off_Target"] = ((wk["SLA_Breach_Pct"] > T_SLA).astype(int) + (wk["Avg_TAT_Hrs"] > T_TAT).astype(int)
                             + (wk["Complaints_per_100"] > T_CMP).astype(int))
    wk["Status"] = np.where(wk["KPIs_Off_Target"] == 0, "On track", np.where(wk["KPIs_Off_Target"] == 1, "Watch", "ALERT"))
    return sc.reset_index(), wk


# ----------------------------------------------------------------------------
# 3. Excel workbook (formula-driven)
# ----------------------------------------------------------------------------
FONT = "Arial"
HDR_FILL = PatternFill("solid", fgColor="1F3864")
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")
KPI_FILL = PatternFill("solid", fgColor="DEEAF6")
HDR_FONT = Font(name=FONT, size=10, bold=True, color="FFFFFF")
BLUE = Font(name=FONT, size=10, color="0000FF")
BOLD = Font(name=FONT, size=10, bold=True)
TITLE = Font(name=FONT, size=14, bold=True, color="1F3864")
NOTE = Font(name=FONT, size=9, italic=True, color="595959")


def header(ws, row, labels, col=1):
    for i, lab in enumerate(labels):
        c = ws.cell(row=row, column=col + i, value=lab)
        c.font, c.fill = HDR_FONT, HDR_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def widths(ws, spec):
    for col, w in spec.items():
        ws.column_dimensions[col].width = w


def build_workbook(vendors, orders, path):
    wb = Workbook()
    wb._named_styles["Normal"].font = Font(name=FONT, size=10)

    n_ord = len(orders)
    OL = n_ord + 1 + 5000                       # last order row covered by formulas (5,000 rows of headroom)
    VL = N_VENDORS + 1                          # last vendor row on Scorecard
    O = lambda col: f"Orders!${col}$2:${col}${OL}"
    S = lambda col: f"Scorecard!${col}$2:${col}${VL}"

    ws_readme = wb.active; ws_readme.title = "README"
    ws_dash = wb.create_sheet("Dashboard")
    ws_sc = wb.create_sheet("Scorecard")
    ws_par = wb.create_sheet("Pareto")
    ws_wk = wb.create_sheet("Weekly_KPI")
    ws_as = wb.create_sheet("Assumptions")
    ws_or = wb.create_sheet("Orders")

    # ---------------- Assumptions ----------------
    ws = ws_as
    ws["A1"] = "Assumptions & thresholds"; ws["A1"].font = TITLE
    ws["A2"] = "Blue cells on yellow are inputs. Change them and every sheet recalculates."; ws["A2"].font = NOTE
    header(ws, 4, ["Parameter", "Value", "Notes"])
    rows = [
        (5, "SLA threshold (hrs)", SLA_HRS, "0", "An order breaches SLA if turnaround exceeds this. Assumed value."),
        (6, "Weight - SLA breach %", W_SLA, "0%", "Share of composite score. Weights must total 100%."),
        (7, "Weight - Avg turnaround", W_TAT, "0%", ""),
        (8, "Weight - Complaints per 100 orders", W_CMP, "0%", ""),
        (9, "Weights check", "=SUM(B6:B8)", "0%", "Should read 100%."),
        (10, "Low-performer cut-off (score below)", LOW_CUT, "0", "Composite score < this => 'Low' band."),
        (11, "Top-performer cut-off (score at/above)", TOP_CUT, "0", "Composite score >= this => 'Top' band."),
        (12, "Min orders to score a vendor", MIN_ORDERS, "0", "Fewer orders => 'Insufficient data'."),
        (13, "Pareto class A cut-off (cum. revenue)", CLASS_A, "0%", "Vendors up to this cumulative revenue share = class A."),
        (14, "Pareto class B cut-off (cum. revenue)", CLASS_B, "0%", "Next tranche = class B; remainder = class C."),
        (15, "Target - weekly SLA breach %", T_SLA, "0%", "Weekly KPI alert threshold. Assumed value."),
        (16, "Target - weekly avg turnaround (hrs)", T_TAT, "0", "Assumed value."),
        (17, "Target - weekly complaints per 100 orders", T_CMP, "0.0", "Assumed value."),
        (18, "Recent window (weeks)", RECENT_WEEKS, "0", "Window used to spot deteriorating vendors."),
        (19, "Recent window start date", f"=MAX({O('C')})-7*B18+1", "dd-mmm-yyyy", "Calculated from the last order date."),
        (20, "Min orders in recent window", RECENT_MIN_ORDERS, "0", "Avoids flagging vendors on tiny samples."),
        (21, "Deterioration trigger (pp rise in breach %)", DETERIORATION_PP, "0%", "Recent breach % minus overall breach % >= this => 'Deteriorating'."),
    ]
    for r, label, val, fmt, note in rows:
        ws.cell(r, 1, label)
        c = ws.cell(r, 2, val); c.number_format = fmt
        if not (isinstance(val, str) and val.startswith("=")):
            c.font, c.fill = BLUE, INPUT_FILL
        ws.cell(r, 3, note).font = NOTE
    widths(ws, {"A": 46, "B": 16, "C": 80})

    # ---------------- Orders (raw data) ----------------
    ws = ws_or
    header(ws, 1, ["Order_ID", "Vendor_ID", "Order_Date", "Week_Start", "Turnaround_Hrs", "Revenue_INR", "Complaint", "SLA_Breach"])
    for i, r in enumerate(orders.itertuples(index=False), start=2):
        ws.cell(i, 1, r.Order_ID); ws.cell(i, 2, r.Vendor_ID)
        ws.cell(i, 3, r.Order_Date.to_pydatetime()).number_format = "dd-mmm-yyyy"
        ws.cell(i, 4, f"=C{i}-WEEKDAY(C{i},3)").number_format = "dd-mmm-yyyy"
        ws.cell(i, 5, r.Turnaround_Hrs).number_format = "0.0"
        ws.cell(i, 6, r.Revenue_INR).number_format = "#,##0.00"
        ws.cell(i, 7, int(r.Complaint))
        ws.cell(i, 8, f"=IF(E{i}>Assumptions!$B$5,1,0)")
    ws.freeze_panes = "A2"
    widths(ws, {"A": 12, "B": 11, "C": 13, "D": 13, "E": 15, "F": 14, "G": 11, "H": 11})

    # ---------------- Scorecard ----------------
    ws = ws_sc
    cols = ["Vendor_ID", "Vendor_Name", "Category", "City", "Orders", "Revenue_INR", "Avg_TAT_Hrs", "SLA_Breach_Pct",
            "Complaints_per_100", "SLA_Score", "TAT_Score", "Complaint_Score", "Composite_Score", "Performance_Band",
            "Cum_Revenue_Share", "Value_Class", "Recent_Orders", "Recent_SLA_Breach_Pct", "Trend_Flag",
            "Recommended_Action", "Revenue_at_Risk_INR"]
    header(ws, 1, cols)
    A = "Assumptions!"
    for i, v in enumerate(vendors.itertuples(index=False), start=2):
        ws.cell(i, 1, v.Vendor_ID); ws.cell(i, 2, v.Vendor_Name); ws.cell(i, 3, v.Category); ws.cell(i, 4, v.City)
        f = {
            5: f"=COUNTIFS({O('B')},$A{i})",
            6: f"=SUMIFS({O('F')},{O('B')},$A{i})",
            7: f"=IFERROR(AVERAGEIFS({O('E')},{O('B')},$A{i}),0)",
            8: f"=IF(E{i}=0,0,SUMIFS({O('H')},{O('B')},$A{i})/E{i})",
            9: f"=IF(E{i}=0,0,SUMIFS({O('G')},{O('B')},$A{i})/E{i}*100)",
            10: f"=100*(1-PERCENTRANK($H$2:$H${VL},H{i},6))",
            11: f"=100*(1-PERCENTRANK($G$2:$G${VL},G{i},6))",
            12: f"=100*(1-PERCENTRANK($I$2:$I${VL},I{i},6))",
            13: f"={A}$B$6*J{i}+{A}$B$7*K{i}+{A}$B$8*L{i}",
            14: f'=IF(E{i}<{A}$B$12,"Insufficient data",IF(M{i}>={A}$B$11,"Top",IF(M{i}<{A}$B$10,"Low","Mid")))',
            15: f'=SUMIF($F$2:$F${VL},">="&F{i})/SUM($F$2:$F${VL})',
            16: f'=IF(O{i}<={A}$B$13,"A",IF(O{i}<={A}$B$14,"B","C"))',
            17: f'=COUNTIFS({O("B")},$A{i},{O("C")},">="&{A}$B$19)',
            18: f'=IF(Q{i}=0,0,SUMIFS({O("H")},{O("B")},$A{i},{O("C")},">="&{A}$B$19)/Q{i})',
            19: f'=IF(AND(Q{i}>={A}$B$20,R{i}-H{i}>={A}$B$21),"Deteriorating","")',
            20: (f'=IF(N{i}="Insufficient data","Collect more data",IF(N{i}="Low",'
                 f'IF(P{i}="A","Escalate - high revenue at risk",IF(P{i}="B","Improvement plan (SLA review)","Review for offboarding")),'
                 f'IF(N{i}="Top",IF(P{i}="C","Nurture - grow volume","Strategic partner - protect & grow"),"Monitor")))'),
            21: f'=IF(N{i}="Low",F{i},0)',
        }
        for col, formula in f.items():
            ws.cell(i, col, formula)
        for col, fmt in {6: "#,##0", 7: "0.0", 8: "0.0%", 9: "0.0", 10: "0.0", 11: "0.0", 12: "0.0", 13: "0.0",
                         15: "0.0%", 18: "0.0%", 21: "#,##0"}.items():
            ws.cell(i, col).number_format = fmt
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = f"A1:U{VL}"
    ws.row_dimensions[1].height = 32
    widths(ws, {"A": 10, "B": 26, "C": 15, "D": 12, "E": 8, "F": 13, "G": 11, "H": 11, "I": 12, "J": 9, "K": 9, "L": 11,
                "M": 11, "N": 15, "O": 12, "P": 8, "Q": 9, "R": 12, "S": 14, "T": 33, "U": 15})
    red = PatternFill("solid", bgColor="F8CBAD", fgColor="F8CBAD")
    green = PatternFill("solid", bgColor="C6E0B4", fgColor="C6E0B4")
    amber = PatternFill("solid", bgColor="FFE699", fgColor="FFE699")
    ws.conditional_formatting.add(f"N2:N{VL}", CellIsRule(operator="equal", formula=['"Low"'], fill=red))
    ws.conditional_formatting.add(f"N2:N{VL}", CellIsRule(operator="equal", formula=['"Top"'], fill=green))
    ws.conditional_formatting.add(f"S2:S{VL}", CellIsRule(operator="equal", formula=['"Deteriorating"'], fill=amber))

    # ---------------- Pareto ----------------
    ws = ws_par
    header(ws, 1, ["Vendor_Rank", "Vendor_ID", "Revenue_INR", "Cum_Revenue_Pct", "Cum_Vendor_Pct", "Value_Class"])
    ws["H1"] = "Total revenue (INR)"; ws["H1"].font = BOLD
    ws["H2"] = f"=SUM({S('F')})"; ws["H2"].number_format = "#,##0"
    for k in range(1, N_VENDORS + 1):
        r = k + 1
        ws.cell(r, 1, k)
        ws.cell(r, 2, f"=INDEX({S('A')},MATCH(C{r},{S('F')},0))")
        ws.cell(r, 3, f"=LARGE({S('F')},A{r})").number_format = "#,##0"
        ws.cell(r, 4, f"=C{r}/$H$2" if k == 1 else f"=D{r-1}+C{r}/$H$2").number_format = "0.0%"
        ws.cell(r, 5, f"=A{r}/COUNT({S('F')})").number_format = "0.0%"
        ws.cell(r, 6, f"=INDEX({S('P')},MATCH(B{r},{S('A')},0))")
    ws.freeze_panes = "A2"
    widths(ws, {"A": 12, "B": 11, "C": 15, "D": 16, "E": 15, "F": 12, "H": 20})
    sc_chart = ScatterChart()
    sc_chart.title = "Pareto curve: cumulative revenue vs cumulative vendors"
    sc_chart.x_axis.title = "Cumulative % of vendors (ranked by revenue)"
    sc_chart.y_axis.title = "Cumulative % of revenue"
    sc_chart.x_axis.number_format = "0%"; sc_chart.y_axis.number_format = "0%"
    sc_chart.x_axis.delete = False; sc_chart.y_axis.delete = False
    s = Series(Reference(ws, min_col=4, min_row=2, max_row=VL), Reference(ws, min_col=5, min_row=2, max_row=VL),
               title="Cumulative revenue %")
    s.marker.symbol = "none"; s.smooth = False
    sc_chart.series.append(s)
    sc_chart.legend = None; sc_chart.height, sc_chart.width = 9, 17
    ws.add_chart(sc_chart, "H5")

    # ---------------- Weekly_KPI ----------------
    ws = ws_wk
    ws["A1"] = "Weekly KPI tracker"; ws["A1"].font = TITLE
    ws["A2"] = ("Rows are driven by the Orders sheet. To add a week: paste new orders under the last Orders row, "
                "fill down Week_Start and SLA_Breach, then copy the last row of this table down one row."); ws["A2"].font = NOTE
    header(ws, 3, ["Week_Start", "Orders", "Revenue_INR", "SLA_Breach_Pct", "Avg_TAT_Hrs", "Complaints_per_100",
                   "Revenue_WoW_Pct", "SLA_Breach_WoW_pp", "KPIs_Off_Target", "Status"])
    ws.row_dimensions[3].height = 32
    first, last = 4, 3 + N_WEEKS
    for r in range(first, last + 1):
        ws.cell(r, 1, f"=MIN({O('C')})-WEEKDAY(MIN({O('C')}),3)" if r == first else f"=A{r-1}+7").number_format = "dd-mmm-yy"
        ws.cell(r, 2, f"=COUNTIFS({O('D')},$A{r})")
        ws.cell(r, 3, f"=SUMIFS({O('F')},{O('D')},$A{r})").number_format = "#,##0"
        ws.cell(r, 4, f"=IF(B{r}=0,0,SUMIFS({O('H')},{O('D')},$A{r})/B{r})").number_format = "0.0%"
        ws.cell(r, 5, f"=IFERROR(AVERAGEIFS({O('E')},{O('D')},$A{r}),0)").number_format = "0.0"
        ws.cell(r, 6, f"=IF(B{r}=0,0,SUMIFS({O('G')},{O('D')},$A{r})/B{r}*100)").number_format = "0.0"
        if r == first:
            ws.cell(r, 7, "n/a"); ws.cell(r, 8, "n/a")
        else:
            ws.cell(r, 7, f"=C{r}/C{r-1}-1").number_format = "0.0%"
            ws.cell(r, 8, f"=D{r}-D{r-1}").number_format = "0.0%"
        ws.cell(r, 9, f"=(D{r}>{A}$B$15)+(E{r}>{A}$B$16)+(F{r}>{A}$B$17)")
        ws.cell(r, 10, f'=IF(I{r}=0,"On track",IF(I{r}=1,"Watch","ALERT"))')
    ws.freeze_panes = "B4"
    widths(ws, {"A": 12, "B": 9, "C": 14, "D": 13, "E": 12, "F": 14, "G": 13, "H": 14, "I": 12, "J": 10})
    ws.conditional_formatting.add(f"J{first}:J{last}", CellIsRule(operator="equal", formula=['"ALERT"'], fill=red))
    ws.conditional_formatting.add(f"J{first}:J{last}", CellIsRule(operator="equal", formula=['"Watch"'], fill=amber))
    ws.conditional_formatting.add(f"J{first}:J{last}", CellIsRule(operator="equal", formula=['"On track"'], fill=green))
    for col, title, fmt, anchor in [(4, "Weekly SLA breach %", "0%", "L3"), (6, "Weekly complaints per 100 orders", "0.0", "L20")]:
        lc = LineChart(); lc.title = title
        lc.add_data(Reference(ws, min_col=col, min_row=3, max_row=last), titles_from_data=True)
        lc.set_categories(Reference(ws, min_col=1, min_row=first, max_row=last))
        lc.y_axis.number_format = fmt; lc.x_axis.number_format = "dd-mmm"
        lc.x_axis.delete = False; lc.y_axis.delete = False
        lc.legend = None; lc.height, lc.width = 7.5, 16
        ws.add_chart(lc, anchor)

    # ---------------- Dashboard ----------------
    ws = ws_dash
    ws["A1"] = "Vendor Operations Intelligence Dashboard"; ws["A1"].font = TITLE
    ws["A2"] = ("Synthetic dataset: 1,000 vendors, 26 weeks of orders. All figures are live formulas "
                "on the Scorecard / Weekly_KPI sheets."); ws["A2"].font = NOTE
    header(ws, 4, ["Headline KPI", "Value"], col=1)
    header(ws, 4, ["Segmentation KPI", "Value"], col=4)
    left = [
        ("Active vendors", f"=COUNTA({S('A')})", "#,##0"),
        ("Orders", f"=COUNT({O('E')})", "#,##0"),
        ("Revenue (INR Cr)", f"=SUM({S('F')})/10000000", "0.00"),
        ("SLA breach %", f"=SUM({O('H')})/COUNT({O('E')})", "0.0%"),
        ("Avg turnaround (hrs)", f"=AVERAGE({O('E')})", "0.0"),
        ("Complaints per 100 orders", f"=SUM({O('G')})/COUNT({O('E')})*100", "0.0"),
    ]
    right = [
        ("Class A vendors (drive Pareto revenue cut-off)", f'=COUNTIF({S("P")},"A")', "#,##0"),
        ("Class A as % of vendors", f'=COUNTIF({S("P")},"A")/COUNTA({S("A")})', "0.0%"),
        ("Low-performing vendors", f'=COUNTIF({S("N")},"Low")', "#,##0"),
        ("Revenue at risk - Low band (INR Cr)", f"=SUM({S('U')})/10000000", "0.00"),
        ("Revenue at risk (% of total)", f"=SUM({S('U')})/SUM({S('F')})", "0.0%"),
        ("Deteriorating vendors (recent window)", f'=COUNTIF({S("S")},"Deteriorating")', "#,##0"),
    ]
    for k, (lab, fml, fmt) in enumerate(left):
        ws.cell(5 + k, 1, lab); c = ws.cell(5 + k, 2, fml); c.number_format = fmt; c.font = BOLD; c.fill = KPI_FILL
    for k, (lab, fml, fmt) in enumerate(right):
        ws.cell(5 + k, 4, lab); c = ws.cell(5 + k, 5, fml); c.number_format = fmt; c.font = BOLD; c.fill = KPI_FILL

    bands = ["Top", "Mid", "Low", "Insufficient data"]
    ws["A13"] = "Vendor count: value class x performance band"; ws["A13"].font = BOLD
    header(ws, 14, ["Value class"] + bands + ["Total"])
    ws["A20"] = "Revenue (INR Cr): value class x performance band"; ws["A20"].font = BOLD
    header(ws, 21, ["Value class"] + bands + ["Total"])
    for k, cl in enumerate(["A", "B", "C"]):
        r1, r2 = 15 + k, 22 + k
        ws.cell(r1, 1, cl); ws.cell(r2, 1, cl)
        for j in range(4):
            col = get_column_letter(2 + j)
            ws.cell(r1, 2 + j, f"=COUNTIFS({S('P')},$A{r1},{S('N')},{col}$14)")
            ws.cell(r2, 2 + j, f"=SUMIFS({S('F')},{S('P')},$A{r2},{S('N')},{col}$21)/10000000").number_format = "0.00"
        ws.cell(r1, 6, f"=SUM(B{r1}:E{r1})").font = BOLD
        ws.cell(r2, 6, f"=SUM(B{r2}:E{r2})").font = BOLD; ws.cell(r2, 6).number_format = "0.00"
    ws.cell(18, 1, "Total").font = BOLD; ws.cell(25, 1, "Total").font = BOLD
    for j in range(5):
        col = get_column_letter(2 + j)
        ws.cell(18, 2 + j, f"=SUM({col}15:{col}17)").font = BOLD
        c = ws.cell(25, 2 + j, f"=SUM({col}22:{col}24)"); c.font = BOLD; c.number_format = "0.00"

    ws["A28"] = "Top 10 vendors by revenue at risk (Low band) - fix these first"; ws["A28"].font = BOLD
    header(ws, 29, ["Rank", "Vendor_ID", "Vendor_Name", "Category", "Value class", "Revenue at risk (INR)",
                    "Composite score", "SLA breach %", "Complaints / 100", "Recommended action"])
    ws.row_dimensions[29].height = 30
    for k in range(1, 11):
        r = 29 + k
        ws.cell(r, 1, k)
        ws.cell(r, 6, f"=LARGE({S('U')},A{r})").number_format = "#,##0"
        mt = f"MATCH($F{r},{S('U')},0)"
        for col, src, fmt in [(2, "A", None), (3, "B", None), (4, "C", None), (5, "P", None), (7, "M", "0.0"),
                              (8, "H", "0.0%"), (9, "I", "0.0"), (10, "T", None)]:
            c = ws.cell(r, col, f"=INDEX({S(src)},{mt})")
            if fmt: c.number_format = fmt
    widths(ws, {"A": 42, "B": 14, "C": 26, "D": 44, "E": 16, "F": 20, "G": 15, "H": 13, "I": 15, "J": 34})

    bc = BarChart(); bc.type = "col"; bc.grouping = "clustered"
    bc.title = "Revenue (INR Cr) by performance band and value class"
    bc.add_data(Reference(ws, min_col=1, max_col=4, min_row=22, max_row=24), from_rows=True, titles_from_data=True)
    bc.set_categories(Reference(ws, min_col=2, max_col=4, min_row=21))
    bc.x_axis.delete = False; bc.y_axis.delete = False
    bc.height, bc.width = 8, 15
    ws.add_chart(bc, "H13")

    # ---------------- README ----------------
    ws = ws_readme
    lines = [
        ("Vendor Operations Intelligence Dashboard", TITLE),
        ("Synthetic-data analytics project: vendor scorecard, Pareto segmentation and weekly KPI tracking for 1,000 vendors.", NOTE),
        ("", None),
        ("Sheets", BOLD),
        ("Dashboard    - headline KPIs, value-class x performance-band matrix, top-10 revenue-at-risk vendors.", None),
        ("Scorecard    - one row per vendor: orders, revenue, turnaround, SLA breach %, complaints, composite score, band, class, action.", None),
        ("Pareto       - vendors ranked by revenue with cumulative revenue % and the Pareto curve.", None),
        ("Weekly_KPI   - weekly orders, revenue, breach %, turnaround, complaints, WoW change and target status.", None),
        ("Assumptions  - every threshold, weight and target (blue cells are inputs).", None),
        ("Orders       - raw order-level data (synthetic).", None),
        ("", None),
        ("Method", BOLD),
        ("1. Composite score = weighted average of three percentile-rank scores (SLA breach %, avg turnaround, complaints per 100); 100 = best.", None),
        ("2. Bands: Top (score >= 70), Mid, Low (score < 30); vendors under the minimum order count are 'Insufficient data'.", None),
        ("3. Pareto class: vendors ranked by revenue; A = first 80% of cumulative revenue, B = next 15%, C = last 5%.", None),
        ("4. Recommended action comes from the value class x band grid (e.g. class A + Low band = 'Escalate - high revenue at risk').", None),
        ("5. 'Deteriorating' = recent-window breach % exceeds overall breach % by the trigger on Assumptions.", None),
        ("", None),
        ("Caveats", BOLD),
        ("Data is simulated; SLA, targets and cut-offs are assumptions. Recent-window flags rest on small samples - treat them as prompts to investigate.", None),
    ]
    for i, (text, font) in enumerate(lines, start=1):
        c = ws.cell(i, 1, text)
        if font: c.font = font
    ws.column_dimensions["A"].width = 140

    wb.save(path)


# ----------------------------------------------------------------------------
if __name__ == "__main__":
    vendors, orders = generate()
    scorecard, weekly = analyse(vendors, orders)

    orders.to_csv(DATA / "orders.csv", index=False)
    vendors.to_csv(DATA / "vendors.csv", index=False)
    scorecard.to_csv(DATA / "vendor_scorecard.csv", index=False)
    weekly.to_csv(DATA / "weekly_kpi.csv", index=False)

    build_workbook(vendors, orders, HERE / "Vendor_Ops_Intelligence_Dashboard.xlsx")

    top20 = scorecard.sort_values("Revenue_INR", ascending=False).head(int(0.2 * len(scorecard)))
    print(f"orders={len(orders):,}  vendors={len(vendors):,}")
    print(f"overall SLA breach={orders['Turnaround_Hrs'].gt(SLA_HRS).mean():.1%}  "
          f"avg TAT={orders['Turnaround_Hrs'].mean():.1f}h  complaints/100={orders['Complaint'].mean()*100:.1f}")
    print(f"top 20% vendors revenue share={top20['Revenue_INR'].sum()/scorecard['Revenue_INR'].sum():.1%}")
    print(scorecard["Performance_Band"].value_counts().to_dict())
    print(scorecard["Value_Class"].value_counts().to_dict())
    print("deteriorating:", (scorecard["Trend_Flag"] == "Deteriorating").sum())
    print(weekly[["Week_Start", "Orders", "SLA_Breach_Pct", "Avg_TAT_Hrs", "Complaints_per_100", "Status"]].to_string())
