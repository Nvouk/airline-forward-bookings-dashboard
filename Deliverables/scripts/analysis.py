"""
Airline - Forward-looking commercial view.
Data preparation + KPI engine (Python equivalent of the Power Query / DAX logic in the PBIP).

Run:  python analysis.py   -> writes ../Forward_Model.xlsx
"""
from pathlib import Path
import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parents[2]          # folder with the raw datasets
OUT = Path(__file__).resolve().parents[1]           # Deliverables/

MONTHS = ["M1", "M2", "M3", "M4", "M5", "M6"]
MARKETS = ["D1", "D2", "D3", "D4", "D5", "I1", "I2", "I3", "I4", "I5"]
CAT_ORDER = ["Business", "Hi Eco", "Mid Eco", "Lo Eco", "Special", "Groups"]
FLOW_MAP = {  # DS3 labels -> DS2 codes (conformed Pax Flow dimension)
    "Dom Dir": "D", "Dom-Dom": "DD", "Dom-Int": "DI", "Int-Dom": "ID", "Int Dir": "I", "Int-Int": "II"}
FLOW_DESC = {
    "D": "Domestic direct", "DD": "Domestic-Domestic connection", "DI": "Domestic-International connection",
    "ID": "International-Domestic connection", "I": "International direct", "II": "International-International connection"}


# ----------------------------------------------------------------------------- load
def load():
    fwd = pd.read_excel(ROOT / "Dataset 1_Forward.xlsx").rename(columns={
        "Last_30_days_RevPax": "Last_30_days_Rev"})          # column holds revenue, not rev/pax
    flows = pd.read_excel(ROOT / "Dataset 2_Pax flows.xlsx")
    cls = pd.read_excel(ROOT / "Dataset 3_Bookings per class.xlsx")
    post = pd.read_excel(ROOT / "Dataset 4_Post.xlsx")
    cls["Pax Flow"] = cls["Pax Flow"].map(FLOW_MAP)
    return fwd, flows, cls, post


# ----------------------------------------------------------------------------- star schema
def star(fwd, flows, cls, post):
    routes = fwd[["Route", "Market", "Dom/Int"]].drop_duplicates().copy()
    routes["Direction"] = routes["Route"].str.split("_").str[1].map({"out": "Outbound", "in": "Inbound"})
    routes = routes.sort_values(["Dom/Int", "Market", "Direction"]).reset_index(drop=True)
    dim_month = pd.DataFrame({"Month": MONTHS, "MonthSort": range(1, 7)})
    dim_flow = pd.DataFrame({"Pax Flow": list(FLOW_DESC), "Pax Flow Desc": list(FLOW_DESC.values()),
                             "Pax Type": ["Direct", "Connected", "Connected", "Connected", "Direct", "Connected"]})
    dim_class = cls[["Class", "Class Category"]].drop_duplicates().copy()
    dim_class["ClassNo"] = dim_class["Class"].str[1:].astype(int)
    dim_class["CategorySort"] = dim_class["Class Category"].map({c: i for i, c in enumerate(CAT_ORDER, 1)})
    dim_class = dim_class.sort_values("ClassNo").reset_index(drop=True)

    f_fwd = fwd.drop(columns=["Dom/Int", "Market"])
    f_post = post.drop(columns=["Dom/Int", "Market", "Year"])
    f_flow = flows[["Route", "Pax Flow", "Year", "Month", "Pax", "Rev"]]
    f_cls = cls[["Route", "Pax Flow", "Year", "Month", "Class", "Pax"]]
    return dict(DimRoute=routes, DimMonth=dim_month, DimPaxFlow=dim_flow, DimClass=dim_class,
                FactForward=f_fwd, FactFinalLY=f_post, FactPaxFlow=f_flow, FactClassBookings=f_cls)


# ----------------------------------------------------------------------------- base grain (route x month)
def base_grain(fwd, post, cls):
    v = ["Flights", "Capacity", "Pax", "Rev", "Last_7_days_Pax", "Last_7_days_Rev",
         "Last_30_days_Pax", "Last_30_days_Rev"]
    y = fwd[fwd.Year == "Y"].set_index(["Route", "Month"])[v].add_suffix("_Y")
    p = fwd[fwd.Year == "Y-1"].set_index(["Route", "Month"])[v].add_suffix("_LY")
    f = post.set_index(["Route", "Month"])[["Pax", "Rev"]].rename(columns={"Pax": "FinPax_LY", "Rev": "FinRev_LY"})
    g = (cls[cls["Class"] == "F6"].groupby(["Route", "Month", "Year"])["Pax"].sum().unstack("Year")
         .rename(columns={"Y": "GrpPax_Y", "Y-1": "GrpFinPax_LY"}))
    b = y.join(p).join(f).join(g).fillna(0).reset_index()
    b = b.merge(fwd[["Route", "Market", "Dom/Int"]].drop_duplicates(), on="Route")
    b["Direction"] = np.where(b.Route.str.endswith("_out"), "Outbound", "Inbound")
    # --- indicative projection: additive remaining pickup, scaled by capacity change, capped at seats
    b["ProjPax_Y"], b["ProjRev_Y"] = project(b)
    return b


def kpis(b, by):
    """Aggregate the route x month grain to any level and compute ratio KPIs (ratios of sums)."""
    num = b.select_dtypes("number").columns
    a = b.groupby(by)[list(num)].sum() if by else b[num].sum().to_frame().T
    out = pd.DataFrame(index=a.index)
    out["Seats Y"] = a.Capacity_Y
    out["Seats YoY %"] = (a.Capacity_Y / a.Capacity_LY - 1) * 100
    out["OTB Pax Y"] = a.Pax_Y
    out["OTB Pax LY"] = a.Pax_LY
    out["OTB Pax YoY %"] = (a.Pax_Y / a.Pax_LY - 1) * 100
    out["OTB Rev Y"] = a.Rev_Y
    out["OTB Rev YoY %"] = (a.Rev_Y / a.Rev_LY - 1) * 100
    out["OTB LF Y %"] = a.Pax_Y / a.Capacity_Y * 100
    out["OTB LF LY %"] = a.Pax_LY / a.Capacity_LY * 100
    out["OTB LF Δ pp"] = out["OTB LF Y %"] - out["OTB LF LY %"]
    out["Yield Y"] = a.Rev_Y / a.Pax_Y
    out["Yield LY"] = a.Rev_LY / a.Pax_LY
    out["Yield YoY %"] = (out["Yield Y"] / out["Yield LY"] - 1) * 100
    out["Rev/Seat YoY %"] = ((a.Rev_Y / a.Capacity_Y) / (a.Rev_LY / a.Capacity_LY) - 1) * 100
    out["Pace 7d YoY %"] = (a.Last_7_days_Pax_Y / a.Last_7_days_Pax_LY.replace(0, np.nan) - 1) * 100
    out["Pace 30d YoY %"] = (a.Last_30_days_Pax_Y / a.Last_30_days_Pax_LY.replace(0, np.nan) - 1) * 100
    out["Pickup Yield 30d Y"] = a.Last_30_days_Rev_Y / a.Last_30_days_Pax_Y.replace(0, np.nan)
    out["Pickup Yield 30d YoY %"] = (out["Pickup Yield 30d Y"] /
                                     (a.Last_30_days_Rev_LY / a.Last_30_days_Pax_LY.replace(0, np.nan)) - 1) * 100
    out["Booking Maturity LY %"] = a.Pax_LY / a.FinPax_LY * 100
    out["Group Share OTB %"] = a.GrpPax_Y / a.Pax_Y * 100
    out["Group Share LY Final %"] = a.GrpFinPax_LY / a.FinPax_LY * 100
    out["Groups booked vs LY final %"] = a.GrpPax_Y / a.GrpFinPax_LY.replace(0, np.nan) * 100
    # lead vs LY, rebuilt at three dates from DS1 (assumes 7/30-day pickup is net of cancellations)
    for lab, w in [("30d ago", "Last_30_days_Pax"), ("7d ago", "Last_7_days_Pax")]:
        y, l = a.Pax_Y - a[f"{w}_Y"], a.Pax_LY - a[f"{w}_LY"]
        out[f"Lead {lab} pax"] = y - l
        out[f"Lead {lab} %"] = (y / l.replace(0, np.nan) - 1) * 100
    out["Lead now pax"] = a.Pax_Y - a.Pax_LY
    out["Lead change 7d pax"] = out["Lead now pax"] - out["Lead 7d ago pax"]
    d_y = a.Last_30_days_Pax_Y - a.Last_7_days_Pax_Y
    d_l = a.Last_30_days_Pax_LY - a.Last_7_days_Pax_LY
    out["Pace d8-30 YoY %"] = (d_y / d_l.replace(0, np.nan) - 1) * 100
    # revenue change split: volume at LY yield, rest is price/mix
    out["Rev change"] = a.Rev_Y - a.Rev_LY
    out["Rev change: volume"] = (a.Pax_Y - a.Pax_LY) * a.Rev_LY / a.Pax_LY
    out["Rev change: price"] = out["Rev change"] - out["Rev change: volume"]
    out["Group Pax Y"] = a.GrpPax_Y
    out["Gap: Pax vs Seats pp"] = out["OTB Pax YoY %"] - out["Seats YoY %"]
    out["Proj Pax Y"] = a.ProjPax_Y
    out["Final Pax LY"] = a.FinPax_LY
    out["Proj Pax vs LY %"] = (a.ProjPax_Y / a.FinPax_LY - 1) * 100
    out["Proj LF Y %"] = a.ProjPax_Y / a.Capacity_Y * 100
    out["Final LF LY %"] = a.FinPax_LY / a.Capacity_LY * 100
    out["Proj Rev Y"] = a.ProjRev_Y
    out["Final Rev LY"] = a.FinRev_LY
    out["Proj Rev vs LY %"] = (a.ProjRev_Y / a.FinRev_LY - 1) * 100
    out["Signal"] = out.apply(signal, axis=1)
    return out


def signal(r):
    """RAG early-warning flag. Uses like-for-like DS1 measures only.
    Red   = act now:  OTB growth below seat growth, OR 7d and 30d pace both negative.
    Green = on track: OTB growth above seat growth AND 7d and 30d pace both >= 0 AND yield >= -3%.
    Amber = watch:    everything else."""
    p7 = 0 if pd.isna(r["Pace 7d YoY %"]) else r["Pace 7d YoY %"]
    p30 = 0 if pd.isna(r["Pace 30d YoY %"]) else r["Pace 30d YoY %"]
    if r["Gap: Pax vs Seats pp"] < 0 or (p7 < 0 and p30 < 0):
        return "Red"
    if r["Gap: Pax vs Seats pp"] > 0 and p7 >= 0 and p30 >= 0 and r["Yield YoY %"] >= -3:
        return "Green"
    return "Amber"


def quadrant(r):
    """Market positioning: booking momentum (30-day pace) vs price (yield)."""
    pace = r["Pace 30d YoY %"] >= 0
    yld = r["Yield YoY %"] >= 0
    if pace and yld:
        return "Pace and yield up"
    if pace:
        return "Pace up, yield down"
    if yld:
        return "Yield up, pace down"
    return "Pace and yield down"


SCENARIOS = [0.80, 0.94, 1.00, 1.135]   # share of the assumed remaining pickup that materialises


def project(b, factor=1.0, seat_scaling=True):
    """Season outcome if `factor` of the assumed remaining pickup arrives (route x month, capped at seats)."""
    rem = b.FinPax_LY - b.Pax_LY
    cap = b.Capacity_Y / b.Capacity_LY if seat_scaling else 1.0
    pax = np.minimum(b.Pax_Y + rem * cap * factor, b.Capacity_Y)
    rev = b.Rev_Y + (pax - b.Pax_Y) * (b.FinRev_LY - b.Rev_LY) / rem
    return pax, rev


def scenarios(b):
    def row(label, factor, scaling=True):
        pax, rev = project(b, factor, scaling)
        return {"Scenario": label, "Pickup factor %": factor * 100, "Proj Pax": pax.sum(), "Proj Rev": rev.sum(),
                "Pax vs LY %": (pax.sum() / b.FinPax_LY.sum() - 1) * 100,
                "Rev vs LY %": (rev.sum() / b.FinRev_LY.sum() - 1) * 100,
                "LF %": pax.sum() / b.Capacity_Y.sum() * 100}
    lo, hi = 0.5, 1.2                     # break-even: factor at which projected revenue equals LY final
    for _ in range(60):
        mid = (lo + hi) / 2
        lo, hi = (mid, hi) if project(b, mid)[1].sum() < b.FinRev_LY.sum() else (lo, mid)
    rows = [row("Remaining pickup 20% lower", 0.80), row("Break-even with LY revenue", hi),
            row("Remaining pickup 6% lower (recent 7-day pace)", 0.94), row("Base: LY remaining pickup x seat change", 1.0),
            row("Remaining pickup 13.5% higher (recent 30-day pace)", 1.135),
            row("Base without seat scaling", 1.0, False)]
    return pd.DataFrame(rows)


def fit_range(b):
    """Individual (ex-group) growth cannot be measured: LY group bookings at the snapshot are not in the data.
    Lower bound: no LY groups were booked yet. Upper bound: all LY flown groups were already booked."""
    gmax = np.minimum(b.GrpFinPax_LY, b.Pax_LY)
    rows = []
    cuts = [("Network", b.index == b.index)] + [(m, b.Market == m) for m in MARKETS] + [(m, b.Month == m) for m in MONTHS]
    for lab, k in cuts:
        fit = (b.Pax_Y - b.GrpPax_Y)[k].sum()
        rows.append({"Cut": lab, "Lower bound %": (fit / b.Pax_LY[k].sum() - 1) * 100,
                     "Upper bound %": (fit / (b.Pax_LY[k].sum() - gmax[k].sum()) - 1) * 100,
                     "Status": "UNKNOWN inside this range"})
    return pd.DataFrame(rows)


# ----------------------------------------------------------------------------- mix tables
def class_mix(cls, by=None):
    keys = ([by] if by else []) + ["Year", "Class Category"]
    m = cls.groupby(keys)["Pax"].sum()
    share = m / m.groupby(level=list(range(len(keys) - 1))).transform("sum") * 100
    return share.unstack("Class Category")[CAT_ORDER]


def flow_mix(flows):
    m = flows.groupby(["Dom/Int", "Year", "Pax Flow"]).agg(Pax=("Pax", "sum"), Rev=("Rev", "sum"))
    m["Share %"] = m.Pax / m.groupby(level=[0, 1]).Pax.transform("sum") * 100
    m["Yield"] = m.Rev / m.Pax
    return m


def connected_share(flows):
    m = flows.groupby(["Market", "Year", "Pax Type"])["Pax"].sum().unstack("Pax Type")
    return (m.Connected / m.sum(axis=1) * 100).unstack("Year")[["Y-1", "Y"]]


# ----------------------------------------------------------------------------- run all
def build():
    fwd, flows, cls, post = load()
    b = base_grain(fwd, post, cls)
    res = dict(
        base=b,
        net=kpis(b, None),
        domint=kpis(b, ["Dom/Int"]),
        month=kpis(b, ["Month"]),
        market=kpis(b, ["Market"]),
        route=kpis(b, ["Route"]),
        market_month=kpis(b, ["Market", "Month"]),
        class_net=class_mix(cls),
        class_market=class_mix(cls, "Market"),
        class_month=class_mix(cls, "Month"),
        flow=flow_mix(flows),
        conn=connected_share(flows),
        raw=(fwd, flows, cls, post),
    )
    res["market"]["Quadrant"] = res["market"].apply(quadrant, axis=1)
    # reconciliation checks
    chk = pd.DataFrame({
        "Check": ["DS2 Y pax = DS1 Y OTB pax", "DS3 Y pax = DS1 Y OTB pax", "DS2 Y-1 pax = DS4 final pax",
                  "DS3 Y-1 pax = DS4 final pax", "DS2 Y rev = DS1 Y OTB rev", "DS2 Y-1 rev = DS4 final rev",
                  "DS1 Y-1 seats = DS4 seats"],
        "Left": [flows[flows.Year == "Y"].Pax.sum(), cls[cls.Year == "Y"].Pax.sum(), flows[flows.Year == "Y-1"].Pax.sum(),
                 cls[cls.Year == "Y-1"].Pax.sum(), flows[flows.Year == "Y"].Rev.sum(), flows[flows.Year == "Y-1"].Rev.sum(),
                 fwd[fwd.Year == "Y-1"].Capacity.sum()],
        "Right": [fwd[fwd.Year == "Y"].Pax.sum()] * 2 + [post.Pax.sum()] * 2 +
                 [fwd[fwd.Year == "Y"].Rev.sum(), post.Rev.sum(), post.Capacity.sum()],
    })
    chk["Status"] = np.where(np.isclose(chk.Left, chk.Right), "OK", "MISMATCH")
    res["checks"] = chk
    res["scenarios"] = scenarios(b)
    res["fit_range"] = fit_range(b)
    res["star"] = star(fwd, flows, cls, post)
    return res


def write_excel(res, path):
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    readme = pd.DataFrame({"Sheet": [
        "README", "KPI_Network", "KPI_DomInt", "KPI_Month", "KPI_Market", "KPI_Route", "KPI_MarketMonth",
        "Mix_Class_Market", "Mix_Class_Month", "Mix_PaxFlow", "Mix_Connected", "Scenarios", "FIT_Range", "Checks",
        "DimRoute", "DimMonth", "DimPaxFlow", "DimClass", "FactForward", "FactFinalLY", "FactPaxFlow", "FactClassBookings"],
        "Content": [
        "Index of this workbook. All KPIs are ratios of sums (never averages of ratios).",
        "Network-level forward KPIs (Y on-the-books vs LY on-the-books at the same snapshot) + indicative projection",
        "Domestic vs International", "By departure month", "By market (incl. quadrant)", "By route/direction",
        "Market x month grid (feeds the heatmap)",
        "Fare-category share of pax: Y OTB vs LY final. NOT like-for-like: booking timing affects every share", "Same by month",
        "Pax-flow share & yield: Y OTB vs LY final (not like-for-like)", "Connected-passenger share by market (not like-for-like)",
        "Season outcome under different remaining-pickup assumptions",
        "Individual (ex-group) growth: lowest and highest possible. The true value is unknown (no LY group data at the snapshot)",
        "Cross-dataset reconciliation tests",
        "Dimension: route -> market, Dom/Int, direction", "Dimension: departure month",
        "Dimension: conformed pax-flow codes (DS2 codes; DS3 labels mapped)", "Dimension: fare class -> category",
        "Fact: DS1 forward bookings Y and LY (same snapshot)", "Fact: DS4 LY flown (final)",
        "Fact: DS2 pax flows", "Fact: DS3 bookings per class"]})
    sheets = {"README": readme,
              "KPI_Network": res["net"].round(2), "KPI_DomInt": res["domint"].round(2),
              "KPI_Month": res["month"].round(2), "KPI_Market": res["market"].round(2),
              "KPI_Route": res["route"].round(2), "KPI_MarketMonth": res["market_month"].round(2),
              "Mix_Class_Market": res["class_market"].round(2), "Mix_Class_Month": res["class_month"].round(2),
              "Mix_PaxFlow": res["flow"].round(2), "Mix_Connected": res["conn"].round(2),
              "Scenarios": res["scenarios"].round(2), "FIT_Range": res["fit_range"].round(1),
              "Checks": res["checks"]}
    sheets.update(res["star"])
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        for name, df in sheets.items():
            keep_index = name.startswith(("KPI", "Mix"))
            df.to_excel(xw, sheet_name=name, index=keep_index)
            ws = xw.sheets[name]
            for c in ws[1]:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="0B2545")
                c.alignment = Alignment(wrap_text=True, vertical="center")
            for i, col in enumerate(ws.columns, 1):
                width = max(len(str(c.value)) if c.value is not None else 0 for c in list(col)[:50])
                ws.column_dimensions[get_column_letter(i)].width = min(max(10, width + 2), 60)
            ws.freeze_panes = "B2"


if __name__ == "__main__":
    import sys
    sys.stdout.reconfigure(encoding="utf-8")
    pd.set_option("display.width", 250, "display.max_columns", 50)
    r = build()
    print(r["checks"])
    print(r["net"].T)
    print(r["market"][["Lead 30d ago pax", "Lead 7d ago pax", "Lead now pax", "Pace 7d YoY %", "Pace 30d YoY %",
                       "Yield YoY %", "Rev change: price", "Signal", "Quadrant"]].round(1))
    print(r["month"][["OTB Pax YoY %", "Yield YoY %", "Pace 7d YoY %", "Pace 30d YoY %", "Signal"]].round(1))
    print(r["scenarios"].round(1))
    write_excel(r, OUT / "Forward_Model.xlsx")
    print("written", OUT / "Forward_Model.xlsx")
