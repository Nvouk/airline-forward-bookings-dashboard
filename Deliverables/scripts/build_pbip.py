"""
Generates the Power BI Project (PBIP): TMDL semantic model + legacy report.json (2 pages) + custom theme.
Run: python build_pbip.py [data_folder]
"""
import json
import shutil
import sys
import uuid
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
OUT = Path(__file__).resolve().parents[1] / "PowerBI"
NAME = "Airline_Forward"
DATA_FOLDER = (sys.argv[1] if len(sys.argv) > 1 else str(ROOT)).rstrip("\\/") + "\\"

SM = OUT / f"{NAME}.SemanticModel"
RP = OUT / f"{NAME}.Report"


def tag():
    return str(uuid.uuid4())


def ind(text, n):
    return "\n".join(("\t" * n + line) if line.strip() else "" for line in text.strip("\n").splitlines())


# ============================================================================ Power Query (M)
def m_excel(file, steps):
    return f'''let
    Source = Excel.Workbook(File.Contents(DataFolder & "{file}"), null, true),
    Sheet = Source{{[Item="Sheet1",Kind="Sheet"]}}[Data],
    Promoted = Table.PromoteHeaders(Sheet, [PromoteAllScalars=true]),
{steps}'''


M_FORWARD = m_excel("Dataset 1_Forward.xlsx", '''    // DS1 column holds 30-day REVENUE (mislabelled "RevPax" in source)
    Renamed = Table.RenameColumns(Promoted, {{"Last_30_days_RevPax", "Last_30_days_Rev"}}),
    Removed = Table.RemoveColumns(Renamed, {"Dom/Int", "Market"}),
    Typed = Table.TransformColumnTypes(Removed, {
        {"Route", type text}, {"Year", type text}, {"Month", type text},
        {"Flights", Int64.Type}, {"Capacity", Int64.Type}, {"Pax", Int64.Type}, {"Rev", type number},
        {"Last_7_days_Pax", Int64.Type}, {"Last_7_days_Rev", type number},
        {"Last_30_days_Pax", Int64.Type}, {"Last_30_days_Rev", type number}})
in
    Typed''')

M_FINAL = m_excel("Dataset 4_Post.xlsx", '''    Removed = Table.RemoveColumns(Promoted, {"Dom/Int", "Market", "Year"}),
    Typed = Table.TransformColumnTypes(Removed, {
        {"Route", type text}, {"Month", type text},
        {"Flights", Int64.Type}, {"Capacity", Int64.Type}, {"Pax", Int64.Type}, {"Rev", type number}})
in
    Typed''')

M_FLOW = m_excel("Dataset 2_Pax flows.xlsx", '''    Selected = Table.SelectColumns(Promoted, {"Route", "Pax Flow", "Year", "Month", "Pax", "Rev"}),
    Typed = Table.TransformColumnTypes(Selected, {
        {"Route", type text}, {"Pax Flow", type text}, {"Year", type text}, {"Month", type text},
        {"Pax", Int64.Type}, {"Rev", type number}})
in
    Typed''')

M_CLASS = m_excel("Dataset 3_Bookings per class.xlsx", '''    Selected = Table.SelectColumns(Promoted, {"Route", "Pax Flow", "Year", "Month", "Class", "Pax"}),
    // conform DS3 pax-flow labels to DS2 codes
    FlowMap = [#"Dom Dir" = "D", #"Dom-Dom" = "DD", #"Dom-Int" = "DI", #"Int-Dom" = "ID", #"Int Dir" = "I", #"Int-Int" = "II"],
    Mapped = Table.TransformColumns(Selected, {{"Pax Flow", each Record.FieldOrDefault(FlowMap, _, _), type text}}),
    Typed = Table.TransformColumnTypes(Mapped, {
        {"Route", type text}, {"Year", type text}, {"Month", type text}, {"Class", type text}, {"Pax", Int64.Type}})
in
    Typed''')

M_DIMROUTE = m_excel("Dataset 1_Forward.xlsx", '''    Selected = Table.SelectColumns(Promoted, {"Route", "Market", "Dom/Int"}),
    Distinct = Table.Distinct(Selected),
    Direction = Table.AddColumn(Distinct, "Direction", each if Text.EndsWith([Route], "_out") then "Outbound" else "Inbound", type text),
    Typed = Table.TransformColumnTypes(Direction, {{"Route", type text}, {"Market", type text}, {"Dom/Int", type text}})
in
    Typed''')

M_DIMCLASS = m_excel("Dataset 3_Bookings per class.xlsx", '''    Selected = Table.SelectColumns(Promoted, {"Class", "Class Category"}),
    Distinct = Table.Distinct(Selected),
    ClassNo = Table.AddColumn(Distinct, "ClassNo", each Number.FromText(Text.Middle([Class], 1)), Int64.Type),
    CatSort = Table.AddColumn(ClassNo, "CategorySort", each List.PositionOf({"Business", "Hi Eco", "Mid Eco", "Lo Eco", "Special", "Groups"}, [Class Category]) + 1, Int64.Type),
    Typed = Table.TransformColumnTypes(CatSort, {{"Class", type text}, {"Class Category", type text}})
in
    Typed''')

M_DIMMONTH = '''let
    Source = #table(type table [Month = text, MonthSort = Int64.Type],
        {{"M1", 1}, {"M2", 2}, {"M3", 3}, {"M4", 4}, {"M5", 5}, {"M6", 6}})
in
    Source'''

M_DIMFLOW = '''let
    Source = #table(type table [#"Pax Flow" = text, #"Pax Flow Desc" = text, #"Pax Type" = text, FlowSort = Int64.Type], {
        {"D", "Domestic direct", "Direct", 1},
        {"DD", "Domestic-Domestic connection", "Connected", 2},
        {"DI", "Domestic-International connection", "Connected", 3},
        {"ID", "International-Domestic connection", "Connected", 4},
        {"I", "International direct", "Direct", 5},
        {"II", "International-International connection", "Connected", 6}})
in
    Source'''

M_MEASURES = '''let
    Source = #table(type table [Dummy = text], {})
in
    Source'''

# ============================================================================ tables / columns
S, I, F = "string", "int64", "double"
TABLES = {
    "DimRoute": (M_DIMROUTE, [("Route", S), ("Market", S), ("Dom/Int", S), ("Direction", S)]),
    "DimMonth": (M_DIMMONTH, [("Month", S), ("MonthSort", I)]),
    "DimPaxFlow": (M_DIMFLOW, [("Pax Flow", S), ("Pax Flow Desc", S), ("Pax Type", S), ("FlowSort", I)]),
    "DimClass": (M_DIMCLASS, [("Class", S), ("Class Category", S), ("ClassNo", I), ("CategorySort", I)]),
    "FactForward": (M_FORWARD, [("Route", S), ("Year", S), ("Month", S), ("Flights", I), ("Capacity", I), ("Pax", I),
                                ("Rev", F), ("Last_7_days_Pax", I), ("Last_7_days_Rev", F), ("Last_30_days_Pax", I),
                                ("Last_30_days_Rev", F)]),
    "FactFinalLY": (M_FINAL, [("Route", S), ("Month", S), ("Flights", I), ("Capacity", I), ("Pax", I), ("Rev", F)]),
    "FactPaxFlow": (M_FLOW, [("Route", S), ("Pax Flow", S), ("Year", S), ("Month", S), ("Pax", I), ("Rev", F)]),
    "FactClassBookings": (M_CLASS, [("Route", S), ("Pax Flow", S), ("Year", S), ("Month", S), ("Class", S), ("Pax", I)]),
}
SORT_BY = {("DimMonth", "Month"): "MonthSort", ("DimClass", "Class Category"): "CategorySort",
           ("DimClass", "Class"): "ClassNo", ("DimPaxFlow", "Pax Flow"): "FlowSort"}
HIDDEN = {"MonthSort", "CategorySort", "ClassNo", "FlowSort"}

RELATIONSHIPS = [
    ("FactForward", "Route", "DimRoute", "Route"), ("FactForward", "Month", "DimMonth", "Month"),
    ("FactFinalLY", "Route", "DimRoute", "Route"), ("FactFinalLY", "Month", "DimMonth", "Month"),
    ("FactPaxFlow", "Route", "DimRoute", "Route"), ("FactPaxFlow", "Month", "DimMonth", "Month"),
    ("FactPaxFlow", "Pax Flow", "DimPaxFlow", "Pax Flow"),
    ("FactClassBookings", "Route", "DimRoute", "Route"), ("FactClassBookings", "Month", "DimMonth", "Month"),
    ("FactClassBookings", "Pax Flow", "DimPaxFlow", "Pax Flow"), ("FactClassBookings", "Class", "DimClass", "Class"),
]

# ============================================================================ DAX measures
PCT = "+0.0%;-0.0%;0.0%"
P0 = "0.0%"
MEASURES = [
    # (folder, name, expression, format, description)
    ("1 Supply", "Seats Y", 'CALCULATE ( SUM ( FactForward[Capacity] ), FactForward[Year] = "Y" )', "#,0", "Scheduled seats, year Y"),
    ("1 Supply", "Seats LY", 'CALCULATE ( SUM ( FactForward[Capacity] ), FactForward[Year] = "Y-1" )', "#,0", "Scheduled seats, year Y-1"),
    ("1 Supply", "Seats YoY %", "DIVIDE ( [Seats Y] - [Seats LY], [Seats LY] )", PCT, "Capacity change vs LY"),
    ("1 Supply", "Flights Y", 'CALCULATE ( SUM ( FactForward[Flights] ), FactForward[Year] = "Y" )', "#,0", ""),
    ("1 Supply", "Flights LY", 'CALCULATE ( SUM ( FactForward[Flights] ), FactForward[Year] = "Y-1" )', "#,0", ""),
    ("2 Demand", "OTB Pax Y", 'CALCULATE ( SUM ( FactForward[Pax] ), FactForward[Year] = "Y" )', "#,0", "Passengers on the books, Y (at reporting date)"),
    ("2 Demand", "OTB Pax LY", 'CALCULATE ( SUM ( FactForward[Pax] ), FactForward[Year] = "Y-1" )', "#,0", "Passengers on the books LY at the same reporting date"),
    ("2 Demand", "OTB Pax YoY %", "DIVIDE ( [OTB Pax Y] - [OTB Pax LY], [OTB Pax LY] )", PCT, ""),
    ("2 Demand", "OTB Rev Y", 'CALCULATE ( SUM ( FactForward[Rev] ), FactForward[Year] = "Y" )', "€#,0", "Net revenue on the books, Y"),
    ("2 Demand", "OTB Rev LY", 'CALCULATE ( SUM ( FactForward[Rev] ), FactForward[Year] = "Y-1" )', "€#,0", ""),
    ("2 Demand", "OTB Rev YoY %", "DIVIDE ( [OTB Rev Y] - [OTB Rev LY], [OTB Rev LY] )", PCT, ""),
    ("2 Demand", "OTB LF Y", "DIVIDE ( [OTB Pax Y], [Seats Y] )", P0, "Load factor on the books"),
    ("2 Demand", "OTB LF LY", "DIVIDE ( [OTB Pax LY], [Seats LY] )", P0, ""),
    ("2 Demand", "OTB LF Δ pp", "( [OTB LF Y] - [OTB LF LY] ) * 100", "+0.0;-0.0;0.0", "Change in OTB load factor, percentage points"),
    ("2 Demand", "Gap Pax vs Seats pp", "( [OTB Pax YoY %] - [Seats YoY %] ) * 100", "+0.0;-0.0;0.0", "Demand growth minus supply growth"),
    ("3 Price", "Yield Y", "DIVIDE ( [OTB Rev Y], [OTB Pax Y] )", "€#,0.0", "Average fare per passenger on the books (no distance data)"),
    ("3 Price", "Yield LY", "DIVIDE ( [OTB Rev LY], [OTB Pax LY] )", "€#,0.0", ""),
    ("3 Price", "Yield YoY %", "DIVIDE ( [Yield Y] - [Yield LY], [Yield LY] )", PCT, ""),
    ("3 Price", "Rev per Seat Y", "DIVIDE ( [OTB Rev Y], [Seats Y] )", "€#,0.00", "RASK proxy (per seat, not per km)"),
    ("3 Price", "Rev per Seat LY", "DIVIDE ( [OTB Rev LY], [Seats LY] )", "€#,0.00", ""),
    ("3 Price", "Rev per Seat YoY %", "DIVIDE ( [Rev per Seat Y] - [Rev per Seat LY], [Rev per Seat LY] )", PCT, ""),
    ("3 Price", "Rev change", "[OTB Rev Y] - [OTB Rev LY]", "€#,0", ""),
    ("3 Price", "Rev change: volume", "( [OTB Pax Y] - [OTB Pax LY] ) * [Yield LY]", "€#,0", "Extra passengers valued at LY yield"),
    ("3 Price", "Rev change: price", "[Rev change] - [Rev change: volume]", "€#,0", "Yield (price or mix) effect"),
    ("4 Momentum", "Pickup 7d Pax Y", 'CALCULATE ( SUM ( FactForward[Last_7_days_Pax] ), FactForward[Year] = "Y" )', "#,0", ""),
    ("4 Momentum", "Pickup 7d Pax LY", 'CALCULATE ( SUM ( FactForward[Last_7_days_Pax] ), FactForward[Year] = "Y-1" )', "#,0", ""),
    ("4 Momentum", "Pace 7d YoY %", "DIVIDE ( [Pickup 7d Pax Y] - [Pickup 7d Pax LY], [Pickup 7d Pax LY] )", PCT, "Bookings taken in the last 7 days vs same window LY"),
    ("4 Momentum", "Pickup 30d Pax Y", 'CALCULATE ( SUM ( FactForward[Last_30_days_Pax] ), FactForward[Year] = "Y" )', "#,0", ""),
    ("4 Momentum", "Pickup 30d Pax LY", 'CALCULATE ( SUM ( FactForward[Last_30_days_Pax] ), FactForward[Year] = "Y-1" )', "#,0", ""),
    ("4 Momentum", "Pace 30d YoY %", "DIVIDE ( [Pickup 30d Pax Y] - [Pickup 30d Pax LY], [Pickup 30d Pax LY] )", PCT, "Bookings taken in the last 30 days vs same window LY"),
    ("4 Momentum", "Pace d8-30 YoY %", "DIVIDE ( ( [Pickup 30d Pax Y] - [Pickup 7d Pax Y] ) - ( [Pickup 30d Pax LY] - [Pickup 7d Pax LY] ), [Pickup 30d Pax LY] - [Pickup 7d Pax LY] )", PCT, "Pickup between 8 and 30 days ago vs same window LY"),
    ("4 Momentum", "Lead now pax", "[OTB Pax Y] - [OTB Pax LY]", "+#,0;-#,0;0", "Passenger lead over LY at the reporting date"),
    ("4 Momentum", "Lead 7d ago pax", "( [OTB Pax Y] - [Pickup 7d Pax Y] ) - ( [OTB Pax LY] - [Pickup 7d Pax LY] )", "+#,0;-#,0;0", "Lead a week ago; assumes pickup is net of cancellations"),
    ("4 Momentum", "Lead 30d ago pax", "( [OTB Pax Y] - [Pickup 30d Pax Y] ) - ( [OTB Pax LY] - [Pickup 30d Pax LY] )", "+#,0;-#,0;0", "Lead 30 days ago; assumes pickup is net of cancellations"),
    ("4 Momentum", "Lead change 7d pax", "[Lead now pax] - [Lead 7d ago pax]", "+#,0;-#,0;0", "Change of the lead in the last 7 days"),
    ("4 Momentum", "Pickup Yield 30d Y", 'DIVIDE ( CALCULATE ( SUM ( FactForward[Last_30_days_Rev] ), FactForward[Year] = "Y" ), [Pickup 30d Pax Y] )', "€#,0.0", "Average fare of the most recent bookings"),
    ("4 Momentum", "Pickup Yield 30d LY", 'DIVIDE ( CALCULATE ( SUM ( FactForward[Last_30_days_Rev] ), FactForward[Year] = "Y-1" ), [Pickup 30d Pax LY] )', "€#,0.0", ""),
    ("4 Momentum", "Pickup Yield 30d YoY %", "DIVIDE ( [Pickup Yield 30d Y] - [Pickup Yield 30d LY], [Pickup Yield 30d LY] )", PCT, ""),
    ("5 Quality", "Group Pax OTB Y", 'CALCULATE ( SUM ( FactClassBookings[Pax] ), FactClassBookings[Year] = "Y", DimClass[Class Category] = "Groups" )', "#,0", ""),
    ("5 Quality", "Group Pax Final LY", 'CALCULATE ( SUM ( FactClassBookings[Pax] ), FactClassBookings[Year] = "Y-1", DimClass[Class Category] = "Groups" )', "#,0", ""),
    ("5 Quality", "Group Share OTB %", "DIVIDE ( [Group Pax OTB Y], [OTB Pax Y] )", P0, "Exposure: share of Y bookings that are groups. Not comparable with LY"),
    ("5 Quality", "Groups Booked vs LY Final %", "DIVIDE ( [Group Pax OTB Y], [Group Pax Final LY] )", "0%", "Y group bookings as % of groups LY actually flew. Above 100% means already exceeded, subject to attrition"),
    ("5 Quality", "Other Pax OTB Y", "[OTB Pax Y] - [Group Pax OTB Y]", "#,0", "Y bookings other than groups. Level only: no LY equivalent at this date"),
    ("5 Quality", "Class Pax", "SUM ( FactClassBookings[Pax] )", "#,0", ""),
    ("5 Quality", "Connected Share Y %", 'DIVIDE ( CALCULATE ( SUM ( FactPaxFlow[Pax] ), FactPaxFlow[Year] = "Y", DimPaxFlow[Pax Type] = "Connected" ), CALCULATE ( SUM ( FactPaxFlow[Pax] ), FactPaxFlow[Year] = "Y", ALL ( DimPaxFlow ) ) )', P0, ""),
    ("5 Quality", "Connected Share LY Final %", 'DIVIDE ( CALCULATE ( SUM ( FactPaxFlow[Pax] ), FactPaxFlow[Year] = "Y-1", DimPaxFlow[Pax Type] = "Connected" ), CALCULATE ( SUM ( FactPaxFlow[Pax] ), FactPaxFlow[Year] = "Y-1", ALL ( DimPaxFlow ) ) )', P0, ""),
    ("6 Outlook", "Final Pax LY", "SUM ( FactFinalLY[Pax] )", "#,0", "LY flown passengers"),
    ("6 Outlook", "Final Rev LY", "SUM ( FactFinalLY[Rev] )", "€#,0", ""),
    ("6 Outlook", "Final LF LY", "DIVIDE ( [Final Pax LY], SUM ( FactFinalLY[Capacity] ) )", P0, ""),
    ("6 Outlook", "Booking Maturity LY %", "DIVIDE ( [OTB Pax LY], [Final Pax LY] )", "0%", "Share of LY final that was booked at this date"),
    ("6 Outlook", "Proj Pax Y", '''SUMX (
    CROSSJOIN ( VALUES ( DimRoute[Route] ), VALUES ( DimMonth[Month] ) ),
    VAR _y = [OTB Pax Y]
    VAR _ly = [OTB Pax LY]
    VAR _fin = [Final Pax LY]
    VAR _cap = [Seats Y]
    VAR _capRatio = DIVIDE ( _cap, [Seats LY] )
    RETURN MIN ( _y + ( _fin - _ly ) * _capRatio, _cap )
)''', "#,0", "Indicative: Y OTB + LY remaining pickup x seat change, capped at capacity (route x month grain)"),
    ("6 Outlook", "Proj Rev Y", '''SUMX (
    CROSSJOIN ( VALUES ( DimRoute[Route] ), VALUES ( DimMonth[Month] ) ),
    VAR _y = [OTB Pax Y]
    VAR _ly = [OTB Pax LY]
    VAR _fin = [Final Pax LY]
    VAR _cap = [Seats Y]
    VAR _proj = MIN ( _y + ( _fin - _ly ) * DIVIDE ( _cap, [Seats LY] ), _cap )
    VAR _remYield = DIVIDE ( [Final Rev LY] - [OTB Rev LY], _fin - _ly )
    RETURN [OTB Rev Y] + ( _proj - _y ) * _remYield
)''', "€#,0", "Indicative: remaining pickup priced at LY remaining-pickup yield"),
    ("6 Outlook", "Proj Pax vs LY %", "DIVIDE ( [Proj Pax Y] - [Final Pax LY], [Final Pax LY] )", PCT, ""),
    ("6 Outlook", "Proj LF Y", "DIVIDE ( [Proj Pax Y], [Seats Y] )", P0, ""),
    ("6 Outlook", "Proj Rev vs LY %", "DIVIDE ( [Proj Rev Y] - [Final Rev LY], [Final Rev LY] )", PCT, ""),
    ("6 Outlook", "Proj Rev 80% pickup", '''SUMX (
    CROSSJOIN ( VALUES ( DimRoute[Route] ), VALUES ( DimMonth[Month] ) ),
    VAR _y = [OTB Pax Y]
    VAR _ly = [OTB Pax LY]
    VAR _fin = [Final Pax LY]
    VAR _cap = [Seats Y]
    VAR _proj = MIN ( _y + ( _fin - _ly ) * DIVIDE ( _cap, [Seats LY] ) * 0.80, _cap )
    VAR _remYield = DIVIDE ( [Final Rev LY] - [OTB Rev LY], _fin - _ly )
    RETURN [OTB Rev Y] + ( _proj - _y ) * _remYield
)''', "€#,0", "Projected revenue if 80% of the base remaining pickup arrives"),
    ("6 Outlook", "Proj Rev 80% vs LY %", "DIVIDE ( [Proj Rev 80% pickup] - [Final Rev LY], [Final Rev LY] )", PCT, ""),
    ("6 Outlook", "Proj Rev 94% pickup", '''SUMX (
    CROSSJOIN ( VALUES ( DimRoute[Route] ), VALUES ( DimMonth[Month] ) ),
    VAR _y = [OTB Pax Y]
    VAR _ly = [OTB Pax LY]
    VAR _fin = [Final Pax LY]
    VAR _cap = [Seats Y]
    VAR _proj = MIN ( _y + ( _fin - _ly ) * DIVIDE ( _cap, [Seats LY] ) * 0.94, _cap )
    VAR _remYield = DIVIDE ( [Final Rev LY] - [OTB Rev LY], _fin - _ly )
    RETURN [OTB Rev Y] + ( _proj - _y ) * _remYield
)''', "€#,0", "Projected revenue if 94% of the base remaining pickup arrives"),
    ("6 Outlook", "Proj Rev 94% vs LY %", "DIVIDE ( [Proj Rev 94% pickup] - [Final Rev LY], [Final Rev LY] )", PCT, ""),
    ("6 Outlook", "Proj Rev 113.5% pickup", '''SUMX (
    CROSSJOIN ( VALUES ( DimRoute[Route] ), VALUES ( DimMonth[Month] ) ),
    VAR _y = [OTB Pax Y]
    VAR _ly = [OTB Pax LY]
    VAR _fin = [Final Pax LY]
    VAR _cap = [Seats Y]
    VAR _proj = MIN ( _y + ( _fin - _ly ) * DIVIDE ( _cap, [Seats LY] ) * 1.135, _cap )
    VAR _remYield = DIVIDE ( [Final Rev LY] - [OTB Rev LY], _fin - _ly )
    RETURN [OTB Rev Y] + ( _proj - _y ) * _remYield
)''', "€#,0", "Projected revenue if 113.5% of the base remaining pickup arrives"),
    ("6 Outlook", "Proj Rev 113.5% vs LY %", "DIVIDE ( [Proj Rev 113.5% pickup] - [Final Rev LY], [Final Rev LY] )", PCT, ""),
    ("7 Signal", "Signal", '''VAR _gap = [Gap Pax vs Seats pp]
VAR _p7 = COALESCE ( [Pace 7d YoY %], 0 )
VAR _p30 = COALESCE ( [Pace 30d YoY %], 0 )
RETURN
    IF (
        ISBLANK ( [OTB Pax Y] ), BLANK (),
        SWITCH (
            TRUE (),
            _gap < 0 || ( _p7 < 0 && _p30 < 0 ), "Red",
            _gap > 0 && _p7 >= 0 && _p30 >= 0 && [Yield YoY %] >= -0.03, "Green",
            "Amber"
        )
    )''', None, "Red = act now, Amber = watch, Green = on track"),
    ("7 Signal", "Signal Color", 'SWITCH ( [Signal], "Red", "#D64545", "Amber", "#E8A33D", "Green", "#2E9E6B" )', None, "Used for conditional formatting"),
    ("7 Signal", "Signal Rank", 'SWITCH ( [Signal], "Red", 1, "Amber", 2, "Green", 3 )', "0", "Sort key: worst first"),
    ("7 Signal", "Quadrant", '''SWITCH (
    TRUE (),
    [Pace 30d YoY %] >= 0 && [Yield YoY %] >= 0, "Pace and yield up",
    [Pace 30d YoY %] >= 0, "Pace up, yield down",
    [Yield YoY %] >= 0, "Yield up, pace down",
    "Pace and yield down"
)''', None, "Market positioning: 30-day pace vs yield (like-for-like)"),
]


# ============================================================================ write TMDL
def tmdl_table(name, m, cols):
    out = [f"table '{name}'" if " " in name or "/" in name else f"table {name}", f"\tlineageTag: {tag()}", ""]
    for c, dt in cols:
        cname = f"'{c}'" if any(ch in c for ch in " /-") else c
        out.append(f"\tcolumn {cname}")
        out.append(f"\t\tdataType: {dt}")
        if dt in (I, F) and c not in HIDDEN:
            fmt = "#,0" if dt == I else "#,0.00"
            out.append(f"\t\tformatString: {fmt}")
        if c in HIDDEN or (name.startswith("Fact") and c in ("Route", "Month", "Class", "Pax Flow")):
            out.append("\t\tisHidden")
        out.append(f"\t\tlineageTag: {tag()}")
        out.append(f"\t\tsummarizeBy: {'sum' if dt in (I, F) and c not in HIDDEN else 'none'}")
        out.append(f"\t\tsourceColumn: {c}")
        if (name, c) in SORT_BY:
            out.append(f"\t\tsortByColumn: {SORT_BY[(name, c)]}")
        out.append("")
        out.append("\t\tannotation SummarizationSetBy = Automatic")
        out.append("")
    out.append(f"\tpartition {name} = m")
    out.append("\t\tmode: import")
    out.append("\t\tsource =")
    out.append(ind(m, 4))
    out.append("")
    out.append("\tannotation PBI_ResultType = Table")
    return "\n".join(out) + "\n"


def tmdl_measures():
    out = ["table _Measures", f"\tlineageTag: {tag()}", ""]
    for folder, name, expr, fmt, desc in MEASURES:
        q = f"'{name}'"
        if desc:
            out.append(f"\t/// {desc}")
        if "\n" in expr:
            out.append(f"\tmeasure {q} =")
            out.append(ind(expr, 3))
        else:
            out.append(f"\tmeasure {q} = {expr}")
        if fmt:
            out.append(f"\t\tformatString: {fmt}")
        out.append(f"\t\tdisplayFolder: {folder}")
        out.append(f"\t\tlineageTag: {tag()}")
        out.append("")
    out += ["\tcolumn Dummy", "\t\tdataType: string", "\t\tisHidden", f"\t\tlineageTag: {tag()}",
            "\t\tsummarizeBy: none", "\t\tsourceColumn: Dummy", "",
            "\t\tannotation SummarizationSetBy = Automatic", "",
            "\tpartition _Measures = m", "\t\tmode: import", "\t\tsource =", ind(M_MEASURES, 4), "",
            "\tannotation PBI_ResultType = Table"]
    return "\n".join(out) + "\n"


def write_model():
    d = SM / "definition"
    (d / "tables").mkdir(parents=True, exist_ok=True)
    (SM / "definition.pbism").write_text(json.dumps({"version": "4.0", "settings": {}}, indent=2), encoding="utf-8")
    (d / "database.tmdl").write_text("database\n\tcompatibilityLevel: 1567\n", encoding="utf-8")
    order = ["DataFolder"] + list(TABLES) + ["_Measures"]
    model = ["model Model", "\tculture: en-US", "\tdefaultPowerBIDataSourceVersion: powerBI_V3",
             "\tdiscourageImplicitMeasures", "\tsourceQueryCulture: en-US", "\tdataAccessOptions",
             "\t\tlegacyRedirects", "\t\treturnErrorValuesAsNull", "",
             f"annotation PBI_QueryOrder = {json.dumps(order)}", "",
             "annotation __PBI_TimeIntelligenceEnabled = 0", ""]
    model += [f"ref table {t}" for t in list(TABLES) + ["_Measures"]]
    (d / "model.tmdl").write_text("\n".join(model) + "\n", encoding="utf-8")
    esc = DATA_FOLDER.replace('"', '""')
    (d / "expressions.tmdl").write_text(
        f'expression DataFolder = "{esc}" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]\n'
        f"\tlineageTag: {tag()}\n\n\tannotation PBI_ResultType = Text\n", encoding="utf-8")
    rel = []
    for ft, fc, dt, dc in RELATIONSHIPS:
        q = lambda t, c: f"{t}.'{c}'" if " " in c else f"{t}.{c}"
        rel += [f"relationship {tag()}", f"\tfromColumn: {q(ft, fc)}", f"\ttoColumn: {q(dt, dc)}", ""]
    (d / "relationships.tmdl").write_text("\n".join(rel), encoding="utf-8")
    for t, (m, cols) in TABLES.items():
        (d / "tables" / f"{t}.tmdl").write_text(tmdl_table(t, m, cols), encoding="utf-8")
    (d / "tables" / "_Measures.tmdl").write_text(tmdl_measures(), encoding="utf-8")


# ============================================================================ report (legacy report.json)
THEME_NAME = "AirlineForward.json"
THEME = {
    "name": "Airline Forward",
    "dataColors": ["#1F7AE0", "#AAB4C3", "#0B2545", "#E8A33D", "#2E9E6B", "#D64545", "#8CC4F5", "#6B7785"],
    "background": "#FFFFFF", "foreground": "#1B2430", "tableAccent": "#0B2545",
    "good": "#2E9E6B", "neutral": "#E8A33D", "bad": "#D64545",
    "maximum": "#2E9E6B", "center": "#E8A33D", "minimum": "#D64545",
    "textClasses": {
        "callout": {"fontSize": 22, "fontFace": "Segoe UI Semibold", "color": "#0B2545"},
        "title": {"fontSize": 11, "fontFace": "Segoe UI Semibold", "color": "#1B2430"},
        "header": {"fontSize": 11, "fontFace": "Segoe UI Semibold", "color": "#1B2430"},
        "label": {"fontSize": 9, "fontFace": "Segoe UI", "color": "#6B7785"},
    },
    "visualStyles": {
        "page": {"*": {"background": [{"color": {"solid": {"color": "#F3F5F8"}}, "transparency": 0}]}},
        "*": {"*": {
            "background": [{"show": True, "color": {"solid": {"color": "#FFFFFF"}}, "transparency": 0}],
            "border": [{"show": True, "color": {"solid": {"color": "#E3E7ED"}}, "radius": 6}],
            "title": [{"show": True, "fontColor": {"solid": {"color": "#1B2430"}}, "fontSize": 11}],
        }},
    },
}

Q = {"_Measures": "m", "DimRoute": "r", "DimMonth": "mo", "DimClass": "c", "DimPaxFlow": "f", "FactClassBookings": "cb"}


def field(ref):
    """ref: 'Measure Name' or 'Table[Column]'."""
    if "[" in ref:
        t, c = ref[:-1].split("[")
        return t, c, False
    return "_Measures", ref, True


def query(roles):
    used, sel = {}, []
    for role, refs in roles.items():
        for ref in refs:
            t, c, is_m = field(ref)
            used[t] = Q[t]
            name = f"{t}.{c}"
            if any(s["Name"] == name for s in sel):
                continue
            key = "Measure" if is_m else "Column"
            sel.append({key: {"Expression": {"SourceRef": {"Source": Q[t]}}, "Property": c}, "Name": name,
                        "NativeReferenceName": c})
    return {"Version": 2, "From": [{"Name": a, "Entity": t, "Type": 0} for t, a in used.items()], "Select": sel}


def lit(v):
    if isinstance(v, bool):
        return {"expr": {"Literal": {"Value": "true" if v else "false"}}}
    if isinstance(v, (int, float)):
        return {"expr": {"Literal": {"Value": f"{v}D"}}}
    return {"expr": {"Literal": {"Value": f"'{v}'"}}}


def measure_expr(m):
    return {"expr": {"Measure": {"Expression": {"SourceRef": {"Entity": "_Measures"}}, "Property": m}}}


SHORT = {"Signal Rank": "Rank", "Seats YoY %": "Seats", "OTB Pax YoY %": "OTB pax", "Lead change 7d pax": "Lead Δ 7d",
         "Group Share OTB %": "Groups", "Yield YoY %": "Yield", "Pace 7d YoY %": "Pace 7d", "Pace 30d YoY %": "Pace 30d",
         "Proj Pax vs LY %": "Proj pax", "Proj LF Y": "Proj LF", "Proj Rev vs LY %": "Proj rev (base)",
         "Lead 30d ago pax": "30d ago", "Lead 7d ago pax": "7d ago", "Lead now pax": "Now",
         "Other Pax OTB Y": "Other", "Group Pax OTB Y": "Groups", "Connected Share LY Final %": "LY final",
         "Connected Share Y %": "Y so far"}
SCN = {"Proj Rev 80% vs LY %": "80%", "Proj Rev 94% vs LY %": "94%", "Proj Rev vs LY %": "100% (base)",
       "Proj Rev 113.5% vs LY %": "113.5%"}


class Page:
    def __init__(self, name, display):
        self.name, self.display, self.vcs, self.z = name, display, [], 0

    def add(self, vtype, x, y, w, h, roles=None, title=None, objects=None, vc=None, sort=None, names=None):
        self.z += 1
        sv = {"visualType": vtype, "drillFilterOtherVisuals": True}
        if vtype.endswith("Chart") and vtype != "scatterChart":
            objects = dict(objects or {})
            ax = {"showAxisTitle": lit(False), "fontSize": lit(8)}
            objects.setdefault("categoryAxis", [{"properties": dict(ax, preferredCategoryWidth=lit(20))}])
            objects.setdefault("valueAxis", [{"properties": ax}])
            objects.setdefault("legend", [{"properties": {"show": lit(True), "fontSize": lit(8)}}])
        if vtype == "scatterChart":
            objects = dict(objects or {})
            objects["categoryAxis"] = [{"properties": {"fontSize": lit(8)}}]
            objects["valueAxis"] = [{"properties": {"fontSize": lit(8)}}]
        if names and roles:
            sv["columnProperties"] = {f"{field(r)[0]}.{field(r)[1]}": {"displayName": names[r]}
                                      for refs in roles.values() for r in refs if r in names}
        if roles:
            sv["projections"] = {r: [{"queryRef": f"{field(ref)[0]}.{field(ref)[1]}"} for ref in refs]
                                 for r, refs in roles.items()}
            sv["prototypeQuery"] = query(roles)
            if sort:
                ref, direction = sort
                t, c, is_m = field(ref)
                key = "Measure" if is_m else "Column"
                sv["prototypeQuery"]["OrderBy"] = [{"Direction": direction, "Expression": {
                    key: {"Expression": {"SourceRef": {"Source": Q[t]}}, "Property": c}}}]
        vco = vc or {}
        if title:
            vco.setdefault("title", [{"properties": {"show": lit(True), "text": lit(title), "fontSize": lit(9)}}])
        if vco:
            sv["vcObjects"] = vco
        if objects:
            sv["objects"] = objects
        cfg = {"name": uuid.uuid4().hex[:20], "layouts": [{"id": 0, "position": {
            "x": x, "y": y, "z": self.z * 1000, "width": w, "height": h, "tabOrder": self.z * 1000}}], "singleVisual": sv}
        self.vcs.append({"x": x, "y": y, "z": self.z * 1000, "width": w, "height": h,
                         "config": json.dumps(cfg), "filters": "[]"})

    def text(self, x, y, w, h, runs, bg=None):
        paras = [{"textRuns": [{"value": t, "textStyle": style} for t, style in runs]}]
        vco = {"background": [{"properties": {"show": lit(bg is not None), "color": {"solid": {"color": lit(bg or "#FFFFFF")}}}}],
               "border": [{"properties": {"show": lit(False)}}]}
        self.add("textbox", x, y, w, h, objects={"general": [{"properties": {"paragraphs": paras}}]}, vc=vco)

    def section(self, idx):
        return {"name": self.name, "displayName": self.display, "displayOption": 1, "width": 1280, "height": 720,
                "config": json.dumps({}), "filters": "[]", "ordinal": idx, "visualContainers": self.vcs}


def font_cf(measure_target):
    """Conditional font colour driven by [Signal Color] for one column of a table/matrix."""
    return [{"properties": {"fontColor": {"solid": {"color": measure_expr("Signal Color")}}},
             "selector": {"data": [{"dataViewWildcard": {"matchingOption": 1}}], "metadata": measure_target}}]


def back_cf(measure_target):
    return [{"properties": {"backColor": {"solid": {"color": measure_expr("Signal Color")}},
                            "fontColor": {"solid": {"color": lit("#FFFFFF")}}},
             "selector": {"data": [{"dataViewWildcard": {"matchingOption": 1}}], "metadata": measure_target}}]


def table_fmt():
    small = [{"properties": {"fontSize": lit(8)}}]
    return {"values": small + font_cf("_Measures.Signal"), "columnHeaders": [{"properties": {"fontSize": lit(8), "wordWrap": lit(True)}}],
            "grid": [{"properties": {"textSize": lit(8), "rowPadding": lit(1)}}], "total": [{"properties": {"totals": lit(False)}}]}


def header_and_slicers(p, subtitle):
    p.text(0, 0, 1280, 44, [("Airline  |  Forward Commercial Performance   ", {"fontSize": "16pt", "fontWeight": "bold", "color": "#FFFFFF"}),
                            (subtitle, {"fontSize": "12pt", "color": "#8CC4F5"})], bg="#0B2545")
    for i, (col, lab) in enumerate([("DimRoute[Dom/Int]", "Dom / Int"), ("DimRoute[Market]", "Market"),
                                     ("DimMonth[Month]", "Departure month"), ("DimRoute[Direction]", "Direction")]):
        p.add("slicer", 8 + i * 160, 46, 150, 56, {"Values": [col]}, title=lab,
              objects={"data": [{"properties": {"mode": lit("Dropdown")}}], "header": [{"properties": {"show": lit(False)}}]})
    p.text(660, 52, 612, 44, [("Y = on the books at reporting date · LY = Y-1 at the same date · LY final = Y-1 flown · Revenue net of taxes",
                               {"fontSize": "9pt", "color": "#6B7785"})])


CARD_FMT = {"dataLabels": [{"properties": {"fontSize": lit(11)}}],
            "categoryLabels": [{"properties": {"fontSize": lit(7)}}],
            "card": [{"properties": {"barShow": lit(False), "cardPadding": lit(0), "outline": lit("None")}}]}


def cards(p, items, y=104, h=104):
    w = (1280 - 16 - 7 * 6) / 8
    for i, (title, refs) in enumerate(items):
        p.add("multiRowCard", 8 + i * (w + 6), y, w, h, {"Values": refs}, title=title, objects=dict(CARD_FMT))


def write_report():
    p1 = Page("ReportSection_overview", "1 · Overview")
    header_and_slicers(p1, "Page 1 · Network overview & early signals")
    cards(p1, [("Seats", ["Seats Y", "Seats YoY %"]), ("Pax on the books", ["OTB Pax Y", "OTB Pax YoY %"]),
               ("Revenue on the books", ["OTB Rev Y", "OTB Rev YoY %"]), ("OTB load factor", ["OTB LF Y", "OTB LF Δ pp"]),
               ("Yield", ["Yield Y", "Yield YoY %"]), ("Lead vs LY (pax)", ["Lead now pax", "Lead change 7d pax"]),
               ("Booking pace", ["Pace 7d YoY %", "Pace 30d YoY %"]), ("Season rev vs LY", ["Proj Rev vs LY %", "Proj Rev 80% vs LY %"])])
    p1.add("lineClusteredColumnComboChart", 8, 214, 440, 232,
           {"Category": ["DimMonth[Month]"], "Y": ["OTB Pax Y", "OTB Pax LY"], "Y2": ["OTB LF Y", "OTB LF LY"]},
           title="Bookings on the books by departure month (bars) and OTB load factor (lines)")
    p1.add("scatterChart", 454, 214, 420, 232,
           {"Category": ["DimRoute[Market]"], "X": ["Pace 30d YoY %"], "Y": ["Yield YoY %"], "Size": ["OTB Rev Y"]},
           title="Market positioning: 30-day booking pace vs yield",
           objects={"categoryLabels": [{"properties": {"show": lit(True)}}]})
    p1.add("pivotTable", 880, 214, 392, 232,
           {"Rows": ["DimRoute[Market]"], "Columns": ["DimMonth[Month]"], "Values": ["OTB Pax YoY %"]},
           title="Market × month heat map: OTB pax YoY, coloured by signal",
           objects={"values": [{"properties": {"fontSize": lit(7)}}] + back_cf("_Measures.OTB Pax YoY %"),
                    "columnHeaders": [{"properties": {"fontSize": lit(8)}}], "rowHeaders": [{"properties": {"fontSize": lit(8)}}],
                    "grid": [{"properties": {"rowPadding": lit(0)}}],
                    "subTotals": [{"properties": {"rowSubtotals": lit(False), "columnSubtotals": lit(False)}}]})
    p1.add("tableEx", 8, 452, 760, 260,
           {"Values": ["Signal Rank", "DimRoute[Market]", "Signal", "Seats YoY %", "OTB Pax YoY %", "Lead change 7d pax", "Group Share OTB %",
                       "Yield YoY %", "Pace 7d YoY %", "Pace 30d YoY %", "Quadrant"]},
           title="Market watch-list: sorted worst first", sort=("Signal Rank", 1),
           objects=table_fmt(), names=SHORT)
    p1.add("clusteredColumnChart", 774, 452, 220, 260,
           {"Category": ["DimRoute[Dom/Int]"], "Y": ["Lead 30d ago pax", "Lead 7d ago pax", "Lead now pax"]},
           title="Lead over LY (pax)", names=SHORT)
    p1.add("clusteredColumnChart", 1000, 452, 272, 260,
           {"Category": ["DimRoute[Market]"], "Y": ["Pace 7d YoY %", "Pace 30d YoY %"]},
           title="Pickup pax vs same window LY", names=SHORT)

    p2 = Page("ReportSection_drivers", "2 · Drivers & Outlook")
    header_and_slicers(p2, "Page 2 · Drivers & season outlook")
    cards(p2, [("Revenue change", ["Rev change", "OTB Rev YoY %"]),
               ("of which volume", ["Rev change: volume"]), ("of which price / mix", ["Rev change: price"]),
               ("30-day pickup yield", ["Pickup Yield 30d Y", "Pickup Yield 30d YoY %"]),
               ("Revenue per seat", ["Rev per Seat Y", "Rev per Seat YoY %"]),
               ("Group exposure", ["Group Pax OTB Y", "Group Share OTB %"]),
               ("Booking maturity LY", ["Booking Maturity LY %"]),
               ("Projected LF (base)", ["Proj LF Y", "Final LF LY"])])
    p2.add("columnChart", 8, 214, 420, 232, {"Category": ["DimRoute[Market]"], "Y": ["Other Pax OTB Y", "Group Pax OTB Y"]},
           title="Group exposure, Y bookings only (growth vs LY unknown)", names=SHORT)
    p2.add("hundredPercentStackedBarChart", 434, 214, 420, 232,
           {"Category": ["FactClassBookings[Year]"], "Series": ["DimClass[Class Category]"], "Y": ["Class Pax"]},
           title="Fare-category mix: Y so far vs Y-1 final. Timing-affected, not like-for-like")
    p2.add("clusteredColumnChart", 860, 214, 412, 232,
           {"Category": ["DimRoute[Market]"], "Y": ["Connected Share LY Final %", "Connected Share Y %"]},
           title="Connecting share. Timing-affected, not like-for-like", names=SHORT)
    p2.add("clusteredColumnChart", 8, 452, 420, 260, {"Category": ["DimRoute[Market]"], "Y": ["Proj Rev 80% vs LY %", "Proj Rev 94% vs LY %", "Proj Rev vs LY %", "Proj Rev 113.5% vs LY %"]},
           title="Season revenue vs LY final, by share of base pickup", names=SCN)
    p2.add("tableEx", 434, 452, 838, 260,
           {"Values": ["Signal Rank", "DimRoute[Route]", "Signal", "Seats YoY %", "OTB Pax YoY %", "Yield YoY %", "Pace 7d YoY %",
                       "Pace 30d YoY %", "Proj Pax vs LY %", "Proj LF Y", "Proj Rev vs LY %"]},
           title="Route detail by direction: sorted worst first", sort=("Signal Rank", 1),
           objects=table_fmt(), names=SHORT)

    res = RP / "StaticResources" / "RegisteredResources"
    res.mkdir(parents=True, exist_ok=True)
    (res / THEME_NAME).write_text(json.dumps(THEME, indent=2), encoding="utf-8")
    shutil.copy(res / THEME_NAME, OUT / "Airline_theme.json")
    config = {"version": "5.43", "themeCollection": {
        "baseTheme": {"name": "CY24SU06", "version": "5.55", "type": 2},
        "customTheme": {"name": THEME_NAME, "version": "5.55", "type": 1}},
        "activeSectionIndex": 0, "defaultDrillFilterOtherVisuals": True, "linguisticSchemaSyncVersion": 0,
        "settings": {"useNewFilterPaneExperience": True, "allowChangeFilterTypes": True, "useStylableVisualContainerHeader": True},
        "objects": {}}
    report = {"config": json.dumps(config), "layoutOptimization": 0,
              "resourcePackages": [{"resourcePackage": {"name": "RegisteredResources", "type": 1, "disabled": False,
                                                        "items": [{"type": 202, "path": THEME_NAME, "name": THEME_NAME}]}}],
              "sections": [p1.section(0), p2.section(1)], "filters": "[]"}
    (RP / "report.json").write_text(json.dumps(report, indent=2), encoding="utf-8")
    (RP / "definition.pbir").write_text(json.dumps({"version": "1.0", "datasetReference": {
        "byPath": {"path": f"../{NAME}.SemanticModel"}, "byConnection": None}}, indent=2), encoding="utf-8")


def main():
    if (RP / "definition").exists() or (SM / ".pbi").exists():
        sys.exit("STOP: this project was saved from Power BI Desktop. Regenerating would delete that work. "
                 "Use build_page1.py to change page 1, or move the PowerBI folder away first.")
    if OUT.exists():
        shutil.rmtree(OUT)
    OUT.mkdir(parents=True)
    write_model()
    write_report()
    (OUT / f"{NAME}.pbip").write_text(json.dumps({
        "version": "1.0", "artifacts": [{"report": {"path": f"{NAME}.Report"}}],
        "settings": {"enableAutoRecovery": True}}, indent=2), encoding="utf-8")
    (OUT / ".gitignore").write_text("**/.pbi/localSettings.json\n**/.pbi/cache.abf\n", encoding="utf-8")
    print("PBIP written to", OUT, "| DataFolder =", DATA_FOLDER)


if __name__ == "__main__":
    main()
