"""
Rebuilds page 2 (Drivers & Outlook) of a SAVED Power BI project to match Dashboard_Mockup_P2_Drivers.png.

Touches only:  <Report>/definition/pages/ReportSection_drivers/   (visuals + page size)
               the slicer sync setting of the five page 1 slicers
               <SemanticModel>/definition/tables/{MixRow,_Display2}.tmdl and their entries in model.tmdl
Run: python build_page2.py <PowerBI folder>      (Power BI Desktop must be closed; can be rerun after build_page1.py)
"""
import json
import re
import shutil

import build_page1 as P
from build_page1 import add, col, each, gid, ind, lit, mex, pr, series, short, sign, st, static_table, text
from build_page1 import AMBER, BG, DEF, GREEN, GRID, INK, LYG, MUTED, NAVY, P0, RED, ROOT, SKY, SKY2, SM

RPT2 = ROOT / "Airline_Forward.Report" / "definition" / "pages" / "ReportSection_drivers"
M2 = []
_old_table_of = P.table_of
P.table_of = lambda name: "_Display2" if any(x[0] == name for x in M2) else _old_table_of(name)
field = P.field


def m(name, dax, fmt=None):
    M2.append((name, dax, fmt))


# ============================================================================ measures
def seur(x):
    return (f'VAR _v = {x} RETURN IF ( ISBLANK ( _v ), "n/a", IF ( _v < 0, "-€", "+€" ) & SWITCH ( TRUE (), ABS ( _v ) >= 100000, FORMAT ( ABS ( _v ) / 1000000, "0.0" ) & "M", '
            f'ABS ( _v ) >= 10000, FORMAT ( ABS ( _v ) / 1000, "0" ) & "k", FORMAT ( ABS ( _v ), "#,0" ) ) )')


def share(x):
    return f'IF ( [Rev change] = 0, "", FORMAT ( DIVIDE ( {x}, [Rev change] ), "0%" ) & " of the change" )'


m("Break-even pickup", '''VAR _t =
    ADDCOLUMNS (
        CROSSJOIN ( VALUES ( DimRoute[Route] ), VALUES ( DimMonth[Month] ) ),
        "@y", [OTB Pax Y], "@ly", [OTB Pax LY], "@fin", [Final Pax LY], "@cap", [Seats Y], "@capl", [Seats LY],
        "@rev", [OTB Rev Y], "@fr", [Final Rev LY], "@lr", [OTB Rev LY]
    )
VAR _target = [Final Rev LY]
VAR _g =
    ADDCOLUMNS (
        GENERATESERIES ( 0, 2, 0.005 ),
        "@r",
            VAR _f = [Value]
            RETURN
                SUMX (
                    _t,
                    VAR _rem = [@fin] - [@ly]
                    VAR _proj = MIN ( [@y] + _rem * DIVIDE ( [@cap], [@capl] ) * _f, [@cap] )
                    RETURN [@rev] + ( _proj - [@y] ) * DIVIDE ( [@fr] - [@lr], _rem )
                )
    )
VAR _below = FILTER ( _g, [@r] < _target )
VAR _above = FILTER ( _g, [@r] >= _target )
VAR _f0 = MAXX ( _below, [Value] )
VAR _f1 = MINX ( _above, [Value] )
VAR _r0 = MAXX ( _below, [@r] )
VAR _r1 = MINX ( _above, [@r] )
RETURN
    IF (
        NOT ISBLANK ( _target ) && COUNTROWS ( _below ) > 0 && COUNTROWS ( _above ) > 0,
        _f0 + DIVIDE ( _target - _r0, _r1 - _r0 ) * ( _f1 - _f0 )
    )''', "0.0%")
m("Card RevChg", seur("[Rev change]")); m("Chg RevChg", 'FORMAT ( [OTB Rev YoY %], "+0.0%;-0.0%;0.0%" ) & " on the books"'); m("Note RevChg", '"vs LY"'); m("Col RevChg", sign("[Rev change]"))
m("Card Vol", seur("[Rev change: volume]")); m("Chg Vol", share("[Rev change: volume]")); m("Note Vol", '"at LY yield"')
m("Card Price", seur("[Rev change: price]")); m("Chg Price", share("[Rev change: price]")); m("Note Price", '"yield"')
m("Card PYield", '"€" & FORMAT ( [Pickup Yield 30d Y], "0.0" )'); m("Chg PYield", 'FORMAT ( [Pickup Yield 30d YoY %], "+0.0%;-0.0%;0.0%" ) & " vs LY"'); m("Note PYield", '"new bookings"')
m("Card Grp", short("COALESCE ( [Group Pax OTB Y], 0 )")); m("Chg Grp", 'FORMAT ( COALESCE ( [Group Share OTB %], 0 ), "0%" ) & " of the book"'); m("Note Grp", '"exposure"')
m("Card Mat", 'FORMAT ( [Booking Maturity LY %], "0%" )'); m("Chg Mat", '"of LY final"'); m("Note Mat", 'FORMAT ( 1 - [Booking Maturity LY %], "0%" ) & " to come"')
m("Card PLF", 'FORMAT ( [Proj LF Y], "0.0%" )'); m("Chg PLF", 'FORMAT ( ( [Proj LF Y] - [Final LF LY] ) * 100, "+0.0;-0.0;0.0" ) & " pp vs LY final"'); m("Note PLF", '"base case"')
m("Card BE", 'VAR _v = [Break-even pickup] RETURN IF ( ISBLANK ( _v ), "n/a", FORMAT ( _v, "0%" ) )'); m("Chg BE", '"of base pickup"'); m("Note BE", '"to match LY rev"')
AX = "ALLSELECTED ( DimRoute[Market] )"
# group exposure
m("Other k", "DIVIDE ( [Other Pax OTB Y], 1000 )", "0.0"); m("Groups k", "DIVIDE ( [Group Pax OTB Y], 1000 )", "0.0")
m("Label room", f"IF ( NOT ISBLANK ( [OTB Pax Y] ), MAXX ( {AX}, [OTB Pax Y] ) / 1000 * 0.2 )", "0.0")
m("Group Label", 'IF ( NOT ISBLANK ( [OTB Pax Y] ), "groups " & FORMAT ( COALESCE ( [Group Share OTB %], 0 ), "0%" ) )')
m("Group axis max", f"MAXX ( {AX}, [OTB Pax Y] ) / 1000 * 1.2", "0")
# fare mix
m("Mix Pax", '''VAR _yr = IF ( SELECTEDVALUE ( MixRow[Period] ) = "LY", "Y-1", "Y" )
RETURN
    SWITCH (
        SELECTEDVALUE ( MixRow[Segment] ),
        "T", CALCULATE ( [Class Pax], FactClassBookings[Year] = _yr ),
        "Dom", CALCULATE ( [Class Pax], FactClassBookings[Year] = _yr, KEEPFILTERS ( DimRoute[Dom/Int] = "Dom" ) ),
        "Int", CALCULATE ( [Class Pax], FactClassBookings[Year] = _yr, KEEPFILTERS ( DimRoute[Dom/Int] = "Int" ) )
    )''', "#,0")
m("Mix Share", "DIVIDE ( [Mix Pax], CALCULATE ( [Mix Pax], ALL ( DimClass ) ) )", "0%")
m("Mix Label", 'IF ( [Mix Share] >= 0.06, FORMAT ( [Mix Share], "0%" ), "" )')
# connecting share
m("Conn LY", "[Connected Share LY Final %]", "0%"); m("Conn Y", "[Connected Share Y %]", '"    "0%'); m("Conn link", "[Connected Share LY Final %]", "0%")
m("Conn axis max", f"MAXX ( {AX}, MAX ( [Connected Share LY Final %], [Connected Share Y %] ) ) * 1.2", "0%")
# season range
for nm, src in [("R link", "[Proj Rev 80% vs LY %]"), ("R 80", "[Proj Rev 80% vs LY %]"), ("R 94", "[Proj Rev 94% vs LY %]"), ("R base", "[Proj Rev vs LY %]"), ("R 113", "[Proj Rev 113.5% vs LY %]")]:
    m(nm, src, P0)
m("R Label", 'VAR _v = ROUND ( [Proj Rev vs LY %], 2 ) RETURN IF ( NOT ISBLANK ( [Proj Rev vs LY %] ), "    base " & FORMAT ( _v, "+0%;-0%;0%" ) )')
m("R min", f"MIN ( -0.05, MINX ( {AX}, [Proj Rev 80% vs LY %] ) - 0.05 )", "0%"); m("R max", f"MAX ( 0.1, MAXX ( {AX}, [Proj Rev 113.5% vs LY %] ) + 0.18 )", "0%")
# routes
m("W ProjPax", "ROUND ( [Proj Pax vs LY %], 2 )", P0); m("W ProjLF", "[Proj LF Y]", "0%"); m("Col ProjPax", sign("[Proj Pax vs LY %]"))
m("Route Sort", "[Signal Rank] * 1000 + [Proj Rev vs LY %]", "0")


def write_model():
    T = SM / "tables"
    rows = [(f"{a} · {b}", 2 * i + j + 1, sg, pd) for i, (a, sg) in enumerate([("Total", "T"), ("Domestic", "Dom"), ("International", "Int")])
            for j, (b, pd) in enumerate([("LY final", "LY"), ("Y so far", "Y")])]
    (T / "MixRow.tmdl").write_text(static_table("MixRow", [("Row", "string"), ("RowSort", "int64"), ("Segment", "string"), ("Period", "string")], rows, ("Row", "RowSort")), encoding="utf-8")
    out = ["table _Display2", f"\tlineageTag: {gid('_Display2')}", ""]
    for name, dax, fmt in M2:
        out += ([f"\tmeasure '{name}' =", ind(dax, 3)] if "\n" in dax else [f"\tmeasure '{name}' = {dax}"])
        out += ([f"\t\tformatString: {fmt}"] if fmt else []) + ["\t\tdisplayFolder: 9 Display page 2", f"\t\tlineageTag: {gid('m2' + name)}", ""]
    out += ["\tpartition _Display2 = m", "\t\tmode: import", "\t\tsource =",
            ind('let\n    Source = #table(type table [Dummy = text], {}),\n    #"Removed Columns" = Table.RemoveColumns(Source,{"Dummy"})\nin\n    #"Removed Columns"', 4), "", "\tannotation PBI_ResultType = Table"]
    (T / "_Display2.tmdl").write_text("\n".join(out) + "\n", encoding="utf-8")
    p = SM / "model.tmdl"
    t = p.read_text(encoding="utf-8")
    for n in ("MixRow", "_Display2"):
        if f"ref table {n}\n" not in t:
            t = t.replace("ref table _Display\n", f"ref table _Display\nref table {n}\n")
        t = re.sub(r'(annotation PBI_QueryOrder = \[)([^\]]*)\]', lambda k: k.group(0) if f'"{n}"' in k.group(2) else f'{k.group(1)}{k.group(2)},"{n}"]', t)
    p.write_text(t, encoding="utf-8")


# ============================================================================ page
SLICERS = [("s1", "Dom / Int", "DimRoute[Dom/Int]"), ("s2", "Market", "DimRoute[Market]"), ("s3", "Departure month", "DimMonth[Month]"),
           ("s4", "Direction", "DimRoute[Direction]"), ("s5", "Signal", "DimSignal[Signal]")]


def scope(table, column, value):
    return {"data": [{"scopeId": {"Comparison": {"ComparisonKind": 0, "Left": {"Column": {"Expression": {"SourceRef": {"Entity": table}}, "Property": column}},
                                                 "Right": {"Literal": {"Value": f"'{value}'"}}}}}]}


def err(ref, lower, upper):
    """Error bar of a series between two measures."""
    return {"properties": {"errorRange": {"kind": "ErrorRange", "explicit": {"isRelative": lit(False), "lowerBound": mex(lower), "upperBound": mex(upper)}}},
            "selector": {"data": [{"dataViewWildcard": {"matchingOption": 0}}], "metadata": field(ref)[1], "highlightMatching": 1}}


def link_bar(ref, lower, upper, color, width):
    return [pr(series(ref), enabled=True, barShow=True, barColor=col(color), barMatchSeriesColor=False, barWidth=width, barBorderSize=0.0, markerShow=False, labelShow=False, tooltipShow=False), err(ref, lower, upper)]


def dot(ref, color, size):
    return [pr(series(ref), enabled=True, barShow=True, barColor=col(color), barMatchSeriesColor=False, barWidth=1.0, barBorderSize=0.0, markerShow=True, markerShape="circle",
               markerSize=size, labelShow=False, tooltipShow=False), err(ref, ref, ref)]


def build_page():
    # ---- header, tabs, slicers (same as page 1)
    text("p2band", 0, 0, 1920, 65, [("", st(8, "#FFFFFF"))], bg=NAVY)
    text("p2title", 22, 14, 700, 40, [("Airline  |  Forward Commercial Performance", st(17, "#FFFFFF", True))])
    text("p2page", 766, 18, 460, 34, [("Page 2 · Drivers & season outlook", st(13, SKY2))])
    text("p2snap1", 1300, 10, 598, 24, [("Snapshot: reporting date Y vs same date Y-1", st(9, "#FFFFFF"))], "right")
    text("p2snap2", 1300, 32, 598, 24, [("Departures M1–M6  ·  Pax/Rev = on the books (OTB)  ·  Rev net of taxes", st(8.5, SKY2))], "right")
    for nm, lab, x, on, link in [("p2tab1", "1 · Overview", 22, False, "ReportSection_overview"), ("p2tab2", "2 · Drivers & Outlook", 195, True, None)]:
        add(nm, "actionButton", x, 73, 163, 31, link=link, objects={
            "icon": [pr(DEF, shapeType="blank")], "shape": [pr(DEF, tileShape="rectangleRoundedByPixel", rectangleRoundedCurve=5)],
            "fill": [pr(show=True), pr(DEF, fillColor=col(NAVY if on else "#FFFFFF"), transparency=0.0)],
            "outline": [pr(show=True), pr(DEF, lineColor=col(NAVY), weight=1.0)],
            "text": [pr(show=True), pr(DEF, text=lab, fontColor=col("#FFFFFF" if on else NAVY), fontSize=9.0, bold=True, fontFamily="Segoe UI")]})
    for i, (nm, lab, c) in enumerate(SLICERS):
        add("p2" + nm, "slicer", 420 + 221 * i, 66, 206, 56, {"Values": [c]}, objects={
            "data": [pr(mode="Dropdown")], "header": [pr(show=True, text=lab, fontColor=col(MUTED), textSize=8.0, fontFamily="Segoe UI", showRestatement=False)],
            "items": [pr(fontColor=col(INK), background=col("#FFFFFF"), textSize=9.0, fontFamily="Segoe UI")]}, pad=0)
        P.VIS[-1]["visual"]["syncGroup"] = {"groupName": lab, "fieldChanges": True, "filterChanges": True}
    # ---- KPI cards
    cards = [("Revenue change vs LY", "RevChg", "Col RevChg"), ("of which volume", "Vol", AMBER), ("of which price / mix", "Price", AMBER), ("30d pickup yield", "PYield", AMBER),
             ("Group bookings", "Grp", AMBER), ("Booking maturity (LY)", "Mat", AMBER), ("Projected load factor", "PLF", AMBER), ("Break-even pickup", "BE", AMBER)]
    for i, (lab, kk, cc) in enumerate(cards):
        v = f"Card {kk}"
        ref = {"data": [{"dataViewWildcard": {"matchingOption": 0}}], "metadata": field(v)[1], "id": gid("ref2" + kk), "order": 0}
        rid = {"metadata": field(v)[1], "id": gid("ref2" + kk)}
        add("p2kpi" + kk, "cardVisual", 23 + 235.5 * i, 121, 225, 128, {"Data": [v]}, names={v: lab}, box=True, pad=4, objects={
            "outline": [pr(DEF, show=False)], "fillCustom": [pr(DEF, show=False)], "padding": [pr(DEF, paddingSelection="Custom", paddingUniform=4)],
            "label": [pr(DEF, show=True, position="aboveValue", fontSize=9.0, fontColor=col(MUTED), fontFamily="Segoe UI", horizontalAlignment="left")],
            "value": [pr(DEF, fontSize=21.0, bold=True, fontColor=col(INK), fontFamily="Segoe UI", horizontalAlignment="left", textWrap=False)],
            "divider": [pr(DEF, show=False)], "cardCalloutArea": [pr(DEF, show=False)],
            "referenceLabelLayout": [pr(position="below", style="tabular", arrangement="rows", labelSpace=0.0, outerPadding=0.0)],
            "referenceLabel": [pr(DEF, backgroundShow=False), pr(ref, value=mex(f"Chg {kk}"), backgroundShow=False)],
            "referenceLabelTitle": [pr(rid, show=False)],
            "referenceLabelValue": [pr(rid, valueFontSize=10.0, valueBold=True, valueFontColor=col(cc), valueFontFamily="Segoe UI")],
            "referenceLabelDetail": [pr(rid, show=True, detailFontSize=8.0, detailFontColor=col(MUTED), detailFontFamily="Segoe UI"), pr(ref, show=True, detailValue=mex(f"Note {kk}"))]})
    axis = dict(fontSize=9.0, labelColor=col(MUTED), fontFamily="Segoe UI")
    cat = dict(show=True, showAxisTitle=False, preferredCategoryWidth=20.0, **axis)
    grid = dict(gridlineShow=True, gridlineColor=col(GRID), gridlineStyle="solid")
    mk = ("DimRoute[Market]", "Ascending")
    # ---- group exposure
    add("p2groups", "barChart", 23, 253, 768, 400, {"Category": ["DimRoute[Market]"], "Y": ["Other k", "Groups k", "Label room"]},
        names={"Other k": "Other bookings", "Groups k": "Group bookings", "Label room": " "}, box=True, filt="Signal Filter", sort=mk,
        title="Group exposure by market", sub="Y bookings only · LY group bookings at this date are not in the data, so growth is unknown", objects={
            "dataPoint": [pr(series("Other k"), fill=col(SKY)), pr(series("Groups k"), fill=col(AMBER)), pr(series("Label room"), fill=col("#FFFFFF"), fillTransparency=100.0)],
            "legend": [pr(show=True, position="BottomRight", fontSize=8.0, labelColor=col(INK), showTitle=False)],
            "categoryAxis": [pr(innerPadding=25, **cat)],
            "valueAxis": [pr(show=True, showAxisTitle=True, titleText="Pax on the books, Y ('000)", titleFontSize=9.0, titleColor=col(MUTED), start=0.0, end=mex("Group axis max"), labelPrecision=0, **grid, **axis)],
            "labels": [pr(show=True, labelDensity=100), pr(series("Other k"), showSeries=False), pr(series("Groups k"), showSeries=False),
                       pr(series("Label room"), showSeries=True, labelPosition="InsideBase", fontSize=8.0, color=col(INK)), pr(each("Label room"), dynamicLabelValue=mex("Group Label"))]})
    # ---- fare mix
    cc = {"Business": NAVY, "Hi Eco": "#1F5FA8", "Mid Eco": "#3F8FE0", "Lo Eco": "#9CC9F3", "Special": "#C9CFD8", "Groups": AMBER}
    add("p2mix", "barChart", 803, 253, 653, 400, {"Category": ["MixRow[Row]"], "Series": ["DimClass[Class Category]"], "Y": ["Mix Share"]}, box=True,
        sort=("MixRow[Row]", "Ascending"), title="Fare-category mix — timing-affected", sub="Y so far vs LY final · groups tend to book early, high fares late: not like-for-like", objects={
            "dataPoint": [pr(scope("DimClass", "Class Category", k), fill=col(v)) for k, v in cc.items()],
            "legend": [pr(show=True, position="BottomCenter", fontSize=8.0, labelColor=col(INK), showTitle=False)],
            "categoryAxis": [pr(innerPadding=22, maxMarginFactor=30, **cat)],
            "valueAxis": [pr(show=True, showAxisTitle=False, start=0.0, end=1.0, labelPrecision=0, **grid, **axis)],
            "labels": [pr(show=True, labelPosition="InsideCenter", fontSize=8.0, color=col("#FFFFFF"), labelDensity=100),
                       pr(scope("DimClass", "Class Category", "Lo Eco"), color=col(INK)), pr(scope("DimClass", "Class Category", "Special"), color=col(INK)),
                       pr({"data": [{"dataViewWildcard": {"matchingOption": 1}}]}, dynamicLabelValue=mex("Mix Label"))]})
    # ---- connecting share (dumbbell)
    C = [("Conn link", "#FFFFFF"), ("Conn LY", LYG), ("Conn Y", SKY)]
    add("p2connframe", "textbox", 1467, 253, 430, 400, objects={"general": [{"properties": {"paragraphs": [{"textRuns": [{"value": ""}]}]}}]}, box=True,
        title="Connecting share — timing-affected",
        sub="LY final → Y on the books · not like-for-like")
    add("p2conn", "clusteredBarChart", 1474, 306, 416, 314, {"Category": ["DimRoute[Market]"], "Y": [x[0] for x in C]}, names={"Conn LY": "LY final", "Conn Y": "Y on the books", "Conn link": " "}, pad=0,
        filt="Signal Filter", sort=mk, objects={
            "dataPoint": [pr(series(n), fill=col(c), fillTransparency=100.0) for n, c in C],
            "legend": [pr(show=False)], "categoryAxis": [pr(innerPadding=10, **cat)],
            "valueAxis": [pr(show=True, showAxisTitle=False, start=0.0, end=mex("Conn axis max"), labelPrecision=0, **grid, **axis)],
            "error": link_bar("Conn link", "Conn LY", "Conn Y", GRID, 3.0) + dot("Conn LY", LYG, 7.0) + dot("Conn Y", SKY, 7.0),
            "labels": [pr(show=True, labelDensity=100), pr(series("Conn link"), showSeries=False), pr(series("Conn LY"), showSeries=False), pr(series("Conn Y"), showSeries=True, labelPosition="OutsideEnd", fontSize=8.0, color=col(INK))],
            "layout": [pr(clusteredGapOverlaps=True, clusteredGapSize=100.0)]})
    # ---- season range
    R = [("R link", SKY2, " "), ("R 80", MUTED, "pickup 80% of base"), ("R 94", AMBER, "94% (7-day pace)"), ("R 113", SKY, "113.5% (30-day pace)"), ("R base", NAVY, "base")]
    add("p2seasonframe", "textbox", 23, 662, 903, 406, objects={"general": [{"properties": {"paragraphs": [{"textRuns": [{"value": ""}]}]}}]}, box=True,
        title="Season outlook — projected revenue vs LY final, as a range",
        sub="Base = Y OTB + LY remaining pickup × seat change (capped), at LY yield · range = 80% to 113.5% of that pickup")
    add("p2season", "clusteredBarChart", 31, 750, 887, 312, {"Category": ["DimRoute[Market]"], "Y": [x[0] for x in R]}, names={x[0]: x[2] for x in R}, pad=0, filt="Signal Filter", sort=mk, objects={
            "dataPoint": [pr(series(n), fill=col(c), fillTransparency=100.0) for n, c, _ in R],
            "legend": [pr(show=False)], "categoryAxis": [pr(innerPadding=10, **cat)],
            "valueAxis": [pr(show=True, showAxisTitle=False, start=mex("R min"), end=mex("R max"), labelPrecision=0, **grid, **axis)],
            "y1AxisReferenceLine": [pr({"id": "1"}, displayName="LY final", show=True, value=0.0, lineColor=col(MUTED), style="solid", width=1.0, transparency=0.0, position="back", dataLabelShow=False)],
            "error": link_bar("R link", "R 80", "R 113", SKY2, 6.0) + dot("R 80", MUTED, 6.0) + dot("R 94", AMBER, 7.0) + dot("R 113", SKY, 6.0) + dot("R base", NAVY, 8.0),
            "labels": [pr(show=True, labelDensity=100)] + [pr(series(n), showSeries=False) for n, _, _ in R if n != "R 113"] +
                      [pr(series("R 113"), showSeries=True, labelPosition="OutsideEnd", fontSize=8.0, color=col(INK)), pr(each("R 113"), dynamicLabelValue=mex("R Label"))],
            "layout": [pr(clusteredGapOverlaps=True, clusteredGapSize=100.0)]})
    key = [("● ", MUTED, "pickup 80% of base     "), ("● ", AMBER, "94% (7-day pace)     "), ("● ", NAVY, "base     "), ("● ", SKY, "113.5% (30-day pace)")]
    text("p2key", 250, 724, 640, 22, [r for s_, c, t in key for r in ((s_, st(9, c, True)), (t, st(8, INK)))])
    key = [("● ", LYG, "LY final     "), ("● ", SKY, "Y on the books")]
    text("p2key2", 1640, 624, 245, 22, [r for s_, c, t in key for r in ((s_, st(9, c, True)), (t, st(8, INK)))], "right")
    # ---- route table
    W = [("DimRoute[Route]", "Route", 88, None), ("Signal Dot", "Sig.", 62, "Signal Color"), ("W Seats", "Seats", 84, None), ("W Pax", "OTB pax", 92, "Col Pax"), ("W Yield", "Yield", 86, "Col Yield"),
         ("W Pace7", "Pace 7d", 92, "Col Pace7"), ("W Pace30", "Pace 30d", 96, "Col Pace30"), ("W ProjPax", "Proj pax", 94, "Col ProjPax"), ("W ProjLF", "Proj LF", 90, None),
         ("W Proj", "Proj rev", 92, "Col Proj"), ("Route Sort", " ", 6, "White")]
    add("p2routes", "tableEx", 937, 662, 960, 406, {"Values": [w[0] for w in W]}, names={w[0]: w[1] for w in W}, box=True, filt="Signal Filter", sort=("Route Sort", "Ascending"),
        title="Route detail — direction split", sub="Sortable table · red signals first", objects={
            "columnHeaders": [pr(fontSize=8.5, bold=True, fontColor=col(MUTED), backColor=col("#FFFFFF"), outlineStyle=0, autoSizeColumnWidth=False, alignment="Left")],
            "values": [pr(fontSize=9.0, fontColorPrimary=col(INK), fontColorSecondary=col(INK), backColorPrimary=col("#F7F9FB"), backColorSecondary=col("#FFFFFF"), outlineStyle=0)] +
                      [pr(each(w[0]), fontColor=col(w[3])) for w in W if w[3]],
            "columnWidth": [pr({"metadata": field(w[0])[1]}, value=float(w[2])) for w in W],
            "columnFormatting": [pr({"metadata": field(w[0])[1]}, alignment="Center" if w[0] == "Signal Dot" else "Left", styleHeader=True, styleValues=True) for w in W],
            "grid": [pr(gridVertical=False, gridHorizontal=False, rowPadding=4.0, outlineWeight=0.0)], "total": [pr(totals=False)]})


def main():
    assert (RPT2 / "page.json").exists(), "not a saved PBIR project"
    write_model()
    build_page()
    shutil.rmtree(RPT2 / "visuals")
    for j in P.VIS:
        d = RPT2 / "visuals" / j["name"]
        d.mkdir(parents=True)
        (d / "visual.json").write_text(json.dumps(j, indent=2, ensure_ascii=False), encoding="utf-8")
    p = json.loads((RPT2 / "page.json").read_text(encoding="utf-8"))
    p["height"], p["width"] = 1080, 1920
    (RPT2 / "page.json").write_text(json.dumps(p, indent=2, ensure_ascii=False), encoding="utf-8")
    # sync setting on the page 1 slicers, matched by field
    n = 0
    for f in P.RPT.glob("visuals/*/visual.json"):
        j = json.loads(f.read_text(encoding="utf-8"))
        if j["visual"]["visualType"] != "slicer":
            continue
        q = j["visual"]["query"]["queryState"]["Values"]["projections"][0]["queryRef"]
        lab = next(l for _, l, c in SLICERS if c.replace("[", ".").rstrip("]") == q)
        j["visual"]["syncGroup"] = {"groupName": lab, "fieldChanges": True, "filterChanges": True}
        f.write_text(json.dumps(j, indent=2, ensure_ascii=False), encoding="utf-8")
        n += 1
    assert n == 5
    print("page 2 written:", len(P.VIS), "visuals,", len(M2), "measures ->", ROOT)


if __name__ == "__main__":
    main()
