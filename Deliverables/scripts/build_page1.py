"""
Rebuilds page 1 (Overview) of a SAVED Power BI project (PBIR format) to match Dashboard_Mockup_P1_Overview.png.

Touches only:  <Report>/definition/pages/ReportSection_overview/   (visuals + page size)
               <SemanticModel>/definition/tables/{DimSignal,LeadPoint,_Display}.tmdl and their entries in model.tmdl
Run: python build_page1.py <PowerBI folder>      (Power BI Desktop must be closed; can be rerun)
"""
import json
import re
import shutil
import sys
import uuid
from pathlib import Path

ROOT = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).resolve().parents[1] / "PowerBI"
RPT = ROOT / "Airline_Forward.Report" / "definition" / "pages" / "ReportSection_overview"
SM = ROOT / "Airline_Forward.SemanticModel" / "definition"
NS = uuid.UUID("6f1d2c64-5c38-4b0e-9a55-0f3f5b1f7c11")      # stable ids, so a rerun gives identical files

NAVY, SKY, SKY2, LYG, INK, MUTED, GRID = "#0B2545", "#1F7AE0", "#8CC4F5", "#AAB4C3", "#1B2430", "#6B7785", "#E3E7ED"
RED, AMBER, GREEN, BG = "#D64545", "#E8A33D", "#2E9E6B", "#F3F5F8"


def gid(name):
    return str(uuid.uuid5(NS, name))


# ============================================================================ model: 2 tables + display measures
P0, N0 = "+0%;-0%;0%", "+#,0;-#,0;0"


def short(x):
    return (f'VAR _v = {x} RETURN IF ( ISBLANK ( _v ), "n/a", SWITCH ( TRUE (), ABS ( _v ) >= 1000000, FORMAT ( _v / 1000000, "0.00" ) & "M", '
            f'ABS ( _v ) >= 10000, FORMAT ( _v / 1000, "0" ) & "k", FORMAT ( _v, "#,0" ) ) )')


def eur(x):
    return (f'VAR _v = {x} RETURN IF ( ISBLANK ( _v ), "n/a", "€" & SWITCH ( TRUE (), ABS ( _v ) >= 1000000, FORMAT ( _v / 1000000, "0.0" ) & "M", '
            f'ABS ( _v ) >= 10000, FORMAT ( _v / 1000, "0" ) & "k", FORMAT ( _v, "#,0" ) ) )')


def k1(x, plus=False):
    f = '"+0.0;-0.0;0.0"' if plus else '"0.0"'
    return f'FORMAT ( DIVIDE ( {x}, 1000 ), {f} ) & "k"'


def chg(x, tail):
    return f'FORMAT ( {x}, "+0.0%;-0.0%;0.0%" ) & "{tail}"'


def sign(x):
    return f'IF ( ISBLANK ( {x} ), "{MUTED}", IF ( {x} < 0, "{RED}", "{GREEN}" ) )'


M = []          # (name, dax, format)


def m(name, dax, fmt=None):
    M.append((name, dax, fmt))


# KPI cards: value / change line / note / change colour
m("Card Seats", short("[Seats Y]")); m("Chg Seats", chg("[Seats YoY %]", " vs LY")); m("Note Seats", '"supply"')
m("Card Pax", short("[OTB Pax Y]")); m("Chg Pax", chg("[OTB Pax YoY %]", " vs LY")); m("Note Pax", '"LY " & ' + f'({short("[OTB Pax LY]")})')
m("Card Rev", eur("[OTB Rev Y]")); m("Chg Rev", chg("[OTB Rev YoY %]", " vs LY")); m("Note Rev", '"net of taxes"')
m("Card LF", 'FORMAT ( [OTB LF Y], "0.0%" )'); m("Chg LF", 'FORMAT ( [OTB LF Δ pp], "+0.0;-0.0;0.0" ) & " pp vs LY"'); m("Note LF", '"LY " & FORMAT ( [OTB LF LY], "0.0%" )')
m("Card Yield", '"€" & FORMAT ( [Yield Y], "0.0" )'); m("Chg Yield", chg("[Yield YoY %]", " vs LY")); m("Note Yield", '"LY €" & FORMAT ( [Yield LY], "0.0" )')
m("Card Lead", k1("[Lead now pax]")); m("Chg Lead", k1("[Lead change 7d pax]", True) + ' & " in 7 days"'); m("Note Lead", '"7d ago " & ' + k1("[Lead 7d ago pax]"))
m("Card Pace", 'FORMAT ( [Pace 7d YoY %], "+0.0%;-0.0%;0.0%" )'); m("Chg Pace", '"30 days: " & ' + chg("[Pace 30d YoY %]", "")); m("Note Pace", '"pickup pax"')
m("Card Proj", eur("[Proj Rev Y]")); m("Chg Proj", chg("[Proj Rev vs LY %]", " vs LY")); m("Note Proj", 'FORMAT ( [Proj Rev 80% vs LY %], "+0.0%;-0.0%;0.0%" ) & " to " & FORMAT ( [Proj Rev 113.5% vs LY %], "+0.0%;-0.0%;0.0%" )')
m("Col Pax", sign("[OTB Pax YoY %]")); m("Col Rev", sign("[OTB Rev YoY %]")); m("Col LF", sign("[OTB LF Δ pp]"))
m("Col Yield", sign("[Yield YoY %]")); m("Col Lead", sign("[Lead change 7d pax]"))
# month chart
m("Label Pax YoY", 'IF ( NOT ISBLANK ( [OTB Pax YoY %] ), FORMAT ( [OTB Pax YoY %], "+0%;-0%;0%" ) )')
m("Month Signal", 'IF ( NOT ISBLANK ( [Signal] ), "● " & SELECTEDVALUE ( DimMonth[Month] ) )')
m("Red Months", '''VAR _t = FILTER ( VALUES ( DimMonth[Month] ), [Signal] = "Red" )
RETURN "OTB pax Y vs LY (bars) · OTB load factor (lines) · red months: "
    & IF ( COUNTROWS ( _t ) = 0, "none", CONCATENATEX ( _t, DimMonth[Month], ", ", DimMonth[Month] ) )''')
# signal filter and watch-list
m("Signal Filter", 'IF ( NOT ISFILTERED ( DimSignal[Signal] ) || [Signal] IN VALUES ( DimSignal[Signal] ), 1, 0 )', "0")
m("White", '"#FFFFFF"')
m("Signal Dot", 'IF ( NOT ISBLANK ( [Signal] ), "●" )')
m("Watch Sort", "[Signal Rank] * 1000000 + [Lead change 7d pax]", "0")
m("Heat OTB Pax YoY", "IF ( [Signal Filter] = 1, ROUND ( [OTB Pax YoY %], 2 ) )", P0)
for nm, src, fmt in [("W Seats", "[Seats YoY %]", P0), ("W Pax", "[OTB Pax YoY %]", P0), ("W Lead", "[Lead change 7d pax]", N0),
                     ("W Groups", "[Group Share OTB %]", "0%"), ("W Yield", "[Yield YoY %]", P0), ("W LF", "[OTB LF Δ pp]", "+0.0;-0.0;0.0"),
                     ("W Pace7", "[Pace 7d YoY %]", P0), ("W Pace30", "[Pace 30d YoY %]", P0), ("W Proj", "[Proj Rev vs LY %]", P0)]:
    m(nm, f"ROUND ( {src}, {0 if fmt == N0 else 1 if '0.0' in fmt else 2} )" if nm != "W Lead" else src, fmt)
m("Col Pace7", sign("[Pace 7d YoY %]")); m("Col Pace30", sign("[Pace 30d YoY %]")); m("Col Proj", sign("[Proj Rev vs LY %]"))
m("Col Groups", f'IF ( [Group Share OTB %] > 0.3, "{RED}", "{INK}" )')
m("Recommended Focus", '''IF (
    NOT ISBLANK ( [Signal] ),
    VAR _p7 = [Pace 7d YoY %]
    VAR _p30 = [Pace 30d YoY %]
    VAR _y = [Yield YoY %]
    RETURN
        SWITCH (
            TRUE (),
            _p30 >= 0 && _y < 0 && _p7 >= 0, "Raise fares first",
            _p30 >= 0 && _y < 0, "No more discounting; small tests",
            _p30 < 0 && _y >= 0 && _p7 < -0.2, "Diagnose 7-day drop first",
            _p30 < 0 && _y >= 0 && [Group Share OTB %] > 0.3, "Test price; check groups",
            _p30 < 0 && _y >= 0, "Test price",
            _p30 >= 0 && _y >= 0.03, "Protect; watch 7-day pace",
            _p30 >= 0 && _y >= 0, "Watch 7-day pace",
            "Fix: price and demand"
        )
)''')
m("Pax axis max", "CALCULATE ( MAXX ( VALUES ( DimMonth[Month] ), MAX ( [OTB Pax Y], [OTB Pax LY] ) ), ALLSELECTED ( DimMonth ) ) * 1.25", "0")
m("LF axis max", "CALCULATE ( MAXX ( VALUES ( DimMonth[Month] ), MAX ( [OTB LF Y], [OTB LF LY] ) ), ALLSELECTED ( DimMonth ) ) * 1.35", "0.00")
# quadrant axis limits: the mock-up range, widened only when the selection needs it
AX = "ALLSELECTED ( DimRoute[Market] )"
m("X min", f"MIN ( -0.3, MINX ( {AX}, [Pace 30d YoY %] ) - 0.05 )", "0.00"); m("X max", f"MAX ( 1, MAXX ( {AX}, [Pace 30d YoY %] ) + 0.1 )", "0.00")
m("Y min", f"MIN ( -0.2, MINX ( {AX}, [Yield YoY %] ) - 0.03 )", "0.00"); m("Y max", f"MAX ( 0.2, MAXX ( {AX}, [Yield YoY %] ) + 0.03 )", "0.00")
m("Pace min", f"MIN ( -0.6, MINX ( {AX}, MIN ( [Pace 7d YoY %], [Pace 30d YoY %] ) ) - 0.15 )", "0%")
m("Pace max", f"MAX ( 1.1, MAXX ( {AX}, MAX ( [Pace 7d YoY %], [Pace 30d YoY %] ) ) + 0.2 )", "0%")
for nm, src in [("7d", "[Pace 7d YoY %]"), ("30d", "[Pace 30d YoY %]")]:
    m(f"{nm} up", f"VAR _v = ROUND ( {src}, 2 ) RETURN IF ( _v >= 0 && NOT ISBLANK ( {src} ), _v )", P0)
    m(f"{nm} down", f"VAR _v = ROUND ( {src}, 2 ) RETURN IF ( _v < 0, _v )", P0)
# lead by point in time, in '000
for nm, code in [("Lead Int k", "Int"), ("Lead Dom k", "Dom")]:
    m(nm, f'''CALCULATE (
    SWITCH ( SELECTEDVALUE ( LeadPoint[PointSort] ), 1, [Lead 30d ago pax], 2, [Lead 7d ago pax], 3, [Lead now pax] ),
    KEEPFILTERS ( DimRoute[Dom/Int] = "{code}" )
) / 1000''', "0.0")


def ind(t, n):
    return "\n".join("\t" * n + x for x in t.splitlines())


def static_table(name, cols, rows, sort=None):
    out = [f"table {name}", f"\tlineageTag: {gid(name)}", ""]
    for c, dt in cols:
        out += [f"\tcolumn {c}", f"\t\tdataType: {dt}"] + (["\t\tisHidden"] if c.endswith("Sort") else [])
        out += [f"\t\tlineageTag: {gid(name + c)}", "\t\tsummarizeBy: none", f"\t\tsourceColumn: {c}"]
        if sort and c == sort[0]:
            out.append(f"\t\tsortByColumn: {sort[1]}")
        out += ["", "\t\tannotation SummarizationSetBy = Automatic", ""]
    typ = ", ".join(f"{c} = {'text' if dt == 'string' else 'Int64.Type'}" for c, dt in cols)
    body = ", ".join("{" + ", ".join(f'"{v}"' if isinstance(v, str) else str(v) for v in r) + "}" for r in rows)
    out += [f"\tpartition {name} = m", "\t\tmode: import", "\t\tsource =",
            ind("let\n    Source = #table(type table [" + typ + "], {" + body + "})\nin\n    Source", 4), "", "\tannotation PBI_ResultType = Table"]
    return "\n".join(out) + "\n"


def write_model():
    T = SM / "tables"
    (T / "DimSignal.tmdl").write_text(static_table("DimSignal", [("Signal", "string"), ("SignalSort", "int64")],
                                                   [("Red", 1), ("Amber", 2), ("Green", 3)], ("Signal", "SignalSort")), encoding="utf-8")
    (T / "LeadPoint.tmdl").write_text(static_table("LeadPoint", [("Point", "string"), ("PointSort", "int64")],
                                                   [("30 days ago", 1), ("7 days ago", 2), ("Now", 3)], ("Point", "PointSort")), encoding="utf-8")
    out = ["table _Display", f"\tlineageTag: {gid('_Display')}", ""]
    for name, dax, fmt in M:
        out += ([f"\tmeasure '{name}' =", ind(dax, 3)] if "\n" in dax else [f"\tmeasure '{name}' = {dax}"])
        out += ([f"\t\tformatString: {fmt}"] if fmt else []) + ["\t\tdisplayFolder: 8 Display", f"\t\tlineageTag: {gid('m' + name)}", ""]
    out += ["\tpartition _Display = m", "\t\tmode: import", "\t\tsource =",
            ind('let\n    Source = #table(type table [Dummy = text], {}),\n    #"Removed Columns" = Table.RemoveColumns(Source,{"Dummy"})\nin\n    #"Removed Columns"', 4), "", "\tannotation PBI_ResultType = Table"]
    (T / "_Display.tmdl").write_text("\n".join(out) + "\n", encoding="utf-8")
    p = SM / "model.tmdl"
    t = p.read_text(encoding="utf-8")
    for n in ("DimSignal", "LeadPoint", "_Display"):
        if f"ref table {n}\n" not in t:
            t = t.replace("ref table _Measures\n", f"ref table _Measures\nref table {n}\n")
        if f'"{n}"' not in t:
            t = t.replace('"_Measures"]', f'"_Measures", "{n}"]') if '"_Measures"]' in t else re.sub(r'("PBI_QueryOrder = .*)\]', rf'\1, "{n}"]', t)
    p.write_text(t, encoding="utf-8")


# ============================================================================ PBIR helpers
def lit(v):
    if isinstance(v, dict):
        return v
    if isinstance(v, bool):
        s = "true" if v else "false"
    elif isinstance(v, int):
        s = f"{v}L"
    elif isinstance(v, float):
        s = f"{v:g}D"
    else:
        s = "'" + v.replace("'", "''") + "'"
    return {"expr": {"Literal": {"Value": s}}}


def table_of(measure):
    return "_Display" if any(x[0] == measure for x in M) else "_Measures"


def field(ref):
    if "[" in ref:
        t, c = ref[:-1].split("[")
        return {"Column": {"Expression": {"SourceRef": {"Entity": t}}, "Property": c}}, f"{t}.{c}", c
    t = table_of(ref)
    return {"Measure": {"Expression": {"SourceRef": {"Entity": t}}, "Property": ref}}, f"{t}.{ref}", ref


def mex(ref):
    return {"expr": field(ref)[0]}


def col(v):
    """Colour: '#hex' or a measure name."""
    return {"solid": {"color": lit(v) if v.startswith("#") else mex(v)}}


FONT_BUMP = 2.0      # pt added to every font size on both pages (pass lit(x) to keep a size exactly)
FONT_KEYS = {"fontSize", "textSize", "titleFontSize", "valueFontSize", "detailFontSize", "secFontSize"}


def pr(sel=None, **kw):
    kw = {k: (v + FONT_BUMP if k in FONT_KEYS and isinstance(v, float) else v) for k, v in kw.items()}
    o = {"properties": {k: (v if isinstance(v, dict) else lit(v)) for k, v in kw.items()}}
    if sel:
        o["selector"] = sel
    return o


def series(ref):
    return {"metadata": field(ref)[1]}


def each(ref, opt=1):
    return {"data": [{"dataViewWildcard": {"matchingOption": opt}}], "metadata": field(ref)[1]}


DEF = {"id": "default"}
VIS = []


def add(name, vtype, x, y, w, h, roles=None, objects=None, title=None, sub=None, box=False, names=None, sort=None, filt=None, link=None, pad=None):
    z = (len(VIS) + 1) * 1000
    v = {"visualType": vtype}
    if roles:
        qs = {}
        for role, refs in roles.items():
            pj = []
            for r in refs:
                f, q, n = field(r)
                e = {"field": f, "queryRef": q, "nativeQueryRef": n}
                if "Column" in f and role in ("Category", "Rows", "Columns"):
                    e["active"] = True
                if names and r in names:
                    e["displayName"] = names[r]
                pj.append(e)
            qs[role] = {"projections": pj}
        v["query"] = {"queryState": qs}
        if sort:
            v["query"]["sortDefinition"] = {"sort": [{"field": field(sort[0])[0], "direction": sort[1]}], "isDefaultSort": False}
    if objects:
        v["objects"] = objects
    vco = {"background": [pr(show=box, color=col("#FFFFFF"), transparency=0.0)], "border": [pr(show=box, color=col(GRID), radius=6.0)],
           "visualHeader": [pr(show=False)]}
    if title:
        vco["title"] = [pr(show=True, text=title, fontSize=11.0, fontFamily="Segoe UI Semibold", bold=True, fontColor=col(INK))]
    else:
        vco["title"] = [pr(show=False)]
    if sub:
        vco["subTitle"] = [pr(show=True, text=(mex(sub[1:]) if sub.startswith("=") else sub), fontSize=9.0, fontFamily="Segoe UI", fontColor=col(MUTED))]
    if pad is None and box:
        pad = (8, 8, 6, 6)
    if pad is not None:
        q = pad if isinstance(pad, tuple) else (pad,) * 4
        vco["padding"] = [pr(left=float(q[0]), right=float(q[1]), top=float(q[2]), bottom=float(q[3]))]
    if link:
        vco["visualLink"] = [pr(show=True, type="PageNavigation", navigationSection=link)]
    v["visualContainerObjects"] = vco
    v["drillFilterOtherVisuals"] = True
    j = {"$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.14.0/schema.json",
         "name": uuid.uuid5(NS, name).hex[:20], "position": {"x": x, "y": y, "z": z, "height": h, "width": w, "tabOrder": z}, "visual": v}
    if filt:
        f, q, n = field(filt)
        j["filterConfig"] = {"filters": [{"name": uuid.uuid5(NS, name + "f").hex[:20], "field": f, "type": "Advanced", "filter": {
            "Version": 2, "From": [{"Name": "d", "Entity": q.split(".")[0], "Type": 0}],
            "Where": [{"Condition": {"Comparison": {"ComparisonKind": 0, "Left": {"Measure": {"Expression": {"SourceRef": {"Source": "d"}}, "Property": n}},
                                                    "Right": {"Literal": {"Value": "1L"}}}}}]}, "isHiddenInViewMode": True}]}
    VIS.append(j)


def text(name, x, y, w, h, runs, align="left", bg=None):
    groups = runs if isinstance(runs[0], list) else [runs]
    paras = [{"textRuns": [{"value": t, "textStyle": sty} for t, sty in g], "horizontalTextAlignment": align} for g in groups]
    add(name, "textbox", x, y, w, h, objects={"general": [{"properties": {"paragraphs": paras}}]}, pad=0)
    if bg:
        VIS[-1]["visual"]["visualContainerObjects"]["background"] = [pr(show=True, color=col(bg), transparency=0.0)]


def st(size, color, bold=False, italic=False):
    o = {"fontSize": f"{size + FONT_BUMP:g}pt", "color": color, "fontFamily": "Segoe UI"}
    if bold:
        o["fontWeight"] = "bold"
    if italic:
        o["fontStyle"] = "italic"
    return o


# ============================================================================ page
def build_page():
    # ---- header
    text("band", 0, 0, 1920, 65, [("", st(8, "#FFFFFF"))], bg=NAVY)
    text("htitle", 22, 14, 700, 40, [("Airline  |  Forward Commercial Performance", st(17, "#FFFFFF", True))])
    text("hpage", 766, 18, 460, 34, [("Page 1 · Network overview & early signals", st(13, SKY2))])
    text("hsnap1", 1300, 10, 598, 24, [("Snapshot: reporting date Y vs same date Y-1", st(9, "#FFFFFF"))], "right")
    text("hsnap2", 1300, 32, 598, 24, [("Departures M1–M6  ·  Pax/Rev = on the books (OTB)  ·  Rev net of taxes", st(8.5, SKY2))], "right")
    # ---- tabs
    for nm, lab, x, on, link in [("tab1", "1 · Overview", 22, True, None), ("tab2", "2 · Drivers & Outlook", 195, False, "ReportSection_drivers")]:
        add(nm, "actionButton", x, 73, 163, 31, link=link, objects={
            "icon": [pr(DEF, shapeType="blank")],
            "shape": [pr(DEF, tileShape="rectangleRoundedByPixel", rectangleRoundedCurve=5)],
            "fill": [pr(show=True), pr(DEF, fillColor=col(NAVY if on else "#FFFFFF"), transparency=0.0)],
            "outline": [pr(show=True), pr(DEF, lineColor=col(NAVY), weight=1.0)],
            "text": [pr(show=True), pr(DEF, text=lab, fontColor=col("#FFFFFF" if on else NAVY), fontSize=9.0, bold=True, fontFamily="Segoe UI")]})
    # ---- slicers
    for i, (nm, lab, c) in enumerate([("s1", "Dom / Int", "DimRoute[Dom/Int]"), ("s2", "Market", "DimRoute[Market]"), ("s3", "Departure month", "DimMonth[Month]"),
                                      ("s4", "Direction", "DimRoute[Direction]"), ("s5", "Signal", "DimSignal[Signal]")]):
        add(nm, "slicer", 420 + 221 * i, 66, 206, 56, {"Values": [c]}, objects={
            "data": [pr(mode="Dropdown")], "header": [pr(show=True, text=lab, fontColor=col(MUTED), textSize=8.0, fontFamily="Segoe UI", showRestatement=False)],
            "items": [pr(fontColor=col(INK), background=col("#FFFFFF"), textSize=9.0, fontFamily="Segoe UI")]}, pad=0)
    # ---- KPI cards
    cards = [("Seats (capacity)", "Seats", AMBER), ("Pax on the books", "Pax", "Col Pax"), ("Revenue on the books", "Rev", "Col Rev"),
             ("OTB load factor", "LF", "Col LF"), ("Yield (rev / pax)", "Yield", "Col Yield"), ("Lead vs LY (pax)", "Lead", "Col Lead"),
             ("Booking pace (7 days YoY)", "Pace", AMBER), ("Projected revenue (base)", "Proj", AMBER)]
    for i, (lab, kk, cc) in enumerate(cards):
        v = f"Card {kk}"
        ref = {"data": [{"dataViewWildcard": {"matchingOption": 0}}], "metadata": field(v)[1], "id": gid("ref" + kk), "order": 0}
        rid = {"metadata": field(v)[1], "id": gid("ref" + kk)}
        add("kpi" + kk, "cardVisual", 23 + 235.5 * i, 121, 225, 128, {"Data": [v]}, names={v: lab}, box=True, pad=4, objects={
            "outline": [pr(DEF, show=False)], "fillCustom": [pr(DEF, show=False)],
            "padding": [pr(DEF, paddingSelection="Custom", paddingUniform=4)],
            "label": [pr(DEF, show=True, position="aboveValue", fontSize=9.0, fontColor=col(MUTED), fontFamily="Segoe UI", horizontalAlignment="left")],
            "value": [pr(DEF, fontSize=21.0, bold=True, fontColor=col(INK), fontFamily="Segoe UI", horizontalAlignment="left", textWrap=False)],
            "divider": [pr(DEF, show=False)],
            "referenceLabelLayout": [pr(position="below", style="tabular", arrangement="rows", labelSpace=0.0, outerPadding=0.0)],
            "referenceLabel": [pr(DEF, backgroundShow=False), pr(ref, value=mex(f"Chg {kk}"), backgroundShow=False)],
            "cardCalloutArea": [pr(DEF, show=False)],
            "referenceLabelTitle": [pr(rid, show=False)],
            "referenceLabelValue": [pr(rid, valueFontSize=10.0, valueBold=True, valueFontColor=col(cc), valueFontFamily="Segoe UI")],
            "referenceLabelDetail": [pr(rid, show=True, detailFontSize=8.0, detailFontColor=col(MUTED), detailFontFamily="Segoe UI"), pr(ref, show=True, detailValue=mex(f"Note {kk}"))]})
    # ---- month chart
    Y, LY, LFY, LFL = "OTB Pax Y", "OTB Pax LY", "OTB LF Y", "OTB LF LY"
    axis = dict(fontSize=9.0, labelColor=col(MUTED), fontFamily="Segoe UI")
    add("month", "lineClusteredColumnComboChart", 23, 253, 691, 400, {"Category": ["DimMonth[Month]"], "Y": [LY, Y], "Y2": [LFY, LFL]},
        names={LY: "OTB LY (same date)", Y: "OTB Y", LFY: "OTB LF Y", LFL: "OTB LF LY"}, box=True, pad=(8, 8, 6, 36),
        title="Bookings on the books by departure month", sub="=Red Months", objects={
            "dataPoint": [pr(series(LY), fill=col(LYG)), pr(series(Y), fill=col(SKY)), pr(series(LFY), fill=col(NAVY)), pr(series(LFL), fill=col(MUTED))],
            "lineStyles": [pr(showMarker=True, strokeWidth=2.0, markerSize=6.0), pr(series(LFL), lineStyle="dashed", strokeWidth=2.0)],
            "legend": [pr(show=True, position="TopRight", fontSize=8.0, labelColor=col(INK), showTitle=False)],
            "categoryAxis": [pr(show=False, showAxisTitle=False, innerPadding=24)],
            "valueAxis": [pr(show=True, showAxisTitle=True, titleText="Pax on the books", titleFontSize=9.0, titleColor=col(MUTED), start=0.0, end=mex("Pax axis max"), labelDisplayUnits=1000.0,
                             gridlineColor=col(GRID), gridlineStyle="solid", secShow=True, secShowAxisTitle=False, secStart=0.0, secEnd=mex("LF axis max"), secFontSize=9.0,
                             secLabelColor=col(MUTED), secLabelPrecision=0, **axis)],
            "labels": [pr(show=True), pr(series(LY), showSeries=False), pr(series(LFY), showSeries=False), pr(series(LFL), showSeries=False),
                       pr(series(Y), showSeries=True, fontSize=9.0, bold=True, color=col(INK), labelPosition="OutsideEnd"),
                       pr(each(Y), dynamicLabelValue=mex("Label Pax YoY"))],
            "layout": [pr(clusteredGapSize=0.0)]})
    add("monthsig", "pivotTable", 106, 612, 560, 40, {"Columns": ["DimMonth[Month]"], "Values": ["Month Signal"]}, pad=0, objects={
        "columnHeaders": [pr(fontSize=lit(6.0), fontColor=col("#FFFFFF"), backColor=col("#FFFFFF"), outlineStyle=0, autoSizeColumnWidth=False, columnAdjustment="growToFit")],
        "values": [pr(fontSize=10.0, bold=True, backColorPrimary=col("#FFFFFF"), backColorSecondary=col("#FFFFFF"), outlineStyle=0),
                   pr(each("Month Signal"), fontColor=col("Signal Color"))],
        "columnFormatting": [pr({"metadata": field("Month Signal")[1]}, alignment="Center", styleHeader=True, styleValues=True)],
        "columnWidth": [pr({"metadata": field("Month Signal")[1]}, value=90.0)],
        "grid": [pr(gridVertical=False, gridHorizontal=False, rowPadding=0.0, outlineWeight=0.0)],
        "subTotals": [pr(rowSubtotals=False, columnSubtotals=False)]})
    # ---- quadrant
    zero = dict(show=True, value=0.0, lineColor=col(MUTED), style="solid", width=1.0, transparency=0.0, position="back", dataLabelShow=False)
    add("quad", "scatterChart", 726, 253, 633, 400, {"Category": ["DimRoute[Market]"], "X": ["Pace 30d YoY %"], "Y": ["Yield YoY %"], "Size": ["OTB Rev Y"]},
        box=True, filt="Signal Filter", title="Market positioning — booking pace vs yield", sub="Bubble = OTB revenue · colour = signal · both axes like-for-like", objects={
            "dataPoint": [pr({"data": [{"dataViewWildcard": {"matchingOption": 1}}]}, fill=col("Signal Color"))],
            "legend": [pr(show=False)], "colorBorder": [pr(show=False)], "bubbles": [pr(bubbleSize=-18)],
            "categoryLabels": [pr(show=True, fontSize=9.0, bold=True, color=col(INK))],
            "xAxisReferenceLine": [pr({"id": "1"}, displayName="Zero pace", **zero)], "y1AxisReferenceLine": [pr({"id": "2"}, displayName="Zero yield", **zero)],
            "categoryAxis": [pr(show=True, showAxisTitle=True, titleText="Last-30-day pickup vs LY, %", titleFontSize=9.0, titleColor=col(MUTED), start=mex("X min"), end=mex("X max"),
                                gridlineShow=True, gridlineColor=col(GRID), gridlineStyle="solid", labelPrecision=0, **axis)],
            "valueAxis": [pr(show=True, showAxisTitle=True, titleText="OTB yield YoY, %", titleFontSize=9.0, titleColor=col(MUTED), start=mex("Y min"), end=mex("Y max"),
                             gridlineShow=True, gridlineColor=col(GRID), gridlineStyle="solid", labelPrecision=0, **axis)]})
    cap = st(7.5, MUTED, italic=True)
    for nm, x, y, w, a, t1, t2 in [("q1", 800, 310, 200, "left", "YIELD UP, PACE DOWN", "diagnose, then test price"), ("q2", 1105, 310, 240, "right", "PACE AND YIELD UP", "protect"),
                                   ("q3", 800, 572, 200, "left", "PACE AND YIELD DOWN", "fix"), ("q4", 1065, 572, 280, "right", "PACE UP, YIELD DOWN", "test price up where 7-day pace holds")]:
        text(nm, x, y, w, 34, [[(t1, cap)], [(t2, cap)]], a)
    # ---- heat map
    H = "Heat OTB Pax YoY"
    add("heat", "pivotTable", 1371, 253, 526, 400, {"Rows": ["DimRoute[Market]"], "Columns": ["DimMonth[Month]"], "Values": [H]}, box=True,
        names={"DimRoute[Market]": " "}, title="Market × month heat map", sub="OTB pax YoY % · colour = RAG signal of that cell", objects={
            "columnHeaders": [pr(fontSize=9.5, fontColor=col(MUTED), backColor=col("#FFFFFF"), alignment="Center", titleAlignment="Center", outlineStyle=0, autoSizeColumnWidth=False, columnAdjustment="growToFit")],
            "rowHeaders": [pr(fontSize=9.5, fontColor=col(MUTED), backColor=col("#FFFFFF"), outlineStyle=0, showExpandCollapseButtons=False)],
            "values": [pr(fontSize=9.0, bold=True, outlineStyle=0, bandedRowHeaders=False), pr(each(H), backColor=col("Signal Color"), fontColor=col("#FFFFFF"))],
            "columnFormatting": [pr({"metadata": field(H)[1]}, alignment="Center", styleHeader=True, styleValues=True)],
            "columnWidth": [pr({"metadata": "DimRoute.Market"}, value=45.0), pr({"metadata": field(H)[1]}, value=76.0)],
            "grid": [pr(gridVertical=True, gridVerticalColor=col("#FFFFFF"), gridVerticalWeight=4.0, gridHorizontal=True, gridHorizontalColor=col("#FFFFFF"),
                        gridHorizontalWeight=4.0, rowPadding=1.0, outlineWeight=0.0)],
            "subTotals": [pr(rowSubtotals=False, columnSubtotals=False)]})
    # ---- watch-list
    W = [("DimRoute[Market]", "Market", 72, None), ("Signal Dot", "Signal", 62, "Signal Color"), ("W Seats", "Seats", 62, None), ("W Pax", "OTB pax", 70, "Col Pax"),
         ("W Lead", "Lead 7d Δ", 76, "Col Lead"), ("W Groups", "Groups %", 74, "Col Groups"), ("W Yield", "Yield", 62, "Col Yield"), ("W LF", "LF Δpp", 64, "Col LF"),
         ("W Pace7", "Pace 7d", 66, "Col Pace7"), ("W Pace30", "Pace 30d", 70, "Col Pace30"), ("W Proj", "Proj. rev", 70, "Col Proj"), ("Recommended Focus", "Recommended focus", 235, None), ("Watch Sort", " ", 6, "White")]
    add("watch", "tableEx", 23, 662, 1017, 406, {"Values": [w[0] for w in W]}, names={w[0]: w[1] for w in W}, box=True, filt="Signal Filter", sort=("Watch Sort", "Ascending"),
        title="Market watch-list — sorted by urgency", sub="RAG = early-warning signal. Groups % = share of Y bookings (exposure, not compared with LY).", objects={
            "columnHeaders": [pr(fontSize=8.5, bold=True, fontColor=col(MUTED), backColor=col("#FFFFFF"), outlineStyle=0, autoSizeColumnWidth=False, alignment="Left")],
            "values": [pr(fontSize=9.0, fontColorPrimary=col(INK), fontColorSecondary=col(INK), backColorPrimary=col("#F7F9FB"), backColorSecondary=col("#FFFFFF"), outlineStyle=0),
                       pr({"metadata": "DimRoute.Market"}, bold=True)] + [pr(each(w[0]), fontColor=col(w[3])) for w in W if w[3]] + [pr({"metadata": field("Signal Dot")[1]}, fontSize=12.0)],
            "columnWidth": [pr({"metadata": field(w[0])[1]}, value=float(w[2])) for w in W],
            "columnFormatting": [pr({"metadata": field(w[0])[1]}, alignment="Center" if w[0] == "Signal Dot" else "Left", styleHeader=True, styleValues=True) for w in W],
            "grid": [pr(gridVertical=False, gridHorizontal=False, rowPadding=4.0, outlineWeight=0.0)], "total": [pr(totals=False)]})
    # ---- lead
    add("lead", "columnChart", 1052, 662, 330, 406, {"Category": ["LeadPoint[Point]"], "Y": ["Lead Int k", "Lead Dom k"]}, names={"Lead Int k": "International", "Lead Dom k": "Domestic"},
        box=True, sort=("LeadPoint[Point]", "Ascending"), title="Lead over LY ('000 pax)", sub="Rebuilt from 7/30-day pickup", objects={
            "dataPoint": [pr(series("Lead Int k"), fill=col(NAVY)), pr(series("Lead Dom k"), fill=col(SKY2))],
            "legend": [pr(show=True, position="TopCenter", fontSize=8.0, labelColor=col(INK), showTitle=False)],
            "categoryAxis": [pr(show=True, showAxisTitle=False, innerPadding=25, **dict(axis, fontSize=lit(10.0)))],
            "valueAxis": [pr(show=True, showAxisTitle=False, gridlineColor=col(GRID), gridlineStyle="solid", labelPrecision=0, **axis)],
            "labels": [pr(show=True, labelPosition="InsideCenter", fontSize=8.0), pr(series("Lead Int k"), color=col("#FFFFFF")), pr(series("Lead Dom k"), color=col(INK))],
            "totals": [pr(show=True, fontSize=9.0, bold=True, color=col(INK))]})
    # ---- momentum: one chart, each window split into an up and a down measure, so colour follows the sign under any filter
    PM = [("7d up", GREEN), ("7d down", RED), ("30d up", "#A3D3BC"), ("30d down", "#EDAAAA")]
    add("pace", "clusteredBarChart", 1394, 662, 503, 406, {"Category": ["DimRoute[Market]"], "Y": [x[0] for x in PM]}, box=True,
        filt="Signal Filter", sort=("DimRoute[Market]", "Ascending"), title="Booking momentum — pickup pax YoY",
        sub="Last 7 days (solid) / last 30 days (light) vs same window LY", objects={
            "dataPoint": [pr(series(n), fill=col(c)) for n, c in PM],
            "legend": [pr(show=False)],
            "categoryAxis": [pr(show=True, showAxisTitle=False, preferredCategoryWidth=20.0, innerPadding=4, **axis)],
            "valueAxis": [pr(show=True, showAxisTitle=False, start=mex("Pace min"), end=mex("Pace max"), gridlineShow=True, gridlineColor=col(GRID), gridlineStyle="solid", **axis)],
            "labels": [pr(show=True, labelPosition="OutsideEnd", fontSize=8.0, color=col(INK), labelDensity=100)],
            "layout": [pr(clusteredGapOverlaps=False, clusteredGapSize=0.0)]})


def main():
    assert (RPT / "page.json").exists(), "not a saved PBIR project"
    write_model()
    build_page()
    shutil.rmtree(RPT / "visuals")
    for j in VIS:
        d = RPT / "visuals" / j["name"]
        d.mkdir(parents=True)
        (d / "visual.json").write_text(json.dumps(j, indent=2, ensure_ascii=False), encoding="utf-8")
    p = json.loads((RPT / "page.json").read_text(encoding="utf-8"))
    p["height"], p["width"] = 1080, 1920
    (RPT / "page.json").write_text(json.dumps(p, indent=2, ensure_ascii=False), encoding="utf-8")
    print("page 1 written:", len(VIS), "visuals,", len(M), "display measures ->", ROOT)


if __name__ == "__main__":
    main()
