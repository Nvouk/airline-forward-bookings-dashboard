"""Exports the KPI results the deck needs as JSON (consumed by build_deck.js)."""
import json
from pathlib import Path
import pandas as pd
from analysis import build, MONTHS, MARKETS, CAT_ORDER

R = build()
OUT = Path(__file__).resolve().parent / "deck_data.json"


def rec(df):
    d = df.reset_index().to_dict(orient="records")
    return [{k: (None if (isinstance(v, float) and pd.isna(v)) else v) for k, v in r.items()} for r in d]


dom_int = R["raw"][2].groupby(["Dom/Int", "Year", "Class Category"])["Pax"].sum()
dom_int = (dom_int / dom_int.groupby(level=[0, 1]).transform("sum") * 100).unstack("Class Category")[CAT_ORDER]
mix = {"Network LY final": R["class_net"].loc["Y-1"].to_dict(), "Network Y OTB": R["class_net"].loc["Y"].to_dict(),
       "Domestic LY final": dom_int.loc[("Dom", "Y-1")].to_dict(), "Domestic Y OTB": dom_int.loc[("Dom", "Y")].to_dict(),
       "International LY final": dom_int.loc[("Int", "Y-1")].to_dict(), "International Y OTB": dom_int.loc[("Int", "Y")].to_dict()}

data = {
    "net": rec(R["net"])[0],
    "domint": rec(R["domint"]),
    "month": rec(R["month"].reindex(MONTHS)),
    "market": rec(R["market"].reindex(MARKETS)),
    "route": rec(R["route"]),
    "market_month": rec(R["market_month"]),
    "class_mix": mix,
    "cat_order": CAT_ORDER,
    "conn": rec(R["conn"].reindex(MARKETS)),
    "checks": rec(R["checks"]),
    "scenarios": rec(R["scenarios"]),
    "fit_range": rec(R["fit_range"]),
}
OUT.write_text(json.dumps(data, indent=1, default=float), encoding="utf-8")
print("written", OUT)
