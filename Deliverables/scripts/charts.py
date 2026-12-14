"""Charts for the deck + high-fidelity Power BI dashboard mock-ups (matplotlib)."""
from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, Rectangle
from matplotlib.colors import to_rgb

from analysis import build, project, SCENARIOS, MONTHS, MARKETS, CAT_ORDER

OUT = Path(__file__).resolve().parents[1]
CH = OUT / "charts"
CH.mkdir(exist_ok=True)

NAVY = "#0B2545"; SKY = "#1F7AE0"; SKY2 = "#8CC4F5"; LY = "#AAB4C3"; INK = "#1B2430"; MUTED = "#6B7785"
BG = "#F3F5F8"; CARD = "#FFFFFF"; GRID = "#E3E7ED"
RED = "#D64545"; AMBER = "#E8A33D"; GREEN = "#2E9E6B"
RAG = {"Red": RED, "Amber": AMBER, "Green": GREEN}
CAT_COL = {"Business": "#0B2545", "Hi Eco": "#1F5FA8", "Mid Eco": "#3F8FE0", "Lo Eco": "#9CC9F3",
           "Special": "#C9CFD8", "Groups": "#E8A33D"}

plt.rcParams.update({
    "font.family": "Segoe UI", "font.size": 10, "axes.edgecolor": GRID, "axes.labelcolor": MUTED,
    "xtick.color": MUTED, "ytick.color": MUTED, "axes.spines.top": False, "axes.spines.right": False,
    "axes.titleweight": "bold", "axes.titlesize": 11, "axes.titlecolor": INK, "axes.titlelocation": "left",
})

R = build()
SC = {f: (project(R["base"], f)[1].sum() / R["base"].FinRev_LY.sum() - 1) * 100 for f in SCENARIOS}


def kpax(v, d=1):
    v = round(v / 1000, d) + 0.0
    return f"{v:+.{d}f}k"


def pct(v, d=1, plus=True):
    if pd.isna(v):
        return "n/a"
    v = round(v, d) + 0.0  # avoid "-0.0"
    return f"{v:.{d}f}%" if (v == 0 or not plus) else f"{v:+.{d}f}%"


def _clean(ax, grid_axis="y"):
    ax.grid(axis=grid_axis, color=GRID, lw=0.8)
    ax.set_axisbelow(True)
    ax.spines["left"].set_visible(False)
    ax.tick_params(length=0)


# ============================================================================ chart primitives
def month_chart(ax, compact=False):
    m = R["month"].reindex(MONTHS)
    x = np.arange(len(MONTHS)); w = 0.38
    ax.bar(x - w / 2, m["OTB Pax LY"] / 1000, w, color=LY, label="OTB LY (same date)")
    ax.bar(x + w / 2, m["OTB Pax Y"] / 1000, w, color=SKY, label="OTB Y")
    for i, (_, r) in enumerate(m.iterrows()):
        ax.text(i + w / 2, r["OTB Pax Y"] / 1000 + 1, pct(r["OTB Pax YoY %"], 0), ha="center", va="bottom",
                fontsize=8 if compact else 9, color=INK, fontweight="bold")
    ax.set_xticks(x, [f"● {mo}" for mo in MONTHS])
    for t, sg in zip(ax.get_xticklabels(), m["Signal"]):
        t.set_color(RAG[sg]); t.set_fontweight("bold")
    ax.set_ylabel("Pax on the books ('000)")
    _clean(ax)
    ax2 = ax.twinx()
    ax2.plot(x, m["OTB LF Y %"], color=NAVY, marker="o", lw=2, label="OTB LF Y")
    ax2.plot(x, m["OTB LF LY %"], color=MUTED, marker="o", lw=1.5, ls="--", label="OTB LF LY")
    ax2.set_ylim(0, max(m["OTB LF Y %"]) * 1.35)
    ax2.yaxis.set_major_formatter(lambda v, _: f"{v:.0f}%")
    ax2.spines[["top", "right", "left"]].set_visible(False)
    ax2.tick_params(length=0, colors=MUTED)
    ax.set_ylim(0, max(m["OTB Pax Y"]) / 1000 * 1.25)
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, frameon=False, ncol=4, fontsize=8, loc="upper right")
    # flag M4
    i4 = MONTHS.index("M4")
    ax.annotate("M4: pax growth below\nseat growth, pace negative", xy=(i4 + w / 2, m.loc["M4", "OTB Pax Y"] / 1000),
                xytext=(i4 + 0.6, max(m["OTB Pax Y"]) / 1000 * 0.72), fontsize=8, color=RED,
                arrowprops=dict(arrowstyle="-", color=RED, lw=1))


def quadrant_chart(ax, compact=False):
    m = R["market"]
    x = m["Pace 30d YoY %"]; y = m["Yield YoY %"]
    s = m["OTB Rev Y"] / m["OTB Rev Y"].max() * (900 if not compact else 650) + 260
    ax.axhline(0, color=MUTED, lw=1); ax.axvline(0, color=MUTED, lw=1)
    xl = (-30, 100); yl = (-17, 17)
    ax.set_xlim(*xl); ax.set_ylim(*yl)
    q = dict(fontsize=8.5 if not compact else 7.5, color=MUTED, style="italic")
    ax.text(xl[1] - 1, yl[1] - 1, "PACE AND YIELD UP\nprotect", ha="right", va="top", **q)
    ax.text(xl[1] - 1, yl[0] + 1, "PACE UP, YIELD DOWN\ntest price up where 7-day pace holds", ha="right", va="bottom", **q)
    ax.text(xl[0] + 1, yl[1] - 1, "YIELD UP, PACE DOWN\ndiagnose, then test price", ha="left", va="top", **q)
    ax.text(xl[0] + 1, yl[0] + 1, "PACE AND YIELD DOWN\nnone today", ha="left", va="bottom", **q)
    ax.scatter(x, y, s=s, c=[RAG[v] for v in m["Signal"]], alpha=0.85, edgecolor="white", lw=1.5, zorder=3)
    for mk, xx, yy in zip(m.index, x, y):
        ax.text(xx, yy, mk, ha="center", va="center", fontsize=8 if compact else 9, color="white",
                fontweight="bold", zorder=4)
    ax.set_xlabel("Last-30-day pickup vs LY, %")
    ax.set_ylabel("OTB yield YoY, %")
    ax.xaxis.set_major_formatter(lambda v, _: f"{v:+.0f}%")
    ax.yaxis.set_major_formatter(lambda v, _: f"{v:+.0f}%")
    _clean(ax, "both")


def heatmap(ax, compact=False):
    mm = R["market_month"].reset_index()
    vals = mm.pivot(index="Market", columns="Month", values="OTB Pax YoY %").reindex(MARKETS)[MONTHS]
    sig = mm.pivot(index="Market", columns="Month", values="Signal").reindex(MARKETS)[MONTHS]
    for i, mk in enumerate(MARKETS):
        for j, mo in enumerate(MONTHS):
            c = RAG[sig.loc[mk, mo]]
            ax.add_patch(Rectangle((j, i), 0.94, 0.9, color=c, alpha=0.85, lw=0))
            v = vals.loc[mk, mo]
            ax.text(j + 0.47, i + 0.45, f"{v:+.0f}%", ha="center", va="center", color="white",
                    fontsize=7.5 if compact else 8.5, fontweight="bold")
    ax.set_xlim(0, 6); ax.set_ylim(len(MARKETS), 0)
    ax.set_xticks(np.arange(6) + 0.47, MONTHS); ax.set_yticks(np.arange(len(MARKETS)) + 0.45, MARKETS)
    ax.tick_params(length=0)
    for sp in ax.spines.values():
        sp.set_visible(False)
    ax.xaxis.tick_top()


def pace_chart(ax, compact=False):
    m = R["market"].reindex(MARKETS)
    y = np.arange(len(MARKETS)); h = 0.38
    p7 = m["Pace 7d YoY %"].clip(-60, 100); p30 = m["Pace 30d YoY %"].clip(-60, 100)
    ax.barh(y - h / 2, p7, h, color=[GREEN if v >= 0 else RED for v in p7], alpha=0.95, label="Last 7 days")
    ax.barh(y + h / 2, p30, h, color=[GREEN if v >= 0 else RED for v in p30], alpha=0.45, label="Last 30 days")
    for yy, a, b in zip(y, m["Pace 7d YoY %"], m["Pace 30d YoY %"]):
        ax.text(a + (2 if a >= 0 else -2), yy - h / 2, pct(a, 0), va="center", ha="left" if a >= 0 else "right", fontsize=7.5, color=INK)
        ax.text(b + (2 if b >= 0 else -2), yy + h / 2, pct(b, 0), va="center", ha="left" if b >= 0 else "right", fontsize=7.5, color=MUTED)
    ax.axvline(0, color=MUTED, lw=1)
    ax.set_yticks(y, MARKETS); ax.invert_yaxis()
    ax.set_xlim(-70, 115)
    ax.xaxis.set_major_formatter(lambda v, _: f"{v:+.0f}%")
    _clean(ax, "x")
    from matplotlib.patches import Patch
    ax.legend(handles=[Patch(color=MUTED, alpha=0.95, label="Last 7 days (solid)"),
                       Patch(color=MUTED, alpha=0.45, label="Last 30 days (light)")],
              frameon=False, fontsize=8, loc="lower right")


def groups_chart(ax, compact=False):
    """Group exposure only: no LY comparison, because LY group bookings at this date are not in the data."""
    m = R["market"].reindex(MARKETS)
    grp = m["Group Pax Y"]
    oth = m["OTB Pax Y"] - grp
    y = np.arange(len(MARKETS))
    ax.barh(y, oth / 1000, color=SKY, label="Other bookings")
    ax.barh(y, grp / 1000, left=oth / 1000, color=AMBER, label="Group bookings")
    for yy, t, sh in zip(y, m["OTB Pax Y"], m["Group Share OTB %"]):
        ax.text(t / 1000 + 0.8, yy, f"groups {sh:.0f}%", va="center", fontsize=8, color=INK)
    ax.set_yticks(y, MARKETS); ax.invert_yaxis()
    ax.set_xlabel("Pax on the books, Y ('000)")
    ax.set_xlim(0, 50)
    _clean(ax, "x")
    ax.legend(frameon=False, fontsize=8, loc="lower right")


def lead_chart(ax, compact=False):
    d = R["domint"]
    x = np.arange(3)
    cols = ["Lead 30d ago pax", "Lead 7d ago pax", "Lead now pax"]
    dom = d.loc["Dom", cols].astype(float).values / 1000 + 1e-9
    itl = d.loc["Int", cols].astype(float).values / 1000 + 1e-9
    ax.bar(x, itl, 0.55, color=NAVY, label="International")
    ax.bar(x, dom, 0.55, bottom=itl, color=SKY2, label="Domestic")
    for i in range(3):
        ax.text(i, itl[i] / 2, f"{itl[i]:.1f}", ha="center", va="center", color="white", fontsize=8)
        ax.text(i, itl[i] + dom[i] / 2, f"{dom[i]:.1f}", ha="center", va="center", color=INK, fontsize=8)
        ax.text(i, itl[i] + dom[i] + 1.5, f"{itl[i] + dom[i]:.1f}k", ha="center", fontsize=9, fontweight="bold", color=INK)
    ax.set_xticks(x, ["30 days ago", "7 days ago", "Now"])
    ax.set_ylim(0, 92)
    _clean(ax)
    ax.legend(frameon=False, fontsize=8, ncol=2, loc="upper center")


def class_mix_chart(ax, compact=False):
    cm = R["class_market"]
    rows = []
    labels = []
    for seg in ["Dom", "Int"]:
        pass
    net = R["class_net"]
    dom_int = R["raw"][2].groupby(["Dom/Int", "Year", "Class Category"])["Pax"].sum()
    dom_int = (dom_int / dom_int.groupby(level=[0, 1]).transform("sum") * 100).unstack("Class Category")[CAT_ORDER]
    for seg, df in [("Network", net), ("Domestic", dom_int.loc["Dom"]), ("International", dom_int.loc["Int"])]:
        rows.append(df.loc["Y-1"]); labels.append(f"{seg}\nLY final")
        rows.append(df.loc["Y"]); labels.append(f"{seg}\nY OTB")
    data = pd.DataFrame(rows)
    y = np.array([0, 0.85, 2.1, 2.95, 4.2, 5.05])
    left = np.zeros(len(data))
    for c in CAT_ORDER:
        ax.barh(y, data[c], left=left, color=CAT_COL[c], label=c, height=0.75)
        for yy, l, v in zip(y, left, data[c]):
            if v >= 6:
                ax.text(l + v / 2, yy, f"{v:.0f}%", ha="center", va="center", fontsize=7.5,
                        color="white" if c in ("Business", "Hi Eco", "Mid Eco", "Groups") else INK)
        left += data[c].values
    ax.set_yticks(y, labels, fontsize=8)
    ax.invert_yaxis(); ax.set_xlim(0, 100)
    ax.xaxis.set_major_formatter(lambda v, _: f"{v:.0f}%")
    _clean(ax, "x")
    ax.legend(frameon=False, fontsize=7.5, ncol=6, loc="upper center", bbox_to_anchor=(0.5, -0.08))


def flow_chart(ax, compact=False):
    cs = R["conn"].reindex(MARKETS)
    y = np.arange(len(MARKETS))
    for yy, a, b in zip(y, cs["Y-1"], cs["Y"]):
        ax.plot([a, b], [yy, yy], color=GRID, lw=3, zorder=1)
    ax.scatter(cs["Y-1"], y, color=LY, s=60, zorder=2, label="LY final")
    ax.scatter(cs["Y"], y, color=SKY, s=60, zorder=3, label="Y on the books")
    for yy, b in zip(y, cs["Y"]):
        ax.text(b + 1.2, yy, f"{b:.0f}%", va="center", fontsize=8, color=INK)
    ax.set_yticks(y, MARKETS); ax.invert_yaxis()
    ax.xaxis.set_major_formatter(lambda v, _: f"{v:.0f}%")
    ax.set_xlim(0, 42)
    _clean(ax, "x")
    ax.legend(frameon=False, fontsize=8, loc="lower right")


def projection_chart(ax, compact=False):
    """Projected revenue vs LY final: range over remaining-pickup scenarios."""
    b = R["base"]
    y = np.arange(len(MARKETS))
    vals = {}
    for f in SCENARIOS:
        rev = project(b, f)[1].groupby(b.Market).sum()
        vals[f] = ((rev / b.groupby("Market").FinRev_LY.sum() - 1) * 100).reindex(MARKETS).values
    lo, mid, base, hi = (vals[f] for f in SCENARIOS)
    ax.hlines(y, lo, hi, color=SKY2, lw=6, zorder=1)
    ax.scatter(lo, y, color=MUTED, s=26, zorder=3, label="pickup 80% of base")
    ax.scatter(mid, y, color=AMBER, s=34, zorder=3, label="94% (7-day pace)")
    ax.scatter(base, y, color=NAVY, s=44, zorder=4, label="base")
    ax.scatter(hi, y, color=SKY, s=26, zorder=3, label="113.5% (30-day pace)")
    for yy, h, a in zip(y, hi, base):
        ax.text(h + 1.5, yy, f"base {pct(a, 0)}", va="center", fontsize=7.5, color=INK)
    ax.axvline(0, color=MUTED, lw=1)
    ax.set_yticks(y, MARKETS); ax.invert_yaxis(); ax.set_xlim(-25, 80)
    ax.xaxis.set_major_formatter(lambda v, _: f"{v:+.0f}%")
    _clean(ax, "x")
    ax.legend(frameon=False, fontsize=7.5, ncol=4, loc="upper center", bbox_to_anchor=(0.5, 1.12))


# ============================================================================ standalone deck charts
def save(fn, name, size, **kw):
    fig, ax = plt.subplots(figsize=size, dpi=200)
    fn(ax, **kw)
    fig.tight_layout()
    fig.savefig(CH / f"{name}.png", transparent=False, facecolor="white")
    plt.close(fig)


def deck_charts():
    save(month_chart, "month", (7.6, 3.9))
    save(quadrant_chart, "quadrant", (6.4, 4.6))
    save(heatmap, "heatmap", (4.6, 4.6))
    save(pace_chart, "pace", (5.2, 4.2))
    save(groups_chart, "groups", (6.2, 4.2))
    save(class_mix_chart, "classmix", (6.2, 4.0))
    save(flow_chart, "connected", (4.4, 4.0))
    save(lead_chart, "lead_trend", (5.0, 4.0))
    save(projection_chart, "projection", (6.0, 4.2))


# ============================================================================ dashboard mock-ups
def card(fig, x, y, w, h, title=None, sub=None):
    fig.patches.append(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0,rounding_size=0.004",
                                      transform=fig.transFigure, fc=CARD, ec=GRID, lw=1, zorder=-5))
    if title:
        fig.text(x + 0.008, y + h - 0.012, title, fontsize=11, fontweight="bold", color=INK, va="top")
    if sub:
        fig.text(x + 0.008, y + h - 0.034, sub, fontsize=8.5, color=MUTED, va="top")


def header(fig, page_title, active):
    fig.patches.append(Rectangle((0, 0.94), 1, 0.06, transform=fig.transFigure, fc=NAVY, zorder=0))
    fig.text(0.012, 0.97, "Airline  |  Forward Commercial Performance", color="white", fontsize=17,
             fontweight="bold", va="center")
    fig.text(0.40, 0.97, page_title, color=SKY2, fontsize=13, va="center")
    fig.text(0.988, 0.977, "Snapshot: reporting date Y vs same date Y-1", color="white", fontsize=9, ha="right", va="center")
    fig.text(0.988, 0.958, "Departures M1–M6  ·  Pax/Rev = on the books (OTB)  ·  Rev net of taxes", color=SKY2,
             fontsize=8.5, ha="right", va="center")
    # page tabs
    for i, t in enumerate(["1 · Overview", "2 · Drivers & Outlook"]):
        x0 = 0.012 + i * 0.09
        on = (i == active)
        fig.patches.append(FancyBboxPatch((x0, 0.905), 0.084, 0.026, boxstyle="round,pad=0,rounding_size=0.004",
                                          transform=fig.transFigure, fc=NAVY if on else CARD, ec=NAVY, lw=1))
        fig.text(x0 + 0.042, 0.918, t, ha="center", va="center", fontsize=9, color="white" if on else NAVY,
                 fontweight="bold")
    # slicers
    for i, (lab, val) in enumerate([("Dom / Int", "All"), ("Market", "All"), ("Departure month", "All"),
                                    ("Direction", "All"), ("Signal", "All")]):
        x0 = 0.22 + i * 0.115
        fig.text(x0, 0.931, lab, fontsize=7.5, color=MUTED, va="center")
        fig.patches.append(FancyBboxPatch((x0, 0.902), 0.105, 0.02, boxstyle="round,pad=0,rounding_size=0.003",
                                          transform=fig.transFigure, fc=CARD, ec=GRID, lw=1))
        fig.text(x0 + 0.005, 0.912, val, fontsize=9, color=INK, va="center")
        fig.text(x0 + 0.1, 0.912, "▼", fontsize=7, color=MUTED, va="center", ha="right")


def kpi_tile(fig, x, y, w, h, label, value, delta, good, note):
    card(fig, x, y, w, h)
    fig.text(x + 0.008, y + h - 0.016, label, fontsize=9, color=MUTED, va="top")
    fig.text(x + 0.008, y + h * 0.42, value, fontsize=21, color=INK, fontweight="bold", va="center")
    col = GREEN if good is True else (RED if good is False else AMBER)
    fig.text(x + 0.008, y + 0.014, delta, fontsize=10, color=col, fontweight="bold", va="bottom")
    fig.text(x + w - 0.006, y + 0.014, note, fontsize=7.5, color=MUTED, va="bottom", ha="right")


def kpi_row(fig, y=0.775, h=0.11):
    n = R["net"].iloc[0]
    tiles = [
        ("Seats (capacity)", f"{n['Seats Y']/1e6:.2f}M", f"{pct(n['Seats YoY %'])} vs LY", None, "supply"),
        ("Pax on the books", f"{n['OTB Pax Y']/1e3:.0f}k", f"{pct(n['OTB Pax YoY %'])} vs LY", True, f"LY {n['OTB Pax LY']/1e3:.0f}k"),
        ("Revenue on the books", f"€{n['OTB Rev Y']/1e6:.1f}M", f"{pct(n['OTB Rev YoY %'])} vs LY", True, "net of taxes"),
        ("OTB load factor", f"{n['OTB LF Y %']:.1f}%", f"{n['OTB LF Δ pp']:+.1f} pp vs LY", True, f"LY {n['OTB LF LY %']:.1f}%"),
        ("Yield (rev / pax)", f"€{n['Yield Y']:.1f}", f"{pct(n['Yield YoY %'])} vs LY", True, f"LY €{n['Yield LY']:.1f}"),
        ("Lead vs LY (pax)", f"{n['Lead now pax']/1e3:.1f}k", f"{kpax(n['Lead change 7d pax'])} in 7 days", False,
         f"7d ago {n['Lead 7d ago pax']/1e3:.1f}k"),
        ("Booking pace (pickup pax)", f"{pct(n['Pace 7d YoY %'])}", f"30 days: {pct(n['Pace 30d YoY %'])}", None, "last 7 days YoY"),
        ("Projected revenue (base)", f"€{n['Proj Rev Y']/1e6:.1f}M", f"{pct(n['Proj Rev vs LY %'])} vs LY", None,
         f"{pct(SC[0.8])} to {pct(SC[1.135])}"),
    ]
    w = (1 - 0.024 - 0.006 * 7) / 8
    for i, t in enumerate(tiles):
        kpi_tile(fig, 0.012 + i * (w + 0.006), y, w, h, *t)


def market_table(fig, x, y, w, h):
    card(fig, x, y, w, h, "Market watch-list — sorted by urgency",
         "RAG = early-warning signal. Groups % = share of Y bookings (exposure, not compared with LY).")
    m = R["market"].copy()
    m["ord"] = m["Signal"].map({"Red": 0, "Amber": 1, "Green": 2})
    m = m.sort_values(["ord", "Lead change 7d pax"])
    cols = [("Market", None), ("Signal", None), ("Seats", "Seats YoY %"), ("OTB pax", "OTB Pax YoY %"),
            ("Lead 7d Δ", "Lead change 7d pax"), ("Groups %", "Group Share OTB %"), ("Yield", "Yield YoY %"),
            ("LF Δpp", "OTB LF Δ pp"), ("Pace 7d", "Pace 7d YoY %"), ("Pace 30d", "Pace 30d YoY %"),
            ("Proj. rev", "Proj Rev vs LY %"), ("Recommended focus", None)]
    xs = [0.008, 0.042, 0.072, 0.105, 0.14, 0.177, 0.212, 0.245, 0.277, 0.311, 0.348, 0.388]
    top = y + h - 0.062
    for (lab, _), xx in zip(cols, xs):
        fig.text(x + xx, top, lab, fontsize=8.5, color=MUTED, fontweight="bold", va="center")
    focus = {"D1": "Raise fares first", "D3": "Raise fares first", "I1": "Diagnose 7-day drop first",
             "I2": "No more discounting; small tests", "I4": "No more discounting; small tests",
             "D2": "Test price, inbound first", "D4": "Test price; check groups", "I3": "Test price; check groups",
             "D5": "Watch 7-day pace", "I5": "Protect; watch 7-day pace"}
    rh = (h - 0.08) / len(m)
    for i, (mk, r) in enumerate(m.iterrows()):
        yy = top - (i + 1) * rh
        if i % 2 == 0:
            fig.patches.append(Rectangle((x + 0.004, yy - rh / 2), w - 0.008, rh, transform=fig.transFigure,
                                         fc="#F7F9FB", lw=0, zorder=0.5))
        fig.text(x + xs[0], yy, mk, fontsize=9.5, fontweight="bold", color=INK, va="center")
        fig.text(x + xs[1] + 0.008, yy, "●", fontsize=13, color=RAG[r["Signal"]], va="center", ha="center")
        for (lab, key), xx in zip(cols[2:-1], xs[2:-1]):
            v = r[key]
            if key == "Group Share OTB %":
                txt, col = f"{v:.0f}%", (RED if v > 30 else INK)
            elif key == "Lead change 7d pax":
                txt, col = f"{v:+,.0f}", (GREEN if v >= 0 else RED)
            elif key == "OTB LF Δ pp":
                txt, col = f"{v:+.1f}", (GREEN if v >= 0 else RED)
            elif key == "Seats YoY %":
                txt, col = pct(v, 0), INK
            else:
                txt, col = pct(v, 0), (GREEN if v >= 0 else RED)
            fig.text(x + xx, yy, txt, fontsize=9, color=col, va="center")
        fig.text(x + xs[-1], yy, focus[mk], fontsize=8.5, color=INK, va="center")


def _raise_axes(fig):
    for a in fig.axes:
        a.set_zorder(5)
        a.patch.set_alpha(0)


def dashboard_p1():
    fig = plt.figure(figsize=(19.2, 10.8), dpi=100, facecolor=BG)
    header(fig, "Page 1 · Network overview & early signals", 0)
    kpi_row(fig)
    # row 2
    card(fig, 0.012, 0.395, 0.36, 0.37, "Bookings on the books by departure month",
         "OTB pax Y vs LY at the same snapshot (bars) · OTB load factor (lines) · ● month signal")
    month_chart(fig.add_axes([0.045, 0.43, 0.30, 0.27]), compact=True)
    card(fig, 0.378, 0.395, 0.33, 0.37, "Market positioning — booking pace vs yield",
         "Bubble = OTB revenue · colour = signal · both axes like-for-like")
    quadrant_chart(fig.add_axes([0.41, 0.435, 0.29, 0.27]), compact=True)
    card(fig, 0.714, 0.395, 0.274, 0.37, "Market × month heat map",
         "OTB pax YoY % · colour = RAG signal of that cell")
    heatmap(fig.add_axes([0.74, 0.41, 0.24, 0.29]), compact=True)
    # row 3
    market_table(fig, 0.012, 0.012, 0.53, 0.375)
    card(fig, 0.548, 0.012, 0.172, 0.375, "Lead over LY ('000 pax)", "Rebuilt from 7/30-day pickup")
    lead_chart(fig.add_axes([0.568, 0.05, 0.145, 0.27]), compact=True)
    card(fig, 0.726, 0.012, 0.262, 0.375, "Booking momentum — pickup pax YoY", "Last 7 / last 30 days vs same window LY")
    pace_chart(fig.add_axes([0.745, 0.04, 0.235, 0.28]), compact=True)
    _raise_axes(fig)
    fig.savefig(OUT / "Dashboard_Mockup_P1_Overview.png", facecolor=BG)
    plt.close(fig)


def dashboard_p2():
    fig = plt.figure(figsize=(19.2, 10.8), dpi=100, facecolor=BG)
    header(fig, "Page 2 · Drivers & season outlook", 1)
    n = R["net"].iloc[0]
    tiles = [
        ("Revenue change vs LY", f"{'+' if n['Rev change'] >= 0 else '-'}€{abs(n['Rev change'])/1e6:.1f}M", f"{pct(n['OTB Rev YoY %'])} on the books", True, ""),
        ("of which volume", f"{'+' if n['Rev change: volume'] >= 0 else '-'}€{abs(n['Rev change: volume'])/1e6:.1f}M", f"{n['Rev change: volume']/n['Rev change']*100:.0f}% of the change", None, "at LY yield"),
        ("of which price / mix", f"{'+' if n['Rev change: price'] >= 0 else '-'}€{abs(n['Rev change: price'])/1e6:.1f}M", f"{n['Rev change: price']/n['Rev change']*100:.0f}% of the change", None, "yield effect"),
        ("30d pickup yield", f"€{n['Pickup Yield 30d Y']:.1f}", f"{pct(n['Pickup Yield 30d YoY %'])} vs LY", None, "new bookings"),
        ("Group bookings", f"{n['Group Pax Y']/1e3:.0f}k", f"{n['Group Share OTB %']:.0f}% of the book", None, "exposure"),
        ("Booking maturity (LY)", f"{n['Booking Maturity LY %']:.0f}%", "LY OTB ÷ LY final", None, "83% still to come"),
        ("Projected load factor", f"{n['Proj LF Y %']:.1f}%", f"{n['Proj LF Y %']-n['Final LF LY %']:+.1f} pp vs LY final", None, "base case"),
        ("Break-even pickup", f"{R['scenarios'].loc[1, 'Pickup factor %']:.0f}%", "of base pickup", None, "to match LY rev"),
    ]
    w = (1 - 0.024 - 0.006 * 7) / 8
    for i, t in enumerate(tiles):
        kpi_tile(fig, 0.012 + i * (w + 0.006), 0.775, w, 0.11, *t)
    card(fig, 0.012, 0.395, 0.40, 0.37, "Group exposure by market",
         "Y bookings only · LY group bookings at this date are not in the data, so growth is unknown")
    groups_chart(fig.add_axes([0.04, 0.44, 0.36, 0.26]), compact=True)
    card(fig, 0.418, 0.395, 0.34, 0.37, "Fare-category mix — timing-affected",
         "Y so far vs LY final · groups tend to book early, high fares late: not like-for-like")
    class_mix_chart(fig.add_axes([0.47, 0.45, 0.28, 0.25]), compact=True)
    card(fig, 0.764, 0.395, 0.224, 0.37, "Connecting share — timing-affected", "LY final → Y on the books · not like-for-like")
    flow_chart(fig.add_axes([0.79, 0.42, 0.19, 0.28]), compact=True)
    card(fig, 0.012, 0.012, 0.47, 0.375, "Season outlook — projected revenue vs LY final, as a range",
         "Base = Y OTB + LY remaining pickup × seat change (capped), at LY yield · range = 80% to 113.5% of that pickup")
    projection_chart(fig.add_axes([0.04, 0.04, 0.43, 0.265]), compact=True)
    card(fig, 0.488, 0.012, 0.5, 0.375, "Route detail — direction split", "Sortable table in Power BI · red signals first, 12 of 20 routes shown")
    rt = R["route"].copy()
    rt["ord"] = rt["Signal"].map({"Red": 0, "Amber": 1, "Green": 2})
    rt = rt.sort_values(["ord", "Proj Rev vs LY %"]).head(12)
    cols = [("Route", None), ("Sig.", None), ("Seats", "Seats YoY %"), ("OTB pax", "OTB Pax YoY %"),
            ("Yield", "Yield YoY %"), ("Pace 7d", "Pace 7d YoY %"), ("Pace 30d", "Pace 30d YoY %"),
            ("Proj pax", "Proj Pax vs LY %"), ("Proj LF", "Proj LF Y %"), ("Proj rev", "Proj Rev vs LY %")]
    xs = [0.01, 0.07, 0.105, 0.15, 0.195, 0.24, 0.29, 0.34, 0.39, 0.44]
    top = 0.012 + 0.375 - 0.062
    for (lab, _), xx in zip(cols, xs):
        fig.text(0.488 + xx, top, lab, fontsize=8.5, color=MUTED, fontweight="bold", va="center")
    rh = 0.295 / 12
    for i, (rtn, r) in enumerate(rt.iterrows()):
        yy = top - (i + 1) * rh
        if i % 2 == 0:
            fig.patches.append(Rectangle((0.492, yy - rh / 2), 0.492, rh, transform=fig.transFigure, fc="#F7F9FB", lw=0))
        fig.text(0.488 + xs[0], yy, rtn, fontsize=9, fontweight="bold", color=INK, va="center")
        fig.text(0.488 + xs[1] + 0.006, yy, "●", fontsize=12, color=RAG[r["Signal"]], va="center", ha="center")
        for (lab, key), xx in zip(cols[2:], xs[2:]):
            v = r[key]
            if key == "Proj LF Y %":
                txt, col = f"{v:.0f}%", INK
            elif key == "Seats YoY %":
                txt, col = pct(v, 0), INK
            else:
                txt, col = pct(v, 0), (GREEN if v >= 0 else RED)
            fig.text(0.488 + xx, yy, txt, fontsize=9, color=col, va="center")
    _raise_axes(fig)
    fig.savefig(OUT / "Dashboard_Mockup_P2_Drivers.png", facecolor=BG)
    plt.close(fig)


if __name__ == "__main__":
    deck_charts()
    dashboard_p1()
    dashboard_p2()
    print("charts + dashboards written")
