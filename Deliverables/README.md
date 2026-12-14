# Airline forward-looking commercial view: method and KPI reference

Airline commercial BI case study on anonymised data. Prepared for the Chief Commercial Officer (CCO), with recommendations for the Head of Revenue Management.

## What's in this folder

| File | What it is |
|---|---|
| `Airline_Forward_View_CCO.pptx` | The 8-slide executive deck. Charts are native PowerPoint charts, so they're editable, and every slide has speaker notes to support a 20–30 min walkthrough. |
| `PowerBI/Airline_Forward.pbip` | The Power BI project, with a 2-page report. Its semantic model (TMDL) reads the 4 original Excel files. |
| `PowerBI/Airline_theme.json` | The report theme, also embedded in the project. |
| `Report_Page1_Overview.png`, `Report_Page2_Drivers.png` | Captures of the two pages of the working Power BI report, unfiltered. Used on slide 8. |
| `Dashboard_Mockup_P1_Overview.png`, `Dashboard_Mockup_P2_Drivers.png` | High-fidelity mock-ups of the two dashboard pages. |
| `Forward_Model.xlsx` | The star-schema tables, KPI tables at every level (network, Dom/Int, month, market, route, market×month), mix tables, season scenarios, the individual-growth range and reconciliation checks. This is the audit trail. |
| `charts/` | Standalone chart images. |
| `scripts/` | The Python and Node.js scripts behind the KPIs, charts, report and deck. See the main README for how to run them. |

## Opening the Power BI project

1. Open `PowerBI/Airline_Forward.pbip` in Power BI Desktop. It opens, refreshes and calculates on version 2.159 (October 2026). A project opens without data, so visuals are blank until you refresh. If Desktop asks, enable *File → Options → Preview features → Power BI Project (.pbip) save option*.
2. Go to *Transform data → Edit parameters* and set **DataFolder** to the folder containing the 4 `Dataset *.xlsx` files (the root of this repository). Keep the trailing `\`.
3. Click **Refresh**, then **Save**. To get a single file, use *File → Save as → .pbix*.

## Data model (star schema)

- **Dimensions**
  - `DimRoute`: Route → Market → Dom/Int, plus Direction (Outbound/Inbound).
  - `DimMonth`: M1–M6, sorted.
  - `DimPaxFlow`: conformed codes D/DD/DI/ID/I/II. DS3's labels (`Dom Dir`, `Int-Dom`, …) are mapped to DS2's codes in Power Query.
  - `DimClass`: Class → Category, with sort keys.
- **Facts** (all share route and month; DS1 adds year, DS2 adds year and flow, DS3 adds year, flow and class)
  - `FactForward` (DS1, Y and Y-1 on the books)
  - `FactFinalLY` (DS4)
  - `FactPaxFlow` (DS2)
  - `FactClassBookings` (DS3)
- **Year handling:** `Year` stays a fact attribute and is resolved inside the measures, so every visual shows Y vs LY side by side.
- **Ratios:** every ratio is a ratio of sums.

### Reconciliation (all 7 pass)

- DS2 and DS3 Y totals equal DS1 Y on-the-books: 244,655 pax and €13.65M.
- DS2 and DS3 Y-1 totals equal DS4 LY final: 1,037,639 pax and €61.39M.
- DS1 Y-1 seats equal DS4 seats.

### Data notes

- The DS1 column `Last_30_days_RevPax` contains last-30-day **revenue**, not revenue per pax. It is renamed `Last_30_days_Rev`.
- **Only DS1 is like-for-like.** DS2 and DS3 compare **Y so far** with **Y-1 final**. Groups tend to book early and high fares late, so even the shares are affected by timing. They are shown as context, never as a driver, and they do not feed the signal.
- **Individual (ex-group) growth cannot be measured.** LY group bookings at the snapshot date are not in the data. Network growth lies anywhere from 0% (no LY groups booked yet) to +83% (all LY flown groups already booked). Sheet `FIT_Range` has every market and month.
- **Lead trend** is rebuilt from DS1 by subtracting the last 7 and 30 days of pickup. It assumes pickup is net of cancellations, which the legend does not state. A percentage lead narrows naturally as the base grows, so read the lead in passengers.
- **"Yield"** is average fare per passenger. There are no distances, so true yield and RASK are not available.
- After the pax-flow mapping, DS2 and DS3 match in all 741 route × month × year × flow cells.

## KPI dictionary (DAX measures, `_Measures` table)

| Family | Measure | Definition |
|---|---|---|
| Supply | Seats Y / LY, Seats YoY % | Scheduled seats, and their change vs LY |
| Demand | OTB Pax Y / LY, OTB Pax YoY % | Passengers on the books at the reporting date, vs LY at the same date |
| Demand | OTB Rev Y / LY, OTB Rev YoY % | Net revenue on the books |
| Demand | OTB LF Y / LY, OTB LF Δ pp | OTB pax ÷ seats; the change is in percentage points |
| Demand | Gap Pax vs Seats pp | OTB pax YoY % minus seats YoY % |
| Price | Yield Y / LY, Yield YoY % | OTB revenue ÷ OTB pax |
| Price | Rev per Seat Y / LY / YoY % | OTB revenue ÷ seats |
| Price | Rev change: volume / price | Extra pax × LY yield; the rest is price or mix |
| Momentum | Pace 7d / 30d / d8-30 YoY % | Pax booked in that window vs the same window LY |
| Momentum | Lead now / 7d ago / 30d ago pax | Y minus LY passengers on the books at that date |
| Momentum | Pickup Yield 30d Y / YoY % | Average fare of the last 30 days' bookings |
| Quality | Group Pax OTB Y, Group Share OTB % | Group-category bookings (class F6). Exposure only |
| Quality | Groups Booked vs LY Final % | Y group bookings ÷ groups LY flew. Above 100% = already exceeded, subject to attrition |
| Quality | Connected Share Y % / LY Final % | Connecting ÷ all passengers. Timing-affected |
| Outlook | Booking Maturity LY % | LY OTB ÷ LY final |
| Outlook | Proj Pax Y, Proj Rev Y | Base: Σ route×month of min(Y OTB + (LY final − LY OTB) × seats Y/LY, seats Y), at LY's remaining-pickup yield |
| Outlook | Proj Rev 80% / 94% / 113.5% pickup | Same, if that share of the base remaining pickup arrives |
| Signal | Signal, Signal Color, Signal Rank | See the rule below; colour and sort key |
| Signal | Quadrant | 30-day pace vs yield, each up or down |

**Signal rule** (thresholds are my choice):

- **Red (act now):** OTB pax growth is below seat growth, **or** 7-day and 30-day pace are both negative.
- **Green (on track):** OTB pax growth is above seat growth **and** 7-day and 30-day pace are both ≥ 0 **and** yield is ≥ −3%.
- **Amber (watch):** everything else.

### Abbreviations

Y / LY = this year / last year (Y-1) · OTB = on the books (booked so far) · Final = LY flown · YoY = year over year · Pax = passengers · Rev = net revenue · LF = load factor · Δ pp = change in percentage points · RASK = revenue per available seat-kilometre · Pickup = bookings added in a period · Pace = pickup vs the same window LY · d8-30 = days 8 to 30 before the snapshot · FIT = free independent traveller (here: every non-group booking) · Proj = projected · RAG = red/amber/green · DS1–DS4 = datasets · Dim / Fact = lookup / numbers table.

## Key findings (Y vs LY at the same date)

- **Headline:** pax on the books +39.5% and revenue +44.4%, seats +7.7%, yield +3.5%, OTB load factor 16.7% vs 12.9%.
- **The lead has started to shrink:** 57.7k pax 30 days ago, 71.1k 7 days ago, 69.3k now. International went from 42.5k to 38.6k in the last week; Domestic from 28.6k to 30.7k.
- **Volume more than price:** €3.7M of the +€4.2M revenue (89%) is volume.
- **Momentum:** International pace went from +13% (days 8–30) to −29% (last 7). Domestic from +32% to +14%.
- **Months:** M4 is red (pax +6.5% vs seats +7.6%, both paces negative). M1 is green.
- **Markets:** pace up, yield down: D1, D3, I2, I4 · yield up, pace down: D2, D4, I1, I3 · both up: I5, D5.
- **Group exposure:** 69k of 245k pax (28%); I3 54%, I1 43%, D4 33%, I2 29%. Already above LY *flown* groups in I2, I3 and I5 and in M1, M5 and M6, subject to attrition.
- **Season revenue vs LY final:** base +12.3% · 94% of base pickup +7.0% · 80% −5.5% · 113.5% +23.6% · break-even at 86%. Without seat scaling the base is +6.3%.

## What was checked

- Every KPI at network, Dom/Int, market, month, route and market×month level was recomputed from the raw files by separate code: 1,683 values, no differences.
- DAX results after a refresh were compared with those numbers (network, Dom/Int, market, month, market×month): 1,195 values, no differences.
- All 8 slides were rendered in PowerPoint and reviewed.
- Power BI page 1 was rebuilt to match the mock-up and rendered in full, unfiltered and International-only. 306 displayed values match the KPI results. Filter scenarios were tested through DAX. Clicking slicers and buttons by hand was not tested.
- `_Display` (folder `8 Display`) holds only presentation measures for page 1: card text, colours, axis limits and the rule-based *Recommended Focus* (thresholds: 7-day pace −20%, group share 30%, yield +3%). The Signal slicer filters the quadrant, heat map, watch-list and momentum visuals only.
- Power BI page 2 was rebuilt the same way and rendered unfiltered and International-only. 331 values match an independent calculation, including break-even pickup per market.
- `_Display2` (folder `9 Display page 2`) holds page 2 presentation measures plus `Break-even pickup`: the share of the base remaining pickup at which projected revenue equals LY final (grid of 0.5% steps with interpolation; n/a when there is no answer between 0% and 200%). `MixRow` supplies the six fare-mix bars.
- Final check, after the project was saved in Power BI Desktop: both pages re-rendered pixel-identical to the slide 8 captures, and every number in the deck (slide text, charts and speaker notes) traced back to the KPI output.
- Slicers are synced between the two pages. On page 2 the Signal slicer filters the group, connecting, season and route visuals; the route table uses each route's own signal.

