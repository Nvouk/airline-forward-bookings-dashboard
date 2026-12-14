# Airline forward bookings dashboard

A Power BI dashboard and executive deck that show how an airline's bookings for the next six months compare with the same date last year, and where the commercial team should act first.

It is a case study built on anonymised, simplified data. Markets, routes and months are masked (`D1`–`D5` domestic, `I1`–`I5` international, `M1`–`M6`), and the figures do not represent any real company's results.

![Dashboard page 1: network overview and early signals](Deliverables/Report_Page1_Overview.png)

## What it found

- **Strong position:** passengers on the books are +39.5% and revenue +44.4% against the same date last year, with +7.7% seats.
- **Early warning:** the lead over last year grew from 57.7k to 71.1k passengers, then slipped to 69.3k in the last week. All of that week's loss came from international markets.
- **Volume, not price:** 89% of the extra revenue comes from more passengers, not higher fares.
- **Actions:** raise fares first in D1 and D3, find out why international slowed before discounting, and fix M4, the one month where bookings grow more slowly than seats.

## What's here

| Path | What it is |
|---|---|
| [`Deliverables/Airline_Forward_View_CCO.pptx`](Deliverables/Airline_Forward_View_CCO.pptx) | The 8-slide deck for the Chief Commercial Officer, with speaker notes |
| [`Deliverables/PowerBI/`](Deliverables/PowerBI) | The Power BI project (PBIP): star schema, DAX measures and a 2-page report, all stored as text |
| [`Deliverables/Forward_Model.xlsx`](Deliverables/Forward_Model.xlsx) | KPI tables at every level, season scenarios and reconciliation checks |
| [`Deliverables/README.md`](Deliverables/README.md) | Data model, KPI dictionary, signal rule, data limitations and what was checked |
| [`Deliverables/scripts/`](Deliverables/scripts) | The Python and Node.js scripts behind the KPIs, charts, report and deck |
| `Dataset 1–4 *.xlsx`, `Legend.docx` | The source data and its field definitions |

![Dashboard page 2: drivers and season outlook](Deliverables/Report_Page2_Drivers.png)

## Open the report

You need Power BI Desktop on Windows.

1. Clone or download this repository.
2. Open `Deliverables/PowerBI/Airline_Forward.pbip`. The visuals are empty until you refresh.
3. Go to *Transform data → Edit parameters* and set **DataFolder** to the folder that holds the four datasets. Keep the trailing `\`, for example `C:\work\airline-forward-bookings-dashboard\`.
4. Click **Refresh**.

## Run the analysis

The KPI engine needs Python 3 with `pandas`, `numpy`, `openpyxl` and `matplotlib`. From `Deliverables/scripts`:

```
python analysis.py          # writes ../Forward_Model.xlsx
python charts.py            # writes ../charts and the dashboard mock-ups
python export_deck_data.py  # writes deck_data.json, the numbers used in the deck
```

`build_deck.js` builds the deck and needs Node.js with `pptxgenjs` and `jszip`. `build_pbip.py`, `build_page1.py` and `build_page2.py` generated the Power BI project. `build_pbip.py` creates the project from scratch and stops if the `PowerBI` folder already holds a saved project.
