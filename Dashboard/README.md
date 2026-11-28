# Global Superstore – Sales Report (Power BI)

A dark, five-page Power BI dashboard styled after the Dribbble "Power BI Product Sales Report" shot. It is built from the KalyanM45 E-Commerce dataset (Global Superstore orders, 2011–2014).

## Open it
- **`Superstore Sales.pbix`**: a single file with the data included. Double-click it to open.
- **`Superstore Sales.pbip`**: the same report as a Power BI project (text files you can version and edit).

## Pages
| Page | What it answers |
|---|---|
| **Overview** | Sales, profit, margin, orders and return rate vs the prior year; monthly trend; markets; annual history; categories; segments |
| **Sales** | Sales and units trends (actual vs PY) with callouts, category/market actuals with Δ PY bars, top 10 products, 10 biggest loss-makers |
| **Products** | Products sold, average selling price, average discount (and how much it cost), loss-making products, margin; sales and margin by sub-category; category mix treemap; discount vs margin by sub-category; top 8 products by profit |
| **Profit** | Margin gauge (target = PY margin), operational KPIs, profit map (violet = profit, red = loss), sub-category profit, top/bottom 10 countries |
| **Customers** | Active and new customers, retention rate (share of PY customers who bought again), sales and orders per customer; monthly new vs returning customers; sales per customer by segment; customer value scatter (sales vs profit, red = loss-making); top 8 customers |

Use the **FY** dropdown (synced across pages) to change the year. Use the buttons at the top right to switch pages.

## Search
Click the **Search** box in the header and start typing. Suggestions appear as you type, and each one is labelled with what it is, for example `Chairs · Sub-category`, `Brazil · Country`, `Sean Miller · Customer` or `CA-2014-…  · Order`. Broad matches (categories, sub-categories, segments, markets, countries) are listed before cities, customers, products and orders.

Tick one or more suggestions to filter every visual on every page. Ticking several shows anything that matches any of them. Untick them, or pick nothing, to see everything again.

How it works: `Search` holds 34,111 terms, and `SearchBridge` links each order line to the terms it matches. A two-way relationship from the bridge to `Sales` turns a picked term into a filter on the order lines.

## Folder layout
- `Data/`: cleaned star-schema CSVs, the search term and bridge files, and `data_quality.txt`
- `design/`: theme JSON, plus page backgrounds as HTML and rendered PNGs
- `scripts/prepare_data.py`: rebuilds `Data/` from `Raw data/github-ecomm/ECOMM DATA.xlsx`
- `scripts/build_report.py`: regenerates the model, measures, theme, backgrounds and report layout

## Rebuild from scratch
Close Power BI first, then run:
```
python -I scripts/prepare_data.py "../Raw data/github-ecomm/ECOMM DATA.xlsx" Data
python -I scripts/build_report.py .
```
Open the `.pbip` and click **Refresh**.

Note: the data path is held in the `DataFolder` parameter (Transform data → Manage parameters). Update it if you move the folder.
