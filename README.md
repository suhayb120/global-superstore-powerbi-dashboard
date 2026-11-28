# Global Superstore: Power BI Sales Dashboard

A dark, 5-page Power BI dashboard built from 51,290 retail orders (2011–2014). It goes from raw Excel to a cleaned star schema, 90 DAX measures, a custom-designed theme, and a search bar with live suggestions.

![Overview](Dashboard/linkedin/1_overview.jpg)

## Key findings

- **Sales grew without becoming more profitable.** Sales went from $2.26M to $4.30M (+90%, about 24% a year), but profit margin stayed at about 11.7% and slipped 0.2 pts in 2014.
- **Discounts are the profit leak.** Orders with no discount earn a 25.3% margin. At 21–40% off, margin is –17.3%; above 40% off, it's –74.1%. Order lines discounted by more than 20% (22% of all lines) lost **$815K**, more than half of the total $1.47M profit.
- **Tables are the only loss-making sub-category** (–$64K, –8.5% margin over four years), with average discounts near 30%.
- **29 of 147 countries are unprofitable** (–$448K combined). Turkey and Nigeria lead the losses, with 60–70% average discounts in 2014.
- **Loyalty is strong but new customers have stalled.** 95.1% of 2013 customers bought again in 2014, but only 15 new customers arrived. Growth came from existing customers: sales per customer rose 21.8%, and Home Office rose 40.9%.

## Pages

| Page | What it shows |
|---|---|
| **Overview** | Sales, profit, margin, orders and return rate vs prior year; monthly trend; markets; annual history; categories; segments |
| **Sales** | Sales and units trends with actual / PY / Δ callouts, category and market variance bars, top 10 and bottom 10 products |
| **Products** | Products sold, average selling price, discount cost, loss-making products; sales and margin by sub-category; category mix; discount vs margin |
| **Profit** | Margin gauge vs PY target, operational KPIs, profit map by country, profit by sub-category, top and bottom 10 countries |
| **Customers** | Active, new and retained customers; sales and orders per customer; new vs returning by month; customer value scatter; top customers |

| | |
|---|---|
| ![Sales](Dashboard/linkedin/2_sales.jpg) | ![Products](Dashboard/linkedin/3_products.jpg) |
| ![Profit](Dashboard/linkedin/4_profit.jpg) | ![Customers](Dashboard/linkedin/5_customers.jpg) |

## Features
- **Year selector** synced across pages. Every KPI compares the selected year with the prior year.
- **Search with suggestions:** start typing to see matching products, customers, cities, countries, segments or order IDs (34K terms), each labelled with its type. Pick one or more to filter every page.
- **Custom design:** dark glass theme, page backgrounds designed in HTML and rendered to PNG, and page buttons. Inspired by the Dribbble concept [Power BI Product Sales Report](https://dribbble.com/shots/21410321-Power-BI-Product-Sales-Report) by Your Own KPI.

## How it's built
1. **Data prep** ([`Dashboard/scripts/prepare_data.py`](Dashboard/scripts/prepare_data.py)): reads the raw workbook with no extra libraries, and builds:
   - a fact table, plus product, customer and geography dimensions
   - a link from orders to returns and regional managers
   - fixed keys for product IDs that are reused across different products
   - a search-term table and a search bridge table
2. **Report generation** ([`Dashboard/scripts/build_report.py`](Dashboard/scripts/build_report.py)): writes the Power BI project as code:
   - the TMDL semantic model with relationships and 90 DAX measures
   - the PBIR report pages and visuals
   - the theme JSON and the rendered page backgrounds
3. **Power BI Desktop** for review, refresh and the final `.pbix`.

## Repository layout
```
Raw data/github-ecomm/          source workbook (ECOMM DATA.xlsx) + its GPL-3.0 license
Dashboard/
  Superstore Sales.pbix        ready-to-open report with data
  Superstore Sales.pbip        same report as a Power BI project (TMDL + PBIR)
  Superstore Sales.Report/     report definition (pages, visuals, theme, backgrounds)
  Superstore Sales.SemanticModel/  model definition (tables, relationships, measures)
  Data/                        cleaned CSVs used by the model
  design/                      theme JSON, background HTML and PNGs
  scripts/                     prepare_data.py, build_report.py
  linkedin/                    page screenshots
```

## Open it
- **Quickest:** download `Dashboard/Superstore Sales.pbix` and open it in Power BI Desktop. The data is already inside.
- **Project version:** open `Dashboard/Superstore Sales.pbip`, then go to *Transform data → Manage parameters* and set `DataFolder` to your local `Dashboard\Data\` path. Then click **Refresh**.

## Rebuild from scratch
From the `Dashboard` folder, with Power BI closed:
```
python -I scripts/prepare_data.py "../Raw data/github-ecomm/ECOMM DATA.xlsx" Data
python -I scripts/build_report.py .
```

## Data source
The Global Superstore dataset comes from [KalyanM45/E-Commerce-Data-Analysis](https://github.com/KalyanM45/E-Commerce-Data-Analysis), redistributed here under its GPL-3.0 license (see `Raw data/github-ecomm/LICENSE`).
