# Universal Dashboard

A single VBA macro that turns any Excel table into a complete interactive dashboard in seconds — KPIs, charts, slicers, an executive summary, and a data-quality report — without touching the original sheet.

## The problem

Small teams and sales managers need a proper BI-style dashboard, but they don't have Power BI, a budget, or a data team. Building a dashboard by hand in Excel takes hours, and it breaks the moment the data changes.

## What it does

Run one macro — `BuildDashboard` — and get:

- **KPIs** — key metrics calculated live from your data
- **Charts** — clear visuals that update with the data
- **Slicers / filters** — slice the dashboard by any field
- **Executive summary** — the story of the data in plain language
- **Data-quality report** — missing values, duplicates, and issues flagged
- **Arabic / English toggle** and dark / light themes

Your original sheet is never modified. The dashboard is built on a copy of your data, so you can rebuild it any time your data changes.

## How to use it

1. Open your Excel workbook.
2. Save it as **Excel Macro-Enabled Workbook (.xlsm)**.
3. Press `Alt + F11` to open the VBA editor.
4. `File → Import File` and choose `Universal_Dashboard.bas`.
5. Go to the sheet with your data, press `Alt + F8`, choose `BuildDashboard`, and click **Run**.

That's it — your dashboard is ready in seconds.

## Who it is for

- Sales and retail teams who report daily and weekly
- Small businesses without a BI tool
- Anyone who lives in Excel and wants a dashboard without learning Power BI

## Status

Downloaded 120 times. Built and tested on real business data — daily sales, prices, and stock — where the dashboard has to work on messy, real-world tables, not demo data.
