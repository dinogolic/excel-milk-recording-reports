# Dairy Herd Year-End Reporting – Excel, Power Query & VBA

A zero-code Excel tool that turns a milk recording export (CSV) into two print-ready PDF reports with one click.

## How it works
1. Drop a herd export (CSV) into the `Input` folder.
2. Open `MikiReports.xlsm` and click **Napravi PDF** (Create PDF).
3. The tool refreshes the data, rebuilds both reports and saves them as one PDF in the `Output` folder, named after the farm and date.

The workbook finds its `Input` folder automatically, so it works wherever it is saved.

## Reports
**Report 1 – Selective Dry Cow Therapy (SDCT) action list**
- Target dry-off date (expected calving − 60 days)
- Four action categories: Teat Sealer Only, Antibiotic + Teat Sealer, Vet/CMT Check, Needs Fresh Test
- Flag for daily yield > 12 kg
- Cows grouped by weekly dry-off batch, KPI header

**Report 2 – Per-cow annual gross profit**
- Milk value from litres plus fat and protein kg
- SCC penalties and variable costs from editable input cells
- Ranking with top 20% and bottom 20% highlighted, herd summary

## Techniques
- **Power Query (M):** From Folder (latest file), locale-aware typing, Group By with All Rows, custom columns for business rules
- **Excel:** tables with structured references, named input cells, PivotTables, conditional formatting
- **VBA:** one-click refresh and PDF export to an Output folder

## Documentation
`Tehnicki_vodic_Excel_izvjestaji_stado.pdf` – a 27-page step-by-step technical guide (in Bosnian) for rebuilding the tool from scratch.

## Data
All data is fictional and generated for testing.

## Screenshots
![Report 1](izvjestaj1.png)
![Report 2](izvjestaj2.png)

## Tools
Excel, Power Query (M), VBA
