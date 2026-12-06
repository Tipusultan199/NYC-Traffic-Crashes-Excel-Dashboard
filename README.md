# NYC Traffic Crashes Excel Dashboard

An interactive Excel dashboard for exploring 85,559 police-reported motor vehicle crashes in New York City from January 1 through December 31, 2025. The project combines Power Query, pivot tables, slicers, dynamic-array formulas, a reusable `LAMBDA`, VBA automation, and a built-in data-quality audit.

![NYC Traffic Crashes dashboard](images/dashboard.png)

## What the workbook includes

- A one-page executive dashboard with six KPIs, six charts, a date timeline, and slicers for borough, severity, day type, and vehicle category.
- A weekday-by-hour heatmap built with `LET`, `SEQUENCE`, `COUNTIFS`, `SUMIFS`, `BYROW`, and `BYCOL`.
- A ZIP explorer with ranked vehicle types, streets, contributing factors, monthly trends, and recent injury crashes.
- A coordinate-based map of crashes involving injured pedestrians or cyclists and fatal crashes.
- Live mapping tables that document how raw vehicle descriptions and contributing-factor codes are standardized.
- Fourteen data-quality checks covering duplicate IDs, dates, missing location fields, coordinates, component totals, and category completeness.
- VBA buttons to reset filters, download and refresh data, run the audit, and export PDF reports.

## 2025 snapshot

| Metric | Result |
| --- | ---: |
| Crashes | 85,559 |
| People injured | 49,640 |
| People killed | 229 |
| Pedestrians and cyclists injured | 13,708 |
| Crashes with an injury | 43.5% |
| Busiest hour | 5 PM to 6 PM |

Friday had the most crashes (13,287). Driver Inattention/Distraction was the leading recorded contributing factor (13,029 crashes), and passenger cars were the largest standardized vehicle category (39,098 crashes).

## Data quality and interpretation

The workbook keeps source-data limitations visible instead of silently filling them. In the included 2025 extract:

- 8.3% of records have no borough, 19.8% have no ZIP code, and 30.8% have no street name.
- 3.1% have no usable coordinates and are excluded from the map.
- 51.7% have no specific contributing factor recorded.
- 3.3% have an injury total that differs from the sum of pedestrian, cyclist, and motorist injuries.
- 33 records have a death total that differs from those road-user components.

The source covers police-reported collisions. It is not a census of every collision, and the data may be revised after the initial report. See the [NYC Open Data dataset](https://data.cityofnewyork.us/Public-Safety/Motor-Vehicle-Collisions-Crashes/h9gi-nx95/about_data) for the official description and update policy.

## Open the finished project

1. Download the repository and keep the workbook beside the `data` and `reports` folders.
2. Open `NYC_Traffic_Crashes_Dashboard.xlsm` in desktop Excel for Windows.
3. Enable macros if you want to use the refresh, audit, and export buttons. Viewing, filtering, and formulas work without running those macros.

A print-ready example is available at [`reports/NYC_Crashes_2025_All_boroughs.pdf`](reports/NYC_Crashes_2025_All_boroughs.pdf).

## Refresh the data

The Settings sheet contains the requested date range and the NYC Open Data API endpoint. Use **Download latest data** to save a new CSV into `data`, repoint the Power Query query, refresh the table and pivot cache, and update the audit. A full year is about 20 MB.

To use a CSV you already have, place it in `data`, update `Setting_FileName` on the Settings sheet, and select **Refresh data**.

## Rebuild from source

Requirements:

- Windows with desktop Microsoft Excel
- Python 3.11 or newer on `PATH`
- PowerShell 5.1 or newer

From this directory, run:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\build.ps1
```

The build script creates the workbook, loads `data/nyc_crashes_2025.csv` through `qCrashes.m`, imports the modules in `vba`, runs all 13 build steps, checks formula errors, removes the one-time builder module, and saves the final `.xlsm`.

The script temporarily enables Excel's **Trust access to the VBA project object model** setting and restores its prior value in a `finally` block. A process-specific watchdog closes only the build's Excel instance if a hidden dialog or timeout would otherwise block automation.

Excel build 16.0.20625 hangs when hidden automation sets a slicer's column count or row height through COM. `patch_slicers.py` applies the equivalent documented Open XML attributes after Excel closes, validates every expected slicer, checks ZIP integrity, and atomically replaces the workbook. It can be rerun in validation-only mode:

```powershell
python -I .\patch_slicers.py --check .\NYC_Traffic_Crashes_Dashboard.xlsm
```

## Repository layout

| Path | Purpose |
| --- | --- |
| `NYC_Traffic_Crashes_Dashboard.xlsm` | Finished interactive workbook |
| `data/nyc_crashes_2025.csv` | Reproducible 2025 source extract |
| `qCrashes.m` | Power Query cleaning and feature-engineering pipeline |
| `vba/` | Dashboard, data refresh, audit, export, utility, and build modules |
| `build.ps1` | Reproducible Excel automation build |
| `patch_slicers.py` | Post-save slicer layout patch and validator |
| `vba_lint.py` | Static checks for the VBA sources |
| `images/dashboard.png` | Rendered dashboard preview |
| `reports/` | Exported PDF reports |

