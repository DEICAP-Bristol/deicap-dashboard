# deicap-dashboard 

This repository contains a **work-in-progress** dashboard for **DEICAP – Digital Emissions Integration for Climate Action Planning**, a project measuring the hidden carbon cost of digital research.

Built with [Quarto](https://quarto.org/) and Observable JS, the dashboard visualises the University of Bristol Digital Services Emissions Model (Young, 2021 data) by GHG scope, digital service and source type. It will eventually include data from other years, and allow users to explore the model's assumptions and sensitivity and also use their own data.

## Requirements

- [Quarto](https://quarto.org/) ≥ 1.4 for the dashboard
- [uv](https://docs.astral.sh/uv/) for the optional Python data step

## Usage

The extracted CSVs are committed in `data/`, so the dashboard runs without the source workbook:

```bash
quarto preview index.qmd    # live preview in the browser
quarto render index.qmd     # build index.html
```

Open the dashboard through `quarto preview` or a local web server rather than as a `file://` page. Browsers block the CSV loads over `file://`.

## Layout

| Path                              | Purpose                                                                                                                                        |
| --------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------- |
| `scripts/extract_data_young.py` | Extracts tidy CSVs from a Young-model workbook (path given as an argument) and checks the line items against its grand total.                 |
| `data/emissions_2021.csv`       | Output of `extract_data_young.py`: one row per emission line item (tCO₂e/yr); `scope › service › detail` drives the sunburst and icicle |
| `data/electricity_2021.csv`     | Output of `extract_data_young.py`: electricity use (MWh/yr) by location and by use                                                           |
| `index.qmd`                     | The dashboard: Overview, Hierarchy (sunburst / icicle), Electricity, About                                                                     |
| `.github/workflows/publish.yml` | Renders the dashboard and publishes it to GitHub Pages                                                                                         |

## Dashboard

- **Overview:** total and per-scope emissions, emissions by service (stacked by scope), by source type, and a table of line items.
- **Hierarchy:** a zoomable sunburst or icicle (chosen in the page toolbar) of scope › service › source, with one colour per scope, plus the data as a table.
- **Electricity:** electricity use by location and by type of use.
- **About:** the DEICAP project, data source, method and caveats.

The sidebar has a **Year** menu and a switch, **Include items outside workbook totals**. The switch adds back *Printing – paper* (14.4 tCO₂e), which the Young model lists but leaves out of its own total. It is off by default, which matches the model's published total.

## Adding a year

The dashboard is built to hold several years of data, chosen from the **Year** menu.

1. Get the new workbook (for example, put it in `data/data_raw/`, and gitignore it if it shouldn't be shared).
2. Extract it to `data/emissions_YYYY.csv` and `data/electricity_YYYY.csv` with the same columns as 2021, setting `dataset` (e.g. `Young 2023`) and `year`. `scripts/extract_data_young.py` pins each line item to a row of the Young 2021 workbook layout, so a workbook with a different layout needs its own row mapping.
3. In `index.qmd`, add one line to the `dataFiles` map:

   ```js
   [2023, { emissions: FileAttachment("data/emissions_2023.csv"), electricity: FileAttachment("data/electricity_2023.csv") }],
   ```

The new year then appears in the menu, and the latest year is selected by default.

## Publishing to GitHub Pages

`.github/workflows/publish.yml` renders the dashboard and publishes it to GitHub Pages on every push to `main`. It can also be run by hand from the **Actions** tab.

One-time setup: in the GitHub repository, go to **Settings › Pages › Build and deployment** and set **Source** to **GitHub Actions**.

The workflow uses the CSVs committed in `data/` and does not run the Python extraction, because the workbook is not in the repository. When the data changes, re-run the extraction locally and commit the updated CSVs. Only the rendered page, its libraries and the CSVs are published.
