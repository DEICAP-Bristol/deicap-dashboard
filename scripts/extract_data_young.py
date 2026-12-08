"""Extract tidy CSVs from the Young UoB Digital Services Emissions Model workbook.

Reads the workbook given on the command line (cached formula values, via
openpyxl) and writes, for its year YYYY:
  <out-dir>/emissions_YYYY.csv    one row per emission line item (tCO2e/year);
                                  scope > service > detail drive the sunburst
                                  and icicle charts
  <out-dir>/electricity_YYYY.csv  electricity use (MWh/year) by location and use

Each line item is pinned to a sheet row of the Young workbook layout; the row
label is checked against the expected text, and the items are checked against
the workbook's grand total, so the script fails loudly if the layout differs.

Usage:
  uv run scripts/extract_data_young.py path/to/Young_data.xlsx [--out-dir data]
"""

import argparse
import csv
import re
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent


# Columns: A=1, C=3, D=4, H=8
S1_COL, S2_COL, S3_COL = 8, 4, 3

# (row, value column, expected label prefix, scope, GHG category, service, source type)
BASELINE = [
    (4, S1_COL, "Gas heating", "Scope 1", "Direct", "Heating (computing rooms)", "Heating"),
    (5, S1_COL, "On-site HPC generator", "Scope 1", "Direct", "On-site HPC", "Fugitive & backup fuel"),
    (6, S1_COL, "On-site Data Centres generator", "Scope 1", "Direct", "On-site data centres", "Fugitive & backup fuel"),
    (7, S1_COL, "Fujitive emissions of coolants from on-site HPC", "Scope 1", "Direct", "On-site HPC", "Fugitive & backup fuel"),
    (8, S1_COL, "Fujitive emissions of coolants from on-site Data", "Scope 1", "Direct", "On-site data centres", "Fugitive & backup fuel"),
    (14, S2_COL, "On-site HPC", "Scope 2", "Purchased electricity", "On-site HPC", "Electricity use"),
    (15, S2_COL, "On-site data centres", "Scope 2", "Purchased electricity", "On-site data centres", "Electricity use"),
    (16, S2_COL, "Network Infrastructure", "Scope 2", "Purchased electricity", "Network infrastructure", "Electricity use"),
    (17, S2_COL, "End-user devices", "Scope 2", "Purchased electricity", "End-user devices", "Electricity use"),
    (18, S2_COL, "AV", "Scope 2", "Purchased electricity", "AV", "Electricity use"),
    (19, S2_COL, "Printing", "Scope 2", "Purchased electricity", "Printing", "Electricity use"),
    (26, S3_COL, "Off-site Data Centres - electricity", "Scope 3", "Cat 1 Purchased goods & services", "Off-site data centres", "Electricity use"),
    (27, S3_COL, "Off-site Data Centres - embodied", "Scope 3", "Cat 1 Purchased goods & services", "Off-site data centres", "Embodied"),
    (28, S3_COL, "Off-site Data Centres - fugitive", "Scope 3", "Cat 1 Purchased goods & services", "Off-site data centres", "Fugitive & backup fuel"),
    (29, S3_COL, "Off-site Data Centres - backup", "Scope 3", "Cat 1 Purchased goods & services", "Off-site data centres", "Fugitive & backup fuel"),
    (30, S3_COL, "Off-site HPC - electricity", "Scope 3", "Cat 1 Purchased goods & services", "Off-site HPC", "Electricity use"),
    (31, S3_COL, "Off-site HPC - embodied", "Scope 3", "Cat 1 Purchased goods & services", "Off-site HPC", "Embodied"),
    (32, S3_COL, "Off-site HPC - fugitive", "Scope 3", "Cat 1 Purchased goods & services", "Off-site HPC", "Fugitive & backup fuel"),
    (33, S3_COL, "Off-site HPC - backup", "Scope 3", "Cat 1 Purchased goods & services", "Off-site HPC", "Fugitive & backup fuel"),
    (34, S3_COL, "On-site HPC - embodied", "Scope 3", "Cat 1 Purchased goods & services", "On-site HPC", "Embodied"),
    (35, S3_COL, "On-site Data Centres - embodied", "Scope 3", "Cat 1 Purchased goods & services", "On-site data centres", "Embodied"),
    (36, S3_COL, "Cloud services", "Scope 3", "Cat 1 Purchased goods & services", "Cloud services", "Purchased services"),
    (37, S3_COL, "Network Infrastructure", "Scope 3", "Cat 1 Purchased goods & services", "Network infrastructure", "Embodied"),
    (38, S3_COL, "Internet infrastructure", "Scope 3", "Cat 1 Purchased goods & services", "Internet & mobile data", "Purchased services"),
    (39, S3_COL, "End-user devices - embodied", "Scope 3", "Cat 1 Purchased goods & services", "End-user devices", "Embodied"),
    (40, S3_COL, "Non-mobile phones - embodied", "Scope 3", "Cat 1 Purchased goods & services", "Non-mobile phones", "Embodied"),
    (41, S3_COL, "AV - embodied", "Scope 3", "Cat 1 Purchased goods & services", "AV", "Embodied"),
    (42, S3_COL, "Printing - embodied", "Scope 3", "Cat 1 Purchased goods & services", "Printing", "Embodied"),
    (43, S3_COL, "Printing - paper", "Scope 3", "Cat 1 Purchased goods & services", "Printing", "Paper & consumables"),
    (52, S3_COL, "A. Upstream emissions of purchased fuels", "Scope 3", "Cat 3 Fuel & energy related", "Energy supply chain", "Upstream energy"),
    (53, S3_COL, "B. Upstream emissions of purchased electricity", "Scope 3", "Cat 3 Fuel & energy related", "Energy supply chain", "Upstream energy"),
    (65, S3_COL, "Total Scope 3 - Category 5", "Scope 3", "Cat 5 Waste", "Waste", "Waste"),
    (70, S3_COL, "Category 7: Employee commuting", "Scope 3", "Cat 7 Homeworking", "Homeworking", "Electricity use"),
]
# "Printing - paper" (14.4 t) is listed under Category 1 but is left out of
# the workbook's Category 1 subtotal and therefore its grand total.
BASELINE_NOT_IN_TOTAL = {43}

# (dataset, year, sheet, items, rows outside the workbook total, grand-total cell)
DATASETS = [
    ("Young 2021", 2021, "Total - 2021", BASELINE, BASELINE_NOT_IN_TOTAL, (87, 3)),
]

# Electricity: (dataset, year, sheet, breakdown, rows, label col, value col)
ELECTRICITY = [
    ("Young 2021", 2021, "Total - 2021", "By location", range(91, 95), 1, 3),
    ("Young 2021", 2021, "Total - 2021", "By use", range(99, 105), 1, 2),
]


def num(v):
    return float(v) if isinstance(v, (int, float)) else 0.0


def short_detail(item):
    """Short, human-readable leaf label (outer ring of the sunburst / icicle)."""
    text = item["line_item"].lower()
    if item["scope"] == "Scope 2":
        return "Electricity (on site)"
    rules = [
        ("gas heating", "Gas heating"),
        ("generator", "Backup generator fuel"),
        ("fujitive", "Coolant leakage"),
        ("fugitive", "Coolant leakage"),
        ("paper", "Paper"),
        ("upstream emissions of purchased fuels", "Upstream: fuels"),
        ("upstream emissions of purchased electricity", "Upstream & grid losses: electricity"),
        ("category 5", "Waste"),
        ("commuting", "Homeworking electricity"),
        ("website", "End-user device electricity"),
        ("cloud services", "Cloud spend (spend-based)"),
        ("internet infrastructure", "Internet & mobile spend (spend-based)"),
        ("- electricity", "Electricity"),
        ("embodied", "Embodied (manufacture)"),
        ("network infrastructure", "Embodied (manufacture)"),
    ]
    for key, label in rules:
        if key in text:
            return label
    raise SystemExit(f"No detail label for line item: {item['line_item']}")


def check_hierarchy(rows):
    """Each non-zero dataset > scope > service > detail path must be unique,
    so every sunburst / icicle leaf is exactly one line item."""
    seen = set()
    for r in rows:
        if r["tco2e"] <= 0:
            continue
        key = (r["dataset"], r["scope"], r["service"], r["detail"])
        if key in seen:
            raise SystemExit(f"Duplicate hierarchy path: {key}")
        seen.add(key)
    return len(seen)


def parse_args():
    parser = argparse.ArgumentParser(
        description="Extract tidy emissions and electricity CSVs from a Young emissions-model workbook.")
    parser.add_argument("workbook", type=Path, help="path to the Young .xlsx workbook")
    parser.add_argument("--out-dir", type=Path, default=ROOT / "data",
                        help="folder for the CSVs (default: the project's data/ folder)")
    return parser.parse_args()


def main():
    args = parse_args()
    if not args.workbook.is_file():
        raise SystemExit(f"Workbook not found: {args.workbook}")
    args.out_dir.mkdir(parents=True, exist_ok=True)
    year = DATASETS[0][1]
    book = load_workbook(args.workbook, data_only=True, read_only=True)
    wb = {
        ws.title: {(c.row, c.column): c.value for r in ws.iter_rows() for c in r if c.value is not None}
        for ws in book.worksheets
    }
    rows = []
    for dataset, year, sheet, items, excluded, (total_row, total_col) in DATASETS:
        cells = wb[sheet]
        reported = 0.0
        for row, col, label, scope, category, service, source in items:
            actual = str(cells.get((row, 1), ""))
            if not actual.startswith(label):
                raise SystemExit(f"{sheet} row {row}: expected '{label}...', found '{actual}'")
            value = num(cells.get((row, col)))
            in_total = row not in excluded
            if in_total:
                reported += value
            rows.append({
                "dataset": dataset,
                "year": year,
                "scope": scope,
                "ghg_category": category,
                "service": service,
                "source_type": source,
                "detail": short_detail({"line_item": actual, "scope": scope}),
                "line_item": actual.strip(),
                "tco2e": round(value, 3),
                "in_workbook_total": str(in_total).lower(),
                "sheet_row": f"{sheet}!{row}",
            })
        expected = cells[(total_row, total_col)]
        if abs(reported - expected) > 0.01:
            raise SystemExit(f"{dataset}: line items sum to {reported:.3f}, workbook total is {expected:.3f}")
        print(f"{dataset}: {reported:,.1f} tCO2e (matches workbook grand total)")

    emissions_path = args.out_dir / f"emissions_{year}.csv"
    with open(emissions_path, "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0]))
        w.writeheader()
        w.writerows(rows)

    elec = []
    for dataset, year, sheet, breakdown, rng, lcol, vcol in ELECTRICITY:
        cells = wb[sheet]
        for row in rng:
            label = str(cells.get((row, lcol), "")).strip()
            label = re.sub(r"\s*\(buildings heating/general\?\)", "", label)
            elec.append({"dataset": dataset, "year": year, "breakdown": breakdown, "label": label,
                         "mwh": round(num(cells.get((row, vcol))), 3)})
    electricity_path = args.out_dir / f"electricity_{year}.csv"
    with open(electricity_path, "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(elec[0]))
        w.writeheader()
        w.writerows(elec)
    n_leaves = check_hierarchy(rows)
    print(f"Wrote {emissions_path} ({len(rows)} rows, {n_leaves} non-zero hierarchy leaves)")
    print(f"Wrote {electricity_path} ({len(elec)} rows)")


if __name__ == "__main__":
    main()
