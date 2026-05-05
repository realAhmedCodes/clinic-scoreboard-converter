# Scoreboard XLSX -> JSON

## How to run

```bash
python3 -m venv .venv
. .venv/bin/activate
pip install -r requirements.txt
python convert.py --input "Scoreboard Test.xlsx" --output output.json
```

## JSON shape (and why)

I used a hybrid shape: **a column lookup + compact records**.

- `columns`: complete column catalog keyed by metric key, with header layers (`metric`, `focus`, `source`, `role`, `top_group`) and layout metadata (hidden, width, spacer flag).
- `column_order`: the original spreadsheet column order, using the same metric keys.
- `records`: weekly rows (date-based rows) where each metric key points to the cell value, formula, format, and comment if present.
- `targets_and_notes`: non-date operational rows (target/helper rows) preserved separately.

Why: headers are stored once for easy lookup, while each dated record stays compact enough to query directly.

Example:

```json
{
  "columns": {
    "clinic_pva_r": {
      "letter": "R",
      "header": {
        "metric": "Clinic PVA",
        "focus": null,
        "source": null,
        "role": null,
        "top_group": null,
        "comment": null
      }
    }
  },
  "records": [
    {
      "period": { "date": "2026-02-09" },
      "metrics": {
        "clinic_pva_r": {
          "value": 6.854545455,
          "display_type": "f",
          "number_format": "0.0",
          "formula": "=Q9/P9",
          "value_source": "cached_formula_result"
        }
      }
    }
  ]
}
```

Workbook-level note:

```json
{
  "workbook": {
    "notes": {
      "formula_values": "Formula values come from workbook cached results. They are not recalculated by this script."
    }
  }
}
```

## Messy bits and trade-offs

- **Merged cells**: I keep the merged ranges in `merged_ranges` and also copy merged header values into the affected `columns` entries, so the header context is easier to query.
- **Spacer and hidden columns**: spacer columns stay in the `columns` catalog with layout metadata, but empty spacer cells are not repeated in every row.
- **Date/label column**: column A stays in the `columns` catalog, but its row values are used as `period.date` for dated records or `row_label` for target/helper rows instead of being repeated as a metric.
- **Formulas**: formula cells include both the raw `formula` and the cached Excel `value`. Formula-based headers use the displayed value for readability and keep the raw formula in `header_formulas`. `openpyxl` does not recalculate formulas, so cached values depend on what was saved in the workbook.
- **Errors**: spreadsheet errors like `#REF!` are preserved as-is.
- **Target/helper rows**: rows 6 and 7 are stored separately under `targets_and_notes`; date-based rows become `records`.
- **Comments**: header and cell comments are preserved when present.

The main trade-off is size: this JSON is larger than a flat export, but it keeps enough context to be useful for a dashboard, another developer, or an LLM.


## With another two hours

I would spend the time adding a few checks around the conversion rather than changing the JSON shape: confirm that the expected number of columns, formulas, comments, and dated rows made it into the output, and add a couple of small sample assertions for the messier cells in the workbook.
