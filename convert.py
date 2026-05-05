"""Convert a clinic scoreboard workbook into query-friendly JSON.

The converter keeps the spreadsheet's layered headers, comments, formulas,
formatting hints, merged ranges, and target/helper rows while exposing weekly
date rows as records that are easy for dashboards or LLMs to consume.
"""

import argparse
import json
import re
from copy import deepcopy
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


def normalize_text(value: Any) -> Any:
    """Normalize text values while leaving non-string cell values unchanged."""
    if not isinstance(value, str):
        return value
    # Keep meaningful internal spacing/newlines but normalize line breaks and trim edges.
    return value.replace("\r\n", "\n").strip()


def slugify(*parts: str) -> str:
    """Create a stable JSON key from header parts and the source column."""
    raw = " | ".join(p for p in parts if p and p.strip())
    s = raw.lower().replace("\n", " ")
    s = re.sub(r"[^a-z0-9]+", "_", s)
    s = re.sub(r"_+", "_", s).strip("_")
    return s or "unnamed_metric"


def json_safe(v: Any) -> Any:
    """Convert Excel/Python date values into JSON-serializable strings."""
    if isinstance(v, (datetime, date)):
        return v.isoformat()
    return v


def date_safe(v: Any) -> Any:
    """Convert Excel/Python date values to date-only strings for record periods."""
    if isinstance(v, (datetime, date)):
        return v.date().isoformat() if isinstance(v, datetime) else v.isoformat()
    return json_safe(v)


def load_sheet(path: Path, sheet_name: Optional[str] = None):
    """Load the selected worksheet twice: once for formulas and once for cached values."""
    wb_formula = load_workbook(path, data_only=False)
    wb_values = load_workbook(path, data_only=True)

    if sheet_name:
        ws_formula = wb_formula[sheet_name]
        ws_values = wb_values[sheet_name]
    else:
        ws_formula = wb_formula[wb_formula.sheetnames[0]]
        ws_values = wb_values[wb_values.sheetnames[0]]

    return ws_formula, ws_values


def merged_top_left_map(ws) -> Dict[str, Any]:
    """Map every cell in a merged range to the range's top-left value."""
    mapping: Dict[str, Any] = {}
    for merged in ws.merged_cells.ranges:
        min_col, min_row, max_col, max_row = merged.bounds
        top_left_value = ws.cell(min_row, min_col).value
        for r in range(min_row, max_row + 1):
            for c in range(min_col, max_col + 1):
                mapping[f"{get_column_letter(c)}{r}"] = top_left_value
    return mapping


def build_column_catalog(sheet_with_formulas, sheet_with_values, merged_map: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Build column metadata from the scoreboard's layered header rows."""
    columns: List[Dict[str, Any]] = []

    for col_index in range(1, sheet_with_formulas.max_column + 1):
        column_letter = get_column_letter(col_index)
        header_formulas: Dict[str, str] = {}

        def get_header_value(row: int, name: str) -> Any:
            formula_cell = sheet_with_formulas.cell(row, col_index)
            value_cell = sheet_with_values.cell(row, col_index)

            if formula_cell.data_type == "f":
                header_formulas[name] = formula_cell.value
                return normalize_text(value_cell.value if value_cell.value is not None else formula_cell.value)

            v = formula_cell.value
            if v is None:
                v = merged_map.get(f"{column_letter}{row}")
            return normalize_text(v)

        metric = get_header_value(2, "metric")
        focus = get_header_value(3, "focus")
        source = get_header_value(4, "source")
        role = get_header_value(5, "role")
        top_group = get_header_value(1, "top_group")
        comment_cell = sheet_with_formulas.cell(2, col_index).comment
        comment_payload = None
        if comment_cell is not None:
            comment_payload = {
                "text": normalize_text(comment_cell.text),
                "author": normalize_text(comment_cell.author),
            }

        width = sheet_with_formulas.column_dimensions[column_letter].width
        hidden = bool(sheet_with_formulas.column_dimensions[column_letter].hidden)

        is_spacer = all(x in (None, "") for x in [metric, focus, source, role, top_group])
        key = slugify(str(metric or ""), str(focus or ""), str(source or ""), str(role or ""), column_letter)

        column_entry = {
            "index": col_index,
            "letter": column_letter,
            "key": key,
            "header": {
                "metric": metric,
                "focus": focus,
                "source": source,
                "role": role,
                "top_group": top_group,
                "comment": comment_payload,
            },
            "layout": {
                "hidden": hidden,
                "width": width,
                "is_spacer": is_spacer,
            },
        }
        if header_formulas:
            column_entry["header_formulas"] = header_formulas

        columns.append(column_entry)

    return columns


def cell_payload(cell_formula, cell_value) -> Dict[str, Any]:
    """Return a JSON-safe representation of a cell's value, formula, format, and comment."""
    payload: Dict[str, Any] = {
        "value": json_safe(cell_value.value),
        "display_type": cell_formula.data_type,
        "number_format": cell_formula.number_format,
    }
    if cell_formula.data_type == "f":
        payload["formula"] = cell_formula.value
        payload["value_source"] = "cached_formula_result"
    if cell_formula.data_type == "f" and cell_value.value is None:
        payload["cached_formula_value_missing"] = True
    if cell_formula.comment is not None:
        payload["comment"] = {
            "text": normalize_text(cell_formula.comment.text),
            "author": normalize_text(cell_formula.comment.author),
        }
    return payload


def infer_data_rows(ws_formula, date_col: int = 1) -> List[int]:
    """Identify weekly record rows by looking for dates in the first column."""
    rows: List[int] = []
    for r in range(1, ws_formula.max_row + 1):
        v = ws_formula.cell(r, date_col).value
        if isinstance(v, (datetime, date)):
            rows.append(r)
    return rows


def build_records(sheet_with_formulas, sheet_with_values, columns: List[Dict[str, Any]], data_rows: List[int]) -> List[Dict[str, Any]]:
    """Build compact date-based records keyed by normalized metric names."""
    records: List[Dict[str, Any]] = []

    for row_index in data_rows:
        row_record: Dict[str, Any] = {
            "row_index": row_index,
            "period": {
                "date": date_safe(sheet_with_formulas.cell(row_index, 1).value),
            },
            "metrics": {},
        }

        for col in columns:
            col_index = col["index"]
            key = col["key"]

            formula_cell = sheet_with_formulas.cell(row_index, col_index)
            value_cell = sheet_with_values.cell(row_index, col_index)

            if col_index == 1:
                continue

            # Skip fully empty metric points for usability.
            if formula_cell.value is None and value_cell.value is None:
                continue

            row_record["metrics"][key] = cell_payload(formula_cell, value_cell)

        records.append(row_record)

    return records


def build_targets(sheet_with_formulas, sheet_with_values, columns: List[Dict[str, Any]], target_rows: List[int]) -> Dict[str, Any]:
    """Build compact non-date target/helper rows separately from weekly records."""
    targets: Dict[str, Any] = {}
    for row_index in target_rows:
        label = normalize_text(sheet_with_formulas.cell(row_index, 1).value)
        row_key = f"row_{row_index}"
        targets[row_key] = {
            "row_index": row_index,
            "row_label": label,
            "metrics": {},
        }
        for col in columns:
            col_index = col["index"]
            formula_cell = sheet_with_formulas.cell(row_index, col_index)
            value_cell = sheet_with_values.cell(row_index, col_index)
            if col_index == 1:
                continue
            if formula_cell.value is None and value_cell.value is None:
                continue
            targets[row_key]["metrics"][col["key"]] = cell_payload(formula_cell, value_cell)
    return targets


def column_lookup(columns: List[Dict[str, Any]]) -> Dict[str, Dict[str, Any]]:
    """Return columns keyed by metric key for fast lookup from records."""
    return {col["key"]: deepcopy(col) for col in columns}


def convert(input_path: Path, output_path: Path, sheet_name: Optional[str] = None) -> None:
    """Convert the workbook at input_path into the selected JSON output file."""
    ws_formula, ws_values = load_sheet(input_path, sheet_name=sheet_name)

    merged_map = merged_top_left_map(ws_formula)
    columns = build_column_catalog(ws_formula, ws_values, merged_map)

    data_rows = infer_data_rows(ws_formula)
    target_rows = [6, 7] if ws_formula.max_row >= 7 else []

    result = {
        "workbook": {
            "source_file": input_path.name,
            "sheet": ws_formula.title,
            "bounds": ws_formula.calculate_dimension(),
            "notes": {
                "formula_values": "Formula values come from workbook cached results. They are not recalculated by this script."
            },
        },
        "header_rows": {
            "title_row": 1,
            "metric_row": 2,
            "focus_row": 3,
            "source_row": 4,
            "role_row": 5,
        },
        "merged_ranges": [str(rng) for rng in ws_formula.merged_cells.ranges],
        "column_order": [col["key"] for col in columns],
        "columns": column_lookup(columns),
        "targets_and_notes": build_targets(ws_formula, ws_values, columns, target_rows),
        "records": build_records(ws_formula, ws_values, columns, data_rows),
    }

    output_path.write_text(json.dumps(result, indent=2, ensure_ascii=False), encoding="utf-8")


def main() -> None:
    parser = argparse.ArgumentParser(description="Convert clinic scoreboard XLSX into usable JSON.")
    parser.add_argument("--input", required=True, help="Path to input .xlsx file")
    parser.add_argument("--output", default="output.json", help="Path to output .json file")
    parser.add_argument("--sheet", default=None, help="Optional sheet name")
    args = parser.parse_args()

    convert(Path(args.input), Path(args.output), sheet_name=args.sheet)


if __name__ == "__main__":
    main()
