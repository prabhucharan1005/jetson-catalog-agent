"""Validation checks for catalog.xlsx produced by ingest.py.

Checks:
  1. Expected sheets exist (Catalog, Sources_Audit, Unmapped_Attributes, Readme)
  2. Exactly 20 products in Catalog
  3. No duplicate product_id values
  4. All numeric columns contain real numeric values (int/float) or blank — never text
  5. Every non-blank non-meta Catalog cell has at least one matching Sources_Audit row
  6. Every calculated tops_per_watt value is flagged extraction_zone='calculated'
  7. Inferred NVIDIA manufacturers are flagged extraction_zone='inferred_from_filename'
  8. AutoFilter and frozen panes are enabled on Catalog

Usage:
    python validate.py
"""

from __future__ import annotations

import sys
from pathlib import Path

import openpyxl

from ingest import AUDIT_EXCLUDED_COLUMNS, CATALOG_COLUMNS, NUMERIC_COLUMNS

CATALOG_XLSX = Path(__file__).parent / "catalog.xlsx"
EXPECTED_PRODUCTS = 20
EXPECTED_SHEETS = {"Catalog", "Sources_Audit", "Unmapped_Attributes", "Readme"}


def validate(xlsx_path: Path = CATALOG_XLSX) -> list[str]:
    errors: list[str] = []
    if not xlsx_path.exists():
        return [f"Missing workbook: {xlsx_path}"]

    wb = openpyxl.load_workbook(xlsx_path, data_only=True)

    # 1. Required sheets
    missing_sheets = EXPECTED_SHEETS - set(wb.sheetnames)
    if missing_sheets:
        errors.append(f"Missing sheets: {sorted(missing_sheets)}")
        return errors

    ws_cat = wb["Catalog"]
    ws_aud = wb["Sources_Audit"]

    # Check AutoFilter + freeze_panes
    if not ws_cat.auto_filter.ref:
        errors.append("Catalog sheet missing AutoFilter")
    if not ws_cat.freeze_panes:
        errors.append("Catalog sheet missing freeze_panes")

    headers = [ws_cat.cell(row=1, column=c).value for c in range(1, ws_cat.max_column + 1)]
    if headers != CATALOG_COLUMNS:
        errors.append("Catalog headers do not match expected schema order/names")
    col_index = {h: idx for idx, h in enumerate(headers)}

    # 2. Exactly 20 products
    data_rows = [
        [ws_cat.cell(row=r, column=c).value for c in range(1, ws_cat.max_column + 1)]
        for r in range(2, ws_cat.max_row + 1)
    ]
    if len(data_rows) != EXPECTED_PRODUCTS:
        errors.append(f"Expected {EXPECTED_PRODUCTS} product rows, found {len(data_rows)}")

    # 3. No duplicate product_id
    pid_idx = col_index["product_id"]
    pids = [row[pid_idx] for row in data_rows]
    if any(not p for p in pids):
        errors.append("One or more rows have blank product_id")
    seen: set[str] = set()
    dupes: set[str] = set()
    for p in pids:
        if p in seen:
            dupes.add(p)
        seen.add(p)
    if dupes:
        errors.append(f"Duplicate product_id values found: {sorted(dupes)}")

    # Build audit lookup
    aud_headers = [ws_aud.cell(row=1, column=c).value for c in range(1, ws_aud.max_column + 1)]
    expected_aud_cols = [
        "product_id",
        "catalog_column",
        "normalized_value",
        "raw_value",
        "source_pdf",
        "source_page",
        "extraction_zone",
        "confidence_note",
    ]
    if aud_headers != expected_aud_cols:
        errors.append(f"Sources_Audit headers mismatch: {aud_headers}")
        return errors

    aud_idx = {h: i for i, h in enumerate(aud_headers)}
    audit_map: dict[tuple[str, str], list[list]] = {}
    for r in range(2, ws_aud.max_row + 1):
        ar = [ws_aud.cell(row=r, column=c).value for c in range(1, ws_aud.max_column + 1)]
        key = (ar[aud_idx["product_id"]], ar[aud_idx["catalog_column"]])
        audit_map.setdefault(key, []).append(ar)

    # 4 & 5. Numeric types + audit coverage for every non-blank non-meta cell
    checked_cells = 0
    for row in data_rows:
        pid = row[pid_idx]
        for col_name, idx in col_index.items():
            val = row[idx]
            if val is None or val == "":
                continue
            if col_name in NUMERIC_COLUMNS:
                if isinstance(val, bool) or not isinstance(val, (int, float)):
                    errors.append(
                        f"Non-numeric value in numeric column: ({pid}, {col_name}) = {val!r} ({type(val).__name__})"
                    )
            if col_name in AUDIT_EXCLUDED_COLUMNS:
                continue
            checked_cells += 1
            aud_rows = audit_map.get((pid, col_name))
            if not aud_rows:
                errors.append(f"Missing Sources_Audit row for non-blank cell: ({pid}, {col_name}) = {val!r}")
                continue
            # Validate special extraction_zone invariants
            if col_name == "tops_per_watt":
                if not any(ar[aud_idx["extraction_zone"]] == "calculated" for ar in aud_rows):
                    errors.append(f"tops_per_watt not flagged extraction_zone='calculated' for {pid}")
            if col_name == "manufacturer" and val == "NVIDIA":
                if not any(
                    ar[aud_idx["extraction_zone"]] == "inferred_from_filename" for ar in aud_rows
                ):
                    errors.append(f"NVIDIA manufacturer not flagged inferred_from_filename for {pid}")
            # Ensure source_pdf & source_page populated
            for ar in aud_rows:
                if not ar[aud_idx["source_pdf"]] or not isinstance(ar[aud_idx["source_page"]], int):
                    errors.append(
                        f"Audit row missing source_pdf or integer source_page: ({pid}, {col_name})"
                    )

    if not errors:
        print(
            f"VALIDATION PASSED: {len(data_rows)} products, {len(headers)} columns, "
            f"{checked_cells} non-blank cells all backed by Sources_Audit "
            f"({ws_aud.max_row - 1} total audit rows)."
        )
    return errors


def main() -> int:
    errors = validate()
    if errors:
        print(f"VALIDATION FAILED ({len(errors)} error(s)):", file=sys.stderr)
        for err in errors:
            print(f"  - {err}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
