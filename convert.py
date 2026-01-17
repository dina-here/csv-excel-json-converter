#!/usr/bin/env python3
"""
convert_data.py

Convert between CSV, Excel (.xlsx), and JSON formats.

Supported conversions:
- CSV  <-> Excel
- CSV  <-> JSON
- Excel <-> JSON

Features:
- Auto-detects input format from file extension
- Writes output based on output file extension
- Supports choosing an Excel sheet (read) and naming sheet (write)
- Handles JSON as either:
    a) list of records (default), or
    b) dict with a top-level key that contains the records (via --json-root)
- Basic type inference with optional overrides
- Clean errors and helpful CLI messages

Requirements:
- Python 3.9+
- pandas
- openpyxl (for Excel)

Install:
    pip install pandas openpyxl
Usage examples:
    python convert_data.py input.csv output.xlsx
    python convert_data.py input.xlsx output.json --sheet "Sheet1"
    python convert_data.py input.json output.csv
    python convert_data.py input.csv output.json --csv-sep ";"
    python convert_data.py input.xlsx output.csv --csv-sep ";"
"""

from __future__ import annotations

import argparse
import json
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

import pandas as pd


# ----------------------------
# Configuration / Data classes
# ----------------------------

SUPPORTED_EXTS = {".csv", ".xlsx", ".json"}


@dataclass(frozen=True)
class ConvertOptions:
    input_path: Path
    output_path: Path

    # CSV options
    csv_sep: str = ","
    csv_encoding: str = "utf-8"
    csv_na_values: Tuple[str, ...] = ("", "NA", "N/A", "null", "None")

    # Excel options
    excel_sheet: Optional[Union[str, int]] = None  # read sheet name or index
    excel_output_sheet_name: str = "Sheet1"

    # JSON options
    json_orient: str = "records"  # we write records by default
    json_indent: int = 2
    json_root: Optional[str] = None  # read: use dict[root] as records; write: wrap

    # General
    infer_types: bool = True
    keep_index: bool = False


class ConversionError(Exception):
    """Raised for user-friendly conversion errors."""


# ----------------------------
# Utility functions
# ----------------------------

def _ext(path: Path) -> str:
    return path.suffix.lower().strip()


def _validate_paths(input_path: Path, output_path: Path) -> None:
    if not input_path.exists():
        raise ConversionError(f"Input file not found: {input_path}")
    if _ext(input_path) not in SUPPORTED_EXTS:
        raise ConversionError(
            f"Unsupported input extension '{input_path.suffix}'. "
            f"Supported: {', '.join(sorted(SUPPORTED_EXTS))}"
        )
    if _ext(output_path) not in SUPPORTED_EXTS:
        raise ConversionError(
            f"Unsupported output extension '{output_path.suffix}'. "
            f"Supported: {', '.join(sorted(SUPPORTED_EXTS))}"
        )
    if input_path.resolve() == output_path.resolve():
        raise ConversionError("Input and output paths must be different.")


def _maybe_infer_types(df: pd.DataFrame, enabled: bool) -> pd.DataFrame:
    """
    Light type inference:
    - Attempts numeric conversion where possible
    - Attempts datetime parsing where possible (conservative)
    """
    if not enabled:
        return df

    # Try numeric conversion for object columns
    for col in df.columns:
        if df[col].dtype == "object":
            # numeric
            df[col] = pd.to_numeric(df[col], errors="ignore")
            # datetime (only try if still object after numeric)
            if df[col].dtype == "object":
                parsed = pd.to_datetime(df[col], errors="coerce", infer_datetime_format=True)
                # Only accept datetime if it actually parsed a meaningful fraction
                if parsed.notna().mean() >= 0.8:
                    df[col] = parsed
    return df


# ----------------------------
# Readers
# ----------------------------

def read_as_dataframe(options: ConvertOptions) -> pd.DataFrame:
    in_ext = _ext(options.input_path)

    if in_ext == ".csv":
        df = pd.read_csv(
            options.input_path,
            sep=options.csv_sep,
            encoding=options.csv_encoding,
            na_values=list(options.csv_na_values),
            keep_default_na=True,
        )
        return _maybe_infer_types(df, options.infer_types)

    if in_ext == ".xlsx":
        df = pd.read_excel(
            options.input_path,
            sheet_name=options.excel_sheet if options.excel_sheet is not None else 0,
            engine="openpyxl",
        )
        return _maybe_infer_types(df, options.infer_types)

    if in_ext == ".json":
        # Read raw JSON then normalize to records
        raw = json.loads(options.input_path.read_text(encoding="utf-8"))

        if options.json_root is not None:
            if not isinstance(raw, dict) or options.json_root not in raw:
                raise ConversionError(
                    f"--json-root '{options.json_root}' was provided, but JSON is not "
                    f"a dict with that key."
                )
            raw = raw[options.json_root]

        if isinstance(raw, list):
            df = pd.DataFrame(raw)
        elif isinstance(raw, dict):
            # common case: single record object
            df = pd.DataFrame([raw])
        else:
            raise ConversionError("JSON must be an object or a list of objects (records).")

        return _maybe_infer_types(df, options.infer_types)

    raise ConversionError(f"Unhandled input extension: {in_ext}")


# ----------------------------
# Writers
# ----------------------------

def write_dataframe(df: pd.DataFrame, options: ConvertOptions) -> None:
    out_ext = _ext(options.output_path)

    if out_ext == ".csv":
        df.to_csv(
            options.output_path,
            index=options.keep_index,
            sep=options.csv_sep,
            encoding=options.csv_encoding,
        )
        return

    if out_ext == ".xlsx":
        with pd.ExcelWriter(options.output_path, engine="openpyxl") as writer:
            df.to_excel(
                writer,
                sheet_name=options.excel_output_sheet_name,
                index=options.keep_index,
            )
        return

    if out_ext == ".json":
        records = df.to_dict(orient=options.json_orient)

        if options.json_root is not None:
            payload: Any = {options.json_root: records}
        else:
            payload = records

        options.output_path.write_text(
            json.dumps(payload, ensure_ascii=False, indent=options.json_indent, default=str),
            encoding="utf-8",
        )
        return

    raise ConversionError(f"Unhandled output extension: {out_ext}")


# ----------------------------
# CLI
# ----------------------------

def parse_args(argv: List[str]) -> ConvertOptions:
    parser = argparse.ArgumentParser(
        description="Convert between CSV, Excel (.xlsx), and JSON formats.",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )

    parser.add_argument("input", type=Path, help="Input file path (.csv, .xlsx, .json)")
    parser.add_argument("output", type=Path, help="Output file path (.csv, .xlsx, .json)")

    # CSV
    parser.add_argument("--csv-sep", default=",", help="CSV delimiter (separator)")
    parser.add_argument("--csv-encoding", default="utf-8", help="CSV file encoding")

    # Excel
    parser.add_argument(
        "--sheet",
        default=None,
        help="Excel sheet name or index to read (e.g. 'Sheet1' or 0). Default: first sheet",
    )
    parser.add_argument(
        "--out-sheet",
        default="Sheet1",
        help="Excel sheet name to write",
    )

    # JSON
    parser.add_argument(
        "--json-root",
        default=None,
        help="If provided, read records from JSON[root] or wrap output as {root: records}.",
    )
    parser.add_argument(
        "--json-indent",
        type=int,
        default=2,
        help="Indentation level for JSON output",
    )

    # General
    parser.add_argument(
        "--no-infer-types",
        action="store_true",
        help="Disable basic type inference (numbers/datetimes).",
    )
    parser.add_argument(
        "--keep-index",
        action="store_true",
        help="Keep dataframe index in output (CSV/Excel).",
    )

    args = parser.parse_args(argv)

    sheet_value: Optional[Union[str, int]] = None
    if args.sheet is not None:
        # If user passes something like "0" treat as int index, else treat as name.
        try:
            sheet_value = int(args.sheet)
        except ValueError:
            sheet_value = args.sheet

    return ConvertOptions(
        input_path=args.input,
        output_path=args.output,
        csv_sep=args.csv_sep,
        csv_encoding=args.csv_encoding,
        excel_sheet=sheet_value,
        excel_output_sheet_name=args.out_sheet,
        json_root=args.json_root,
        json_indent=args.json_indent,
        infer_types=not args.no_infer_types,
        keep_index=args.keep_index,
    )


def main(argv: List[str]) -> int:
    try:
        options = parse_args(argv)
        _validate_paths(options.input_path, options.output_path)

        df = read_as_dataframe(options)
        write_dataframe(df, options)

        print(f"✅ Converted: {options.input_path} -> {options.output_path}")
        return 0

    except ConversionError as e:
        print(f"Error: {e}", file=sys.stderr)
        return 2
    except KeyboardInterrupt:
        print("Cancelled.", file=sys.stderr)
        return 130
    except Exception as e:
        # Unexpected errors (still keep it user-friendly)
        print(f"Unexpected error: {e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
