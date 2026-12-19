"""Better Metal Snake (BMS): Spreadsheet & Config Format Converter.

Reads character-delimited files (CSV, TSV) and structured config files
(JSON, YAML, TOML), parses spreadsheet checkmarks into Python booleans,
supports filtering and JOIN operations on checked rows, and exports to
JSON, YAML, TOML, CSV, or TSV as both an importable module and a CLI.
"""

import argparse
import csv
import io
import json
import math
import re
import sys
import tomllib
from pathlib import Path
from typing import Any

try:
    import tomlkit
except ImportError:
    tomlkit = None  # type: ignore[assignment]

try:
    import yaml
except ImportError:
    yaml = None  # type: ignore[assignment]

CellValue = str | int | float | bool

TRUE_TOKENS = {"true", "✓", "✔", "☑"}
FALSE_TOKENS = {"false", "✗", "✘", "☐"}
SUPPORTED_FORMATS = ("json", "yaml", "toml", "csv", "tsv")


def parse_cell(raw_text: str) -> CellValue:
    """Convert a raw CSV text cell into a bool, int, float, or str."""
    cleaned = raw_text.strip()
    if cleaned == "":
        return ""

    lowered = cleaned.lower()
    if lowered in TRUE_TOKENS:
        return True
    if lowered in FALSE_TOKENS:
        return False

    unsigned = cleaned.lstrip("+-")
    has_leading_zero = (
        len(unsigned) > 1
        and unsigned.startswith("0")
        and "." not in unsigned
    )
    if not has_leading_zero:
        try:
            return int(cleaned)
        except ValueError:
            pass
        try:
            number = float(cleaned)
            if math.isfinite(number):
                return number
        except ValueError:
            pass

    return cleaned


def format_cell_for_csv(value: CellValue) -> str:
    """Convert a typed Python cell value back into spreadsheet CSV text."""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    return str(value)


class TableRow:
    """Represents one row in a TabularFile with header-aware cell access."""

    def __init__(self, headers: list[str], values: list[CellValue]) -> None:
        self.headers = headers
        self.values = values

    def column(self, col: int | str) -> CellValue:
        """Return a cell value by 0-based index or column header name."""
        if isinstance(col, str):
            if col not in self.headers:
                raise KeyError(f"Column {col!r} does not exist.")
            col = self.headers.index(col)
        return self.values[col]

    def last_column(self) -> CellValue:
        """Return the value in the rightmost column of this row."""
        if not self.values:
            raise IndexError("This row contains no columns.")
        return self.values[-1]

    def has_checkmark(self, check_column: str | None = None) -> bool:
        """Return True if check_column (or any cell) is boolean True."""
        if check_column is not None:
            return self.column(check_column) is True
        return any(cell is True for cell in self.values)

    def to_dict(self) -> dict[str, CellValue]:
        """Convert this row into a {header: value} dictionary."""
        return dict(zip(self.headers, self.values, strict=True))


class TabularFile:
    """In-memory table supporting validation, search, edits, JOINs, export."""

    def __init__(
        self,
        path: str | Path | None = None,
        headers: list[str] | None = None,
        rows: list[list[CellValue]] | None = None,
        delimiter: str | None = None,
    ) -> None:
        self.path: Path | None = Path(path) if path is not None else None
        self.headers: list[str] = list(headers) if headers is not None else []
        self.rows: list[list[CellValue]] = (
            [list(row) for row in rows] if rows is not None else []
        )
        self.delimiter: str = delimiter or self._default_delimiter()
        self.errors: list[str] = []

        if self.path is not None and headers is None and rows is None:
            self.load()

    def _default_delimiter(self) -> str:
        """Choose tab for .tsv files and comma for everything else."""
        if self.path is not None and self.path.suffix.lower() == ".tsv":
            return "\t"
        return ","

    def load(self) -> bool:
        """Load data from self.path into headers and rows without crashing."""
        self.headers = []
        self.rows = []
        self.errors = []

        if self.path is None:
            self.errors.append("No input file path was provided.")
            return False
        if not self.path.exists():
            self.errors.append(f"File not found: {self.path}")
            return False
        if not self.path.is_file():
            self.errors.append(f"Path is not a regular file: {self.path}")
            return False

        suffix = self.path.suffix.lower()
        try:
            if suffix in {".csv", ".tsv"}:
                delim = "\t" if suffix == ".tsv" else self.delimiter
                self._load_delimited(self.path, delim)
            elif suffix == ".json":
                text = self.path.read_text(encoding="utf-8")
                self._load_structured(json.loads(text))
            elif suffix in {".yaml", ".yml"}:
                if yaml is None:
                    self.errors.append("PyYAML is required for YAML files.")
                    return False
                text = self.path.read_text(encoding="utf-8")
                self._load_structured(yaml.safe_load(text))
            elif suffix == ".toml":
                text = self.path.read_text(encoding="utf-8")
                self._load_structured(tomllib.loads(text))
            else:
                self._load_delimited(self.path, self.delimiter)
        except (OSError, UnicodeDecodeError, ValueError, csv.Error) as exc:
            self.errors.append(f"Failed to read {self.path.name}: {exc}")
            return False
        except Exception as exc:
            self.errors.append(f"Failed to parse {self.path.name}: {exc}")
            return False

        return self.is_valid()

    def _load_delimited(self, path: Path, delimiter: str) -> None:
        """Read CSV or TSV rows from path and infer cell data types."""
        with path.open(mode="r", encoding="utf-8", newline="") as in_f:
            raw_rows = list(csv.reader(in_f, delimiter=delimiter))

        if not raw_rows:
            self.errors.append("File is empty.")
            return

        self.headers = [col.strip() for col in raw_rows[0]]
        if not any(self.headers):
            self.errors.append("Header row is blank.")
            return

        expected = len(self.headers)
        for line_num, raw_row in enumerate(raw_rows[1:], start=2):
            if len(raw_row) != expected:
                msg = (
                    f"Line {line_num} has {len(raw_row)} columns; "
                    f"expected {expected}."
                )
                self.errors.append(msg)
            self.rows.append([parse_cell(cell) for cell in raw_row])

    def _load_structured(self, data: Any) -> None:
        """Convert parsed JSON, YAML, or TOML data into headers and rows."""
        if isinstance(data, dict) and isinstance(data.get("rows"), list):
            records = data["rows"]
        elif isinstance(data, list):
            records = data
        elif (
            isinstance(data, dict)
            and data
            and all(isinstance(v, dict) for v in data.values())
        ):
            records = [{"key": k, **v} for k, v in data.items()]
        else:
            self.errors.append("File does not contain tabular records.")
            return

        if not records:
            self.errors.append("Structured file contains zero records.")
            return

        if isinstance(records[0], list):
            self.headers = [str(col) for col in records[0]]
            self.rows = [
                [self._coerce_value(cell) for cell in row]
                for row in records[1:]
            ]
            return

        if not all(isinstance(rec, dict) for rec in records):
            self.errors.append("Records must all be dicts or all be lists.")
            return

        self.headers = list(records[0].keys())
        for index, rec in enumerate(records, start=1):
            if list(rec.keys()) != self.headers:
                self.errors.append(
                    f"Record {index} keys do not match header keys."
                )
            self.rows.append(
                [self._coerce_value(rec.get(h, "")) for h in self.headers]
            )

    @staticmethod
    def _coerce_value(value: Any) -> CellValue:
        """Normalize a loaded JSON/YAML/TOML value into a valid CellValue."""
        if value is None:
            return ""
        if isinstance(value, (bool, int, float, str)):
            return value
        return str(value)

    def is_valid(self) -> bool:
        """Return True if the file parsed cleanly into a rectangular table."""
        if self.errors or not self.headers:
            return False
        expected = len(self.headers)
        return all(len(row) == expected for row in self.rows)

    def row_count(self) -> int:
        """Return the number of data rows (excluding the header row)."""
        return len(self.rows)

    def column_count(self) -> int:
        """Return the number of columns defined by the header row."""
        return len(self.headers)

    def _resolve_col(self, col: int | str) -> int:
        """Convert a column index or header name into a valid int index."""
        if isinstance(col, str):
            if col not in self.headers:
                raise KeyError(f"Unknown column header: {col!r}")
            return self.headers.index(col)
        if col < -len(self.headers) or col >= len(self.headers):
            raise IndexError(f"Column index {col} is out of range.")
        return col

    def get_row(self, row_index: int) -> TableRow:
        """Return a TableRow wrapper for the given 0-based data row index."""
        return TableRow(self.headers, self.rows[row_index])

    def last_row(self) -> TableRow:
        """Return a TableRow wrapper for the final data row in the table."""
        if not self.rows:
            raise IndexError("Table has no data rows.")
        return TableRow(self.headers, self.rows[-1])

    def get_cell(self, row_index: int, col: int | str) -> CellValue:
        """Return the value at (row_index, col)."""
        col_idx = self._resolve_col(col)
        return self.rows[row_index][col_idx]

    def search_rows(self, pattern: str) -> list[TableRow]:
        """Return every row where at least one cell matches regex pattern."""
        regex = re.compile(pattern, re.IGNORECASE)
        matches: list[TableRow] = []
        for row in self.rows:
            if any(regex.search(str(cell)) for cell in row):
                matches.append(TableRow(self.headers, row))
        return matches

    def search_cells(self, pattern: str) -> list[tuple[int, str, CellValue]]:
        """Return (row_index, header_name, value) for every matching cell."""
        regex = re.compile(pattern, re.IGNORECASE)
        hits: list[tuple[int, str, CellValue]] = []
        for row_idx, row in enumerate(self.rows):
            for col_idx, cell in enumerate(row):
                if regex.search(str(cell)):
                    hits.append((row_idx, self.headers[col_idx], cell))
        return hits

    def update_cell(
        self,
        row_index: int,
        col: int | str,
        value: CellValue,
    ) -> None:
        """Overwrite a single cell in memory at (row_index, col)."""
        col_idx = self._resolve_col(col)
        self.rows[row_index][col_idx] = value

    def add_row_after(self, row_index: int, new_row: list[CellValue]) -> None:
        """Insert new_row after row_index (use -1 to insert at the top)."""
        if len(new_row) != len(self.headers):
            raise ValueError(
                f"Row has {len(new_row)} values; expected {len(self.headers)}."
            )
        if row_index < -1 or row_index >= len(self.rows):
            raise IndexError(f"Row index {row_index} is out of range.")
        self.rows.insert(row_index + 1, list(new_row))

    def add_column(
        self,
        header: str,
        values: list[CellValue] | None = None,
        default: CellValue = "",
    ) -> None:
        """Append a new column to headers and every existing row safely."""
        clean_header = header.strip()
        if not clean_header:
            raise ValueError("Column header cannot be blank.")
        if clean_header in self.headers:
            raise ValueError(f"Column {clean_header!r} already exists.")
        if values is not None and len(values) != len(self.rows):
            raise ValueError(
                f"Got {len(values)} column values for {len(self.rows)} rows."
            )

        self.headers.append(clean_header)
        for idx, row in enumerate(self.rows):
            cell_value = values[idx] if values is not None else default
            row.append(cell_value)

    def filter_checked(self, check_column: str | None = None) -> "TabularFile":
        """Return a new TabularFile keeping only rows with a True checkmark."""
        if check_column is not None:
            self._resolve_col(check_column)

        kept_rows: list[list[CellValue]] = []
        for row in self.rows:
            if TableRow(self.headers, row).has_checkmark(check_column):
                kept_rows.append(list(row))

        return TabularFile(
            path=self.path,
            headers=self.headers,
            rows=kept_rows,
            delimiter=self.delimiter,
        )

    def join_checked_values(
        self,
        target_column: int | str,
        separator: str = ", ",
        check_column: str | None = None,
    ) -> str:
        """Join target_column values across all checked rows into a string."""
        checked = self.filter_checked(check_column)
        col_idx = checked._resolve_col(target_column)
        return separator.join(str(row[col_idx]) for row in checked.rows)

    def join_with(
        self,
        other: "TabularFile",
        on_column: str,
        only_checked: bool = False,
        check_column: str | None = None,
    ) -> "TabularFile":
        """Inner-JOIN this table with another TabularFile on on_column."""
        left = self.filter_checked(check_column) if only_checked else self
        right = other.filter_checked(check_column) if only_checked else other

        left_key_idx = left._resolve_col(on_column)
        right_key_idx = right._resolve_col(on_column)

        right_lookup: dict[CellValue, list[list[CellValue]]] = {}
        for r_row in right.rows:
            key = r_row[right_key_idx]
            right_lookup.setdefault(key, []).append(r_row)

        extra_indices = [
            idx for idx in range(len(right.headers)) if idx != right_key_idx
        ]
        merged_headers = list(left.headers)
        for idx in extra_indices:
            candidate = right.headers[idx]
            if candidate in merged_headers:
                candidate = f"joined_{candidate}"
            merged_headers.append(candidate)

        merged_rows: list[list[CellValue]] = []
        for l_row in left.rows:
            key = l_row[left_key_idx]
            for r_row in right_lookup.get(key, []):
                extra_cells = [r_row[idx] for idx in extra_indices]
                merged_rows.append(list(l_row) + extra_cells)

        return TabularFile(headers=merged_headers, rows=merged_rows)

    def to_records(self) -> list[dict[str, CellValue]]:
        """Convert all rows into a list of {header: value} dictionaries."""
        return [
            dict(zip(self.headers, row, strict=True)) for row in self.rows
        ]

    def to_keyed_dict(
        self,
        key_column: str,
    ) -> dict[str, dict[str, CellValue]]:
        """Convert rows into a nested config dict keyed by key_column."""
        key_idx = self._resolve_col(key_column)
        config: dict[str, dict[str, CellValue]] = {}
        for row in self.rows:
            section_name = str(row[key_idx])
            section_body: dict[str, CellValue] = {}
            for idx, header in enumerate(self.headers):
                if idx != key_idx:
                    section_body[header] = row[idx]
            config[section_name] = section_body
        return config

    def serialize(self, fmt: str = "json", key_by: str | None = None) -> str:
        """Serialize the table into a JSON, YAML, TOML, CSV, or TSV string."""
        target_fmt = fmt.lower().lstrip(".")
        if target_fmt == "yml":
            target_fmt = "yaml"
        if target_fmt not in SUPPORTED_FORMATS:
            raise ValueError(
                f"Unsupported format {fmt!r}. Choose from {SUPPORTED_FORMATS}."
            )

        if target_fmt in {"csv", "tsv"}:
            delim = "\t" if target_fmt == "tsv" else ","
            buffer = io.StringIO()
            writer = csv.writer(buffer, delimiter=delim, lineterminator="\n")
            writer.writerow(self.headers)
            for row in self.rows:
                writer.writerow([format_cell_for_csv(cell) for cell in row])
            return buffer.getvalue()

        if key_by is not None:
            payload: Any = self.to_keyed_dict(key_by)
        else:
            payload = self.to_records()

        if target_fmt == "json":
            return json.dumps(payload, indent=4, allow_nan=False) + "\n"

        if target_fmt == "yaml":
            if yaml is None:
                raise RuntimeError("PyYAML missing. Run: pip install pyyaml")
            return yaml.safe_dump(payload, sort_keys=False, allow_unicode=True)

        if tomlkit is None:
            raise RuntimeError("tomlkit missing. Run: pip install tomlkit")
        if isinstance(payload, dict):
            toml_payload = payload
        else:
            toml_payload = {"rows": payload}
        return tomlkit.dumps(toml_payload)

    def write_new(
        self,
        output_path: str | Path,
        fmt: str | None = None,
        key_by: str | None = None,
    ) -> Path:
        """Serialize in memory first, then write UTF-8 text to output_path."""
        target = Path(output_path)
        resolved_fmt = fmt or target.suffix.lstrip(".") or "json"
        serialized_text = self.serialize(fmt=resolved_fmt, key_by=key_by)
        target.write_text(serialized_text, encoding="utf-8")
        return target

    def commit(self) -> Path:
        """Overwrite the original source file with current table state."""
        if self.path is None:
            raise ValueError("Cannot commit a table without a source path.")
        return self.write_new(self.path)


def emit_json_status(
    ok: bool,
    exit_code: int,
    message: str,
    **details: Any,
) -> int:
    """Print a structured JSON report to stdout and return exit_code."""
    report: dict[str, Any] = {
        "ok": ok,
        "exit_code": exit_code,
        "message": message,
        **details,
    }
    print(json.dumps(report, indent=2))
    return exit_code


def build_parser() -> argparse.ArgumentParser:
    """Configure command-line arguments for the BMS converter CLI."""
    parser = argparse.ArgumentParser(
        prog="bms",
        description=(
            "Convert CSV/TSV data with checkmarks into JSON, YAML, or TOML."
        ),
    )
    parser.add_argument(
        "input_file",
        help="Path to input file (.csv, .tsv, .json, .yaml, .toml).",
    )
    parser.add_argument(
        "-f",
        "--format",
        default="json",
        choices=[*SUPPORTED_FORMATS, "all"],
        help="Output format (default: json, or 'all' for json+yaml+toml).",
    )
    parser.add_argument("-o", "--output", help="Custom output file path.")
    parser.add_argument(
        "--checked-only",
        action="store_true",
        help="Keep only rows that contain a True boolean checkmark.",
    )
    parser.add_argument(
        "--check-column",
        help="Specific checkbox column name (default: inspect any column).",
    )
    parser.add_argument(
        "--key-by",
        help="Turn output into a config dict keyed by this column name.",
    )
    parser.add_argument(
        "--join-values",
        metavar="COLUMN",
        help="Include a joined string of checked values from COLUMN.",
    )
    parser.add_argument(
        "--join-file",
        help="Optional second tabular file to inner-JOIN with input_file.",
    )
    parser.add_argument(
        "--join-on",
        help="Shared column header required when --join-file is used.",
    )
    parser.add_argument(
        "--validate-only",
        action="store_true",
        help="Check whether input_file is valid without writing files.",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    """Run the BMS CLI workflow and return a standard process exit code."""
    raw_args = sys.argv[1:] if argv is None else argv
    if not raw_args:
        return emit_json_status(
            ok=False,
            exit_code=2,
            message="Usage: python bms_solution.py <input_file> [options]",
        )

    parser = build_parser()
    args = parser.parse_args(raw_args)

    table = TabularFile(args.input_file)
    if not table.is_valid():
        return emit_json_status(
            ok=False,
            exit_code=1,
            message="Input file failed validation.",
            input=str(args.input_file),
            errors=table.errors,
        )

    if args.validate_only:
        return emit_json_status(
            ok=True,
            exit_code=0,
            message="Input file is valid.",
            input=str(args.input_file),
            rows=table.row_count(),
            columns=table.column_count(),
        )

    try:
        if args.join_file:
            if not args.join_on:
                return emit_json_status(
                    ok=False,
                    exit_code=2,
                    message="--join-on <column> is required with --join-file.",
                )
            second_table = TabularFile(args.join_file)
            if not second_table.is_valid():
                return emit_json_status(
                    ok=False,
                    exit_code=1,
                    message="Joined file failed validation.",
                    join_file=str(args.join_file),
                    errors=second_table.errors,
                )
            table = table.join_with(
                second_table,
                on_column=args.join_on,
                only_checked=args.checked_only,
                check_column=args.check_column,
            )
        elif args.checked_only:
            table = table.filter_checked(args.check_column)

        joined_summary: str | None = None
        if args.join_values:
            joined_summary = table.join_checked_values(
                args.join_values,
                check_column=args.check_column,
            )

        base_path = Path(args.output) if args.output else Path(args.input_file)
        if args.format == "all":
            target_formats = ["json", "yaml", "toml"]
        else:
            target_formats = [args.format]

        written_files: list[str] = []
        for fmt in target_formats:
            if args.output and args.format != "all":
                out_path = Path(args.output)
            else:
                out_path = base_path.with_suffix(f".{fmt}")
            table.write_new(out_path, fmt=fmt, key_by=args.key_by)
            written_files.append(str(out_path))
    except (KeyError, IndexError, ValueError, RuntimeError, OSError) as exc:
        return emit_json_status(
            ok=False,
            exit_code=1,
            message=str(exc),
            input=str(args.input_file),
        )

    extra: dict[str, Any] = {
        "input": str(args.input_file),
        "outputs": written_files,
        "rows_exported": table.row_count(),
    }
    if joined_summary is not None:
        extra["joined_checked_values"] = joined_summary

    return emit_json_status(
        ok=True,
        exit_code=0,
        message="Conversion completed successfully.",
        **extra,
    )


if __name__ == "__main__":
    sys.exit(main())
