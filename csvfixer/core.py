from __future__ import annotations

import csv
import io
import json
import re
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any, Iterable

from openpyxl import Workbook, load_workbook


@dataclass(slots=True)
class CleanOptions:
    trim_cells: bool = True
    normalize_headers: bool = True
    drop_empty_rows: bool = True
    deduplicate: bool = True


@dataclass(slots=True)
class CleanReport:
    input_rows: int = 0
    output_rows: int = 0
    removed_empty_rows: int = 0
    removed_duplicates: int = 0
    trimmed_cells: int = 0
    renamed_headers: list[str] = field(default_factory=list)
    encoding: str = "n/a"
    delimiter: str = "n/a"
    warnings: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def normalize_header(value: Any, index: int) -> str:
    text = "" if value is None else str(value)
    normalized = re.sub(r"[^\w]+", "_", text.strip().lower(), flags=re.UNICODE)
    normalized = normalized.strip("_")
    return normalized or f"column_{index + 1}"


def _read_csv(path: Path) -> tuple[list[list[Any]], str, str]:
    raw = path.read_bytes()
    text = ""
    encoding = ""
    for candidate in ("utf-8-sig", "cp1251", "cp1252", "latin-1"):
        try:
            text = raw.decode(candidate)
            encoding = candidate
            break
        except UnicodeDecodeError:
            continue
    if not encoding:
        raise UnicodeError("Could not decode the CSV file using supported encodings.")

    sample = text[:8192]
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        delimiter = dialect.delimiter
    except csv.Error:
        delimiter = ","

    try:
        rows = list(csv.reader(io.StringIO(text, newline=""), delimiter=delimiter, strict=True))
    except csv.Error as exc:
        raise ValueError(f"Invalid CSV structure: {exc}") from exc
    return rows, encoding, delimiter


def read_table(path: str | Path, sheet: str | None = None) -> tuple[list[list[Any]], str, str]:
    source = Path(path)
    suffix = source.suffix.lower()
    if suffix == ".csv":
        return _read_csv(source)
    if suffix == ".xlsx":
        workbook = load_workbook(source, read_only=True, data_only=True)
        try:
            if sheet:
                if sheet not in workbook.sheetnames:
                    raise ValueError(f"Worksheet not found: {sheet}")
                worksheet = workbook[sheet]
            else:
                worksheet = workbook.active
            rows = [list(row) for row in worksheet.iter_rows(values_only=True)]
            return rows, "xlsx", "n/a"
        finally:
            workbook.close()
    raise ValueError("Supported input formats are .csv and .xlsx.")


def _is_empty_row(row: Iterable[Any]) -> bool:
    return all(value is None or str(value).strip() == "" for value in row)


def clean_rows(
    rows: Iterable[Iterable[Any]], options: CleanOptions | None = None
) -> tuple[list[list[Any]], CleanReport]:
    opts = options or CleanOptions()
    table = [list(row) for row in rows]
    if not table:
        raise ValueError("The input file is empty or has no header row.")

    original_widths = {len(row) for row in table}
    width = max(original_widths, default=0)
    if width == 0:
        raise ValueError("The input file contains no columns.")
    warnings = (
        ["Rows have different column counts; shorter rows were padded."]
        if len(original_widths) > 1
        else []
    )

    for row in table:
        row.extend([None] * (width - len(row)))

    report = CleanReport(input_rows=max(0, len(table) - 1), warnings=warnings)
    raw_headers = table[0]
    headers: list[Any] = []
    used: dict[str, int] = {}
    for index, value in enumerate(raw_headers):
        if opts.trim_cells and isinstance(value, str):
            value = value.strip()
        if opts.normalize_headers:
            base = normalize_header(value, index)
            used[base] = used.get(base, 0) + 1
            header = base if used[base] == 1 else f"{base}_{used[base]}"
            if str(raw_headers[index]) != header:
                report.renamed_headers.append(f"{raw_headers[index]!s} -> {header}")
            headers.append(header)
        else:
            headers.append(value)

    output_rows: list[list[Any]] = [headers]
    seen: set[tuple[str, ...]] = set()
    for source_row in table[1:]:
        row: list[Any] = []
        for value in source_row:
            if opts.trim_cells and isinstance(value, str):
                trimmed = value.strip()
                if trimmed != value:
                    report.trimmed_cells += 1
                value = trimmed
            row.append(value)

        if opts.drop_empty_rows and _is_empty_row(row):
            report.removed_empty_rows += 1
            continue

        key = tuple("" if value is None else str(value) for value in row)
        if opts.deduplicate and key in seen:
            report.removed_duplicates += 1
            continue
        seen.add(key)
        output_rows.append(row)

    report.output_rows = len(output_rows) - 1
    return output_rows, report


def _write_csv(path: Path, rows: list[list[Any]]) -> None:
    with path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerows(rows)


def _write_xlsx(path: Path, rows: list[list[Any]]) -> None:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Cleaned"
    for row in rows:
        worksheet.append(row)
    workbook.save(path)


def process_file(
    input_path: str | Path,
    output_path: str | Path | None = None,
    options: CleanOptions | None = None,
    *,
    sheet: str | None = None,
    force: bool = False,
    dry_run: bool = False,
    report_path: str | Path | None = None,
) -> tuple[CleanReport, Path | None, list[list[Any]]]:
    source = Path(input_path)
    if not source.is_file():
        raise FileNotFoundError(f"Input file not found: {source}")
    report_file = Path(report_path) if report_path else None
    if report_file and report_file.resolve() == source.resolve():
        raise ValueError("JSON report path must be different from the input path.")

    rows, encoding, delimiter = read_table(source, sheet=sheet)
    cleaned, report = clean_rows(rows, options)
    report.encoding = encoding
    report.delimiter = delimiter

    destination: Path | None = None
    if not dry_run:
        destination = Path(output_path) if output_path else source.with_name(
            f"{source.stem}.cleaned{source.suffix}"
        )
        if destination.resolve() == source.resolve():
            raise ValueError("Output path must be different from the input path.")
        if destination.suffix.lower() != source.suffix.lower():
            raise ValueError("Output extension must match the input format.")
        if report_file and report_file.resolve() == destination.resolve():
            raise ValueError("JSON report path must be different from the output path.")
        if destination.exists() and not force:
            raise FileExistsError(
                f"Output already exists: {destination}. Use --force to overwrite it."
            )
        destination.parent.mkdir(parents=True, exist_ok=True)
        if source.suffix.lower() == ".csv":
            _write_csv(destination, cleaned)
        else:
            _write_xlsx(destination, cleaned)

    if report_file:
        report_file.parent.mkdir(parents=True, exist_ok=True)
        report_file.write_text(
            json.dumps(report.to_dict(), ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
    return report, destination, cleaned
