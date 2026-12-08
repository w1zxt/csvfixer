from pathlib import Path

from openpyxl import Workbook, load_workbook

from csvfixer.core import CleanOptions, clean_rows, process_file


def test_clean_rows_trims_deduplicates_and_normalizes_headers():
    rows = [
        [" Customer Name ", "Order Total", "Order Total"],
        [" Alice ", " 12 ", "12"],
        ["Alice", "12", "12"],
        [" ", " ", " "],
        ["Bob", "8", "8"],
    ]
    cleaned, report = clean_rows(rows)
    assert cleaned == [
        ["customer_name", "order_total", "order_total_2"],
        ["Alice", "12", "12"],
        ["Bob", "8", "8"],
    ]
    assert report.input_rows == 4
    assert report.output_rows == 2
    assert report.removed_duplicates == 1
    assert report.removed_empty_rows == 1
    assert report.trimmed_cells == 3
    assert len(report.renamed_headers) == 3


def test_options_can_preserve_rows_and_headers():
    rows = [["Name "], [" A "], [" A "], [" "]]
    cleaned, report = clean_rows(
        rows,
        CleanOptions(
            trim_cells=False,
            normalize_headers=False,
            drop_empty_rows=False,
            deduplicate=False,
        ),
    )
    assert cleaned == rows
    assert report.removed_duplicates == 0
    assert report.removed_empty_rows == 0


def test_csv_process_does_not_overwrite_input_and_writes_report(tmp_path: Path):
    source = tmp_path / "input.csv"
    output = tmp_path / "cleaned.csv"
    report_file = tmp_path / "report.json"
    source.write_text("Name,Value\n Alice ,1\nAlice,1\n", encoding="utf-8")
    original = source.read_bytes()

    report, destination, rows = process_file(source, output, report_path=report_file)

    assert destination == output
    assert source.read_bytes() == original
    assert rows[0] == ["name", "value"]
    assert report.removed_duplicates == 1
    assert output.exists()
    assert report_file.exists()


def test_existing_output_requires_force(tmp_path: Path):
    source = tmp_path / "input.csv"
    output = tmp_path / "cleaned.csv"
    source.write_text("name\nAlice\n", encoding="utf-8")
    output.write_text("keep me", encoding="utf-8")
    try:
        process_file(source, output)
    except FileExistsError:
        pass
    else:
        raise AssertionError("Expected FileExistsError")
    assert output.read_text(encoding="utf-8") == "keep me"


def test_xlsx_round_trip(tmp_path: Path):
    source = tmp_path / "input.xlsx"
    output = tmp_path / "cleaned.xlsx"
    workbook = Workbook()
    sheet = workbook.active
    sheet.append([" Name ", "Score"])
    sheet.append([" Alice ", 10])
    sheet.append(["Alice", 10])
    workbook.save(source)

    report, destination, _ = process_file(source, output)
    assert destination == output
    assert report.removed_duplicates == 1
    result = load_workbook(output, data_only=True)
    assert list(result.active.values) == [("name", "score"), ("Alice", 10)]
