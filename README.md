# CSVFixer

**Project guide:** [https://w1zxt.github.io/csv-excel-cleanup.html](https://w1zxt.github.io/csv-excel-cleanup.html)

**Local-first CSV and Excel cleanup — without uploading your files.**

![CSVFixer preview illustration](docs/preview.svg)

CSVFixer is a small Python toolkit and optional Streamlit interface for cleaning messy CSV and XLSX spreadsheets. It trims accidental whitespace, removes blank and duplicate rows, normalizes headers, and writes a machine-readable report.

## Features

- CSV input with encoding and delimiter detection (UTF-8, Windows-1251, common separators).
- XLSX input and output (first worksheet by default; choose a sheet in the CLI).
- Safe defaults: the source file is never modified; existing output files are not overwritten unless `--force` is used.
- Optional whitespace trimming, blank-row removal, duplicate removal and snake_case headers.
- JSON report with counts and warnings.
- CLI for repeatable workflows and optional drag-and-drop Streamlit UI.
- No network calls. Files are processed on your machine.

## Quick start

Python 3.11 or newer is required.

```bash
python -m venv .venv
# Windows: .venv\Scripts\activate
# macOS/Linux: source .venv/bin/activate
pip install -e .
csvfixer messy.csv -o cleaned.csv --report report.json
```

For XLSX files:

```bash
csvfixer sales.xlsx -o sales.cleaned.xlsx --sheet "January"
```

Preview the planned changes without writing an output file:

```bash
csvfixer messy.csv --dry-run
```

## Options

```text
csvfixer INPUT [-o OUTPUT] [--report REPORT.json] [--sheet SHEET]
               [--keep-whitespace] [--keep-empty-rows]
               [--keep-duplicates] [--keep-headers]
               [--dry-run] [--force]
```

By default CSVFixer trims cell whitespace, removes fully blank rows, removes exact duplicate data rows (keeping the first), and normalizes headers. It does not guess whether two different values are semantically duplicates.

## Optional web UI

```bash
pip install -e ".[web]"
streamlit run csvfixer/web.py
```

Open the local address printed by Streamlit, upload a CSV/XLSX file, review the preview and download the cleaned result. The web UI runs locally.

## Development

```bash
pip install -e ".[dev]"
pytest
```

## Safety and limitations

- The input file is read-only; output is written to a separate path.
- The first worksheet is used unless `--sheet` is specified.
- Formulas are read as cell values; macro-enabled XLSM files are not supported.
- CSV encoding detection tries a small set of common encodings. Check the preview/report if your file uses an unusual legacy encoding.
- Duplicate removal is exact and case-sensitive after optional trimming.
- Always keep a backup of important spreadsheets and inspect the cleaned output before using it.

## Русский

CSVFixer — локальный инструмент для очистки CSV и Excel XLSX. Он удаляет полностью пустые строки и точные дубликаты, обрезает случайные пробелы, нормализует заголовки и формирует JSON-отчёт. Исходный файл не изменяется.

Установка: `pip install -e .`. Запуск: `csvfixer messy.csv -o cleaned.csv --report report.json`. Для Excel: `csvfixer input.xlsx -o output.xlsx`. Предварительный просмотр без записи: `csvfixer input.csv --dry-run`.

Для веб-интерфейса: `pip install -e ".[web]"`, затем `streamlit run csvfixer/web.py`. Обработка выполняется локально. Поддерживаются CSV и XLSX; XLSM и сложное семантическое сравнение данных не поддерживаются.

## License

MIT — see [LICENSE](LICENSE).
