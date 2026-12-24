# Tablo Otopsi (`tablo-otopsi`)

![Status: Completed](https://img.shields.io/badge/status-Completed-brightgreen)
![Python: 3.12+](https://img.shields.io/badge/python-3.12%2B-blue)
![Dependencies: Zero](https://img.shields.io/badge/dependencies-zero%20runtime-informational)

Small and medium-sized businesses often accumulate critical pricing, approval, and operational logic inside `.xlsx` and `.csv` spreadsheets that lack version control, tests, or clear documentation. **Tablo Otopsi** is a zero-dependency Python 3.12 CLI tool that parses these workbooks directly, exposes hidden columns, external links, conditional formula chains, and manual overrides, transpiles the extracted logic into standalone Python code, runs it in shadow mode against historical rows to produce a row-by-row diff report, and generates a Turkish behavioral specification, a "Do Not Touch This Cell" risk register, and an edge-case `pytest` suite.

## Türkçe Özet

Tablo Otopsi, Excel ve CSV tablolarındaki gizli iş mantığını inceleyen bir komut satırı aracıdır. Üç komutu vardır:

- `inspect`: gizli sayfa, satır ve sütunları, dış bağlantıları ve riskli hücreleri listeler.
- `replay`: baskın formül mantığını Python koduna dönüştürür ve tablodaki satırlarla karşılaştırır.
- `export`: JSON raporlarını, davranış spesifikasyonunu, Python kodunu ve `pytest` paketini bir klasöre yazar.

```bash
python -m tablo_otopsi inspect examples/sample_pricing.xlsx
python -m tablo_otopsi export examples/sample_pricing.xlsx --out report
```

## Features

- **Pure-Python `.xlsx` & `.csv` Ingestion (`loader.py`)**: Reads OOXML spreadsheets and CSV files using only the Python standard library (`zipfile`, `xml.etree.ElementTree`, `csv`), capturing values, formulas, hidden rows/columns, and workbook metadata.
- **Formula AST Parser & Pattern Normalizer (`formula_parser.py`)**: Parses Excel formulas into an AST and normalizes structural patterns across rows to identify consistent business rules and spot manual deviations.
- **Dependency Graph & Risk Auditor (`auditor.py`)**: Builds cell dependency graphs, detects structural anomalies (hidden columns, external links, hardcoded overrides, deep conditional chains), and produces a prioritized "Do Not Touch" risk list.
- **Deterministic Formula Evaluator (`evaluator.py`)**: Evaluates parsed Excel formula ASTs deterministically to verify intermediate and final cell outputs without Excel.
- **Standalone Python Transpiler & Shadow Runner (`transpiler.py`, `shadow.py`)**: Converts spreadsheet logic into standalone Python functions and executes them in parallel (shadow mode) against historical data, generating a row-by-row discrepancy report.
- **Specification, Risk Report & Test Generator (`generator.py`)**: Emits a Turkish behavioral specification, a risk report for high-impact cells, and an automated `pytest` suite covering edge cases.
- **CLI Interface (`cli.py`, `__main__.py`)**: Exposes the full inspection, transpilation, shadow-comparison, and artifact-generation pipeline from the command line.

## Architecture

```text
src/tablo_otopsi/
├── __init__.py
├── __main__.py          # Entry point for `python -m tablo_otopsi`
├── cli.py               # argparse CLI interface
├── models.py            # Core dataclasses and domain models
├── loader.py            # Pure-Python OOXML (.xlsx) and CSV reader
├── formula_parser.py    # Excel formula AST parser and pattern normalizer
├── auditor.py           # Dependency graph, structural auditor, and risk engine
├── evaluator.py         # Deterministic Excel AST formula evaluator
├── transpiler.py        # Standalone Python logic generator
├── shadow.py            # Parallel shadow runner and row-by-row diffing
└── generator.py         # Specification, risk report, and pytest suite generator
```

## Installation

Requires Python 3.12 or higher. Runtime uses the standard library only; `pytest` and `ruff` are used for testing and linting.

```bash
git clone <repository-url>
cd tablo-otopsi
pip install -e .
```

## Usage

Run the tool against a spreadsheet using the module entry point:

```bash
python -m tablo_otopsi path/to/workbook.xlsx --output-dir ./report
```

Inspect command-line options:

```bash
python -m tablo_otopsi --help
```

## Example

A sample pricing workbook is included at `examples/sample_pricing.xlsx` (built by the test fixture `create_sample_pricing_xlsx`).

```bash
python -m tablo_otopsi replay examples/sample_pricing.xlsx
```

The CLI reports in Turkish. Here the shadow run finds four cells that differ from the dominant formula because of manual overrides:

```text
Kontrol Edilen: 8 | Eşleşen: 4 | Fark: 4 | Eşleşme Oranı: %50.00
Kök Neden Dağılımı:
  - MANUAL_OVERRIDE: 4
İlk Farklar (İlk 15):
  - Fiyatlandirma!E4 [MANUAL_OVERRIDE]: beklenen=0.25, uretilen=0.15
  - Fiyatlandirma!F4 [MANUAL_OVERRIDE]: beklenen=1350.0, uretilen=1530.0
  - Fiyatlandirma!E5 [MANUAL_OVERRIDE]: beklenen=0.2, uretilen=0.15
  - Fiyatlandirma!F5 [MANUAL_OVERRIDE]: beklenen=1200.0, uretilen=1275.0
```

## Testing & Linting

Run the test suite (unit, integration, and end-to-end tests):

```bash
pytest -q
```

Run static analysis and style checks:

```bash
ruff check .
```

## Development Progress

| Task | Description | Status |
| :--- | :--- | :---: |
| T1 | Project skeleton, core models, and `.xlsx` test fixture builder | Done |
| T2 | Pure-Python OOXML (`.xlsx`) and CSV reader layer | Done |
| T3 | Excel formula AST parser and pattern normalizer | Done |
| T4 | Dependency graph, structural auditor, and "Do Not Touch" risk engine | Done |
| T5 | Deterministic Excel AST formula evaluator | Done |
| T6 | Standalone Python logic transpiler and parallel shadow runner | Done |
| T7 | Behavioral specification, risk report, and edge-case `pytest` generator | Done |
| T8 | CLI interface, end-to-end SMB integration tests, and documentation | Done |

## Roadmap

All planned core milestones (T1–T8) are complete. Future enhancements are not currently scheduled.

## Tech Stack

- **Runtime**: Python 3.12 standard library (`zipfile`, `xml.etree.ElementTree`, `csv`, `argparse`, `ast`, `dataclasses`, `json`, `pathlib`)
- **Testing**: `pytest`
- **Linting & Formatting**: `ruff`
