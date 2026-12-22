# Tablo Otopsi (`tablo-otopsi`)

![Status: In Progress](https://img.shields.io/badge/status-in%20progress-yellow)

Tablo Otopsi is a zero-dependency Python 3.12 CLI tool designed to audit critical business logic embedded in `.xlsx` and `.csv` spreadsheets used by SMBs. It uncovers hidden columns, external links, conditional formula chains, and hardcoded overrides, then translates spreadsheet logic into standalone Python code. By running the generated code in shadow mode against historical data, it produces row-by-row diff reports, Turkish behavior specifications, "Do Not Touch" risk lists, and automated `pytest` suites covering edge cases.

## Implemented Features

Only the foundation completed in **T1** is currently available:

- **Project skeleton**: Standard `src/` layout configured with `pyproject.toml` for Python 3.12 (`tablo_otopsi` package).
- **Core data models** (`src/tablo_otopsi/models.py`): Typed dataclasses representing spreadsheet structures and audit primitives.
- **Test fixture generator** (`tests/fixtures_xlsx.py`): Helper utilities for building synthetic `.xlsx` files for testing without external spreadsheet dependencies.
- **Model unit tests** (`tests/test_models.py`): Baseline test coverage verifying the core data models.

## Roadmap

Planned features not yet implemented:

- **Pure-Python OOXML (`.xlsx`) and CSV reader** (T2)
- **Excel formula AST parser and pattern normalizer** (T3)
- **Dependency graph, structural auditor, and "Do Not Touch" risk engine** (T4)
- **Deterministic Excel AST formula evaluator** (T5)
- **Standalone Python logic generator and parallel shadow runner** (T6)
- **Behavior specification, risk report, and edge-case `pytest` generator** (T7)
- **CLI interface, end-to-end SMB integration tests, and final documentation** (T8)

## Installation and Usage

Requires Python 3.12. Runtime uses only the Python standard library (`zipfile`, `xml.etree.ElementTree`, `csv`, `argparse`, `ast`, `dataclasses`, `json`, `pathlib`).

```bash
python3.12 -m venv .venv
source .venv/bin/activate
pip install -e ".[dev]"
```

The CLI entry point is planned for **T8**. At the current stage, the repository exposes the core models and test fixtures:

```text
.gitignore
README.md
pyproject.toml
src/tablo_otopsi/__init__.py
src/tablo_otopsi/models.py
tests/__init__.py
tests/fixtures_xlsx.py
tests/test_models.py
```

## Testing and Linting

Run the test suite:

```bash
pytest -q
```

Run static analysis and formatting checks:

```bash
ruff check .
```

## Development Progress

| ID | Task | Status |
| :--- | :--- | :--- |
| T1 | Project skeleton, core models, and `.xlsx` test generator | Done |
| T2 | Pure-Python OOXML (`.xlsx`) and CSV reader layer | Pending |
| T3 | Excel formula AST parser and pattern normalizer | Pending |
| T4 | Dependency graph, structural auditor, and "Do Not Touch" risk engine | Pending |
| T5 | Deterministic Excel AST formula evaluator | Pending |
| T6 | Standalone Python logic generator and parallel shadow runner | Pending |
| T7 | Behavior specification, risk report, and edge-case `pytest` generator | Pending |
| T8 | CLI interface, end-to-end SMB integration tests, and documentation | Pending |
