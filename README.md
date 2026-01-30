# xlsxsplit

Split a multi-sheet Excel workbook into separate one-sheet files named after each tab.

Two modes:
1. **Data-only (fast, cross-platform)** — values only (formatting/formulas not preserved)
2. **Full fidelity (Windows only)** — preserves formatting and formulas via Excel COM

---

## Quick start — Poetry

```bash
# (If you don't have Poetry yet) https://python-poetry.org/docs/#installation
poetry install
poetry run xlssplit_data path/to/Workbook.xlsx
# or on Windows (Excel installed):
poetry run xlssplit_windows path/to/Workbook.xlsx
```

## Quick start — Pipenv

```bash
pipenv --python 3.11
pipenv install
# Data-only:
pipenv run xlssplit_data path/to/Workbook.xlsx
# Full fidelity (Windows + Excel installed):
pipenv run xlssplit_windows path/to/Workbook.xlsx
```

> Output goes to `./<WorkbookName>_sheets/` by default. 
> You can pass an output dir as the 2nd argument.

---

## CLI

```
xlssplit_data INPUT.xlsx [OUTPUT_DIR]
xlssplit_windows INPUT.xlsx [OUTPUT_DIR]  # Windows + Excel required
```

- File names are sanitized for Windows-unsafe characters.
- Hidden sheets are included; change behavior in code if needed.
- If a sheet name is empty after sanitization, it falls back to `"Sheet"`.

---

## Why two modes?

- **Data-only**: quickest way to break apart a workbook. 
- Uses `pandas + openpyxl` to read values and write new files.

- **Full fidelity**: uses Excel automation to copy each sheet into a new workbook, 
- keeping formats, formulas, charts, etc. 
- Works only on **Windows** with **Excel installed**.

---

## Setup

This project uses **Poetry** for dependency and virtual environment management.  
The recommended setup keeps the virtual environment **inside the project directory**.

### 1. Configure Poetry (one-time)

```bash
poetry config virtualenvs.in-project true
```

### 2. Select Python version (pyenv recommended)

```bash
pyenv versions
pyenv local 3.11.9
```

Verify:

```bash
python -V
pyenv which python
```

Tell Poetry to use the same Python interpreter:

```bash
poetry env use "$(pyenv which python)"
```

Alternatively:

```bash
poetry env use "$(command -v python3)"
```

### 3. Install dependencies

```bash
poetry install
```

---

## Sample Commands

All commands are executed via `poetry run` to ensure the correct environment is used.

### Print a specific row from an Excel file

```bash
poetry run python3 ./bin/print_line.py "/var/tmp/sample.xlsx" 5
```

### Hash inspection across multiple Excel files

```bash
clear
for i in /var/tmp/sheets/*.xlsx; do
  echo "$i"
  poetry run python3 ./bin/print_hash.py "$i" 5
done
```

### Preview rows across multiple Excel files

```bash
clear
for i in /var/tmp/sheets/*.xlsx; do
  echo "$i"
  poetry run python3 ./bin/print_line.py "$i" 5
done
```

### Extract data from Excel files

```bash
clear
for i in /var/tmp/sheets/*.xlsx; do
  echo "$i"
  poetry run python3 ./bin/extractor.py "$i"
done
```

---

## Notes

- All scripts live in `./bin/`
- Commands are intentionally small and composable
- Typical usage follows an inspect → hash → extract flow

---

## Notes

- Very large workbooks: prefer the data-only path for speed and portability.
- Mac/Linux: full-fidelity mode is not supported due to Excel COM dependencies.

