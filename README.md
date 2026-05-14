# HEX Optimization Script

Builds a HEX Optimizations Excel workbook by merging:

- `InputFiles/detailed cluster level.csv` or `InputFiles/detailed cluster level.xlsx`
- `InputFiles/export.csv`
- `InputFiles/Optimizations.xlsx`

The generated workbook is saved to `OutputFile/Hex Optimizations DD-Mon-YYYY.xlsx`.

## Quick Start

```bash
cd "/Users/bar.ifergan/Desktop/projects and scripts/optScript"
source .venv/bin/activate
python New_Optimization_Script.py
```

## Input Files

Place these files in `InputFiles/` before running:

- `detailed cluster level.csv` or `detailed cluster level.xlsx` from Tableau. If both exist, the script uses the CSV.
- `export.csv` from the API export.
- `Optimizations.xlsx` as the template and prior-run reference.

## CLI Options

```bash
python New_Optimization_Script.py --help
python New_Optimization_Script.py --tableau-input "InputFiles/detailed cluster level.xlsx"
python New_Optimization_Script.py --prior-sheet "New 28.04"
```

Available options:

- `--base-dir`: project root containing `InputFiles/` and `OutputFile/`.
- `--tableau-input`: override the detailed cluster input path. Supports `.csv`, `.xlsx`, `.xlsm`, and `.xls`.
- `--tableau-csv`: compatibility alias for `--tableau-input`.
- `--export-csv`: override `export.csv`.
- `--template-xlsx`: override `Optimizations.xlsx`.
- `--prior-sheet`: choose the prior/template sheet explicitly. By default, the latest valid `New ...` sheet is selected.

## Output Contract

The output workbook contains exactly columns A-I:

1. `Cluster ID`
2. `Cluster`
3. `SM Account`
4. `Monthly Potential Savings`
5. `Maintenance Window`
6. `Require Advanced Notification`
7. `VIP`
8. `Last Maintenance`
9. `Scheduled (UTC)`

Rows are highlighted blue when `export.csv` marks the cluster as excluded from optimization.
