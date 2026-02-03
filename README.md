# Optimization Script

Merges cluster data from Tableau, NBO exports, and optimization files into a consolidated Excel report.

## Quick Start

```bash
# Navigate to project
cd /Users/bar.ifergan/Downloads/optScript

# Setup (first time only)
python3 -m venv venv
source venv/bin/activate
pip install pandas openpyxl

# Run (activate venv if not already active)
source venv/bin/activate
python New_Optimization_Script.py
```

## Input Files

Place these in `InputFiles/` before running:
- `detailed cluster level.xlsx` (Tableau export)
- `clusters.csv` (NBO cluster export)
- `Optimizations.xlsx` (optimization tracking file)

## Output

Generated report saved to `OutputFile/Optimizations DD-Mon-YYYY.xlsx`
