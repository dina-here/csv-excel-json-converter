Convert CSV / Excel / JSON
===========================

Contents
- convert.exe : standalone CLI converter
- convert.bat : wrapper that runs convert.exe from this folder
- convert.py  : original Python source (optional)

Quick Start (Windows)
1) Put your input file next to this folder or note its path.
2) Double-click convert.bat, or run it from PowerShell/CMD with arguments (examples below).
3) Output files are created where you specify (no prompts).

Basic Usage
- CSV -> Excel:      convert.bat input.csv output.xlsx
- CSV -> JSON:       convert.bat input.csv output.json
- Excel -> CSV:      convert.bat input.xlsx output.csv
- Excel -> JSON:     convert.bat input.xlsx output.json
- JSON -> CSV:       convert.bat input.json output.csv
- JSON -> Excel:     convert.bat input.json output.xlsx

CSV Separator (important)
- Default separator is a comma.
- If your CSV uses semicolons, add:  --csv-sep ";"
  Example: convert.bat input.csv output.json --csv-sep ";"

Excel Sheet Options
- Read a specific sheet:      --sheet Sheet1   (name) or --sheet 0 (index)
- Write sheet name (Excel):   --out-sheet MySheet

JSON Options
- Wrap/unwrap records under a root key:  --json-root data
- Indentation for JSON output:           --json-indent 2

Type Inference and Index
- Disable type inference (numbers/dates): --no-infer-types
- Keep DataFrame index in output:          --keep-index

Return Codes
- 0   success
- 2   user error (bad path/extension)
- 130 cancelled (Ctrl+C)
- 1   unexpected error

Troubleshooting
- If double-clicking convert.bat closes instantly, run it from PowerShell to see messages.
- Paths with spaces: quote them. Example: convert.bat "C:\Data\my file.csv" out.json --csv-sep ";"
- Large Excel files: ensure you have write permissions to the output location.

Rebuild the EXE (for developers)
- Requires Python, pandas, openpyxl, pyinstaller
- Install deps:  python -m pip install pandas openpyxl pyinstaller
- Build:         python -m PyInstaller --onefile --console convert.py
- The exe will be in the dist/ folder.
