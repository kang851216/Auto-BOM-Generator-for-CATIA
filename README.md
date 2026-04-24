# Auto BOM Generator

Windows desktop tool for generating a BOM and drawing list from a CATIA `.CATProduct` assembly.

The application provides a Tkinter UI to:

- select a target `.CATProduct` file
- run the BOM export from a button
- view live progress and error messages in a log window
- save the Excel output as `BOM and process list.xlsx` in the same folder as the selected CATProduct

## Features

- Recursive traversal of CATIA product structure
- Excel export using `openpyxl`
- Drawing list generation
- Quantity counting for repeated parts
- Live process log in the UI
- Skips broken CATIA links that fail on `PartNumber` access instead of stopping the whole run

## Requirements

- Windows
- CATIA installed and available through COM automation
- Python 3.10+ recommended
- Access to the `pycatia` package

## Python Dependencies

Install the required packages:

```bash
pip install -r requirements.txt
```

## Run

From the project folder:

```bash
python "Auto BOM Generator.py"
```

## How To Use

1. Launch the application.
2. Click `Browse` and select a `.CATProduct` file.
3. Click `Run`.
4. Watch the log window for progress.
5. When the process completes, check the generated Excel file in the same folder as the CATProduct.

## Output

The tool writes:

- `BOM and process list.xlsx`

The workbook includes:

- `开料与加工清单`
- `图纸清单`

## Notes

- The script uses CATIA COM automation, so it must run on a machine with CATIA installed.
- `tkinter` is part of the Python standard library on most Windows Python installs and is not listed in `requirements.txt`.
- If your environment uses a local checked-out copy of `pycatia` instead of a pip-installed package, adjust the import path or remove the manual `sys.path.insert(...)` line as needed.
- Standard hardware or linked components with broken references may be skipped if CATIA cannot resolve their `PartNumber`.

## Repository Structure

- `Auto BOM Generator.py` — main Tkinter application and CATIA BOM export logic
- `requirements.txt` — Python dependencies for the project

## Troubleshooting

### CATIA cannot open the file

Confirm:

- CATIA is installed
- the selected `.CATProduct` path is valid
- the file is accessible from Windows

### Some parts are skipped

This can happen when:

- the CATIA product link is broken
- the linked component is unresolved
- `PartNumber` access fails through COM

The log window will continue running and skip those items when possible.

### Excel file is not created

Check:

- the target folder is writable
- the output workbook is not already locked by Excel
- the CATIA run completed without a blocking error
