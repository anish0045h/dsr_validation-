# DSR Validation

Python scripts that pull daily sales figures from three source files and write them into the DSR base workbook, so the numbers can be checked against each other instead of copied by hand.

## What it does

`base_file.py` is the entry point. It asks for a month and a year, collects data from the other modules, and writes FTD (for the day) and MTD (month to date) values into the `MTD 16th May` sheet of the DSR base file.

| Module | Source | Provides |
|--------|--------|----------|
| `Multi_by_cr.py` | DSR `.xlsb` workbook, sheet `DSR_R_AOP` | FTD and MTD sales for Sosyo, Lotus, Udhaiyam, Manna, GGG Sales, Nepal, Internal Total, Franchisee Sales, Other Sales |
| `real_plants_sales.py` | Plant sales file (read through Excel COM) | FTD and MTD per plant for the chosen month and year |
| `sheet56.py` | Sheet 56 CSV export | Sales by group (External, Lotus, Internal, Other, Export) |
| `category_sheet56.py` | Sheet 56 CSV export | FTD and MTD dictionary by category |

The mapping dictionaries in `base_file.py` (`ROW_MAPPING`, `PLANT_MAPPING`, `SHEET56_MAPPING`) decide which row of the base sheet each brand or group lands in.

## Requirements

- Windows with Microsoft Excel installed (the plant and sheet 56 readers use `pywin32`)
- Python 3.10 or newer
- `pandas`, `openpyxl`, `pyxlsb`, `pywin32`

```bash
pip install pandas openpyxl pyxlsb pywin32
```

## Before you run it

The input and output file locations are set at the top of each script (`file_path`, `csv_file`, `BASE_FILE`) and point to folders on the original author's PC. Edit these paths, and the sheet name in `base_file.py`, to match your files first.

## Run

```bash
python base_file.py
```

Enter the month and year when prompted. The script prints each cell it updates, then saves a copy of the base workbook with `_UPDATED` added to the file name. The original base file is not overwritten.
