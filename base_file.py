
import openpyxl

# ==================================================
# IMPORT FROM FILE 1
# ==================================================

from Multi_by_cr import get_sales_data

# ==================================================
# IMPORT FROM FILE 2
# ==================================================

from real_plants_sales import get_plant_sales_data

# ==================================================
# IMPORT FROM FILE 3
# ==================================================

from sheet56 import get_sales_group_data

# ==================================================
# GET DATA
# ==================================================
month = int(input("Enter Month: "))
year = int(input("Enter Year: "))
sales_data = get_sales_data()
final_dict = get_plant_sales_data(month,year)
sheet56_data = get_sales_group_data()

# ==================================================
# BASE FILE
# ==================================================

BASE_FILE = r"C:\Users\anish\OneDrive\Desktop\15-05-2026 DSR Base File_UPDATED.xlsx"

SHEET_NAME = "MTD 16th May"

# ==================================================
# ROW MAPPING
# ==================================================

ROW_MAPPING = {
    "Sosyo": 10,
    "Lotus": 11,
    "Udhaiyam": 12,
    "Nepal": 13,
    "Franchisee Sales": 15,
    "Internal Total": 16,
    "Other Sales": 17,
    "Manna": 18,
    "GGG Sales": 19
}

# ==================================================
# PLANT SALES NAME MAPPING
# ==================================================

PLANT_MAPPING = {
    "Sosyo": "Sosyo",
    "Lotus": "Lotus",
    "Udhaiyam": "Udhaiyam",
    "Manna": "Manna",
    "Nepal": "Nepal",
    "Franchise": "Franchisee Sales",
    "Goodness Global Group": "GGG Sales"
}

# ==================================================
# SHEET 56 NAME MAPPING
# ==================================================

SHEET56_MAPPING = {
    "External": 9,
    "Lotus": 11,
    "Internal": 16,
    "Other": 17,
    "Export": 20
}

# ==================================================
# OPEN BASE FILE
# ==================================================

wb = openpyxl.load_workbook(BASE_FILE)

ws = wb[SHEET_NAME]

# ==================================================
# UPDATE C AND G
# DATA FROM XLSB FILE
# ==================================================

print("\nUpdating DSR Values (C,G)\n")

for brand, values in sales_data.items():

    if brand not in ROW_MAPPING:
        continue

    row = ROW_MAPPING[brand]

    ws[f"C{row}"] = round(values["FTD"])
    ws[f"G{row}"] = round(values["MTD"])

    print(
        f"{brand}: "
        f"C{row}={round(values['FTD'])}, "
        f"G{row}={round(values['MTD'])}"
    )

# ==================================================
# UPDATE B AND F
# DATA FROM PLANT SALES FILE
# ==================================================

print("\nUpdating Plant Values (B,F)\n")

for plant, values in final_dict.items():

    mapped_name = PLANT_MAPPING.get(plant)

    if mapped_name is None:
        continue

    if mapped_name not in ROW_MAPPING:
        continue

    row = ROW_MAPPING[mapped_name]

    ftd = values.get("FTD", 0)
    mtd = values.get("MTD", 0)

    if ftd is None:
        ftd = 0

    if mtd is None:
        mtd = 0

    ws[f"B{row}"] = round(ftd)
    ws[f"F{row}"] = round(mtd)

    print(
        f"{mapped_name}: "
        f"B{row}={round(ftd)}, "
        f"F{row}={round(mtd)}"
    )

# ==================================================
# UPDATE B AND F
# DATA FROM SHEET 56 FILE
# ==================================================

print("\nUpdating Sheet 56 Values (B,F)\n")

for category, values in sheet56_data.items():

    if category not in SHEET56_MAPPING:
        continue

    row = SHEET56_MAPPING[category]

    ftd = values.get("FTD", 0)
    mtd = values.get("MTD", 0)

    if ftd is None:
        ftd = 0

    if mtd is None:
        mtd = 0

    ws[f"B{row}"] = round(ftd)
    ws[f"F{row}"] = round(mtd)

    print(
        f"{category}: "
        f"B{row}={round(ftd)}, "
        f"F{row}={round(mtd)}"
    )

# ==================================================
# SAVE
# ==================================================

output_file = BASE_FILE.replace(
    ".xlsx",
    "_UPDATED.xlsx"
)

wb.save(output_file)

print("\n================================")
print("UPDATED FILE SAVED")
print(output_file)
print("================================")

