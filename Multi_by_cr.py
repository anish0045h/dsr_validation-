from pyxlsb import open_workbook

file_path = r"C:\Users\anish\OneDrive\Desktop\DSR 14.05.2026 - V14.xlsb"
sheet_name = "DSR_R_AOP"

target_rows = [
    "Sosyo", "Lotus", "Udhaiyam", "Manna",
    "GGG Sales", "Nepal", "Internal Total", "Franchisee Sales", "Other Sales"
]

def get_sales_data():
    sales_data = {}

    with open_workbook(file_path) as wb:
        with wb.get_sheet(sheet_name) as sheet:
            print(f"Opened sheet: {sheet_name}")

            for row_number, row in enumerate(sheet.rows(), start=1):
                if row_number > 67:
                    break

                values = [cell.v for cell in row]
                if not values:
                    continue

                row_name = str(values[3]).strip() if values[3] else ""

                if row_name in target_rows:
                    try:
                        ftd = values[5]
                        mtd = values[8]
                        ftd_result = float(ftd) * 10000000
                        mtd_result = float(mtd) * 10000000

                        sales_data[row_name] = {"FTD": ftd_result, "MTD": mtd_result}
                        print(f"{row_name}: FTD={ftd_result}, MTD={mtd_result}")

                    except (ValueError, TypeError) as e:
                        print(f"Error in {row_name}: {e}")
    return sales_data

if __name__ == "__main__":
    sales_data = get_sales_data()
    print(sales_data)