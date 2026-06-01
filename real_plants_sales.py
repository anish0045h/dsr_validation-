import pandas as pd
import os
import win32com.client as win32

# =========================================
# MAIN FUNCTION
# =========================================

def get_plant_sales_data(month, year):
    """
    Retrieve plant sales data for a specific month and year.
    
    Parameters:
    -----------
    month : int
        Month (1-12)
    year : int
        Year
    
    Returns:
    --------
    dict : Dictionary with plant names as keys and FTD/MTD values
    """
    
    # =========================================
    # FILE PATH
    # =========================================
    
    csv_file = r"C:\Users\anish\OneDrive\Desktop\Plant_Sales (2) - Copy - Copy - Copy.csv"
    
    # =========================================
    # READ CSV
    # =========================================
    
    # Try to detect if the CSV already has headers and is in the 3-column format
    temp_df = pd.read_csv(csv_file, nrows=2)
    if "Plant" in temp_df.columns:
        df = pd.read_csv(csv_file)
    else:
        df = pd.read_csv(csv_file, header=None)
        if len(df.columns) == 4:
            df.drop(columns=[2], inplace=True)
        df.columns = ["Plant", "Date", "Value"]
    
    # Convert date
    df["Date"] = pd.to_datetime(
        df["Date"].astype(str).str.strip(),
        format="%d-%m-%Y",
        errors="coerce"
    )
    
    df = df.dropna(subset=["Date"])
    
    # =========================================
    # FILTER MONTH & YEAR
    # =========================================
    
    filtered_df = df[
        (df["Date"].dt.month == month) &
        (df["Date"].dt.year == year)
    ].copy()
    
    # =========================================
    # FTD VALUES
    # =========================================
    
    latest_date = filtered_df["Date"].max()
    
    ftd_df = filtered_df[
        filtered_df["Date"] == latest_date
    ]
    
    ftd_dict = dict(
        zip(
            ftd_df["Plant"],
            
            ftd_df["Value"]
        )
    )
    
    print("\nFTD Dictionary")
    print(ftd_dict)
    
    # =========================================
    # SAVE FILTERED CSV
    # =========================================
    
    filtered_df["Date"] = filtered_df["Date"].dt.strftime("%d-%m-%Y")
    
    if os.path.exists(csv_file):
        os.remove(csv_file)
    
    filtered_df.to_csv(csv_file, index=False)
    
    # =========================================
    # CONVERT TO XLSX
    # =========================================
    
    xlsx_file = csv_file.replace(".csv", ".xlsx")
    
    excel = win32.gencache.EnsureDispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    
    wb = excel.Workbooks.Open(csv_file)
    
    wb.SaveAs(xlsx_file, FileFormat=51)
    
    wb.Close()
    
    # =========================================
    # OPEN XLSX
    # =========================================
    
    wb = excel.Workbooks.Open(xlsx_file)
    
    ws_data = wb.Sheets(1)
    
    # =========================================
    # CREATE TABLE
    # =========================================
    
    used_range = ws_data.UsedRange
    
    table_name = "SalesTable"
    
    try:
        ws_data.ListObjects(table_name).Delete()
    except:
        pass
    
    excel_table = ws_data.ListObjects.Add(
        1,
        used_range,
        None,
        1
    )
    
    excel_table.Name = table_name
    
    # =========================================
    # CREATE PIVOT SHEET
    # =========================================
    
    try:
        wb.Sheets("PivotTable").Delete()
    except:
        pass
    
    ws_pivot = wb.Sheets.Add()
    ws_pivot.Name = "PivotTable"
    
    # =========================================
    # CREATE PIVOT
    # =========================================
    
    pivot_cache = wb.PivotCaches().Create(
        SourceType=1,
        SourceData=table_name
    )
    
    pivot_table = pivot_cache.CreatePivotTable(
        TableDestination=ws_pivot.Cells(1, 1),
        TableName="SalesPivot"
    )
    
    # Filter
    pivot_table.PivotFields("Date").Orientation = 3
    
    # Rows
    pivot_table.PivotFields("Plant").Orientation = 1
    
    # Values
    pivot_table.AddDataField(
        pivot_table.PivotFields("Value"),
        "Sum of Value",
        -4157
    )
    
    pivot_table.RefreshTable()
    
    # =========================================
    # MTD VALUES
    # =========================================
    
    mtd_dict = {}
    
    start_row = 4
    
    last_row = ws_pivot.Cells(
        ws_pivot.Rows.Count,
        1
    ).End(-4162).Row
    
    for row in range(start_row, last_row + 1):
    
        plant = ws_pivot.Cells(row, 1).Value
        value = ws_pivot.Cells(row, 2).Value
    
        if plant and plant != "Grand Total":
            mtd_dict[plant] = value
    
    print("\nMTD Dictionary")
    print(mtd_dict)
    
    # =========================================
    # COMBINED DICTIONARY
    # =========================================
    
    final_dict = {}
    
    for plant in set(ftd_dict.keys()) | set(mtd_dict.keys()):
    
        final_dict[plant] = {
            "FTD": ftd_dict.get(plant, 0),
            "MTD": mtd_dict.get(plant, 0)
        }
    
    print("\nFinal Dictionary")
    print(final_dict)
    
    # =========================================
    # SAVE & CLOSE
    # =========================================
    
    wb.Save()
    wb.Close()
    
    excel.Quit()
    
    return final_dict


# =========================================
# EXECUTE
# =========================================

if __name__ == "__main__":
    month = int(input("Enter Month (1-12): "))
    year = int(input("Enter Year: "))
    
    result = get_plant_sales_data(month, year)