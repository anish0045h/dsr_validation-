
import pandas as pd
import win32com.client as win32

def get_sales_group_data():

    # =========================================
    # FILE PATH
    # =========================================

    csv_file = r"C:\Users\anish\OneDrive\Desktop\Sheet 56 (19) (1) - Copy.csv"

    # =========================================
    # READ CSV
    # =========================================

    df = pd.read_csv(csv_file)

    # =========================================
    # DATE COLUMN
    # =========================================

    df["Day of Billing Date"] = pd.to_numeric(
                df["Day of Billing Date"],
                errors="coerce"
        )

    df = df.dropna(subset=["Day of Billing Date"])

    # =========================================
    # NET SALES COLUMN
    # =========================================

    df["Net Sales With Tax"] = pd.to_numeric(
    df["Net Sales With Tax"]
        .astype(str)
        .str.replace(",", "", regex=False),
    errors="coerce"
)

    # =========================================
    # FTD VALUES
    # LATEST BILLING DATE
    # =========================================

    latest_day = df["Day of Billing Date"].max()

    print("Latest Day:", latest_day)
    
    ftd_df = df[
        df["Day of Billing Date"] == latest_day
    ]
    print("\nRows selected for FTD:")
    print(len(ftd_df))
    
    print(
    ftd_df[
        ["Day of Billing Date",
         "SALES GROUP (FINAL)",
         "Net Sales With Tax"]
    ].tail(20)
)
    


    ftd_dict = (
        ftd_df
        .groupby("SALES GROUP (FINAL)")["Net Sales With Tax"]
        .sum()
        .to_dict()
    )

    print("\nFTD Dictionary")
    print(ftd_dict)

    # =========================================
    # OPEN EXCEL
    # =========================================

    excel = win32.gencache.EnsureDispatch(
        "Excel.Application"
    )

    excel.Visible = False
    excel.DisplayAlerts = False

    # =========================================
    # CONVERT CSV → XLSX
    # =========================================

    xlsx_file = csv_file.replace(
        ".csv",
        ".xlsx"
    )

    wb_csv = excel.Workbooks.Open(csv_file)

    wb_csv.SaveAs(
        xlsx_file,
        FileFormat=51
    )

    wb_csv.Close()

    # =========================================
    # OPEN XLSX
    # =========================================

    wb = excel.Workbooks.Open(xlsx_file)

    ws_data = wb.Sheets(1)

    # =========================================
    # CREATE TABLE
    # =========================================

    used_range = ws_data.UsedRange

    table_name = "SalesGroupTable"

    try:
        ws_data.ListObjects(
            table_name
        ).Delete()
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
        wb.Sheets(
            "PivotTable"
        ).Delete()
    except:
        pass

    ws_pivot = wb.Sheets.Add()

    ws_pivot.Name = "PivotTable"

    # =========================================
    # CREATE PIVOT CACHE
    # =========================================

    pivot_cache = wb.PivotCaches().Create(
        SourceType=1,
        SourceData=table_name
    )

    # =========================================
    # CREATE PIVOT TABLE
    # =========================================

    pivot_table = pivot_cache.CreatePivotTable(
        TableDestination=ws_pivot.Cells(1, 1),
        TableName="SalesGroupPivot"
    )

    # =========================================
    # FILTER FIELD
    # =========================================

    pivot_table.PivotFields(
        "Day of Billing Date"
    ).Orientation = 3

    # =========================================
    # ROW FIELD
    # =========================================

    pivot_table.PivotFields(
        "SALES GROUP (FINAL)"
    ).Orientation = 1

    # =========================================
    # VALUE FIELD
    # =========================================

    pivot_table.AddDataField(
        pivot_table.PivotFields(
            "Net Sales With Tax"
        ),
        "Sum of Net Sales With Tax",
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

    for row in range(
        start_row,
        last_row + 1
    ):

        sales_group = ws_pivot.Cells(
            row,
            1
        ).Value

        value = ws_pivot.Cells(
            row,
            2
        ).Value

        if (
            sales_group
            and sales_group != "Grand Total"
        ):

            if value is None:
                value = 0

            mtd_dict[sales_group] = value

    print("\nMTD Dictionary")
    print(mtd_dict)

    # =========================================
    # COMBINE FTD + MTD
    # =========================================

    final_dict = {}

    all_groups = (
        set(ftd_dict.keys())
        |
        set(mtd_dict.keys())
    )

    for group in all_groups:

        final_dict[group] = {
            "FTD": ftd_dict.get(
                group,
                0
            ),
            "MTD": mtd_dict.get(
                group,
                0
            )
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
# RUN FILE
# =========================================

if __name__ == "__main__":

    result = get_sales_group_data()

    print("\nReturned Dictionary:\n")

    print(result)
