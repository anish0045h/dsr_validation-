import pandas as pd


def get_ftd_mtd_dict(csv_file=None):

    # Default file path
    if csv_file is None:
        csv_file = r"C:\Users\anish\OneDrive\Desktop\Sheet 56 (19) (1) - Copy.csv"

    print(f"\nReading File:\n{csv_file}")

    # Read CSV
    df = pd.read_csv(csv_file)

    # -------------------------
    # Clean Column Names
    # -------------------------
    df.columns = df.columns.str.strip()

    # -------------------------
    # Clean Net Sales Column
    # -------------------------
    df["Net Sales With Tax"] = (
        df["Net Sales With Tax"]
        .astype(str)
        .str.replace(",", "", regex=False)
        .str.replace("(", "-", regex=False)
        .str.replace(")", "", regex=False)
        .str.strip()
    )

    df["Net Sales With Tax"] = pd.to_numeric(
        df["Net Sales With Tax"],
        errors="coerce"
    ).fillna(0)

    # -------------------------
    # Clean Category Column
    # -------------------------
    df["Rcpl Category"] = (
        df["Rcpl Category"]
        .astype(str)
        .str.strip()
    )

    # -------------------------
    # Clean Day Column
    # -------------------------
    df["Day of Billing Date"] = pd.to_numeric(
        df["Day of Billing Date"],
        errors="coerce"
    )

    # -------------------------
    # Find Latest Day
    # -------------------------
    latest_day = int(df["Day of Billing Date"].max())

    print(f"\nLatest Day Found: {latest_day}")

    # -------------------------
    # MTD Calculation
    # (Same as Excel Pivot with Day Filter = All)
    # -------------------------
    mtd_dict = (
        df.groupby("Rcpl Category")["Net Sales With Tax"]
        .sum()
        .round(2)
        .to_dict()
    )

    # -------------------------
    # FTD Calculation
    # (Same as Excel Pivot with Day Filter = Latest Day)
    # -------------------------
    ftd_df = df[df["Day of Billing Date"] == latest_day]

    ftd_dict = (
        ftd_df.groupby("Rcpl Category")["Net Sales With Tax"]
        .sum()
        .round(2)
        .to_dict()
    )

    # -------------------------
    # Final Result Dictionary
    # -------------------------
    result = {}

    all_categories = sorted(
        set(mtd_dict.keys()) |
        set(ftd_dict.keys())
    )

    for category in all_categories:

        result[category] = {
            "FTD": float(ftd_dict.get(category, 0)),
            "MTD": float(mtd_dict.get(category, 0))
        }

    return result


# ------------------------------------------------
# Run Directly
# ------------------------------------------------
if __name__ == "__main__":

    data = get_ftd_mtd_dict()

    print("\n========== RESULT ==========\n")

    for category, values in data.items():
        print(
            f"{category:<20} "
            f"FTD = {values['FTD']:,.2f}    "
            f"MTD = {values['MTD']:,.2f}"
        )