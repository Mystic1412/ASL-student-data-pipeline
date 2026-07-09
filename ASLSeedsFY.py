import numpy as np
import pandas as pd
import os
import glob

def GenerateReport(output_path = "Final_FY_Report.xlsx"):
    all_files = glob.glob("*.xlsx") + glob.glob("*.csv")
    
    dataframe_list = []

    column_mapping = {
        "School/College/University/Org": "School/Organization",
        "Application Date": "Application_Date",
        "Application Status": "Application_Status",
        "age": "Age",
    }

    print("Scanning folder and combining raw data...")


    for file in all_files:
        if ("Final_Report_" in file or "Final FY" in file or "Final_Master_" in file or "Final_FY_Report" in file):
            continue

        base_name, ext = os.path.splitext(file)

        if ext.lower() == ".csv": #check for .csv or .excel
            df_temp = pd.read_csv(file)
        else:
            df_temp = pd.read_excel(file)

        df_temp.columns = df_temp.columns.str.strip() #gets rid of any invisible space that the beginning or end

        df_temp.rename(columns=column_mapping , inplace=True)

        if("Application_Date" not in df_temp.columns or "School/Organization" not in df_temp.columns):
            print(f" Skipping {file} because it lacks required column headers.")
            continue
        output_name = f"Final_Report_{base_name}.xlsx"

        print(f" + Successfully loaded {file}...")
        dataframe_list.append(df_temp)

    if not dataframe_list:
        print("No valid raw data file found in the folder!")
        return
    
    df = pd.concat(dataframe_list, ignore_index=True)

    if"Application_Status" in df.columns:
        df["Application_Status"] = (
            df["Application_Status"].astype(str).str.strip()
        )
        df = df[df["Application_Status"].str.lower() != "declined"]
    
    df["Application_Date"] = pd.to_datetime(
        df["Application_Date"], errors= "coerce"
        )
    df["Age"] = pd.to_numeric(df["Age"], errors = "coerce")

    df = df[(df["Age"].isna()) | ((df["Age"] > 0) & (df["Age"] <= 115))]

    df["School/Organization"] = (
        df["School/Organization"].astype(str).str.strip()
    )
    df["School/Organization"] = (
        df["School/Organization"].replace(["nan", "NaN", "", " "], "N/A").fillna("N/A")
    )
    df = df.dropna(subset=["Application_Date"]) #drop rows taht don't have vaulid School names or a valide Application Date

    df["Month"] = df["Application_Date"].dt.month
    df["Year"] = df["Application_Date"].dt.year
    df["Date_Term"] = np.where(
        df["Month"].isin([6, 7, 8]), "June - Aug", "Sept - May"
        )
    
    df["Fiscal_Year_Num"] = np.where(
        df["Month"].isin([9,10,11,12]), df["Year"]+1, df["Year"]
    )

    df["FY"] = "FY " + df["Fiscal_Year_Num"].astype(str)

    age_stats = (
        df.groupby("School/Organization")["Age"]
        .agg(
            min_age=lambda x: (str(int(x.min())) if not pd.isna(x.min()) else "N/A"
            ),
            max_age=lambda x: (str(int(x.max())) if not pd.isna(x.max()) else "N/A"
            ),
        )
        .reset_index()
    )

    age_stats["Age Range"] = np.where(
        (age_stats["min_age"] == "N/A") | (age_stats["max_age"] == "N/A"),
        "N/A",
        age_stats["min_age"] + " - " + age_stats["max_age"],
    )

    def build_split_pivot(target_df):
        if target_df.empty:
            return pd.DataFrame()
        
        pivot_df = target_df.pivot_table(
            index=["School/Organization", "Date_Term"], 
            columns = "FY",
            values="Application_Date",
            aggfunc="count",
            fill_value = 0,
        ).reset_index()

        matrix = pd.merge(
            pivot_df, 
            age_stats[["School/Organization", "Age Range"]], 
            on="School/Organization", 
            how="left"
        )

        matrix["Type"] = "Unknown"

        fy_columns = sorted(
            [col for col in matrix.columns if col.startswith("FY ")]
        )
        col_order = ["School/Organization", "Type", "Age Range"] + fy_columns + ["Date_Term"]
        matrix = matrix[col_order]

        matrix.rename(
            columns={"Date_Term": "Date"},
            inplace = True,
        )
        matrix[fy_columns] = matrix[fy_columns].replace(0, "")
        return matrix
    
    df_summer = df[df["Date_Term"] == "June - Aug"]
    df_academic = df[df["Date_Term"] == "Sept - May"]

    Summer_Matrix = build_split_pivot(df_summer)
    Academic_Matrix = build_split_pivot(df_academic)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        if not Academic_Matrix.empty:
            Academic_Matrix.to_excel(
                writer, sheet_name="Academic Year (Sept - May)", index=False
            )
        if not Summer_Matrix.empty:
            Summer_Matrix.to_excel(
                writer, sheet_name="Summer (June - Aug)", index=False
            )
        
        print(f"Success! Perfect matrix layout saved to {output_path}")

GenerateReport()