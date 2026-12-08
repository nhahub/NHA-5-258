import numpy as np
import pandas as pd

# ---------- functions reused from the notebook ----------
def load_dataset(file_path):
    try:
        df = pd.read_excel(file_path)
        print("data loaded successfully")
        return df
    except Exception as e:
        print(e)

def missing_reports(df):
    missing = df.isnull().sum()
    percentage = (missing / len(df)) * 100
    return pd.DataFrame({"missing values": missing, "percentage": percentage})

def remove_duplicates(df):
    print("Duplicates Before:", df.duplicated().sum())
    df = df.drop_duplicates()
    print("Duplicates After:", df.duplicated().sum())
    return df

def clean_numeric(df, cols):
    for col in cols:
        df[col] = df[col].fillna(df[col].median())
    return df

def clean_categorical(df, cols):
    for col in cols:
        df[col] = df[col].fillna(df[col].mode()[0])
    return df

# ---------- load ----------
df = load_dataset("/mnt/user-data/uploads/Engineering_Milestones.xlsx")
print(missing_reports(df))

# ---------- cleaning specific to this dataset ----------
code_map = {"MDN": "Madinaty", "RHB": "Al Rehab", "PRV": "Privado", "NOR": "Noor Smart City",
            "SMD": "SouthMED", "CEL": "Celia", "MYF": "May Fair", "RBW": "Al Rabwa",
            "VGB": "Virginia Beach", "FSN": "Four Seasons Nile Plaza Residences",
            "FSS": "Four Seasons San Stefano", "MSP": "Madinaty Spine Commercial"}
df["Project_Name"] = df["Milestone_Code"].str[:3].map(code_map)
df["Actual_Cost_EGP"] = pd.to_numeric(df["Actual_Cost_EGP"], errors="coerce")
df["Target_Date"] = pd.to_datetime(df["Target_Date"])

# ---------- notebook cleaning steps ----------
df = remove_duplicates(df)
numeric_columns = df.select_dtypes(include=np.number).columns
categorical_columns = df.select_dtypes(exclude=[np.number, "datetime"]).columns
df = clean_numeric(df, numeric_columns)
df = clean_categorical(df, categorical_columns)

df["Actual_Cost_EGP"] = df["Actual_Cost_EGP"].round(0).astype("int64")
df.to_excel("/mnt/user-data/outputs/Engineering_Milestones_Cleaned.xlsx", index=False)
print(df.shape)
