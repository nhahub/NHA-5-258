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

def clean_categorical(df, cols):
    for col in cols:
        df[col] = df[col].fillna(df[col].mode()[0])
    return df

# ---------- load ----------
df = load_dataset("/mnt/user-data/uploads/Helpdesk_Tickets_Raw.xlsx")
print(missing_reports(df))

# ---------- text cleaning ----------
for col in ["Ticket_No", "Project_Name", "Unit_Code", "Resident_Name", "Category", "Priority", "SLA_Flag", "Status"]:
    df[col] = df[col].str.strip()

df["Resident_Name"] = df["Resident_Name"].str.title()

category_map = {c.lower(): c for c in [
    "HVAC / Air Conditioning", "Plumbing & Water Leak", "Electrical & Power", "Landscaping & Pest Control",
    "Elevators & Common Areas", "Security & Smart Gate Access", "Fiber Internet & Intercom"]}
df["Category"] = df["Category"].str.lower().map(category_map)

project_map = {
    "madinaty": "Madinaty", "madinaty res.": "Madinaty", "madinaty - residential": "Madinaty",
    "al rehab": "Al Rehab", "al-rehab city": "Al Rehab", "rehab": "Al Rehab", "al rehab phase ii": "Al Rehab",
    "noor smart city": "Noor Smart City", "noor - capital gardens": "Noor Smart City", "noor": "Noor Smart City", "noor city": "Noor Smart City",
    "privado": "Privado", "privado madinaty": "Privado", "privado - luxury": "Privado",
    "southmed": "SouthMED", "south med - north coast": "SouthMED", "south med": "SouthMED",
    "celia": "Celia", "celia nac": "Celia", "celia new capital": "Celia",
    "madinaty spine commercial": "Madinaty Spine Commercial", "madinaty spine": "Madinaty Spine Commercial", "mdn commercial hub": "Madinaty Spine Commercial",
    "al rabwa": "Al Rabwa", "rabwa compound": "Al Rabwa", "al-rabwa zayed": "Al Rabwa",
    "virginia beach": "Virginia Beach", "virginia": "Virginia Beach", "virginia north coast": "Virginia Beach",
    "four seasons san stefano": "Four Seasons San Stefano", "fs san stefano": "Four Seasons San Stefano",
    "san_stefano": "Four Seasons San Stefano", "san stefano alex": "Four Seasons San Stefano",
    "four seasons nile plaza residences": "Four Seasons Nile Plaza Residences", "fs nile plaza": "Four Seasons Nile Plaza Residences",
    "fs_nile": "Four Seasons Nile Plaza Residences", "four seasons cairo": "Four Seasons Nile Plaza Residences",
    "may fair": "May Fair", "mayfair shorouk": "May Fair", "may-fair": "May Fair",
}
df["Project_Name"] = df["Project_Name"].str.lower().map(project_map)

# ---------- dates ----------
df["Reported_Timestamp"] = pd.to_datetime(df["Reported_Timestamp"])
df["Closed_Timestamp"] = pd.to_datetime(df["Closed_Timestamp"])

# ---------- notebook cleaning steps ----------
df = remove_duplicates(df)

# Fill ALL missing values (as requested):
# Resolution_Hours -> median (notebook method); Closed_Timestamp -> Reported_Timestamp + Resolution_Hours
# NOTE: for Open / In Progress tickets these are estimated values, not real ones.
df["Resolution_Hours"] = df["Resolution_Hours"].fillna(df["Resolution_Hours"].median())
df["Closed_Timestamp"] = df["Closed_Timestamp"].fillna(
    df["Reported_Timestamp"] + pd.to_timedelta(df["Resolution_Hours"], unit="h")).dt.round("s")

categorical_columns = df.select_dtypes(exclude=[np.number, "datetime"]).columns
df = clean_categorical(df, categorical_columns)

df.to_excel("/mnt/user-data/outputs/Helpdesk_Tickets_Cleaned.xlsx", index=False)
print(df.shape)
