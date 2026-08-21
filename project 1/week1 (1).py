port pandas as pd

# Load Deliveries data
df = pd.read_excel("GreenFleet_DataVault_Sprint1_Dataset.xlsx", sheet_name="Deliveries_Raw")

# Show first rows
print(df.head())

# -----------------------------
# CHECK DATA
# -----------------------------
print("\nINFO:")
print(df.info())

print("\nMISSING VALUES:")
print(df.isnull().sum())

# -----------------------------
# REMOVE DUPLICATES
# -----------------------------
df = df.drop_duplicates()

# -----------------------------
# HANDLE MISSING VALUES
# -----------------------------
df['Customer_ID'] = df['Customer_ID'].fillna("Unknown")

# -----------------------------
# FIX DATE FORMAT
# -----------------------------
df['Delivery_Date'] = pd.to_datetime(df['Delivery_Date'], errors='coerce')

# -----------------------------
# REMOVE INVALID VALUES
# -----------------------------
df = df[df['Distance_Miles'] > 0]
df = df[df['Delivery_Time_Min'] > 0]

# -----------------------------
# SAVE CLEAN DATA
# -----------------------------
df.to_csv("DataDriven_GreenFleet_Week1.csv", index=False)

print("\n✅ CLEANING COMPLETE — FILE SAVED")