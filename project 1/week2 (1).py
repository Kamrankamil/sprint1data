mport pandas as pd
import matplotlib.pyplot as plt

# Load cleaned Week 1 dataset
df = pd.read_csv("DataDriven_GreenFleet_Week1.csv")

print("Dataset loaded successfully")
print(df.head())

# -----------------------------
# BASIC SUMMARY
# -----------------------------
print("\nDATA SUMMARY:")
print(df.describe())

print("\nAVERAGE DELIVERY TIME:")
print(df["Delivery_Time_Min"].mean())

print("\nAVERAGE DISTANCE:")
print(df["Distance_Miles"].mean())

# -----------------------------
# CHART 1: Delivery Time Distribution
# -----------------------------
plt.figure()
df["Delivery_Time_Min"].hist()
plt.title("Delivery Time Distribution")
plt.xlabel("Delivery Time (Minutes)")
plt.ylabel("Number of Deliveries")
plt.savefig("Chart1_Delivery_Time_Distribution.png")
plt.show()

# -----------------------------
# CHART 2: Distance vs Delivery Time
# -----------------------------
plt.figure()
plt.scatter(df["Distance_Miles"], df["Delivery_Time_Min"])
plt.title("Distance vs Delivery Time")
plt.xlabel("Distance (Miles)")
plt.ylabel("Delivery Time (Minutes)")
plt.savefig("Chart2_Distance_vs_Delivery_Time.png")
plt.show()

# -----------------------------
# CHART 3: Top 10 Longest Deliveries
# -----------------------------
top10 = df.sort_values(by="Delivery_Time_Min", ascending=False).head(10)

plt.figure()
plt.bar(top10["Delivery_ID"], top10["Delivery_Time_Min"])
plt.title("Top 10 Longest Deliveries")
plt.xlabel("Delivery ID")
plt.ylabel("Delivery Time (Minutes)")
plt.xticks(rotation=45)
plt.tight_layout()
plt.savefig("Chart3_Top_10_Longest_Deliveries.png")
plt.show()

print("\n✅ WEEK 2 ANALYSIS COMPLETE")