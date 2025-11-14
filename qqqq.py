import pandas as pd
import matplotlib.pyplot as plt

# Step 1: Load the Excel file
file_path = "Sales-Distribution-Practice.xlsx"
df = pd.read_excel(file_path, sheet_name="Input Data")  # replace "sheet" if needed

# Step 2: Convert 'DATE' column to datetime
df['DATE'] = pd.to_datetime(df['DATE'])

# Step 3: Create a 'Quarter' column
df['Quarter'] = df['DATE'].dt.to_period('Q')

# Step 4: Count transactions per quarter
quarter_counts = df['Quarter'].value_counts().sort_index()

# Step 5: Rank quarters from most to least transactions
ranked_quarters = quarter_counts.sort_values(ascending=False)

# Step 6: Display results
print("Transactions per quarter:\n", quarter_counts)
print("\nRanked Quarters (Most → Least):\n", ranked_quarters)

# Step 7: Save results to CSV
ranked_quarters.to_csv("ranked_quarters.csv", header=['Transaction_Count'])

# Step 8: Plot a bar chart
plt.figure(figsize=(8,5))
quarter_counts.plot(kind='bar', color='skyblue')
plt.title('Number of Transactions per Quarter')
plt.xlabel('Quarter')
plt.ylabel('Number of Transactions')
plt.xticks(rotation=0)
plt.grid(axis='y', linestyle='--', alpha=0.7)
plt.tight_layout()
plt.savefig("transactions_per_quarter.png")
plt.show()
