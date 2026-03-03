import pandas as pd

try:
    df = pd.read_excel('outsourcing_summary.xlsx')
    print("Columns:", df.columns.tolist())
    print("First few rows:")
    print(df.head())
except Exception as e:
    print(f"Error reading excel: {e}")
