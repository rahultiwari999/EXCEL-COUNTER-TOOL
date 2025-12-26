import os
import pandas as pd


folder_path = r"C:\Users\Amar\Desktop\HB111"

total_count = 0
file_counts = []


for file in os.listdir(folder_path):
    if file.endswith(".xlsx") or file.endswith(".xls"):
        file_path = os.path.join(folder_path, file)
        try:
            df = pd.read_excel(file_path, engine="openpyxl")  # openpyxl required
            row_count = len(df)
            file_counts.append({"File Name": file, "Row Count": row_count})
            total_count += row_count
        except Exception as e:
            print(f"❌ Error reading {file}: {e}")


if file_counts:
    result_df = pd.DataFrame(file_counts)


    print("\n📊 Har file ka data count (table format):\n")
    print(result_df.to_string(index=False))

    print("\n✅ Total Rows Across All Files:", total_count)


    result_df.loc[len(result_df.index)] = ["TOTAL", total_count]


    output_file = os.path.join(folder_path, "Row_Count_Report.xlsx")
    result_df.to_excel(output_file, index=False)

    print(f"\n💾 Report Excel file me save ho gayi: {output_file}")

else:
    print("\n⚠️ Koi bhi Excel file nahi mili is folder me.")
