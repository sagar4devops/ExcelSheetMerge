import pandas as pd

# Path to your Excel file
excel_file = 'your_excel_file.xlsx'

# Load the Excel file
excel_data = pd.ExcelFile(excel_file)

# Read each tab
df_tab1 = excel_data.parse('tab1')
df_tab2 = excel_data.parse('tab2')
df_tab3 = excel_data.parse('tab3')

# Replace pr column with the tab name
df_tab1['pr'] = 'tab1'
df_tab2['pr'] = 'tab2'
df_tab3['pr'] = 'tab3'

# Merge dataframes vertically in the specified order
merged_df = pd.concat([df_tab1, df_tab2, df_tab3], ignore_index=True)

# Load the original workbook with openpyxl
with pd.ExcelWriter(excel_file, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
    # Write the merged dataframe to a new sheet called tabNew
    merged_df.to_excel(writer, sheet_name='tabNew', index=False)

print(f"✅ Merged data written to '{excel_file}' in sheet 'tabNew'.")
