from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows

wb = Workbook()
ws = wb.active
ws.title = "Tables"

import pdfplumber
import pandas as pd

pdf_path = '../2019-All_SGs_1.pdf'

with pdfplumber.open(pdf_path) as pdf:
    for i, page in enumerate(pdf.pages):
        print(f"Processing page {i + 1}/{len(pdf.pages)}")
        tables = page.extract_tables()
        for table in tables:
            if table and any(row for row in table):
                df = pd.DataFrame(table)
                df.insert(0, "Page", i + 1)  # Add page number
                for r in dataframe_to_rows(df, index=False, header=True):
                    ws.append(r)

wb.save("output_2019.xlsx")
print("✅ Done.")


# import pdfplumber
# import pandas as pd
# import csv
# import os

# pdf_path = '../2020-All_SGs_.pdf'
# intermediate_csv = 'temp_output_2020.csv'
# final_excel = 'output_2020.xlsx'

# # Step 1: Open a fast CSV stream for writing raw table data
# with open(intermediate_csv, mode='w', newline='', encoding='utf-8') as csvfile:
#     writer = csv.writer(csvfile)
    
#     with pdfplumber.open(pdf_path) as pdf:
#         total_pages = len(pdf.pages)
#         print(f"📄 Total pages: {total_pages}")
        
#         for i, page in enumerate(pdf.pages):
#             print(f"⚙️ Page {i + 1}/{total_pages}", end='\r')
#             tables = page.extract_tables()
            
#             for table in tables:
#                 if table and any(row for row in table):
#                     for row in table:
#                         writer.writerow([i + 1] + row)  # Add page number as first column

# print("\n✅ All tables written to temporary CSV.")

# # Step 2: Load into pandas and save as Excel
# df = pd.read_csv(intermediate_csv, header=None)
# df.columns = ['Page'] + [f'Col_{i}' for i in range(1, len(df.columns))]

# df.to_excel(final_excel, index=False)
# print(f"✅ Excel file saved as {final_excel}")

# # Optional: Clean up intermediate CSV
# os.remove(intermediate_csv)
