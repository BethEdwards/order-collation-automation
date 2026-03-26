"""
This script is an internal example to showcase Python automation skills.
Input/output paths are placeholders; actual data is not included.
"""

import os, glob #File handling
from pathlib import Path #Modern file paths
from datetime import datetime, date, timedelta #Date calculations
from openpyxl import Workbook #Excel file management

#Gets dates required
today = date.today()
date_1 = today - timedelta(days=7)
date_2 = today - timedelta(days=3)

#Gets order numbers from txt files between 2 dates
folder = Path('C:/Path/To/Orders')  #Placeholder for input file
all_orders = []
for file in folder.rglob('*'):
    if "example" in file.name:  #Placeholder for specific file
        temp_date = datetime.strptime(file.name, 'example_%d_%m_%Y_%H%M.txt')
        if date_1 <= temp_date.date() <= date_2:
            temp_path = (str(folder) + '/' + file.name)
            with open(temp_path) as f:
                lines = f.readlines()
                for x in lines:
                    all_orders.append((x.split('|')[9]).strip())

#Organises orders into 2 types
col_a, col_c = [], []
for order in all_orders:
    if int(order[-4]) != 0:
        col_a.append(order)
    else:
        col_c.append(order)
        
#Organises into excel sheet
a_val, c_val = 1, 1
wb = Workbook()
ws = wb.active
for order in (col_a):
    ws.cell(a_val, 1).value = order
    a_val += 1
for order in (col_c):
    ws.cell(c_val, 3).value = order
    c_val += 1

#Increases cell width and saves excel sheet
for col in ws.columns:
    max_length = 0
    column = col[0].column_letter #Get the col name
    for cell in col:
                try: # Necessary to avoid error on empty cells
                     if len(str(cell.value)) > max_length:
                             max_length = len(str(cell.value))
                except:
                        pass
    adjusted_width = (max_length + 2) * 1.2
    ws.column_dimensions[column].width = adjusted_width

#Saving the file
file_path = "C:/Path/To/Output/"  #Placeholder for output file
file_name = "file" + str(today).replace("-","") + ".xlsx"
wb.save(file_path + file_name)

#Deleting oldest file if more than 3
if len(glob.glob(file_path + "*.xlsx")) > 3:
    oldest_file = sorted([file_path + f for f in os.listdir(file_path)], key=os.path.getctime)[0]
    os.remove(oldest_file)
