import re
from bs4 import BeautifulSoup
from openpyxl import Workbook
from datetime import datetime
import os

html_path = 'C:/Users/rickyqin/WorkBuddy/2026-07-13-17-12-44/rsgt_vessel.html'
with open(html_path, 'r', encoding='utf-8') as f:
    html = f.read()

soup = BeautifulSoup(html, 'html.parser')

# Find the table containing Vessel Name
# We locate the table by header text
table = None
for tbl in soup.find_all('table'):
    headers = [th.get_text(strip=True) for th in tbl.find_all('th')]
    if 'Vessel Name' in headers and 'Visit ID' in headers and 'Voyage' in headers:
        table = tbl
        break

if table is None:
    raise ValueError('Could not find vessel schedule table')

rows = []
for tr in table.find_all('tr'):
    cells = [td.get_text(strip=True) for td in tr.find_all(['td', 'th'])]
    # Skip header rows and empty rows
    if not cells or all(not c for c in cells):
        continue
    # The first column is #, second is Vessel Name, third Visit ID, fourth Voyage, fifth Service ID (hidden), sixth ETB, seventh Cargo Cut Off Time
    if len(cells) >= 7 and cells[1] == 'Vessel Name':
        continue
    if len(cells) >= 7:
        no = cells[0]
        vessel_name = cells[1]
        visit_id = cells[2]
        voyage = cells[3]
        # cells[4] is Service ID (hidden)
        etb = cells[5]
        cargo_cut_off = cells[6]
        rows.append([no, vessel_name, visit_id, voyage, etb, cargo_cut_off])

print(f'Extracted {len(rows)} rows')

# Create Excel workbook
wb = Workbook()
ws = wb.active
ws.title = 'Vessel Schedule'
ws.append(['#', 'Vessel Name', 'Visit ID', 'Voyage', 'ETB', 'Cargo Cut Off Time'])
for row in rows:
    ws.append(row)

# Auto-adjust column widths
for col in ws.columns:
    max_length = 0
    column = col[0].column_letter
    for cell in col:
        try:
            if len(str(cell.value)) > max_length:
                max_length = len(str(cell.value))
        except:
            pass
    adjusted_width = min(max_length + 2, 50)
    ws.column_dimensions[column].width = adjusted_width

output_path = 'C:/Users/rickyqin/WorkBuddy/2026-07-13-17-12-44/RSGT_Vessel_Schedule.xlsx'
wb.save(output_path)
print(f'Saved to {output_path}')
