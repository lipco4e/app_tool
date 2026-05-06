import openpyxl
from pprint import pprint
wb = openpyxl.load_workbook('Appointment_Output.xlsx', data_only=True)
ws = wb.active
cols = ['L', 'Q', 'AA']
result = {}
for col in cols:
    result[col] = []
    for r in range(2, 7):
        cell = ws[f'{col}{r}']
        result[col].append((cell.value, type(cell.value).__name__, cell.number_format))
pprint(result)
