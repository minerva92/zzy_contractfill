import openpyxl
import pandas as pd
import os

# Simulate data
data = {
    '{{party_name}}': 'Test Party',
    '{{contact_address}}': 'Test Address',
    '{{name}}': 'Test Name',
    '{{tax_number}}': '123456789',
    '{{bank}}': 'Test Bank',
    '{{bank_number}}': '987654321',
    '{{address}}': 'Bank Address',
    '{{tel_number}}': '555-1234',
    '{{contact_info}}': 'Contact Person',
    '{{number}}': 100
}

template_path = 'template.xlsx'
output_path = 'verified_output.xlsx'

if not os.path.exists(template_path):
    print("Template not found")
    exit(1)

wb = openpyxl.load_workbook(template_path)

for sheet in wb.worksheets:
    for row in sheet.iter_rows():
        for cell in row:
            if cell.value and isinstance(cell.value, str):
                current_val = cell.value
                is_replaced_by_number = False
                
                for placeholder, value in data.items():
                    if placeholder in current_val:
                        if current_val.strip() == placeholder and isinstance(value, (int, float)):
                            cell.value = value
                            is_replaced_by_number = True
                            break
                        else:
                            current_val = current_val.replace(placeholder, str(value))
                
                if not is_replaced_by_number:
                    cell.value = current_val

wb.save(output_path)
print(f"Saved to {output_path}")

# Verification
wb_check = openpyxl.load_workbook(output_path)
sheet = wb_check.active
# Check some known locations (from previous inspection)
# {{party_name}} at B1 (0, 1) -> Row 1, Col 2
print(f"B1: {sheet['B1'].value}")
# {{number}} at I5 -> Row 5, Col 9
print(f"I5: {sheet['I5'].value} (Type: {type(sheet['I5'].value)})")
