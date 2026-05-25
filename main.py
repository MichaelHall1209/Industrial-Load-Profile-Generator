import openpyxl

df = openpyxl.load_workbook('data.xlsx')
sheet = df.active

for i in range(1, sheet.max_row + 1):
    for j in range(1, sheet.max_column + 1):
        print(sheet.cell(row=i, column=j).value, end=' ')
    print()  # Print a newline after each row

