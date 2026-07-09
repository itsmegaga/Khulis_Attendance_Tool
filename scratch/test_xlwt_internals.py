import xlrd
from xlutils.copy import copy

rb = xlrd.open_workbook("/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.27 工资记录文件/员工刷卡记录表xls.xls", formatting_info=True)
wb = copy(rb)
sheet = wb.get_sheet(0)

print("Type of sheet:", type(sheet))
print("Attributes of sheet:", [attr for attr in dir(sheet) if not attr.startswith('__')])

# Let's inspect rows
print("Rows dict:", type(sheet.rows), len(sheet.rows))
if len(sheet.rows) > 5:
    row5 = sheet.rows[4]
    print("Row 5 type:", type(row5))
    print("Row 5 attributes:", [attr for attr in dir(row5) if not attr.startswith('__')])
    print("Row 5 cells:", type(row5.cells), row5.cells)
