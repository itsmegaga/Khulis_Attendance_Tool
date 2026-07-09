import xlrd
from xlutils.copy import copy

rb = xlrd.open_workbook("/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.27 工资记录文件/员工刷卡记录表xls.xls", formatting_info=True)
wb = copy(rb)
sheet = wb.get_sheet(0)

# Row 5, Col 5 is "5501"
row5 = sheet.rows[4]
cell = row5._Row__cells[5]
print("Cell type:", type(cell))
print("Cell attributes:", [attr for attr in dir(cell) if not attr.startswith('__')])

# Check if we can see value
if hasattr(cell, 'value'):
    print("Old cell value:", cell.value)
if hasattr(cell, 'label'):
    print("Old cell label:", cell.label)
