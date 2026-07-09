import xlwt
import xlrd

# Save
wb = xlwt.Workbook()
ws = wb.add_sheet("Test")
row = ws.row(0)
row.height = 255
row.height_mismatch = True
ws.write(0, 0, "Test height")

# Also check properties
print("Default Row properties:")
print("  height_mismatch:", row.height_mismatch)
print("  has_default_height:", hasattr(row, 'has_default_height') and row.has_default_height or "N/A")

wb.save("/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/scratch/test_height.xls")

# Load
rb = xlrd.open_workbook("/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/scratch/test_height.xls", formatting_info=True)
sheet = rb.sheet_by_index(0)
if 0 in sheet.rowinfo_map:
    print("Saved Row height in xlrd:", sheet.rowinfo_map[0].height)
else:
    print("Row 0 NOT in rowinfo_map after save!")
