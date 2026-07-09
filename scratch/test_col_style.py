import xlrd
import xlwt
from xlutils.copy import copy
from xlutils.filter import XLRDReader, XLWTWriter, process

orig_path = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.27 工资记录文件/员工刷卡记录表xls_backup.xls"
rb = xlrd.open_workbook(orig_path, formatting_info=True)
sheet_orig = rb.sheet_by_name("员工刷卡记录表")

writer = XLWTWriter()
process(XLRDReader(rb, 'unknown.xls'), writer)
wb = writer.output[0][1]
ws = wb.get_sheet(0)
style_list = writer.style_list

# Test setting style for col 32 (AG)
col_idx = 32
cinfo = sheet_orig.colinfo_map[col_idx]
print(f"Orig Col 33 xf_index: {cinfo.xf_index}")
ws.col(col_idx).set_style(style_list[cinfo.xf_index])

# Save
wb.save("/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/scratch/test_col_output.xls")

# Read back and check
rb_check = xlrd.open_workbook("/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/scratch/test_col_output.xls", formatting_info=True)
sheet_check = rb_check.sheet_by_index(0)
cinfo_check = sheet_check.colinfo_map[col_idx]
print(f"Check Col 33 xf_index: {cinfo_check.xf_index}")
if cinfo_check.xf_index == cinfo.xf_index:
    print("Success! Column style saved and verified.")
else:
    print("Failed! Column style not matching.")
