import xlrd

orig_path = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.27 工资记录文件/员工刷卡记录表xls_backup.xls"
gen_path = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.27 工资记录文件/员工刷卡记录表xls.xls"

rb_orig = xlrd.open_workbook(orig_path, formatting_info=True)
rb_gen = xlrd.open_workbook(gen_path, formatting_info=True)

sheet_orig = rb_orig.sheet_by_name("员工刷卡记录表")
sheet_gen = rb_gen.sheet_by_name("员工刷卡记录表")

print("=== GRIDLINES CHECK ===")
# Check xlrd sheet properties
# xlrd Sheet object properties related to window/grid
print("Original sheet.show_grid_lines:", getattr(sheet_orig, 'show_grid_lines', 'N/A'))
print("Generated sheet.show_grid_lines:", getattr(sheet_gen, 'show_grid_lines', 'N/A'))

# In BIFF, window2 record stores this. Let's see if we can find it in sheet.visibility or other attributes
print("Original visibility:", sheet_orig.visibility)
print("Generated visibility:", sheet_gen.visibility)

# Check if there are any columns beyond 32 in orig template that had styling
# Sometimes sheet.ncols is 32, but Excel might have colinfo for cols > 32
print("Original colinfo_map keys:", sorted(list(sheet_orig.colinfo_map.keys())))
print("Generated colinfo_map keys:", sorted(list(sheet_gen.colinfo_map.keys())))

# Check if there is any default style or background color for columns beyond 32
# Let's check colinfo_map details
for col_idx in sorted(sheet_orig.colinfo_map.keys()):
    if col_idx >= 30:
        cinfo = sheet_orig.colinfo_map[col_idx]
        print(f"Col {col_idx+1} in Orig: width={cinfo.width}, hidden={cinfo.hidden}, xf_index={cinfo.xf_index}")

for col_idx in sorted(sheet_gen.colinfo_map.keys()):
    if col_idx >= 30:
        cinfo = sheet_gen.colinfo_map[col_idx]
        print(f"Col {col_idx+1} in Gen : width={cinfo.width}, hidden={cinfo.hidden}, xf_index={cinfo.xf_index}")
