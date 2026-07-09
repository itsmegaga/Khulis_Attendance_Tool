import xlrd

rb = xlrd.open_workbook("/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.27 工资记录文件/员工刷卡记录表xls_backup.xls", formatting_info=True)
sheet = rb.sheet_by_name("员工刷卡记录表")

print("Keys in rowinfo_map:", sorted(list(sheet.rowinfo_map.keys())))
for r in range(10):
    if r in sheet.rowinfo_map:
        print(f"Row {r+1} in map, height={sheet.rowinfo_map[r].height}")
    else:
        print(f"Row {r+1} NOT in map")
