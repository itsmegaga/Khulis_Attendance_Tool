import xlrd

rb = xlrd.open_workbook("/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.27 工资记录文件/员工刷卡记录表xls.xls", formatting_info=True)
sheet = rb.sheet_by_name("员工刷卡记录表")

print("Total merged cells:", len(sheet.merged_cells))
# Print the first 20 merged cells
for idx, (rlo, rhi, clo, chi) in enumerate(sheet.merged_cells[:20]):
    print(f"Merged cell {idx+1}: Rows {rlo+1} to {rhi}, Cols {clo+1} to {chi} (values: {[sheet.cell_value(rlo, c) for c in range(clo, chi)]})")
