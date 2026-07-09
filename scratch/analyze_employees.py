import xlrd

def analyze_xls(file_path):
    wb = xlrd.open_workbook(file_path, formatting_info=True)
    print("Sheets:", wb.sheet_names())
    sheet = wb.sheet_by_name("员工刷卡记录表")
    print(f"Sheet '员工刷卡记录表' rows: {sheet.nrows}, cols: {sheet.ncols}")
    
    # Print the first 20 rows
    for r in range(min(30, sheet.nrows)):
        row_vals = [sheet.cell_value(r, c) for c in range(min(15, sheet.ncols))]
        print(f"Row {r+1}: {row_vals}")

if __name__ == "__main__":
    file_path = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.27 工资记录文件/员工刷卡记录表xls.xls"
    analyze_xls(file_path)
