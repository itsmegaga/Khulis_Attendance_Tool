import xlrd

file_path = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.18刷卡记录表/0_(6月)员工刷卡记录表(7)_测试.xls"
try:
    wb = xlrd.open_workbook(file_path)
    sheet = wb.sheet_by_index(0)

    print(f"Sheet name: {sheet.name}")
    print(f"Rows: {sheet.nrows}, Cols: {sheet.ncols}")

    # Print first 60 rows to see the meta rows and the first few employee blocks
    for r in range(min(60, sheet.nrows)):
        row_values = sheet.row_values(r)
        # Check if the row is completely empty
        is_empty = all(str(val).strip() == '' for val in row_values)
        if not is_empty:
            print(f"Row {r:02d}: {[str(val).strip() for val in row_values[:15]]}")
except Exception as e:
    print(f"Error: {e}")
