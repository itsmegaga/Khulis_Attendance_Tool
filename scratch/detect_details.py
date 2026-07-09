import xlrd

def detect_structure(file_path):
    rb = xlrd.open_workbook(file_path, formatting_info=True)
    sheet = rb.sheet_by_name("员工刷卡记录表")
    print(f"Total rows in sheet: {sheet.nrows}")
    
    emp_blocks = []
    r = 0
    while r < sheet.nrows:
        row_vals = sheet.row_values(r)
        # Check if this row is employee info start
        is_emp = False
        for col_idx in range(len(row_vals)):
            if str(row_vals[col_idx]).strip() == "工号：":
                is_emp = True
                break
        if is_emp:
            emp_blocks.append(r)
        r += 1
        
    print(f"Found {len(emp_blocks)} employee blocks at row indices:")
    for idx, start_r in enumerate(emp_blocks):
        # Calculate how many rows this employee has before the next employee or end of sheet
        end_r = emp_blocks[idx+1] if idx + 1 < len(emp_blocks) else sheet.nrows
        rows_count = end_r - start_r
        
        # Parse basic info
        gh = ""
        xm = ""
        bm = ""
        # Look for F5 (col 5), L5 (col 11), X5 (col 23) in start_r
        if start_r < sheet.nrows:
            # Let's get the values of this row
            vals = sheet.row_values(start_r)
            # Find the value after "工号："
            for c in range(len(vals) - 1):
                if str(vals[c]).strip() == "工号：":
                    gh = str(vals[c+1]).strip()
                if str(vals[c]).strip() == "姓名：":
                    xm = str(vals[c+1]).strip()
                if str(vals[c]).strip() == "部门：":
                    bm = str(vals[c+1]).strip()
        
        print(f"Emp {idx+1}: StartRow={start_r+1}, RowsCount={rows_count}, 工号={gh}, 姓名={xm}, 部门={bm}")

if __name__ == "__main__":
    file_path = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.27 工资记录文件/员工刷卡记录表xls.xls"
    detect_structure(file_path)
