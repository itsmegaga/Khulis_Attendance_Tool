import xlrd

def read_emp_list(file_path):
    rb = xlrd.open_workbook(file_path)
    sheet = rb.sheet_by_index(0)
    print(f"Sheet name: {sheet.name}")
    print(f"Total rows: {sheet.nrows}, cols: {sheet.ncols}")
    
    # Header check
    print("Header:", sheet.row_values(0))
    
    employees = []
    # Data starts from row 1 (index 1)
    for r in range(1, sheet.nrows):
        vals = sheet.row_values(r)
        # D列 (index 3) is 工号, B列 (index 1) is 姓名, F列 (index 5) is 部门
        # If row is empty, skip
        if len(vals) < 6:
            continue
        
        gh_val = vals[3]
        if isinstance(gh_val, float):
            gh = str(int(gh_val))
        else:
            gh = str(gh_val).strip()
            if gh.endswith(".0"):
                gh = gh[:-2]
                
        xm = str(vals[1]).strip()
        bm = str(vals[5]).strip()
        
        if gh:
            employees.append((gh, xm, bm))
            
    print(f"Found {len(employees)} employees in employee list:")
    for idx, (gh, xm, bm) in enumerate(employees):
        print(f"List Emp {idx+1}: 工号={gh}, 姓名={xm}, 部门={bm}")

if __name__ == "__main__":
    file_path = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.27 工资记录文件/员工名单.xls"
    read_emp_list(file_path)
