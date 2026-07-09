import os
import xlrd
import re
from datetime import datetime, timedelta

def parse_date_range(sheet):
    date_range_str = None
    for r in range(sheet.nrows):
        for c in range(sheet.ncols):
            val = str(sheet.cell_value(r, c)).strip()
            if "考勤日期" in val:
                date_range_str = val
                break
        if date_range_str:
            break
    
    if not date_range_str:
        return None, None
    
    match = re.search(r"考勤日期：\s*(\d{4}-\d{2}-\d{2})\s*～\s*(\d{4}-\d{2}-\d{2})", date_range_str)
    if not match:
        return None, None
    
    start_str, end_str = match.groups()
    start_date = datetime.strptime(start_str, "%Y-%m-%d")
    end_date = datetime.strptime(end_str, "%Y-%m-%d")
    return start_date, end_date

def inspect_files():
    base_dir = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统"
    records_dir = os.path.join(base_dir, "01 7.1考勤记录核查/刷卡记录表")
    
    files = sorted([f for f in os.listdir(records_dir) if f.endswith(".xls")])
    print(f"Found {len(files)} files to inspect.")
    
    for filename in files:
        file_path = os.path.join(records_dir, filename)
        try:
            wb = xlrd.open_workbook(file_path)
            sheet = wb.sheet_by_index(0)
            start_date, end_date = parse_date_range(sheet)
            print(f"\nFile: {filename}")
            print(f"  Rows: {sheet.nrows}, Cols: {sheet.ncols}")
            print(f"  Date Range: {start_date.strftime('%Y-%m-%d') if start_date else 'None'} to {end_date.strftime('%Y-%m-%d') if end_date else 'None'}")
            
            # Simple count of employees
            emp_count = 0
            for r in range(sheet.nrows):
                row_vals = sheet.row_values(r)
                if any(str(v).strip() == "工号：" for v in row_vals):
                    emp_count += 1
            print(f"  Employee Blocks Found: {emp_count}")
        except Exception as e:
            print(f"Error reading {filename}: {e}")

if __name__ == "__main__":
    inspect_files()
