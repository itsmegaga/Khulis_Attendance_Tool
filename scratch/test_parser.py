import xlrd
import os
import re
from datetime import datetime, timedelta

def parse_date_range(sheet):
    # Search for date range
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
        return None
    
    match = re.search(r"考勤日期：\s*(\d{4}-\d{2}-\d{2})\s*～\s*(\d{4}-\d{2}-\d{2})", date_range_str)
    if not match:
        return None
    
    start_str, end_str = match.groups()
    start_date = datetime.strptime(start_str, "%Y-%m-%d")
    end_date = datetime.strptime(end_str, "%Y-%m-%d")
    return start_date, end_date

def get_full_date(day_num, date_seq):
    # day_num is an integer like 16, 17, 18
    # Search in date_seq (list of datetime objects) for a matching day
    for dt in date_seq:
        if dt.day == day_num:
            return dt.strftime("%Y-%m-%d")
    return None

def parse_excel(file_path):
    wb = xlrd.open_workbook(file_path)
    sheet = wb.sheet_by_index(0)
    
    start_date, end_date = parse_date_range(sheet)
    if not start_date or not end_date:
        print(f"Could not parse date range from {file_path}")
        return []
    
    # Generate date sequence
    date_seq = []
    curr = start_date
    while curr <= end_date:
        date_seq.append(curr)
        curr += timedelta(days=1)
        
    print(f"Parsed Date Range: {start_date.strftime('%Y-%m-%d')} to {end_date.strftime('%Y-%m-%d')}")
    
    employees = []
    
    r = 0
    while r < sheet.nrows:
        row_vals = sheet.row_values(r)
        # Check if this row is the start of an employee block
        is_emp_start = False
        gh_col_idx = -1
        for c in range(sheet.ncols):
            if str(row_vals[c]).strip() == "工号：":
                is_emp_start = True
                gh_col_idx = c
                break
                
        if not is_emp_start:
            r += 1
            continue
            
        # Parse Employee Info
        # Find 工号 value
        gh_val = ""
        if gh_col_idx + 1 < sheet.ncols:
            val = sheet.cell_value(r, gh_col_idx + 1)
            # if float, convert to int-like string
            if isinstance(val, float):
                gh_val = str(int(val))
            else:
                gh_val = str(val).strip()
                if gh_val.endswith(".0"):
                    gh_val = gh_val[:-2]
                    
        # Find 姓名 value
        xm_val = ""
        xm_col_idx = -1
        for c in range(sheet.ncols):
            if str(row_vals[c]).strip() == "姓名：":
                xm_col_idx = c
                break
        if xm_col_idx != -1 and xm_col_idx + 1 < sheet.ncols:
            xm_val = str(sheet.cell_value(r, xm_col_idx + 1)).strip()
            
        # Find 部门 value
        bm_val = ""
        bm_col_idx = -1
        for c in range(sheet.ncols):
            if str(row_vals[c]).strip() == "部门：":
                bm_col_idx = c
                break
        if bm_col_idx != -1 and bm_col_idx + 1 < sheet.ncols:
            bm_val = str(sheet.cell_value(r, bm_col_idx + 1)).strip()
            
        # The next row must be the date headers row
        r += 1
        if r >= sheet.nrows:
            break
            
        header_row_vals = sheet.row_values(r)
        # Determine date columns
        date_cols = {} # col_idx -> Date String (YYYY-MM-DD)
        for c in range(sheet.ncols):
            cell_val = header_row_vals[c]
            # Try to parse day number
            day_num = None
            if isinstance(cell_val, float):
                day_num = int(cell_val)
            elif isinstance(cell_val, int):
                day_num = cell_val
            else:
                val_str = str(cell_val).strip()
                if val_str.endswith(".0"):
                    val_str = val_str[:-2]
                if val_str.isdigit():
                    day_num = int(val_str)
            
            if day_num is not None and 1 <= day_num <= 31:
                full_date_str = get_full_date(day_num, date_seq)
                if full_date_str:
                    date_cols[c] = full_date_str
                    
        # Now collect swipe records below this row, until we hit next employee header or end of sheet
        r += 1
        emp_records = {dt_str: [] for dt_str in date_cols.values()}
        
        while r < sheet.nrows:
            next_row_vals = sheet.row_values(r)
            # Check if this is the start of next employee block
            is_next_emp = False
            for c in range(sheet.ncols):
                if str(next_row_vals[c]).strip() == "工号：":
                    is_next_emp = True
                    break
            if is_next_emp:
                # Do not increment r, so the outer loop will process the next employee
                break
                
            # Read swipe times for each date column
            for col_idx, dt_str in date_cols.items():
                cell_val = str(sheet.cell_value(r, col_idx)).strip()
                if cell_val:
                    # Split by newline, carriage return, space or whatever delimiter
                    # The user specifies: "按换行符拆开成单条时间"
                    times = [t.strip() for t in cell_val.split('\n') if t.strip()]
                    emp_records[dt_str].extend(times)
            r += 1
            
        # Process swipe records (deduplicate and sort)
        cleaned_records = {}
        has_data = False
        for dt_str, times in emp_records.items():
            # Deduplicate
            unique_times = list(set(times))
            # Sort chronologically (as strings since they are HH:MM format)
            unique_times.sort()
            if unique_times:
                has_data = True
                cleaned_records[dt_str] = "\n".join(unique_times)
            else:
                cleaned_records[dt_str] = ""
                
        status = "有打卡数据" if has_data else "无打卡数据"
        
        employees.append({
            "工号": gh_val,
            "姓名": xm_val,
            "部门": bm_val,
            "状态": status,
            "打卡数据": cleaned_records
        })
        
    return employees

if __name__ == "__main__":
    file_path = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.18刷卡记录表/0_(6月)员工刷卡记录表(7)_测试.xls"
    emps = parse_excel(file_path)
    print(f"Total employees parsed: {len(emps)}")
    for emp in emps[:5]:
        print(f"工号: {emp['工号']}, 姓名: {emp['姓名']}, 部门: {emp['部门']}, 状态: {emp['状态']}")
        print(f"  打卡数据: {emp['打卡数据']}")
