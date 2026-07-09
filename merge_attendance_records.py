import xlrd
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import os
import re
from datetime import datetime, timedelta

def parse_date_range(sheet):
    """
    Search for the date range cell and parse start/end dates.
    Format: 考勤日期：YYYY-MM-DD～YYYY-MM-DD
    """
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

def get_full_date(day_num, date_seq):
    """
    Given a day number (int), find the corresponding YYYY-MM-DD string from date_seq.
    """
    for dt in date_seq:
        if dt.day == day_num:
            return dt.strftime("%Y-%m-%d")
    return None

def parse_excel_file(file_path):
    """
    Parse a single non-standard Excel attendance file.
    Returns a list of employee records and all dates covered.
    """
    if not os.path.exists(file_path):
        print(f"File not found: {file_path}")
        return [], []
        
    wb = xlrd.open_workbook(file_path)
    sheet = wb.sheet_by_index(0)
    
    start_date, end_date = parse_date_range(sheet)
    if not start_date or not end_date:
        print(f"Could not parse date range from {file_path}")
        return [], []
    
    # Generate the full range of dates for this file
    date_seq = []
    curr = start_date
    while curr <= end_date:
        date_seq.append(curr)
        curr += timedelta(days=1)
        
    all_dates = [dt.strftime("%Y-%m-%d") for dt in date_seq]
    
    employees = []
    r = 0
    while r < sheet.nrows:
        row_vals = sheet.row_values(r)
        
        # Check if the row starts an employee block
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
            
        # Parse Employee Info (工号, 姓名, 部门)
        gh_val = ""
        if gh_col_idx + 1 < sheet.ncols:
            val = sheet.cell_value(r, gh_col_idx + 1)
            if isinstance(val, float):
                gh_val = str(int(val))
            else:
                gh_val = str(val).strip()
                if gh_val.endswith(".0"):
                    gh_val = gh_val[:-2]
                    
        xm_val = ""
        xm_col_idx = -1
        for c in range(sheet.ncols):
            if str(row_vals[c]).strip() == "姓名：":
                xm_col_idx = c
                break
        if xm_col_idx != -1 and xm_col_idx + 1 < sheet.ncols:
            xm_val = str(sheet.cell_value(r, xm_col_idx + 1)).strip()
            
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
        
        # Map columns to YYYY-MM-DD date strings
        date_cols = {} # col_idx -> Date String (YYYY-MM-DD)
        for c in range(sheet.ncols):
            cell_val = header_row_vals[c]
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
                    
        # Now collect swipe records below this row
        r += 1
        emp_records = {dt_str: [] for dt_str in date_cols.values()}
        
        while r < sheet.nrows:
            next_row_vals = sheet.row_values(r)
            
            # Check if this row is the start of the next employee block
            is_next_emp = False
            for c in range(sheet.ncols):
                if str(next_row_vals[c]).strip() == "工号：":
                    is_next_emp = True
                    break
            if is_next_emp:
                break
                
            # Read swipe times for each date column
            for col_idx, dt_str in date_cols.items():
                cell_val = str(sheet.cell_value(r, col_idx)).strip()
                if cell_val:
                    # Split by newline and add valid time segments
                    times = [t.strip() for t in cell_val.split('\n') if t.strip()]
                    emp_records[dt_str].extend(times)
            r += 1
            
        employees.append({
            "工号": gh_val,
            "姓名": xm_val,
            "部门": bm_val,
            "打卡数据": emp_records
        })
        
    return employees, all_dates

def merge_records(file_paths):
    """
    Merge attendance records from multiple files.
    """
    merged_employees = {} # gh -> employee dict
    global_dates = set()
    
    for fp in file_paths:
        print(f"Parsing: {os.path.basename(fp)}...")
        employees, file_dates = parse_excel_file(fp)
        global_dates.update(file_dates)
        
        for emp in employees:
            gh = emp["工号"]
            if not gh:
                continue
                
            if gh not in merged_employees:
                merged_employees[gh] = {
                    "工号": gh,
                    "姓名": emp["姓名"],
                    "部门": emp["部门"],
                    "打卡数据": {}
                }
            else:
                # Information complement/override rules
                # 3. 若姓名/部门在某份文件里是空的、另一份文件里有值，取非空的那个
                existing = merged_employees[gh]
                if not existing["姓名"] and emp["姓名"]:
                    existing["姓名"] = emp["姓名"]
                if not existing["部门"] and emp["部门"]:
                    existing["部门"] = emp["部门"]
            
            # Merge dates and times
            for dt_str, times in emp["打卡数据"].items():
                if dt_str not in merged_employees[gh]["打卡数据"]:
                    merged_employees[gh]["打卡数据"][dt_str] = set()
                merged_employees[gh]["打卡数据"][dt_str].update(times)
                
    # Normalize global dates (sorted list)
    sorted_dates = sorted(list(global_dates))
    
    # Process final fields for each merged employee (dedup, sort, state)
    final_employees = []
    for gh, emp in merged_employees.items():
        cleaned_records = {}
        has_data = False
        
        for dt_str in sorted_dates:
            times_set = emp["打卡数据"].get(dt_str, set())
            # Convert set to sorted list
            sorted_times = sorted(list(times_set))
            if sorted_times:
                has_data = True
                cleaned_records[dt_str] = "\n".join(sorted_times)
            else:
                cleaned_records[dt_str] = ""
                
        status = "有打卡数据" if has_data else "无打卡数据"
        
        final_employees.append({
            "工号": gh,
            "姓名": emp["姓名"],
            "部门": emp["部门"],
            "状态": status,
            "打卡数据": cleaned_records
        })
        
    return final_employees, sorted_dates

def get_visual_width(text):
    """
    Calculate the visual width of a string in Excel, where Chinese characters
    count as 2 units and ascii characters count as 1 unit. Handles multiline text.
    """
    if not text:
        return 0
    lines = str(text).split('\n')
    max_w = 0
    for line in lines:
        w = 0
        for char in line:
            if '\u4e00' <= char <= '\u9fff':
                w += 2
            else:
                w += 1
        max_w = max(max_w, w)
    return max_w

def write_to_excel(employees, all_dates, output_path):
    """
    Write the parsed and merged employee attendance records to a styled Excel sheet using openpyxl.
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "考勤汇总表"
    
    # Enable grid lines visibility
    ws.views.sheetView[0].showGridLines = True
    
    # Define Column Headers
    headers = ["工号", "姓名", "部门", "状态"] + all_dates
    ws.append(headers)
    
    # Styles Definition
    # Header Font and Fill
    header_font = Font(name="Microsoft YaHei", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid") # Deep steel blue
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    
    # Body Styles
    body_font = Font(name="Microsoft YaHei", size=10, color="000000")
    
    # Status Fills
    status_have_data_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid") # Soft Green
    status_no_data_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid") # Soft Orange-Red
    
    status_have_data_font = Font(name="Microsoft YaHei", size=10, bold=True, color="375623") # Dark Green
    status_no_data_font = Font(name="Microsoft YaHei", size=10, bold=True, color="C65911") # Dark Red
    
    # Border
    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )
    
    # Sort Employees by Employee ID (numerical if possible, else alphabetical)
    def sort_key(emp):
        emp_id = emp["工号"]
        try:
            return (0, int(emp_id))
        except ValueError:
            return (1, emp_id)
            
    sorted_employees = sorted(employees, key=sort_key)
    
    # Write Employee Records
    for emp in sorted_employees:
        row_data = [
            emp["工号"],
            emp["姓名"],
            emp["部门"],
            emp["状态"]
        ]
        for dt in all_dates:
            row_data.append(emp["打卡数据"].get(dt, ""))
            
        ws.append(row_data)
        
    # Format and Style Headers
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border
    ws.row_dimensions[1].height = 28 # Generous height for header
        
    # Style Body Cells and Auto-adjust Row Heights
    for row_num in range(2, ws.max_row + 1):
        max_lines_in_row = 1
        
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=row_num, column=col_idx)
            cell.font = body_font
            cell.border = thin_border
            
            # Calculate maximum line height for this row based on multiline swipe records
            val_str = str(cell.value or "")
            lines = val_str.count('\n') + 1
            max_lines_in_row = max(max_lines_in_row, lines)
            
            # Alignments
            if col_idx in [1, 4]: # 工号 and 状态 (center)
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif col_idx in [2, 3]: # 姓名 and 部门 (left)
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            else: # Date Columns (center, for swipe times)
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                
            # Style Status Column specifically
            if col_idx == 4:
                if cell.value == "有打卡数据":
                    cell.fill = status_have_data_fill
                    cell.font = status_have_data_font
                elif cell.value == "无打卡数据":
                    cell.fill = status_no_data_fill
                    cell.font = status_no_data_font
                    
        # Apply Row Height dynamically
        ws.row_dimensions[row_num].height = max(20, max_lines_in_row * 16 + 4)
        
    # Auto-adjust Column Widths based on content lengths
    for col_idx in range(1, len(headers) + 1):
        max_len = 0
        for row_num in range(1, ws.max_row + 1):
            cell_val = ws.cell(row=row_num, column=col_idx).value
            cell_w = get_visual_width(cell_val)
            max_len = max(max_len, cell_w)
            
        col_letter = get_column_letter(col_idx)
        # Add safety margin
        ws.column_dimensions[col_letter].width = max(11, max_len + 3)
        
    # Save Workbook
    wb.save(output_path)
    print(f"Excel report saved successfully to: {output_path}")

def main():
    base_dir = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统"
    records_dir = os.path.join(base_dir, "6.18刷卡记录表")
    
    # 1. Processing the single test file requested by the user
    test_file = os.path.join(records_dir, "0_(6月)员工刷卡记录表(7)_测试.xls")
    test_output = os.path.join(base_dir, "测试文件考勤汇总表.xlsx")
    
    print("=== TASK 1: Processing Single Test File ===")
    test_emps, test_dates = parse_excel_file(test_file)
    if test_emps:
        # We need to map parse_excel_file's format to match merge_records' outputs
        # To run standard write_to_excel on single file, we need formatting
        formatted_test_emps = []
        for emp in test_emps:
            cleaned_records = {}
            has_data = False
            for dt in test_dates:
                times = emp["打卡数据"].get(dt, [])
                unique_times = sorted(list(set(times)))
                if unique_times:
                    has_data = True
                    cleaned_records[dt] = "\n".join(unique_times)
                else:
                    cleaned_records[dt] = ""
            status = "有打卡数据" if has_data else "无打卡数据"
            formatted_test_emps.append({
                "工号": emp["工号"],
                "姓名": emp["姓名"],
                "部门": emp["部门"],
                "状态": status,
                "打卡数据": cleaned_records
            })
            
        write_to_excel(formatted_test_emps, test_dates, test_output)
    else:
        print("Failed to process test file.")
        
    # 2. Processing all files in the folder (multi-file merge)
    print("\n=== TASK 2: Merging All Files in the Folder ===")
    all_files = []
    for fn in sorted(os.listdir(records_dir)):
        if fn.endswith(".xls") and not fn.startswith("~$"):
            all_files.append(os.path.join(records_dir, fn))
            
    if all_files:
        merged_emps, merged_dates = merge_records(all_files)
        merged_output = os.path.join(base_dir, "考勤汇总表_合并版.xlsx")
        write_to_excel(merged_emps, merged_dates, merged_output)
    else:
        print("No files found to merge.")

if __name__ == "__main__":
    main()
