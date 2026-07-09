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
                cleaned_records[dt_str] = sorted_times
            else:
                cleaned_records[dt_str] = []
                
        status = "有打卡数据" if has_data else "无打卡数据"
        
        final_employees.append({
            "工号": gh,
            "姓名": emp["姓名"],
            "部门": emp["部门"],
            "状态": status,
            "打卡数据": cleaned_records
        })
        
    return final_employees, sorted_dates

def calculate_work_hours(times_list):
    """
    Calculate work hours based on the earliest and latest swipe times.
    If less than 2 swipe records, return 0.0.
    """
    if len(times_list) < 2:
        return 0.0
    
    t_start_str = times_list[0]
    t_end_str = times_list[-1]
    
    try:
        t_start = datetime.strptime(t_start_str, "%H:%M")
        t_end = datetime.strptime(t_end_str, "%H:%M")
        delta = t_end - t_start
        hours = delta.total_seconds() / 3600.0
        return round(hours, 2)
    except Exception:
        return 0.0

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

def write_double_sheets(employees, all_dates, output_path):
    """
    Write the merged employee data to two sheets:
    Sheet 1: 打卡时间汇总
    Sheet 2: 实际上班时长汇总
    """
    wb = openpyxl.Workbook()
    
    # ------------------ Sheet 1: 打卡时间汇总 ------------------
    ws1 = wb.active
    ws1.title = "打卡时间汇总"
    
    # ------------------ Sheet 2: 实际上班时长汇总 ------------------
    ws2 = wb.create_sheet("实际上班时长汇总")
    
    sheets = [ws1, ws2]
    
    # Headers
    headers = ["工号", "姓名", "部门", "状态"] + all_dates
    for ws in sheets:
        ws.views.sheetView[0].showGridLines = True
        ws.append(headers)
        
    # Styles Definition
    header_font = Font(name="Microsoft YaHei", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid") # Deep steel blue
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    
    body_font = Font(name="Microsoft YaHei", size=10, color="000000")
    
    # Status styling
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
    
    # Exception highlight for Sheet 2 (only 1 swipe record -> 0.00 hours)
    exception_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid") # Light Grey
    
    # Sort Employees by Employee ID (numerical if possible, else alphabetical)
    def sort_key(emp):
        emp_id = emp["工号"]
        try:
            return (0, int(emp_id))
        except ValueError:
            return (1, emp_id)
            
    sorted_employees = sorted(employees, key=sort_key)
    
    # Write Row Data
    for emp in sorted_employees:
        # Sheet 1 row data (times joined by \n)
        row1_data = [emp["工号"], emp["姓名"], emp["部门"], emp["状态"]]
        # Sheet 2 row data (hours calculated, or blank if no swipes)
        row2_data = [emp["工号"], emp["姓名"], emp["部门"], emp["状态"]]
        
        for dt in all_dates:
            times = emp["打卡数据"].get(dt, [])
            # Sheet 1 raw times
            if times:
                row1_data.append("\n".join(times))
            else:
                row1_data.append("")
                
            # Sheet 2 work hours
            if not times:
                row2_data.append("") # Keep blank if no swipes
            else:
                hours = calculate_work_hours(times)
                row2_data.append(hours)
                
        ws1.append(row1_data)
        ws2.append(row2_data)
        
    # Format sheets
    for ws_idx, ws in enumerate(sheets):
        is_sheet_hours = (ws_idx == 1) # True for Sheet 2
        
        # 1. Format headers
        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
            cell.border = thin_border
        ws.row_dimensions[1].height = 28
        
        # 2. Format body cells
        for row_num in range(2, ws.max_row + 1):
            max_lines_in_row = 1
            
            for col_idx in range(1, len(headers) + 1):
                cell = ws.cell(row=row_num, column=col_idx)
                cell.font = body_font
                cell.border = thin_border
                
                # Check status styling
                if col_idx == 4:
                    if cell.value == "有打卡数据":
                        cell.fill = status_have_data_fill
                        cell.font = status_have_data_font
                    elif cell.value == "无打卡数据":
                        cell.fill = status_no_data_fill
                        cell.font = status_no_data_font
                
                # Alignments
                if col_idx in [1, 4]: # 工号, 状态
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                elif col_idx in [2, 3]: # 姓名, 部门
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                else: # Date columns
                    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                    
                    if is_sheet_hours:
                        # Work hours sheet specific: Format numbers and exception backgrounds
                        val = cell.value
                        if val == 0.00:
                            # Day has swipes but work hours is 0.00 (means exactly 1 swipe record)
                            cell.fill = exception_fill
                        if isinstance(val, (int, float)):
                            cell.number_format = '0.00'
                    else:
                        # Raw swipe times sheet specific: track max multiline
                        val_str = str(cell.value or "")
                        lines = val_str.count('\n') + 1
                        max_lines_in_row = max(max_lines_in_row, lines)
                        
            # Apply row height dynamically for Sheet 1
            if not is_sheet_hours:
                ws.row_dimensions[row_num].height = max(20, max_lines_in_row * 16 + 4)
            else:
                ws.row_dimensions[row_num].height = 20 # Constant height for hours sheet
                
        # 3. Auto-adjust Column Widths based on contents
        for col_idx in range(1, len(headers) + 1):
            max_len = 0
            for row_num in range(1, ws.max_row + 1):
                cell_val = ws.cell(row=row_num, column=col_idx).value
                # If it's a float, represent it as 0.00 string for visual length calc
                if isinstance(cell_val, float):
                    val_str = f"{cell_val:.2f}"
                else:
                    val_str = str(cell_val or "")
                cell_w = get_visual_width(val_str)
                max_len = max(max_len, cell_w)
                
            col_letter = get_column_letter(col_idx)
            ws.column_dimensions[col_letter].width = max(11, max_len + 3)
            
    # Save Workbook
    wb.save(output_path)
    print(f"Excel report with double sheets saved successfully to: {output_path}")

def main():
    base_dir = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统"
    records_dir = os.path.join(base_dir, "01 7.1考勤记录核查/刷卡记录表")
    
    # 显式且严格指定 1 到 7 份表格，以防出现其他无关表格干扰
    all_files = []
    for i in range(1, 8):
        fn = f"员工刷卡记录表{i}.xls"
        fp = os.path.join(records_dir, fn)
        if os.path.exists(fp):
            all_files.append(fp)
        else:
            print(f"警告：未找到文件 {fn}")
            
    if not all_files:
        print("错误：未找到任何需要合并的刷卡记录表！")
        return
        
    print(f"开始解析合并 1 至 7 号刷卡记录表（共 {len(all_files)} 个文件）...")
    merged_emps, merged_dates = merge_records(all_files)
    
    # 最终输出宽表到根目录
    output_path = os.path.join(base_dir, "考勤汇总表_7.1_合并版.xlsx")
    write_double_sheets(merged_emps, merged_dates, output_path)
    print("全部合并与时长计算工作已完成！")

if __name__ == "__main__":
    main()
