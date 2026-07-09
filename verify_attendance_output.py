import xlrd
import sys

def parse_time(time_str):
    parts = time_str.split(":")
    return int(parts[0]) * 60 + int(parts[1])

def format_time(total_minutes):
    hours = (total_minutes // 60) % 24
    minutes = total_minutes % 60
    return f"{hours:02d}:{minutes:02d}"

def verify():
    list_path = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.27 工资记录文件/员工名单.xls"
    output_path = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.27 工资记录文件/员工刷卡记录表xls.xls"
    
    # 1. Load employee list (source of truth)
    rb_list = xlrd.open_workbook(list_path)
    sheet_list = rb_list.sheet_by_index(0)
    
    days_seq = [16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15]
    
    list_employees = []
    for r in range(1, sheet_list.nrows):
        vals = sheet_list.row_values(r)
        if len(vals) < 37:
            continue
        gh_cell = vals[3]
        if isinstance(gh_cell, float):
            gh = str(int(gh_cell))
        else:
            gh = str(gh_cell).strip()
            if gh.endswith(".0"):
                gh = gh[:-2]
        if not gh:
            continue
        xm = str(vals[1]).strip()
        bm = str(vals[5]).strip()
        
        hours_dict = {}
        for idx, day in enumerate(days_seq):
            h_val = vals[6 + idx]
            if h_val != "" and h_val is not None:
                hours_dict[day] = float(h_val)
        
        list_employees.append({
            "工号": gh,
            "姓名": xm,
            "部门": bm,
            "工时": hours_dict
        })
        
    print(f"Truth: {len(list_employees)} employees.")
    
    # 2. Load generated file
    rb_gen = xlrd.open_workbook(output_path, formatting_info=True)
    sheets = rb_gen.sheet_names()
    print("Sheets in output file:", sheets)
    if "员工刷卡记录表" not in sheets or "YRC名单" not in sheets:
        print("ERROR: Sheets mismatch! Needs '员工刷卡记录表' and 'YRC名单'.")
        sys.exit(1)
        
    sheet_gen = rb_gen.sheet_by_name("员工刷卡记录表")
    print(f"Total rows in generated sheet: {sheet_gen.nrows}")
    if sheet_gen.nrows != 360:
        print(f"ERROR: Expected 360 rows, but got {sheet_gen.nrows}!")
        sys.exit(1)
        
    # Check merged cells
    print("Merged cells in output sheet:", sheet_gen.merged_cells)
    if len(sheet_gen.merged_cells) != 1:
        print(f"WARNING: Merged cells count is {len(sheet_gen.merged_cells)}, expected 1!")
    else:
        rlo, rhi, clo, chi = sheet_gen.merged_cells[0]
        if rlo != 0 or rhi != 4 or clo != 8 or chi != 24:
            print(f"WARNING: Merged cell coordinate mismatch: {sheet_gen.merged_cells[0]}!")
            
    errors = 0
    warnings = 0
    
    for idx, emp in enumerate(list_employees):
        row_idx = 4 + idx * 4
        
        # Check Info Row values
        gh_gen = str(sheet_gen.cell_value(row_idx, 5)).strip()
        if gh_gen.endswith(".0"):
            gh_gen = gh_gen[:-2]
        xm_gen = str(sheet_gen.cell_value(row_idx, 11)).strip()
        bm_gen = str(sheet_gen.cell_value(row_idx, 23)).strip()
        
        if gh_gen != emp["工号"]:
            print(f"ERROR: Emp {idx+1} ID mismatch! Expected {emp['工号']}, got {gh_gen} at row {row_idx+1}.")
            errors += 1
        if xm_gen != emp["姓名"]:
            print(f"ERROR: Emp {idx+1} Name mismatch! Expected {emp['姓名']}, got {xm_gen} at row {row_idx+1}.")
            errors += 1
        if bm_gen != emp["部门"]:
            print(f"ERROR: Emp {idx+1} Dept mismatch! Expected {emp['部门']}, got {bm_gen} at row {row_idx+1}.")
            errors += 1
            
        # Check Dates Row
        for day_offset, expected_day in enumerate(days_seq):
            col_idx = 1 + day_offset
            day_gen_val = sheet_gen.cell_value(row_idx + 1, col_idx)
            try:
                day_gen = int(float(day_gen_val))
            except ValueError:
                day_gen = None
            if day_gen != expected_day:
                print(f"ERROR: Emp {idx+1} Date mismatch at Col {col_idx}! Expected {expected_day}, got {day_gen_val} at row {row_idx+2}.")
                errors += 1
                
        # Check Attendance Swipe Row (AM and PM)
        for day_offset, day in enumerate(days_seq):
            col_idx = 1 + day_offset
            hours = emp["工时"].get(day)
            
            am_cell_val = str(sheet_gen.cell_value(row_idx + 2, col_idx)).strip()
            pm_cell_val = str(sheet_gen.cell_value(row_idx + 3, col_idx)).strip()
            
            if hours is None or hours == 0:
                if am_cell_val != "":
                    print(f"ERROR: Emp {idx+1} (ID {emp['工号']}) has AM swipe [{am_cell_val}] but hour is empty for day {day} (row {row_idx+3}, col {col_idx})")
                    errors += 1
                if pm_cell_val != "":
                    print(f"ERROR: Emp {idx+1} (ID {emp['工号']}) has PM swipe [{pm_cell_val}] but hour is empty for day {day} (row {row_idx+4}, col {col_idx})")
                    errors += 1
            else:
                am_times = [t.strip() for t in am_cell_val.split("\n") if t.strip()]
                pm_times = [t.strip() for t in pm_cell_val.split("\n") if t.strip()]
                
                if len(am_times) != 2:
                    print(f"ERROR: Emp {idx+1} (ID {emp['工号']}) AM times length is {len(am_times)} (expected 2) for day {day} (row {row_idx+3}, col {col_idx}, text='{am_cell_val}')")
                    errors += 1
                if len(pm_times) != 2:
                    print(f"ERROR: Emp {idx+1} (ID {emp['工号']}) PM times length is {len(pm_times)} (expected 2) for day {day} (row {row_idx+4}, col {col_idx}, text='{pm_cell_val}')")
                    errors += 1
                    
                if len(am_times) == 2 and len(pm_times) == 2:
                    t1, t2 = am_times
                    t3, t4 = pm_times
                    
                    try:
                        m1 = parse_time(t1)
                        m2 = parse_time(t2)
                        m3 = parse_time(t3)
                        m4 = parse_time(t4)
                        
                        # Handle cross-day shift for PM end (T4)
                        # e.g., if hours is 18, theory_end is 18:00 + 10 hours = 04:00 (next day).
                        # In this case, m4 will be smaller than m3 (e.g. 4*60+30 = 270 < 13*60+30 = 810).
                        # If hours >= 12 and m4 < m3, we treat m4 as next day (+ 24*60)
                        if hours >= 12 and m4 < m3:
                            m4 += 24 * 60
                            
                        # Check time ranges
                        # T1: 05:20 ~ 05:40
                        if not (5*60 + 20 <= m1 <= 5*60 + 40):
                            print(f"WARNING: T1 [{t1}] out of range (05:20-05:40) for Emp {idx+1} day {day}")
                            warnings += 1
                        # T2: 12:20 ~ 12:40
                        if not (12*60 + 20 <= m2 <= 12*60 + 40):
                            print(f"WARNING: T2 [{t2}] out of range (12:20-12:40) for Emp {idx+1} day {day}")
                            warnings += 1
                        # T3: 13:20 ~ 13:40
                        if not (13*60 + 20 <= m3 <= 13*60 + 40):
                            print(f"WARNING: T3 [{t3}] out of range (13:20-13:40) for Emp {idx+1} day {day}")
                            warnings += 1
                        
                        # T4 check: H hours theory is 18:00 + (H-8)*60. Actual is +20~40.
                        theory_end = 18 * 60 + int((hours - 8.0) * 60)
                        lower_bound = theory_end + 20
                        upper_bound = theory_end + 40
                        
                        if m4 <= m3:
                            print(f"ERROR: Time logic error! T4 [{t4}] <= T3 [{t3}] for Emp {idx+1} day {day}")
                            errors += 1
                        else:
                            # Verify if it fits the formula or fallback
                            if theory_end + 20 > m3:  # Regular case: theory lower bound is after afternoon start
                                if not (lower_bound <= m4 <= upper_bound):
                                    print(f"WARNING: T4 [{t4}] out of formula range ({format_time(lower_bound)}-{format_time(upper_bound)}) for Emp {idx+1} day {day} (Hours={hours})")
                                    warnings += 1
                            else:  # Fallback case (adjusted to T3 + 15~30)
                                if not (m3 + 15 <= m4 <= m3 + 30):
                                    print(f"ERROR: Adjusted T4 [{t4}] not in range T3+15~30 for Emp {idx+1} day {day} (T3={format_time(m3)})")
                                    errors += 1
                                    
                        # Order check
                        if not (m1 < m2 < m3 < m4):
                            print(f"ERROR: Time order error! {t1} < {t2} < {t3} < {t4} is invalid for Emp {idx+1} day {day} (Minutes: {m1} < {m2} < {m3} < {m4})")
                            errors += 1
                                    
                    except Exception as ex:
                        print(f"ERROR: Parsing time failed for Emp {idx+1} day {day}: {ex}")
                        errors += 1
                        
    print(f"\nVerification finished: {errors} Errors, {warnings} Warnings.")
    if errors > 0:
        print("Status: FAILED")
        sys.exit(1)
    else:
        print("Status: SUCCESS")
        sys.exit(0)

if __name__ == "__main__":
    verify()
