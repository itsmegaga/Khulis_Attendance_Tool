import os
import copy
import random
import xlrd
import xlwt
from xlutils.filter import XLRDReader, XLWTWriter, process

def get_wrap_style(style):
    new_style = copy.deepcopy(style)
    new_style.alignment.wrap = 1
    return new_style

def format_time(total_minutes):
    hours = (total_minutes // 60) % 24
    minutes = total_minutes % 60
    return f"{hours:02d}:{minutes:02d}"

def generate_swipe_times(hours):
    # 1. AM start (05:20 ~ 05:40)
    t1_min = 5 * 60 + random.randint(20, 40)
    # 2. AM end (12:20 ~ 12:40)
    t2_min = 12 * 60 + random.randint(20, 40)
    # 3. PM start (14:20 ~ 14:40)
    t3_min = 14 * 60 + random.randint(20, 40)
    # 4. PM end: 19:00 + (hours - 10) hours + (20 ~ 40) mins
    theory_end_min = 19 * 60 + int((hours - 10.0) * 60)
    t4_min = theory_end_min + random.randint(20, 40)
    
    # Logic check: Ensure T4 is at least 15-30 minutes after T3
    if t4_min < t3_min + 15:
        t4_min = t3_min + random.randint(15, 30)
        
    return format_time(t1_min), format_time(t2_min), format_time(t3_min), format_time(t4_min)

def main():
    base_dir = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统"
    list_path = os.path.join(base_dir, "6.27 工资记录文件/员工名单.xls")
    template_path = os.path.join(base_dir, "6.27 工资记录文件/员工刷卡记录表xls.xls")
    
    print("Step 1: Reading employee list and hours...")
    rb_list = xlrd.open_workbook(list_path)
    sheet_list = rb_list.sheet_by_index(0)
    
    # The columns from G to AK correspond to days 16..31, 1..15
    days_seq = [16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15]
    
    employees = []
    # Row index 0 is header. Data starts from index 1.
    for r in range(1, sheet_list.nrows):
        vals = sheet_list.row_values(r)
        if len(vals) < 37:
            continue
        
        # 工号 D列 (index 3)
        gh_cell = vals[3]
        if isinstance(gh_cell, float):
            gh = str(int(gh_cell))
        else:
            gh = str(gh_cell).strip()
            if gh.endswith(".0"):
                gh = gh[:-2]
        
        if not gh:
            continue
            
        # 姓名 B列 (index 1)
        xm = str(vals[1]).strip()
        # 部门 F列 (index 5)
        bm = str(vals[5]).strip()
        
        # Hours: G列 (index 6) to AK列 (index 36)
        hours_dict = {}
        for idx, day in enumerate(days_seq):
            h_val = vals[6 + idx]
            if h_val != "" and h_val is not None:
                try:
                    hours_dict[day] = float(h_val)
                except ValueError:
                    pass
        
        employees.append({
            "工号": gh,
            "姓名": xm,
            "部门": bm,
            "工时": hours_dict
        })
        
    print(f"Loaded {len(employees)} employees from list.")
    
    print("\nStep 2: Processing target template and copying styles...")
    rb_temp = xlrd.open_workbook(os.path.join(base_dir, "6.27 工资记录文件/员工刷卡记录表xls_backup.xls"), formatting_info=True)
    sheet_temp = rb_temp.sheet_by_name("员工刷卡记录表")
    
    # Use XLWTWriter to map styles
    writer = XLWTWriter()
    process(XLRDReader(rb_temp, 'unknown.xls'), writer)
    wb_target = writer.output[0][1]
    style_list = writer.style_list
    w_sheet = wb_target.get_sheet(0)
    
    # Find the representative 4-row block for styles (already verified starting at row 97 / index 96)
    # Row indices: 96, 97, 98, 99
    rep_start = 96
    info_styles = [style_list[sheet_temp.cell(rep_start, c).xf_index] for c in range(sheet_temp.ncols)]
    date_styles = [style_list[sheet_temp.cell(rep_start+1, c).xf_index] for c in range(sheet_temp.ncols)]
    am_styles = [style_list[sheet_temp.cell(rep_start+2, c).xf_index] for c in range(sheet_temp.ncols)]
    pm_styles = [style_list[sheet_temp.cell(rep_start+3, c).xf_index] for c in range(sheet_temp.ncols)]
    
    # Heights
    info_height = sheet_temp.rowinfo_map[rep_start].height if rep_start in sheet_temp.rowinfo_map else 450
    date_height = sheet_temp.rowinfo_map[rep_start+1].height if (rep_start+1) in sheet_temp.rowinfo_map else 450
    am_height = sheet_temp.rowinfo_map[rep_start+2].height if (rep_start+2) in sheet_temp.rowinfo_map else 450
    pm_height = sheet_temp.rowinfo_map[rep_start+3].height if (rep_start+3) in sheet_temp.rowinfo_map else 450
    
    # Clear original sheet row content
    w_sheet.rows.clear()
    
    print("Step 2.5: Cloning column properties and styles from template...")
    for col_idx in sorted(sheet_temp.colinfo_map.keys()):
        cinfo = sheet_temp.colinfo_map[col_idx]
        w_col = w_sheet.col(col_idx)
        w_col.width = cinfo.width
        w_col.hidden = cinfo.hidden
        if cinfo.xf_index < len(style_list):
            w_col.set_style(style_list[cinfo.xf_index])
            
    print("Step 3: Writing大标题(Row 0-3)...")
    for r in range(4):
        # Set row height
        w_row = w_sheet.row(r)
        if r in sheet_temp.rowinfo_map:
            w_row.height = sheet_temp.rowinfo_map[r].height
            w_row.height_mismatch = True
            
        for c in range(sheet_temp.ncols):
            val = sheet_temp.cell_value(r, c)
            xf_idx = sheet_temp.cell(r, c).xf_index
            w_sheet.write(r, c, val, style_list[xf_idx])
            
    print("Step 4: Writing employees attendance data...")
    curr_row = 4
    for idx, emp in enumerate(employees):
        # 1. Info Row
        r_info = w_sheet.row(curr_row)
        r_info.height = info_height
        r_info.height_mismatch = True
        # Fill cells with default styles
        for c in range(sheet_temp.ncols):
            w_sheet.write(curr_row, c, "", info_styles[c])
        # Write specific values
        w_sheet.write(curr_row, 4, "工号：", info_styles[4])
        w_sheet.write(curr_row, 5, emp["工号"], info_styles[5])
        w_sheet.write(curr_row, 10, "姓名：", info_styles[10])
        w_sheet.write(curr_row, 11, emp["姓名"], info_styles[11])
        w_sheet.write(curr_row, 22, "部门：", info_styles[22])
        w_sheet.write(curr_row, 23, emp["部门"], info_styles[23])
        
        # 2. Date Row
        r_date = w_sheet.row(curr_row + 1)
        r_date.height = date_height
        r_date.height_mismatch = True
        for c in range(sheet_temp.ncols):
            w_sheet.write(curr_row + 1, c, "", date_styles[c])
        # Write 31 days sequence
        for day_offset, day in enumerate(days_seq):
            col_idx = 1 + day_offset # B列 is index 1
            w_sheet.write(curr_row + 1, col_idx, day, date_styles[col_idx])
            
        # 3. AM Swipe Row
        r_am = w_sheet.row(curr_row + 2)
        r_am.height = am_height
        r_am.height_mismatch = True
        for c in range(sheet_temp.ncols):
            w_sheet.write(curr_row + 2, c, "", am_styles[c])
            
        # 4. PM Swipe Row
        r_pm = w_sheet.row(curr_row + 3)
        r_pm.height = pm_height
        r_pm.height_mismatch = True
        for c in range(sheet_temp.ncols):
            w_sheet.write(curr_row + 3, c, "", pm_styles[c])
            
        # Generate Swipe Records
        for day_offset, day in enumerate(days_seq):
            col_idx = 1 + day_offset
            hours = emp["工时"].get(day)
            
            if hours is not None and hours > 0:
                t1, t2, t3, t4 = generate_swipe_times(hours)
                
                # Write AM cell (T1, T2)
                am_style = get_wrap_style(am_styles[col_idx])
                w_sheet.write(curr_row + 2, col_idx, f"{t1}\n{t2}", am_style)
                
                # Write PM cell (T3, T4)
                pm_style = get_wrap_style(pm_styles[col_idx])
                w_sheet.write(curr_row + 3, col_idx, f"{t3}\n{t4}", pm_style)
        
        curr_row += 4
        
    print(f"Total rows written: {curr_row}. Expected: 360.")
    
    # Save target workbook
    wb_target.save(template_path)
    print(f"Successfully saved and updated: {template_path}")

if __name__ == "__main__":
    main()
