import xlrd

def verify():
    # Load employee list (source of hours)
    rb_list = xlrd.open_workbook("/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.27 工资记录文件/员工名单.xls")
    sheet_list = rb_list.sheet_by_index(0)
    
    # Map gh -> list of hours
    # G列 (index 6) to AK列 (index 36)
    list_emps = {}
    for r in range(1, sheet_list.nrows):
        vals = sheet_list.row_values(r)
        if len(vals) < 37:
            continue
        gh_val = vals[3]
        if isinstance(gh_val, float):
            gh = str(int(gh_val))
        else:
            gh = str(gh_val).strip()
            if gh.endswith(".0"):
                gh = gh[:-2]
        
        hours = {}
        for day_idx, day_num in enumerate([16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15]):
            val = vals[6 + day_idx]
            if val != "" and val is not None:
                hours[day_num] = float(val)
        list_emps[gh] = hours

    # Load attendance sheet (source of original card records)
    rb_att = xlrd.open_workbook("/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.27 工资记录文件/员工刷卡记录表xls.xls", formatting_info=True)
    sheet_att = rb_att.sheet_by_name("员工刷卡记录表")
    
    # Traverse blocks in attendance sheet
    # We find employees in attendance sheet, match with list_emps, and print hour -> card records mapping
    r = 0
    records_map = {} # hour -> list of (am_text, pm_text)
    
    while r < sheet_att.nrows:
        row_vals = sheet_att.row_values(r)
        is_emp = False
        gh = ""
        for c in range(len(row_vals)):
            if str(row_vals[c]).strip() == "工号：":
                is_emp = True
                gh_cell = row_vals[c+1]
                if isinstance(gh_cell, float):
                    gh = str(int(gh_cell))
                else:
                    gh = str(gh_cell).strip()
                    if gh.endswith(".0"):
                        gh = gh[:-2]
                break
        
        if is_emp:
            # Determine block rows
            # Find next employee block or sheet end
            next_r = r + 1
            while next_r < sheet_att.nrows:
                next_vals = sheet_att.row_values(next_r)
                is_next = False
                for c in range(len(next_vals)):
                    if str(next_vals[c]).strip() == "工号：":
                        is_next = True
                        break
                if is_next:
                    break
                next_r += 1
                
            block_size = next_r - r
            
            # If the employee is in our list_emps
            if gh in list_emps:
                hours_dict = list_emps[gh]
                
                # Check rows structure
                # Normally, Row r+1 is dates, Row r+2 is AM, Row r+3 is PM (if block_size >= 3)
                date_row = r + 1
                am_row = r + 2
                pm_row = r + 3 if block_size >= 4 else None
                
                # We need to map dates columns (B列 to AF列, index 1 to 31)
                # B列 index 1 corresponds to 16
                date_cols = sheet_att.row_values(date_row)[1:32]
                for col_offset, d_val in enumerate(date_cols):
                    if not d_val:
                        continue
                    try:
                        day_num = int(float(d_val))
                    except ValueError:
                        continue
                        
                    # Get hour for this day
                    hour_val = hours_dict.get(day_num)
                    if hour_val is not None:
                        col_idx = 1 + col_offset
                        am_val = sheet_att.cell_value(am_row, col_idx).strip() if am_row < sheet_att.nrows else ""
                        pm_val = sheet_att.cell_value(pm_row, col_idx).strip() if pm_row and pm_row < sheet_att.nrows else ""
                        
                        if am_val or pm_val:
                            if hour_val not in records_map:
                                records_map[hour_val] = []
                            records_map[hour_val].append((am_val, pm_val))
            r = next_r
        else:
            r += 1

    # Print sample records for each hour
    print("Mapped hours to existing check-in records:")
    for h in sorted(records_map.keys()):
        samples = records_map[h][:5]
        print(f"\nHour {h}: total matched = {len(records_map[h])}")
        for idx, s in enumerate(samples):
            # Format text
            am_s = s[0].replace('\n', ' / ')
            pm_s = s[1].replace('\n', ' / ')
            print(f"  Sample {idx+1}: AM = [{am_s}], PM = [{pm_s}]")

if __name__ == "__main__":
    verify()
