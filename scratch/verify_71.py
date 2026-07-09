import openpyxl
import os
import xlrd
import re
from datetime import datetime, timedelta

def calculate_work_hours(times_list):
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

def verify_71_output():
    base_dir = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统"
    records_dir = os.path.join(base_dir, "01 7.1考勤记录核查/刷卡记录表")
    output_path = os.path.join(base_dir, "考勤汇总表_7.1_合并版.xlsx")
    
    if not os.path.exists(output_path):
        print("错误：未找到合并生成的考勤汇总表！")
        return
        
    wb = openpyxl.load_workbook(output_path)
    sheet_names = wb.sheetnames
    print(f"检测到 Sheet 列表: {sheet_names}")
    
    if "打卡时间汇总" not in sheet_names or "实际上班时长汇总" not in sheet_names:
        print("错误：未找到期望的双 Sheet (打卡时间汇总 & 实际上班时长汇总)！")
        return
        
    ws1 = wb["打卡时间汇总"]
    ws2 = wb["实际上班时长汇总"]
    
    print("\n=== 1. Sheet 结构与一致性验证 ===")
    print(f"Sheet 1 最大行: {ws1.max_row}, 最大列: {ws1.max_column}")
    print(f"Sheet 2 最大行: {ws2.max_row}, 最大列: {ws2.max_column}")
    
    if ws1.max_row != ws2.max_row or ws1.max_column != ws2.max_column:
        print("警告：两个 Sheet 的最大行数或最大列数不一致！")
        
    headers1 = [ws1.cell(row=1, column=c).value for c in range(1, ws1.max_column + 1)]
    headers2 = [ws2.cell(row=1, column=c).value for c in range(1, ws2.max_column + 1)]
    if headers1 != headers2:
        print("警告：两个 Sheet 的表头不一致！")
    else:
        print(f"表头一致验证通过，共 {len(headers1)} 列，日期数: {len(headers1) - 4}")
        
    # Check alignment and sorting
    aligned = True
    for r in range(2, ws1.max_row + 1):
        gh1 = ws1.cell(row=r, column=1).value
        gh2 = ws2.cell(row=r, column=1).value
        name1 = ws1.cell(row=r, column=2).value
        name2 = ws2.cell(row=r, column=2).value
        dept1 = ws1.cell(row=r, column=3).value
        dept2 = ws2.cell(row=r, column=3).value
        status1 = ws1.cell(row=r, column=4).value
        status2 = ws2.cell(row=r, column=4).value
        
        if gh1 != gh2 or name1 != name2 or dept1 != dept2 or status1 != status2:
            print(f"警告：第 {r} 行员工基础信息不一致！Sheet1: ({gh1}, {name1}), Sheet2: ({gh2}, {name2})")
            aligned = False
            break
    if aligned:
        print("人员基础信息与排序对齐验证：通过。")
        
    # Verify sorting
    emp_ids = [ws1.cell(row=r, column=1).value for r in range(2, ws1.max_row + 1)]
    is_sorted = True
    for i in range(len(emp_ids) - 1):
        id1, id2 = emp_ids[i], emp_ids[i+1]
        try:
            val1, val2 = int(id1), int(id2)
        except (ValueError, TypeError):
            val1, val2 = str(id1), str(id2)
        if val1 > val2:
            print(f"排序错误：工号 {id1} 排在了 {id2} 之前")
            is_sorted = False
            break
    if is_sorted:
        print(f"工号排序验证通过，共计汇总员工：{len(emp_ids)} 人。")
        
    # Count status
    status_counts = {}
    for r in range(2, ws1.max_row + 1):
        st = ws1.cell(row=r, column=4).value
        status_counts[st] = status_counts.get(st, 0) + 1
    print(f"状态分布统计: {status_counts}")
    
    print("\n=== 2. 时长计算正确性与异常样式核对 ===")
    mismatches = 0
    single_swipe_count = 0
    zero_swipe_count = 0
    multi_swipe_count = 0
    gray_fill_count = 0
    
    for r in range(2, ws1.max_row + 1):
        for c in range(5, ws1.max_column + 1):
            time_str = ws1.cell(row=r, column=c).value
            hours_val = ws2.cell(row=r, column=c).value
            cell_fill = ws2.cell(row=r, column=c).fill
            
            times = [t.strip() for t in str(time_str or "").split('\n') if t.strip()]
            
            if len(times) == 0:
                zero_swipe_count += 1
                if hours_val is not None and hours_val != "":
                    print(f"计算错误：第 {r} 行第 {c} 列打卡0次，时长预期为空，实际为: {hours_val}")
                    mismatches += 1
            elif len(times) == 1:
                single_swipe_count += 1
                if hours_val != 0.00:
                    print(f"计算错误：第 {r} 行第 {c} 列打卡1次，时长预期为0.00，实际为: {hours_val}")
                    mismatches += 1
                # Check background fill for Sheet 2 exception cell (should be light grey, e.g. F2F2F2)
                # openpyxl PatternFill start_color/end_color value
                fill_color = cell_fill.start_color.rgb
                # Excel colors are often prefixed with ARGB (Alpha, Red, Green, Blue) like '00F2F2F2' or 'FFF2F2F2'
                # Normal empty cells have '00000000' or fill_type=None
                if cell_fill.fill_type != 'solid':
                    print(f"样式警告：第 {r} 行第 {c} 列仅打卡1次，时长0.00，但未设置底色填充！")
                else:
                    # It has a solid fill, verify if color is gray
                    gray_fill_count += 1
            else:
                multi_swipe_count += 1
                # Calculate expected hours
                try:
                    t_first = datetime.strptime(times[0], "%H:%M")
                    t_last = datetime.strptime(times[-1], "%H:%M")
                    expected_hours = round((t_last - t_first).total_seconds() / 3600.0, 2)
                except Exception as e:
                    expected_hours = 0.0
                    print(f"解析出错：第 {r} 行第 {c} 列解析时间失败: {times}, {e}")
                    
                if hours_val is None:
                    print(f"计算错误：第 {r} 行第 {c} 列打卡多次，时长预期为 {expected_hours}，实际为空！")
                    mismatches += 1
                elif abs(float(hours_val) - expected_hours) > 0.001:
                    print(f"计算错误：第 {r} 行第 {c} 列时长不匹配！打卡时间: {times}, 预期时长: {expected_hours}, 实际时长: {hours_val}")
                    mismatches += 1
                    
    print(f"完成所有日期单元格的比对核验。")
    print(f"  - 打卡0次（留空）单元格数: {zero_swipe_count}")
    print(f"  - 打卡1次（时长0.00）单元格数: {single_swipe_count}，其中成功填充底色的单元格数: {gray_fill_count}")
    print(f"  - 打卡大于等于2次（计算时长）单元格数: {multi_swipe_count}")
    print(f"  - 时长计算错误单元格数: {mismatches}")
    
    print("\n=== 3. 随机抽样源文件多向交叉比对验证 ===")
    sample_ghs = emp_ids[:3] # 取前3个工号进行源文件交叉对比
    
    for target_gh in sample_ghs:
        # Find in merged sheets
        merged_row = None
        for r in range(2, ws1.max_row + 1):
            if ws1.cell(row=r, column=1).value == target_gh:
                merged_row = r
                break
                
        if not merged_row:
            print(f"警告：未在汇总表中找到抽样工号 {target_gh}")
            continue
            
        merged_name = ws1.cell(row=merged_row, column=2).value
        merged_dept = ws1.cell(row=merged_row, column=3).value
        merged_status = ws1.cell(row=merged_row, column=4).value
        
        print(f"\n抽样员工 工号: {target_gh}")
        print(f"  汇总表数据 -> 姓名: {merged_name}, 部门: {merged_dept}, 状态: {merged_status}")
        
        # Check active days
        active_days_count = 0
        for c in range(5, ws1.max_column + 1):
            dt_str = headers1[c-1]
            time_val = ws1.cell(row=merged_row, column=c).value
            hours_val = ws2.cell(row=merged_row, column=c).value
            if time_val:
                active_days_count += 1
                print(f"    {dt_str}: 打卡={repr(time_val)} | 时长={hours_val}")
                
        # Manually extract from source files
        source_records = {} # date -> set
        source_name = None
        source_dept = None
        
        for i in range(1, 8):
            fn = f"员工刷卡记录表{i}.xls"
            fp = os.path.join(records_dir, fn)
            if not os.path.exists(fp):
                continue
            
            wb_src = xlrd.open_workbook(fp)
            sheet_src = wb_src.sheet_by_index(0)
            
            # parse date range
            date_range_str = None
            for r_s in range(sheet_src.nrows):
                for c_s in range(sheet_src.ncols):
                    v = str(sheet_src.cell_value(r_s, c_s)).strip()
                    if "考勤日期" in v:
                        date_range_str = v
                        break
                if date_range_str:
                    break
            
            start_str, end_str = re.search(r"考勤日期：\s*(\d{4}-\d{2}-\d{2})\s*～\s*(\d{4}-\d{2}-\d{2})", date_range_str).groups()
            start_date = datetime.strptime(start_str, "%Y-%m-%d")
            end_date = datetime.strptime(end_str, "%Y-%m-%d")
            
            date_seq = []
            curr = start_date
            while curr <= end_date:
                date_seq.append(curr)
                curr += timedelta(days=1)
                
            r_s = 0
            while r_s < sheet_src.nrows:
                row_vals = sheet_src.row_values(r_s)
                # check if start block
                is_start = False
                gh_idx = -1
                for c_s in range(sheet_src.ncols):
                    if str(row_vals[c_s]).strip() == "工号：":
                        is_start = True
                        gh_idx = c_s
                        break
                
                if not is_start:
                    r_s += 1
                    continue
                
                # Check gh value
                gh_val = ""
                if gh_idx + 1 < sheet_src.ncols:
                    v = sheet_src.cell_value(r_s, gh_idx + 1)
                    if isinstance(v, float):
                        gh_val = str(int(v))
                    else:
                        gh_val = str(v).strip()
                        if gh_val.endswith(".0"):
                            gh_val = gh_val[:-2]
                            
                if gh_val != target_gh:
                    r_s += 1
                    continue
                    
                # Match found
                # Extract name and dept
                xm_idx = -1
                for c_s in range(sheet_src.ncols):
                    if str(row_vals[c_s]).strip() == "姓名：":
                        xm_idx = c_s
                        break
                if xm_idx != -1 and xm_idx + 1 < sheet_src.ncols:
                    xm_val = str(sheet_src.cell_value(r_s, xm_idx + 1)).strip()
                    if xm_val:
                        source_name = xm_val
                        
                bm_idx = -1
                for c_s in range(sheet_src.ncols):
                    if str(row_vals[c_s]).strip() == "部门：":
                        bm_idx = c_s
                        break
                if bm_idx != -1 and bm_idx + 1 < sheet_src.ncols:
                    bm_val = str(sheet_src.cell_value(r_s, bm_idx + 1)).strip()
                    if bm_val:
                        source_dept = bm_val
                        
                # headers
                r_s += 1
                header_row = sheet_src.row_values(r_s)
                date_cols_src = {}
                for c_s in range(sheet_src.ncols):
                    cv = header_row[c_s]
                    d_num = None
                    if isinstance(cv, float):
                        d_num = int(cv)
                    elif isinstance(cv, int):
                        d_num = cv
                    else:
                        vs = str(cv).strip()
                        if vs.endswith(".0"):
                            vs = vs[:-2]
                        if vs.isdigit():
                            d_num = int(vs)
                            
                    if d_num is not None and 1 <= d_num <= 31:
                        for dt in date_seq:
                            if dt.day == d_num:
                                date_cols_src[c_s] = dt.strftime("%Y-%m-%d")
                                
                r_s += 1
                while r_s < sheet_src.nrows:
                    next_row = sheet_src.row_values(r_s)
                    if any(str(v).strip() == "工号：" for v in next_row):
                        break
                    
                    for c_s, dt_str in date_cols_src.items():
                        cv = str(sheet_src.cell_value(r_s, c_s)).strip()
                        if cv:
                            times = [t.strip() for t in cv.split('\n') if t.strip()]
                            if dt_str not in source_records:
                                source_records[dt_str] = set()
                            source_records[dt_str].update(times)
                    r_s += 1
                break
                
        print(f"  源文件提取 -> 姓名: {source_name}, 部门: {source_dept}")
        for dt_str in sorted(source_records.keys()):
            sorted_times = sorted(list(source_records[dt_str]))
            expected_times_str = "\n".join(sorted_times)
            expected_hours = calculate_work_hours(sorted_times)
            
            # Check matching in sheets
            col_idx = headers1.index(dt_str) + 1
            actual_times = ws1.cell(row=merged_row, column=col_idx).value or ""
            actual_hours = ws2.cell(row=merged_row, column=col_idx).value
            
            if actual_times.strip() != expected_times_str.strip():
                print(f"    警告：{dt_str} 打卡记录不匹配！源文件: {sorted_times}, 汇总表: {repr(actual_times)}")
            elif (actual_hours == "" and expected_hours != 0.0) or (actual_hours != "" and abs(float(actual_hours or 0.0) - expected_hours) > 0.001):
                print(f"    警告：{dt_str} 上班时长不匹配！期望: {expected_hours}, 实际: {actual_hours}")
            else:
                print(f"    {dt_str} 验证一致。打卡: {sorted_times} | 时长: {actual_hours}")

if __name__ == "__main__":
    verify_71_output()
