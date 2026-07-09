import openpyxl
import os
import xlrd
import re
from datetime import datetime, timedelta

def verify_output():
    base_dir = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统"
    records_dir = os.path.join(base_dir, "6.18刷卡记录表")
    output_path = os.path.join(base_dir, "考勤汇总表_6.18_合并版.xlsx")
    
    if not os.path.exists(output_path):
        print("错误：未找到生成的汇总 Excel 文件！")
        return
        
    wb = openpyxl.load_workbook(output_path)
    ws = wb.active
    
    print("=== 1. 表格基本结构验证 ===")
    print(f"Sheet 标题: {ws.title}")
    print(f"最大行数: {ws.max_row}")
    print(f"最大列数: {ws.max_column}")
    
    headers = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
    print(f"表头内容: {headers}")
    
    # Check if dates are parsed correctly as YYYY-MM-DD
    date_cols = headers[4:]
    for d in date_cols:
        if not d or not len(d) == 10 or d[4] != '-' or d[7] != '-':
            print(f"警告：日期列标题格式似乎不正确：{d}")
            
    print("\n=== 2. 数据完整性与排序验证 ===")
    emp_ids = []
    has_empty_name = 0
    has_empty_dept = 0
    status_counts = {}
    
    for r in range(2, ws.max_row + 1):
        gh = ws.cell(row=r, column=1).value
        name = ws.cell(row=r, column=2).value
        dept = ws.cell(row=r, column=3).value
        status = ws.cell(row=r, column=4).value
        
        emp_ids.append(gh)
        if not name:
            has_empty_name += 1
        if not dept:
            has_empty_dept += 1
            
        status_counts[status] = status_counts.get(status, 0) + 1
        
    print(f"总员工数: {len(emp_ids)}")
    print(f"无姓名员工数: {has_empty_name}")
    print(f"无部门员工数: {has_empty_dept}")
    print(f"状态分布: {status_counts}")
    
    # Verify sorting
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
        print("工号排序验证通过：从小到大排序无误。")
        
    print("\n=== 3. 随机抽样一致性交叉比对验证 ===")
    # 动态抽取前 3 个员工进行交叉验证
    sample_ghs = emp_ids[:3]
    
    for target_gh in sample_ghs:
        # Find in merged excel
        merged_row = None
        for r in range(2, ws.max_row + 1):
            if ws.cell(row=r, column=1).value == target_gh:
                merged_row = r
                break
                
        if not merged_row:
            print(f"警告：合并表中未找到抽样工号 {target_gh}，可能没有该工号的记录。")
            continue
            
        # Get details from merged excel
        merged_name = ws.cell(row=merged_row, column=2).value
        merged_dept = ws.cell(row=merged_row, column=3).value
        merged_status = ws.cell(row=merged_row, column=4).value
        
        print(f"\n抽样员工 工号: {target_gh}")
        print(f"  合并表数据 -> 姓名: {merged_name}, 部门: {merged_dept}, 状态: {merged_status}")
        for c in range(5, ws.max_column + 1):
            date_str = headers[c-1]
            val = ws.cell(row=merged_row, column=c).value
            if val:
                print(f"    {date_str}: {repr(val)}")
                
        # Manually extract from source files
        source_records = {} # date -> set
        source_name = None
        source_dept = None
        
        for i in range(1, 8):
            fn = f"{i}_(6月)员工刷卡记录表.xls"
            fp = os.path.join(records_dir, fn)
            if not os.path.exists(fp):
                continue
            
            wb_src = xlrd.open_workbook(fp)
            sheet_src = wb_src.sheet_by_index(0)
            
            # Find date seq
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
                        
                # Next is headers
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
                        # find date seq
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
                
        print(f"  源文件比对 -> 姓名: {source_name}, 部门: {source_dept}")
        for dt_str in sorted(source_records.keys()):
            sorted_times = sorted(list(source_records[dt_str]))
            print(f"    {dt_str}: {sorted_times}")
            
        # Check matching
        if merged_name != source_name and source_name is not None:
            print("警告：姓名不一致！")
        if merged_dept != source_dept and source_dept is not None:
            print("警告：部门不一致！")
        for dt_str in sorted(source_records.keys()):
            sorted_times = sorted(list(source_records[dt_str]))
            expected_val = "\n".join(sorted_times)
            
            # Find in merged excel value
            col_idx = headers.index(dt_str) + 1
            actual_val = ws.cell(row=merged_row, column=col_idx).value or ""
            if actual_val.strip() != expected_val.strip():
                print(f"警告：{dt_str} 数据不匹配！预期: {repr(expected_val)}, 实际: {repr(actual_val)}")
            else:
                print(f"    {dt_str} 验证通过：一致。")

if __name__ == "__main__":
    verify_output()
