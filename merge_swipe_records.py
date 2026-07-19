import xlrd
import xlrd.sheet
import xlutils.copy
import xlutils.filter
import xlwt
from array import array
import os
import re
import math

# 1. xlrd Monkey Patch - 解决 array('h') 溢出 signed short 范围的问题
original_sheet_init = xlrd.sheet.Sheet.__init__
def patched_sheet_init(self, book, position, name, number):
    original_sheet_init(self, book, position, name, number)
    self.bf = array('i', [-1])  # 使用 32 位有符号整型 'i'，防止溢出
xlrd.sheet.Sheet.__init__ = patched_sheet_init

# 2. 包装 SafeStyleList，使超出索引的 xf_index (如 65535) 安全降级，防止 IndexError
class SafeStyleList(list):
    def __getitem__(self, index):
        try:
            if index == 65535 or index < 0 or index >= len(self):
                return self[0] if len(self) > 0 else xlwt.Style.default_style
            return super().__getitem__(index)
        except IndexError:
            return self[0] if len(self) > 0 else xlwt.Style.default_style

global_style_list = None

# 3. xlutils Monkey Patch - 拦截 style_list
original_writer_sheet = xlutils.filter.XLWTWriter.sheet
def patched_writer_sheet(self, rdsheet, wtsheet_name):
    global global_style_list
    if not isinstance(self.style_list, SafeStyleList):
        self.style_list = SafeStyleList(self.style_list)
    global_style_list = self.style_list
    return original_writer_sheet(self, rdsheet, wtsheet_name)
xlutils.filter.XLWTWriter.sheet = patched_writer_sheet

# 员工数据结构
class EmployeeData:
    def __init__(self, emp_id):
        self.emp_id = emp_id
        self.name = ""
        self.dept = ""
        from collections import defaultdict
        self.punches = defaultdict(set)

# 解析单元格内的多行打卡时间
def clean_cell_times(val):
    if not val:
        return []
    times = []
    if isinstance(val, (int, float)):
        val = str(val)
    for line in str(val).split('\n'):
        t = line.strip()
        if t:
            if ':' in t:
                times.append(t)
    return times

# 寻找能够匹配的已有员工（工号相同且姓名相容）
def is_name_compatible(name1, name2):
    n1 = name1.strip().upper() if name1 else ""
    n2 = name2.strip().upper() if name2 else ""
    if not n1 or not n2:
        return True
    if n1 == n2:
        return True
    if n1 in n2 or n2 in n1:
        return True
    w1 = set(n1.split())
    w2 = set(n2.split())
    if w1 & w2:
        return True
    return False

def find_matching_employee(active_list, temp_id, temp_name):
    for emp in active_list:
        if emp.emp_id == temp_id:
            if is_name_compatible(emp.name, temp_name):
                return emp
    return None

# 提取单个刷卡文件中的员工数据
def extract_employees(file_path):
    rb = xlrd.open_workbook(file_path, formatting_info=True)
    sheet = rb.sheet_by_index(0)
    
    employees = []
    i = 0
    while i < sheet.nrows:
        row_values = sheet.row_values(i)
        
        # 寻找包含 "工号：" 的单元格
        is_emp_head = False
        emp_id = None
        emp_name = ""
        emp_dept = ""
        
        for col_idx in range(len(row_values)):
            val = str(row_values[col_idx])
            if '工号：' in val:
                is_emp_head = True
                m = re.search(r'工号：\s*(\d+)', val)
                if m:
                    emp_id = int(m.group(1))
                else:
                    if col_idx + 1 < len(row_values) and row_values[col_idx + 1] != '':
                        try:
                            # 尝试从浮点数字符串如 "1.0" 中提取整型
                            emp_id = int(float(str(row_values[col_idx + 1]).strip()))
                        except:
                            pass
            if '姓名：' in val:
                m = re.search(r'姓名：\s*(\S+)', val)
                if m:
                    emp_name = m.group(1)
                else:
                    if col_idx + 1 < len(row_values) and row_values[col_idx + 1] != '':
                        emp_name = str(row_values[col_idx + 1]).strip()
            if '部门：' in val:
                m = re.search(r'部门：\s*(\S+)', val)
                if m:
                    emp_dept = m.group(1)
                else:
                    if col_idx + 1 < len(row_values) and row_values[col_idx + 1] != '':
                        emp_dept = str(row_values[col_idx + 1]).strip()
                        
        if is_emp_head:
            # 兜底提取逻辑
            if emp_id is None:
                try:
                    emp_id = int(float(str(row_values[5]).strip()))
                except:
                    pass
            if not emp_name and 11 < len(row_values) and row_values[11] != '':
                emp_name = str(row_values[11]).strip()
            if not emp_dept and 23 < len(row_values) and row_values[23] != '':
                emp_dept = str(row_values[23]).strip()
                
            emp_data = EmployeeData(emp_id)
            emp_data.name = emp_name
            emp_data.dept = emp_dept
            
            # 动态检测当前卡片的所有有效日期列
            card_date_cols = []
            if i + 1 < sheet.nrows:
                date_row_vals = sheet.row_values(i + 1)
                for c in range(1, len(date_row_vals)):
                    val = date_row_vals[c]
                    day_num = None
                    if isinstance(val, (int, float)):
                        day_num = int(val)
                    else:
                        val_str = str(val).strip()
                        if val_str.endswith(".0"):
                            val_str = val_str[:-2]
                        if val_str.isdigit():
                            day_num = int(val_str)
                    if day_num is not None and 1 <= day_num <= 31:
                        card_date_cols.append(c)
            
            # 越过头部行及考勤日期行
            i += 2
            
            # 读取接下来的打卡记录行
            while i < sheet.nrows:
                next_row_values = sheet.row_values(i)
                # 检查下一行是否是新员工的头部
                has_gonghao = False
                for col_v in next_row_values:
                    if '工号：' in str(col_v):
                        has_gonghao = True
                        break
                if has_gonghao:
                    i -= 1
                    break
                
                # 仅循环已检测到的有效日期列
                for c in card_date_cols:
                    if c < len(next_row_values):
                        times = clean_cell_times(next_row_values[c])
                        for t in times:
                            emp_data.punches[c].add(t)
                i += 1
                
            if emp_data.emp_id is not None:
                employees.append(emp_data)
        i += 1
        
    return employees

from datetime import datetime, timedelta

def calc_work_hours(times):
    if not times:
        return ""
    if len(times) == 1:
        return "/"
    
    sorted_t = sorted(list(times))
    try:
        fmt = "%H:%M"
        t_first = datetime.strptime(sorted_t[0], fmt)
        t_last = datetime.strptime(sorted_t[-1], fmt)
        
        if len(sorted_t) >= 4:
            t_mid_start = datetime.strptime(sorted_t[1], fmt)
            t_mid_end = datetime.strptime(sorted_t[2], fmt)
            delta = (t_last - t_first) - (t_mid_end - t_mid_start)
        else:
            # 2次或3次打卡
            # 判断是否跨越中午休息时间 (12:00 ~ 15:00，3小时)
            t_noon_start = datetime.strptime("12:00", fmt)
            t_noon_end = datetime.strptime("15:00", fmt)
            
            delta = t_last - t_first
            if t_first < t_noon_start and t_last > t_noon_end:
                seconds = max(0.0, delta.total_seconds() - 10800.0)
                delta = timedelta(seconds=seconds)
            
        hours = delta.total_seconds() / 3600.0
        return round(hours, 2)
    except:
        return "/"

def get_display_day(val):
    if isinstance(val, float):
        return str(int(val))
    val_str = str(val).strip()
    if val_str.endswith('.0'):
        val_str = val_str[:-2]
    return val_str

def main():
    source_dir = '/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/04 考勤核查及优化网站/刷卡记录表合并'
    output_file = os.path.join(source_dir, '合并刷卡记录表.xls')
    
    # 获取 7 个源文件
    files = sorted([f for f in os.listdir(source_dir) if f.endswith('.xls') and f != '合并刷卡记录表.xls'])
    print(f"待处理文件: {files}")
    
    merged_employees = []
    for f in files:
        file_path = os.path.join(source_dir, f)
        print(f"正在读取 {f}...")
        emps = extract_employees(file_path)
        print(f"  成功提取了 {len(emps)} 个员工数据。")
        for emp in emps:
            # 根据“工号相同且姓名相容”进行匹配合并
            existing = find_matching_employee(merged_employees, emp.emp_id, emp.name)
            if existing:
                if emp.name and not existing.name:
                    existing.name = emp.name
                if emp.dept and not existing.dept:
                    existing.dept = emp.dept
                for c in emp.punches:
                    existing.punches[c].update(emp.punches[c])
            else:
                new_emp = EmployeeData(emp.emp_id)
                new_emp.name = emp.name
                new_emp.dept = emp.dept
                for c in emp.punches:
                    new_emp.punches[c].update(emp.punches[c])
                merged_employees.append(new_emp)
                
    # 过滤出有实际打卡记录的员工
    active_emps = []
    for emp in merged_employees:
        has_any_punch = any(len(emp.punches[c]) > 0 for c in emp.punches)
        if has_any_punch:
            active_emps.append(emp)
            
    # 按工号升序排序
    active_emps.sort(key=lambda x: x.emp_id)
    print(f"有打卡记录的去重并分立员工数: {len(active_emps)}")
    
    # 以第一个文件 Machine1.xls 为样式模板进行复制
    template_path = os.path.join(source_dir, files[0])
    print(f"读取样式模板文件: {files[0]}...")
    template_rb = xlrd.open_workbook(template_path, formatting_info=True)
    template_sheet = template_rb.sheet_by_index(0)
    
    wb = xlutils.copy.copy(template_rb)
    sheet = wb.get_sheet(0)
    
    # 动态检测模板里的有效列索引
    template_date_cols = []
    header_row_vals = template_sheet.row_values(5)
    for c in range(1, len(header_row_vals)):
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
            template_date_cols.append(c)
            
    # 提取列的样式 (分别对应基本信息行、日期行和打卡记录行样式，自适应 ncols)
    header_xf_indices = [template_sheet.cell_xf_index(4, c) for c in range(template_sheet.ncols)]
    date_xf_indices = [template_sheet.cell_xf_index(5, c) for c in range(template_sheet.ncols)]
    punch_xf_indices = [template_sheet.cell_xf_index(12, c) for c in range(template_sheet.ncols)]
    
    header_styles = [global_style_list[idx] for idx in header_xf_indices]
    date_styles = [global_style_list[idx] for idx in date_xf_indices]
    punch_styles = [global_style_list[idx] for idx in punch_xf_indices]
    
    # 复制日期行单元格内容（第 5 行）
    date_values = [template_sheet.cell_value(5, c) for c in range(template_sheet.ncols)]
    
    # 清空 sheet 内原有的所有行数据，防止旧数据污染
    sheet._Worksheet__rows.clear()
    
    # 写入表头 (Row 0 到 3) 单元格及其样式 (自适应 ncols)
    for r in range(4):
        for c in range(template_sheet.ncols):
            val = template_sheet.cell_value(r, c)
            xf_idx = template_sheet.cell_xf_index(r, c)
            style = global_style_list[xf_idx]
            sheet.write(r, c, val, style)
            
    curr_row = 4
    
    # 写入每个活跃员工的数据卡片
    for emp in active_emps:
        # 1. 写入员工基本信息行 (自适应 ncols)
        info_row_vals = [""] * template_sheet.ncols
        info_row_vals[4] = "工号："
        info_row_vals[5] = str(emp.emp_id)
        info_row_vals[10] = "姓名："
        info_row_vals[11] = emp.name
        info_row_vals[22] = "部门："
        info_row_vals[23] = emp.dept
        
        for c in range(template_sheet.ncols):
            sheet.write(curr_row, c, info_row_vals[c], header_styles[c])
        curr_row += 1
        
        # 2. 写入日期行 (自适应 ncols)
        for c in range(template_sheet.ncols):
            sheet.write(curr_row, c, date_values[c], date_styles[c])
        curr_row += 1
        
        # 计算打卡记录行数 R (动态有效列)
        max_punches = max(len(emp.punches[c]) for c in template_date_cols) if template_date_cols else 0
        R = math.ceil(max_punches / 2)
        if R == 0:
            R = 1
            
        # 3. 写入打卡记录行 (自适应 ncols)
        for ri in range(R):
            punch_row_vals = [""] * template_sheet.ncols
            for c in template_date_cols:
                T = sorted(list(emp.punches[c]))
                idx1 = 2 * ri
                idx2 = 2 * ri + 1
                
                if idx1 >= len(T):
                    punch_row_vals[c] = ""
                elif idx2 >= len(T):
                    # 奇数个时间点，末尾附加 5 个空格以对齐格式
                    punch_row_vals[c] = f"{T[idx1]}\n     "
                else:
                    punch_row_vals[c] = f"{T[idx1]}\n{T[idx2]}"
                    
            for c in range(template_sheet.ncols):
                sheet.write(curr_row, c, punch_row_vals[c], punch_styles[c])
            curr_row += 1
            
    # 6. 新增 '打卡统计表' Sheet
    print("正在创建第二个 Sheet: 打卡统计表...")
    sheet2 = wb.add_sheet('打卡统计表')
    
    # 样式配置
    header_style = xlwt.easyxf('font: bold on, name 宋体, height 220; align: horz center, vert center; border: top thin, bottom thin, left thin, right thin; pattern: pattern solid, fore_color gray25')
    data_style = xlwt.easyxf('font: name 宋体, height 200; align: horz center, vert center; border: top thin, bottom thin, left thin, right thin')
    yes_style = xlwt.easyxf('font: name 宋体, height 200, color green, bold on; align: horz center, vert center; border: top thin, bottom thin, left thin, right thin')
    no_style = xlwt.easyxf('font: name 宋体, height 200, color red, bold on; align: horz center, vert center; border: top thin, bottom thin, left thin, right thin; pattern: pattern solid, fore_color rose')
    warn_style = xlwt.easyxf('font: name 宋体, height 200; align: horz center, vert center; border: top thin, bottom thin, left thin, right thin; pattern: pattern solid, fore_color ice_blue')
    
    # 设置列宽
    sheet2.col(0).width = 4000
    sheet2.col(1).width = 4000
    sheet2.col(2).width = 5000
    sheet2.col(3).width = 4000
    
    # 写入表头
    headers = ['工号', '姓名', '部门', '有无打卡记录'] + [get_display_day(date_values[c]) for c in template_date_cols]
    
    # 日期列宽统一设置为 1500
    for c_idx in range(len(template_date_cols)):
        sheet2.col(4 + c_idx).width = 1500
        
    sheet2.row(0).height = 400
    sheet2.row(0).height_mismatch = True
    for c, h in enumerate(headers):
        sheet2.write(0, c, h, header_style)
        
    # 对所有解析出的员工（包括有打卡和无打卡的）进行工号升序排序
    all_emps_sorted = sorted(merged_employees, key=lambda x: x.emp_id)
    
    for idx, emp in enumerate(all_emps_sorted):
        r = idx + 1
        sheet2.row(r).height = 320
        sheet2.row(r).height_mismatch = True
        
        has_any_punch = any(len(emp.punches[c]) > 0 for c in template_date_cols) if template_date_cols else False
        status = "有" if has_any_punch else "无"
        status_style = yes_style if has_any_punch else no_style
        
        sheet2.write(r, 0, emp.emp_id, data_style)
        sheet2.write(r, 1, emp.name, data_style)
        sheet2.write(r, 2, emp.dept, data_style)
        sheet2.write(r, 3, status, status_style)
        
        # 写入每日工作小时数和高亮警示
        for c_idx, c in enumerate(template_date_cols):
            times = emp.punches[c]
            val = calc_work_hours(times)
            
            cnt = len(times)
            if 1 <= cnt <= 3:
                cell_style = warn_style
            else:
                cell_style = data_style
                
            sheet2.write(r, 4 + c_idx, val, cell_style)
        
    # 保存合并表
    wb.save(output_file)
    print(f"\n合并刷卡记录表保存成功！文件路径: {output_file}")

if __name__ == '__main__':
    main()
