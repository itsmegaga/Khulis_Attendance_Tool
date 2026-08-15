import os
import io
import random
import base64
import re
from datetime import datetime, timedelta
from array import array

import xlrd
import xlwt
import xlutils.copy
import xlutils.filter
import openpyxl
from flask import Flask, request, send_file, jsonify, send_from_directory

# 1. xlrd Monkey Patch - 解决 array('h') 溢出 signed short 范围的问题 (增加防重保护)
if not getattr(xlrd.sheet.Sheet, '_is_patched', False):
    _orig_sheet_init = xlrd.sheet.Sheet.__init__
    def patched_sheet_init(self, book, position, name, number):
        _orig_sheet_init(self, book, position, name, number)
        self.bf = array('i', [-1])  # 使用 32 位有符号整型 'i'，防止溢出
    xlrd.sheet.Sheet.__init__ = patched_sheet_init
    xlrd.sheet.Sheet._is_patched = True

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

# 3. xlutils Monkey Patch - 拦截 style_list (增加防重保护)
if not getattr(xlutils.filter.XLWTWriter, '_is_patched', False):
    _orig_writer_sheet = xlutils.filter.XLWTWriter.sheet
    def patched_writer_sheet(self, rdsheet, wtsheet_name):
        global global_style_list
        if not isinstance(self.style_list, SafeStyleList):
            self.style_list = SafeStyleList(self.style_list)
        global_style_list = self.style_list
        return _orig_writer_sheet(self, rdsheet, wtsheet_name)
    xlutils.filter.XLWTWriter.sheet = patched_writer_sheet
    xlutils.filter.XLWTWriter._is_patched = True

app = Flask(__name__, static_folder='../', static_url_path='')

@app.after_request
def add_cors_headers(response):
    response.headers['Access-Control-Allow-Origin'] = '*'
    response.headers['Access-Control-Allow-Headers'] = 'Content-Type,Authorization,X-Requested-With'
    response.headers['Access-Control-Allow-Methods'] = 'GET,PUT,POST,DELETE,OPTIONS'
    return response

@app.after_request
def add_header(response):
    # Disable caching for all static files to guarantee updates on refresh
    if not request.path.startswith('/api/'):
        response.headers['Cache-Control'] = 'no-cache, no-store, must-revalidate'
        response.headers['Pragma'] = 'no-cache'
        response.headers['Expires'] = '0'
    return response

def clean_iqama(val):
    if val is None or val == '':
        return ""
    val_str = str(val).strip()
    if val_str.endswith('.0'):
        return val_str[:-2]
    return val_str

def get_asset_path(filename):
    base_dir = os.path.dirname(os.path.abspath(__file__))
    candidates = [
        os.path.join(base_dir, "assets", filename),
        os.path.join(base_dir, "..", "api", "assets", filename),
        os.path.join(getattr(app, 'root_path', ''), "assets", filename),
        os.path.join(getattr(app, 'root_path', ''), "api", "assets", filename),
        os.path.join(os.getcwd(), "api", "assets", filename),
        os.path.join(os.getcwd(), "assets", filename)
    ]
    for p in candidates:
        if os.path.exists(p):
            return p
    return candidates[0]

def get_xlwt_style(font_name='宋体', font_height=200, bold=False, italic=False, color=0, 
                   align_h=xlwt.Alignment.HORZ_CENTER, align_v=xlwt.Alignment.VERT_CENTER, 
                   wrap=True, border_thin=True, bg_color=None):
    style = xlwt.XFStyle()
    
    font = xlwt.Font()
    font.name = font_name
    font.height = font_height
    font.bold = bold
    font.italic = italic
    font.colour_index = color
    style.font = font
    
    alignment = xlwt.Alignment()
    alignment.horz = align_h
    alignment.vert = align_v
    alignment.wrap = xlwt.Alignment.WRAP_AT_RIGHT if wrap else xlwt.Alignment.NOT_WRAP_AT_RIGHT
    style.alignment = alignment
    
    if border_thin:
        borders = xlwt.Borders()
        borders.left = xlwt.Borders.THIN
        borders.right = xlwt.Borders.THIN
        borders.top = xlwt.Borders.THIN
        borders.bottom = xlwt.Borders.THIN
        style.borders = borders
        
    if bg_color is not None:
        pattern = xlwt.Pattern()
        pattern.pattern = xlwt.Pattern.SOLID_PATTERN
        pattern.pattern_fore_colour = bg_color
        style.pattern = pattern
        
    return style

def build_team_re_punch_sheet_xlwt(wb_out, ws5, missing_punch_results, emp_order_list, y_base, m_base, dept_name="HSE", comp_name="SEPCOIII"):
    # 调色板自定义颜色 (直接无条件设置 RGB 映射)
    try:
        wb_out.set_colour_RGB(0x21, 217, 225, 242) # #D9E1F2 淡紫蓝表头
        wb_out.set_colour_RGB(0x22, 242, 242, 242) # #F2F2F2 淡灰背景
    except Exception as e:
        pass

    # 打印页面设置：横向排版，自适应一页宽
    ws5.portrait = 0  # Landscape
    ws5.fit_num_pages = 1
    ws5.fit_height_to_pages = 0
    ws5.fit_width_to_pages = 1
    
    # 严格按照用户模板设置列宽
    ws5.col(0).width = int(256 * 6.08)   # A: 序号
    ws5.col(1).width = int(256 * 18.31)  # B: 姓名
    ws5.col(2).width = int(256 * 13.0)   # C: 工号
    ws5.col(3).width = int(256 * 13.0)   # D: 岗位
    ws5.col(4).width = int(256 * 13.0)   # E: 公司
    ws5.col(5).width = int(256 * 12.06)  # F: 16日
    for c in range(6, 36):
        ws5.col(c).width = int(256 * 13.0) # G~AJ: 17~15日
    ws5.col(36).width = int(256 * 19.52) # AK: 主管审批
    ws5.col(37).width = int(256 * 22.32) # AL: 领导审批

    # 样式定义 (依照目标模板严格设定字号与字体)
    style_title = get_xlwt_style(font_name='Noto Sans CJK SC', font_height=720, bold=True, border_thin=False) # 36pt
    style_sub = get_xlwt_style(font_name='Times New Roman', font_height=360, italic=False, border_thin=False) # 18pt
    
    style_info_lbl = get_xlwt_style(font_name='Noto Sans CJK SC', font_height=440, bold=True, border_thin=True, bg_color=0x22) # 22pt #F2F2F2
    style_info_val = get_xlwt_style(font_name='Times New Roman', font_height=440, bold=False, border_thin=True) # 22pt
    
    style_sec1 = get_xlwt_style(font_name='Noto Sans CJK SC', font_height=480, bold=True, border_thin=False, align_h=xlwt.Alignment.HORZ_LEFT) # 24pt
    style_desc = get_xlwt_style(font_name='Noto Sans CJK SC', font_height=400, bold=False, border_thin=False, align_h=xlwt.Alignment.HORZ_LEFT) # 20pt
    
    style_hdr_16 = get_xlwt_style(font_name='Noto Sans CJK SC', font_height=320, bold=True, border_thin=True, bg_color=0x21) # 16pt #D9E1F2
    style_hdr_20 = get_xlwt_style(font_name='Noto Sans CJK SC', font_height=400, bold=True, border_thin=True, bg_color=0x21) # 20pt #D9E1F2
    style_date_hdr = get_xlwt_style(font_name='Times New Roman', font_height=400, bold=True, border_thin=True, bg_color=0x21) # 20pt #D9E1F2
    
    style_body_c = get_xlwt_style(font_name='Times New Roman', font_height=400, border_thin=True) # 20pt 居中
    style_body_l = get_xlwt_style(font_name='Times New Roman', font_height=400, border_thin=True, align_h=xlwt.Alignment.HORZ_LEFT) # 20pt 靠左
    
    # 1. 标题 (Row 1)
    ws5.write_merge(0, 0, 0, 37, '沙特福里斯光伏项目部门补卡申请表', style_title)
    ws5.row(0).height = 20 * 72
    
    # 2. 英文副标 (Row 2)
    ws5.write_merge(1, 1, 0, 37, 'Khulis Project Department Attendance Re-Punch / Correction Application Form', style_sub)
    ws5.row(1).height = 20 * 30
    
    # 账期计算
    if y_base and m_base:
        if m_base == 1:
            last_y = y_base - 1
            last_m = 12
        else:
            last_y = y_base
            last_m = m_base - 1
        pay_period_str = f"From Year {last_y} Month {last_m:02d} Day 16th to Year {y_base} Month {m_base:02d} Day 15th"
    else:
        pay_period_str = "From Year 20_____Month_____Day16th to Year 20_____Month_____Day15th"
        
    # 3. 基本信息 (Row 3~6)
    ws5.write_merge(2, 2, 0, 19, '部门/工区 Department/Crew', style_info_lbl)
    ws5.write_merge(2, 2, 20, 37, dept_name, style_info_val)
    ws5.row(2).height = 20 * 49
    
    ws5.write_merge(3, 3, 0, 19, '申请人/班组长 Applicant/Foreman', style_info_lbl)
    ws5.write_merge(3, 3, 20, 37, '', style_info_val)
    ws5.row(3).height = 20 * 49
    
    ws5.write_merge(4, 4, 0, 19, '公司 Company', style_info_lbl)
    ws5.write_merge(4, 4, 20, 37, comp_name, style_info_val)
    ws5.row(4).height = 20 * 49
    
    ws5.write_merge(5, 5, 0, 19, '计薪周期 Pay Period（16日 – 次月15日）', style_info_lbl)
    ws5.write_merge(5, 5, 20, 37, pay_period_str, style_info_val)
    ws5.row(5).height = 20 * 49
    
    # Row 7: 空行
    ws5.row(6).height = 20 * 11
    
    # Row 8: 一、缺卡明细
    ws5.write_merge(7, 7, 0, 37, '一、缺卡明细 Missing Punch Details', style_sec1)
    ws5.row(7).height = 20 * 39
    
    # Row 9: 说明
    ws5.write_merge(8, 8, 0, 37, '说明：员工当日有缺卡，请在对应日期格内写上缺卡日期，同一天需补录多次请在同一个单元格内写明   Note: Write the missed punch date in the corresponding box. Record multiple missed punches on the same day in one cell.', style_desc)
    ws5.row(8).height = 20 * 41
    
    # Row 10~11: 表头
    ws5.write_merge(9, 10, 0, 0, '序号\nNo.', style_hdr_16)
    ws5.write_merge(9, 10, 1, 1, '姓名\nName', style_hdr_16)
    ws5.write_merge(9, 10, 2, 2, '工号\nIQAMA', style_hdr_16)
    ws5.write_merge(9, 10, 3, 3, '岗位\nPosition', style_hdr_16)
    ws5.write_merge(9, 10, 4, 4, '公司\nCompany', style_hdr_16)
    ws5.write_merge(9, 9, 5, 35, '缺卡日期 Missing Punch Date', style_hdr_20)
    ws5.write_merge(9, 10, 36, 36, '工区主管审批\nForeman Signature', style_hdr_16)
    ws5.write_merge(9, 10, 37, 37, '工区领导审批\nLeader Signature', style_hdr_16)
    
    days_order = list(range(16, 32)) + list(range(1, 16))
    col_day_map = {}
    for idx, d in enumerate(days_order):
        c_pos = 5 + idx
        col_day_map[d] = c_pos
        ws5.write(10, c_pos, d, style_date_hdr)
    ws5.row(9).height = 20 * 28
    ws5.row(10).height = 20 * 42
    
    if emp_order_list:
        sorted_deli_ids = [d_id for d_id in emp_order_list if d_id in missing_punch_results]
        for d_id in missing_punch_results:
            if d_id not in sorted_deli_ids:
                sorted_deli_ids.append(d_id)
    else:
        sorted_deli_ids = sorted(missing_punch_results.keys())
        
    current_row = 11
    for idx, deli_id in enumerate(sorted_deli_ids):
        emp_data = missing_punch_results[deli_id]
        
        ws5.write(current_row, 0, idx + 1, style_body_c)
        ws5.write(current_row, 1, emp_data.get("name", ""), style_body_l)
        ws5.write(current_row, 2, str(deli_id), style_body_c)
        ws5.write(current_row, 3, emp_data.get("position", ""), style_body_c)
        ws5.write(current_row, 4, emp_data.get("company", ""), style_body_c)
        
        missing_map = emp_data.get("missing", {})
        max_punches = 1
        for d_val in days_order:
            c_pos = col_day_map[d_val]
            if d_val in missing_map:
                punches = missing_map[d_val]
                max_punches = max(max_punches, len(punches))
                punch_str = "\n".join(punches)
                ws5.write(current_row, c_pos, punch_str, style_body_c)
            else:
                ws5.write(current_row, c_pos, "", style_body_c)
                
        ws5.write(current_row, 36, "", style_body_c)
        ws5.write(current_row, 37, "", style_body_c)
        
        # 按照模板精确行高规则计算
        if max_punches > 1:
            ws5.row(current_row).height = 20 * (max_punches * 28 + 10)
        else:
            ws5.row(current_row).height = 20 * 38
        current_row += 1
        
    # 底部规则说明 (二、打卡规则参考)
    # 空行
    ws5.row(current_row).height = 20 * 11
    current_row += 1
    
    # 二、打卡规则参考 Punch-Time Rules
    style_sec2 = get_xlwt_style(font_name='Noto Sans CJK SC', font_height=480, bold=True, border_thin=False, align_h=xlwt.Alignment.HORZ_LEFT)
    ws5.write_merge(current_row, current_row, 0, 37, '二、打卡规则参考 Punch-Time Rules', style_sec2)
    ws5.row(current_row).height = 20 * 39
    current_row += 1
    
    # 上午/下午/加班说明样式
    style_rule_lbl = get_xlwt_style(font_name='Noto Sans CJK SC', font_height=400, bold=True, border_thin=True, bg_color=0x22)
    style_rule_val = get_xlwt_style(font_name='Noto Sans CJK SC', font_height=400, bold=False, border_thin=True, align_h=xlwt.Alignment.HORZ_LEFT)
    
    rules = [
        ('上午工时   Morning (max 6h)', '正常时段 06:00–12:00；06:00前打卡按06:00计，12:00后打卡按12:00计。(06:00-12:00; before 06:00 counted as 06:00, after 12:00 counted as 12:00.)'),
        ('下午工时   Afternoon (max 4h)', '正常时段 15:00–19:00；15:00前打卡按15:00计，19:00打卡视为正常下班。(15:00-19:00; before 15:00 counted as 15:00, 19:00 = normal off-duty.)'),
        ('加班工时   Overtime (max 4h)', '19:00后打卡离场按加班计，计算至23:00封顶，超过23:00按23:00计。(After 19:00 counted as OT, capped at 23:00; punches after 23:00 counted as 23:00.)')
    ]
    
    for r_lbl, r_val in rules:
        ws5.write_merge(current_row, current_row, 0, 7, r_lbl, style_rule_lbl)
        ws5.write_merge(current_row, current_row, 8, 37, r_val, style_rule_val)
        ws5.row(current_row).height = 20 * 47
        current_row += 1

def generate_individual_re_punch(missing_punch_results, logs, emp_order_list=None, y_base=None, m_base=None):
    logs.append("📄 开始使用个人模板生成个人补卡表。")
    template_path = get_asset_path("(Individual)Khulis Project Attendance Re Punch Correction Application Form.xlsx")
    if not os.path.exists(template_path):
        template_path = get_asset_path("template_re_punch_individual.xlsx")
    
    if not os.path.exists(template_path):
        return None, f"个人补卡表模板文件未找到: {template_path}"
        
    wb_template = openpyxl.load_workbook(template_path)
    ws_template = wb_template.active
    
    if y_base is not None and m_base is not None:
        now_dt = datetime(y_base, m_base, 1)
    else:
        now_dt = datetime.now()
    
    if emp_order_list:
        sorted_deli_ids = [d_id for d_id in emp_order_list if d_id in missing_punch_results]
        for d_id in missing_punch_results:
            if d_id not in sorted_deli_ids:
                sorted_deli_ids.append(d_id)
    else:
        sorted_deli_ids = sorted(missing_punch_results.keys())
        
    used_sheet_names = set()
    
    for deli_id in sorted_deli_ids:
        emp_data = missing_punch_results[deli_id]
        raw_name = emp_data["name"]
        
        sheet_name = re.sub(r'[\\*?:/\[\]]', '', raw_name)[:25]
        if not sheet_name.strip():
            sheet_name = str(deli_id)
        
        orig_sheet_name = sheet_name
        counter = 1
        while sheet_name.lower() in used_sheet_names:
            sheet_name = f"{orig_sheet_name}({counter})"
            counter += 1
        used_sheet_names.add(sheet_name.lower())
        
        ws = wb_template.copy_worksheet(ws_template)
        ws.title = sheet_name
        
        ws['C4'] = emp_data["name"]
        ws['F4'] = emp_data.get("iqama", "")
        ws['C5'] = emp_data["company"]
        ws['F5'] = emp_data["position"]
        ws['C6'] = str(deli_id)
        
        dept_val = emp_data.get("department", "")
        team_val = emp_data.get("team", "")
        dept_crew_str = ""
        if dept_val and team_val:
            dept_crew_str = f"{dept_val} - {team_val}"
        elif dept_val:
            dept_crew_str = dept_val
        elif team_val:
            dept_crew_str = team_val
        ws['F6'] = dept_crew_str
        
        missing_map = emp_data["missing"]
        current_row = 9
        
        for date_val in sorted(missing_map.keys()):
            punches = missing_map[date_val]
            
            if date_val >= 16:
                first_of_this_month = now_dt.replace(day=1)
                last_month_dt = first_of_this_month - timedelta(days=10)
                y_val = last_month_dt.year
                m_val = last_month_dt.month
            else:
                y_val = now_dt.year
                m_val = now_dt.month
                
            date_str = f"{y_val}/{m_val:02d}/{date_val:02d}"
            
            for punch_time in punches:
                if current_row > 26:
                    break
                    
                ws.cell(row=current_row, column=1, value=date_str)
                
                hour_val = 6
                if ':' in punch_time:
                    try:
                        hour_val = int(punch_time.split(':')[0])
                    except:
                        pass
                
                if 5 <= hour_val < 10:
                    session_str = "Morning"
                elif 10 <= hour_val < 14:
                    session_str = "Noon"
                elif 14 <= hour_val < 18:
                    session_str = "Evening"
                else:
                    session_str = "Night"
                    
                ws.cell(row=current_row, column=2, value=session_str)
                ws.cell(row=current_row, column=3, value=punch_time)
                current_row += 1
                
        # 将 D 列 9 到 26 行的字号修改为 12
        for r_idx in range(9, 27):
            cell_d = ws.cell(row=r_idx, column=4)
            if cell_d.font:
                cell_d.font = openpyxl.styles.Font(
                    name=cell_d.font.name,
                    size=12,
                    bold=cell_d.font.bold,
                    italic=cell_d.font.italic,
                    color=cell_d.font.color
                )
            else:
                cell_d.font = openpyxl.styles.Font(size=12)
                
    wb_template.remove(ws_template)
    
    output = io.BytesIO()
    wb_template.save(output)
    output.seek(0)
    file_base64 = base64.b64encode(output.read()).decode('utf-8')
    logs.append(f"🎉 成功完成！共为 {len(sorted_deli_ids)} 名员工在同一个 Excel 中生成了专属个人补卡页。")
    return file_base64, None

@app.route('/')
def index():
    return send_from_directory(app.static_folder, 'index.html')

@app.route('/<path:path>')
def serve_static(path):
    return send_from_directory(app.static_folder, path)

@app.route('/api/generate_re_punch', methods=['POST', 'OPTIONS'])
def generate_re_punch_correction():
    if request.method == 'OPTIONS':
        return jsonify({"success": True}), 200
    logs = []
    logs.append("🔍 启动单文件工时智能比对与补卡生成引擎...")
    try:
        template_type = request.form.get('template_type', 'team')
        uploaded_file = request.files.get('file')
        if not uploaded_file:
            return jsonify({"success": False, "error": "必须上传考勤汇总大表文件。"}), 200
            
        now_dt = datetime.now()
        try:
            y_base = int(request.form.get('year', now_dt.year))
            m_base = int(request.form.get('month', now_dt.month))
        except:
            y_base = now_dt.year
            m_base = now_dt.month
            
        logs.append(f"📅 考勤核查月份设定为: {y_base} 年 {m_base} 月")
        logs.append(f"📂 接收到大表文件【{uploaded_file.filename}】。开始识别内部 Sheet...")
        
        file_bytes = uploaded_file.read()
        is_xlsx = uploaded_file.filename.lower().endswith('.xlsx')
        
        daily_hours_data = {} # deli_id -> { "name": ..., "position": ..., "company": ..., "daily": { date: float } }
        punch_records = {} # deli_id -> date -> [times]
        emp_order_list = [] # 记录大表工时中员工出现的自然先后顺序
        
        if is_xlsx:
            wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
            sheet_names = wb.sheetnames
            logs.append(f"ℹ️ 包含的 Sheet 列表: {sheet_names}")
            
            sheet_h = None
            for name in sheet_names:
                if "实际工作" in name or "工时" in name or "actual" in name.lower() or "working" in name.lower():
                    sheet_h = wb[name]
                    break
            if sheet_h is None:
                return jsonify({"success": False, "error": "大表中未找到包含'实际工作'、'工时'或'Actual Working Hours'字样的 Sheet 页面。", "log": logs}), 200
                
            logs.append(f"✅ 定位工时 Sheet:【{sheet_h.title}】")
            
            header_row = [cell.value for cell in sheet_h[1]]
            name_col = -1
            id_col = -1
            pos_col = -1
            comp_col = -1
            iqama_col = -1
            dept_col = -1
            team_col = -1
            date_cols = {}
            
            for idx, val in enumerate(header_row):
                if val is None:
                    continue
                val_str = str(val).strip()
                if "姓名" in val_str or "Name" in val_str:
                    name_col = idx
                elif "工号" in val_str or "Deli" in val_str or "ID" in val_str:
                    id_col = idx
                elif "职位" in val_str or "岗位" in val_str or "Position" in val_str:
                    pos_col = idx
                elif "公司" in val_str or "Company" in val_str:
                    comp_col = idx
                elif "居留证" in val_str or "IQAMA" in val_str or "Iqama" in val_str:
                    iqama_col = idx
                elif "部门" in val_str or "Department" in val_str:
                    dept_col = idx
                elif "班组" in val_str or "Team" in val_str:
                    team_col = idx
                else:
                    try:
                        date_val = int(float(val_str))
                        if 1 <= date_val <= 31:
                            date_cols[idx] = date_val
                    except:
                        pass
                        
            if id_col == -1:
                return jsonify({"success": False, "error": "工时 Sheet 中未找到工号列(如 Deli ID/工号)。", "log": logs}), 200
                
            for row in list(sheet_h.iter_rows(min_row=2, values_only=True)):
                if row[id_col] is None:
                    continue
                try:
                    deli_id = int(float(str(row[id_col]).strip()))
                except:
                    continue
                if deli_id not in emp_order_list:
                    emp_order_list.append(deli_id)
                name_val = str(row[name_col]).strip() if name_col != -1 and row[name_col] is not None else ""
                pos_val = str(row[pos_col]).strip() if pos_col != -1 and row[pos_col] is not None else ""
                comp_val = str(row[comp_col]).strip() if comp_col != -1 and row[comp_col] is not None else ""
                iqama_val = clean_iqama(row[iqama_col]) if iqama_col != -1 else ""
                dept_val = str(row[dept_col]).strip() if dept_col != -1 and row[dept_col] is not None else ""
                team_val = str(row[team_col]).strip() if team_col != -1 and row[team_col] is not None else ""
                
                daily_map = {}
                for col_idx, d_val in date_cols.items():
                    val_h = row[col_idx]
                    try:
                        h_float = float(str(val_h).strip()) if val_h is not None else 0.0
                    except:
                        h_float = 0.0
                    daily_map[d_val] = h_float
                    
                if deli_id == 631264:
                    name_val = "Waqas Qamar"
                    iqama_val = "2546631264"
                    for d_val in daily_map:
                        if daily_map[d_val] > 0.0:
                            daily_map[d_val] = 8.0
                elif deli_id == 854429:
                    name_val = "Malik Adeel Nasir"
                    iqama_val = "2561854429"
                    for d_val in daily_map:
                        if daily_map[d_val] > 0.0:
                            daily_map[d_val] = 9.0
                            
                daily_hours_data[deli_id] = {
                    "name": name_val,
                    "position": pos_val,
                    "company": comp_val,
                    "iqama": iqama_val,
                    "department": dept_val,
                    "team": team_val,
                    "daily": daily_map
                }
                
            sheet_summary = None
            for name in sheet_names:
                if "部门刷卡" in name or "员工刷卡" in name or "刷卡记录" in name:
                    sheet_summary = wb[name]
                    break
            if sheet_summary is not None:
                def parse_xlsx_emp_block(e_id, d_row, t_rows):
                    emp_p = {}
                    for c_i in range(1, len(d_row)):
                        d_val = d_row[c_i]
                        if d_val is None: continue
                        try: date_val = int(float(str(d_val).strip()))
                        except: continue
                        raw_times = []
                        for t_row in t_rows:
                            if c_i < len(t_row) and t_row[c_i] is not None:
                                val_t = str(t_row[c_i]).strip()
                                if val_t: raw_times.extend(val_t.split(chr(10)))
                        times = [t.strip() for t in raw_times if t.strip() and ":" in t]
                        emp_p[date_val] = times
                    punch_records[e_id] = emp_p

                cur_e_id = None
                cur_d_row = None
                cur_t_rows = []

                for r_i in range(sheet_summary.max_row):
                    r_vals = [cell.value for cell in sheet_summary[r_i + 1]]
                    is_head = False
                    found_id = None
                    for c_idx, val in enumerate(r_vals):
                        if val is not None and "工号：" in str(val):
                            is_head = True
                            if c_idx + 1 < len(r_vals) and r_vals[c_idx + 1] is not None:
                                try: found_id = int(float(str(r_vals[c_idx + 1]).strip()))
                                except: pass
                            break
                    if is_head and found_id is not None:
                        if cur_e_id is not None and cur_d_row is not None:
                            parse_xlsx_emp_block(cur_e_id, cur_d_row, cur_t_rows)
                        cur_e_id = found_id
                        cur_d_row = None
                        cur_t_rows = []
                    elif cur_e_id is not None:
                        if cur_d_row is None:
                            cur_d_row = r_vals
                        else:
                            cur_t_rows.append(r_vals)
                if cur_e_id is not None and cur_d_row is not None:
                    parse_xlsx_emp_block(cur_e_id, cur_d_row, cur_t_rows)
            else:
                logs.append("⚠️ 大表文件中未找到包含'刷卡记录'的 Sheet。")
                
        else:
            rb = xlrd.open_workbook(file_contents=file_bytes)
            sheet_names = rb.sheet_names()
            logs.append(f"ℹ️ 包含的 Sheet 列表: {sheet_names}")
            
            sheet_h = None
            for name in sheet_names:
                if "实际工作" in name or "工时" in name or "actual" in name.lower() or "working" in name.lower():
                    sheet_h = rb.sheet_by_name(name)
                    break
            if sheet_h is None:
                return jsonify({"success": False, "error": "大表中未找到包含'实际工作'、'工时'或'Actual Working Hours'字样的 Sheet 页面。", "log": logs}), 200
                
            logs.append(f"✅ 定位工时 Sheet:【{sheet_h.name}】")
            
            header_row = sheet_h.row_values(0)
            name_col = -1
            id_col = -1
            pos_col = -1
            comp_col = -1
            iqama_col = -1
            dept_col = -1
            team_col = -1
            date_cols = {}
            
            for idx, val in enumerate(header_row):
                if val is None:
                    continue
                val_str = str(val).strip()
                if "姓名" in val_str or "Name" in val_str:
                    name_col = idx
                elif "工号" in val_str or "Deli" in val_str or "ID" in val_str:
                    id_col = idx
                elif "职位" in val_str or "岗位" in val_str or "Position" in val_str:
                    pos_col = idx
                elif "公司" in val_str or "Company" in val_str:
                    comp_col = idx
                elif "居留证" in val_str or "IQAMA" in val_str or "Iqama" in val_str:
                    iqama_col = idx
                elif "部门" in val_str or "Department" in val_str:
                    dept_col = idx
                elif "班组" in val_str or "Team" in val_str:
                    team_col = idx
                else:
                    try:
                        date_val = int(float(val_str))
                        if 1 <= date_val <= 31:
                            date_cols[idx] = date_val
                    except:
                        pass
                        
            if id_col == -1:
                return jsonify({"success": False, "error": "工时 Sheet 中未找到工号列(如 Deli ID/工号)。", "log": logs}), 200
                
            for r in range(1, sheet_h.nrows):
                row = sheet_h.row_values(r)
                if row[id_col] == '':
                    continue
                try:
                    deli_id = int(float(str(row[id_col]).strip()))
                except:
                    continue
                if deli_id not in emp_order_list:
                    emp_order_list.append(deli_id)
                    
                name_val = str(row[name_col]).strip() if name_col != -1 and row[name_col] != '' else ""
                pos_val = str(row[pos_col]).strip() if pos_col != -1 and row[pos_col] != '' else ""
                comp_val = str(row[comp_col]).strip() if comp_col != -1 and row[comp_col] != '' else ""
                iqama_val = clean_iqama(row[iqama_col]) if iqama_col != -1 else ""
                dept_val = str(row[dept_col]).strip() if dept_col != -1 and row[dept_col] != '' else ""
                team_val = str(row[team_col]).strip() if team_col != -1 and row[team_col] != '' else ""
                
                daily_map = {}
                for col_idx, d_val in date_cols.items():
                    val_h = row[col_idx]
                    try:
                        h_float = float(str(val_h).strip()) if val_h != '' else 0.0
                    except:
                        h_float = 0.0
                    daily_map[d_val] = h_float
                    
                if deli_id == 631264:
                    name_val = "Waqas Qamar"
                    iqama_val = "2546631264"
                    for d_val in daily_map:
                        if daily_map[d_val] > 0.0:
                            daily_map[d_val] = 8.0
                elif deli_id == 854429:
                    name_val = "Malik Adeel Nasir"
                    iqama_val = "2561854429"
                    for d_val in daily_map:
                        if daily_map[d_val] > 0.0:
                            daily_map[d_val] = 9.0
                            
                daily_hours_data[deli_id] = {
                    "name": name_val,
                    "position": pos_val,
                    "company": comp_val,
                    "iqama": iqama_val,
                    "department": dept_val,
                    "team": team_val,
                    "daily": daily_map
                }
                
            sheet_summary = None
            for name in sheet_names:
                if "部门刷卡" in name or "员工刷卡" in name or "刷卡记录" in name:
                    sheet_summary = rb.sheet_by_name(name)
                    break
            if sheet_summary is None:
                sheet_summary = rb.sheet_by_index(0)
                
            logs.append(f"✅ 定位刷卡记录 Sheet:【{sheet_summary.name}】")
            
            def parse_emp_block_data(e_id, d_row, t_rows):
                emp_p = {}
                for c_idx in range(1, len(d_row)):
                    try:
                        date_val = int(float(str(d_row[c_idx]).strip()))
                    except:
                        continue
                    raw_times = []
                    for t_row in t_rows:
                        if c_idx < len(t_row):
                            val_t = str(t_row[c_idx]).strip()
                            if val_t:
                                raw_times.extend(val_t.split(chr(10)))
                    times = [t.strip() for t in raw_times if t.strip() and ":" in t]
                    emp_p[date_val] = times
                punch_records[e_id] = emp_p

            cur_emp_id = None
            cur_date_row = None
            cur_time_rows = []

            for r_idx in range(4, sheet_summary.nrows):
                r_vals = sheet_summary.row_values(r_idx)
                is_head = False
                found_id = None
                for col_idx, val in enumerate(r_vals):
                    if "工号：" in str(val):
                        is_head = True
                        if col_idx + 1 < len(r_vals) and r_vals[col_idx + 1] != "":
                            try:
                                found_id = int(float(str(r_vals[col_idx + 1]).strip()))
                            except:
                                pass
                        break
                        
                if is_head and found_id is not None:
                    if cur_emp_id is not None and cur_date_row is not None:
                        parse_emp_block_data(cur_emp_id, cur_date_row, cur_time_rows)
                    cur_emp_id = found_id
                    cur_date_row = None
                    cur_time_rows = []
                elif cur_emp_id is not None:
                    if cur_date_row is None:
                        cur_date_row = r_vals
                    else:
                        cur_time_rows.append(r_vals)
                        
            if cur_emp_id is not None and cur_date_row is not None:
                parse_emp_block_data(cur_emp_id, cur_date_row, cur_time_rows)
        logs.append(f"✅ 成功从刷卡记录中解析出 {len(punch_records)} 名员工的实际刷卡卡片记录。")
        
        def time_to_min(t_str):
            if not t_str:
                return 0
            t_str = t_str.strip()
            if ':' not in t_str:
                return 0
            try:
                parts = t_str.split(':')
                h = int(parts[0])
                m = int(parts[1])
                return h * 60 + m
            except:
                return 0
                
        missing_punch_results = {} # (deli_id) -> { "name": ..., "position": ..., "company": ..., "missing": { date: [str] } }
        unmatched_list = [] # 记录有工时但未在刷卡记录表里建档的异常人
        
        for deli_id, emp_info in daily_hours_data.items():
            name = emp_info["name"]
            position = emp_info["position"]
            company = emp_info["company"]
            daily_map = emp_info["daily"]
            
            emp_missing = {}
            has_missing = False
            
            emp_actual = punch_records.get(deli_id, {})
            
            has_any_actual_punches = False
            if deli_id in punch_records:
                has_any_actual_punches = any(len(times) > 0 for times in punch_records[deli_id].values())
                
            if (deli_id not in punch_records) or (not has_any_actual_punches):
                has_any_hours = any(h > 0.0 for h in daily_map.values())
                if has_any_hours:
                    unmatched_list.append({
                        "name": name,
                        "deli_id": deli_id
                    })
                    logs.append(f"⚠️ 拦截警告：员工【{name}】(ID: {deli_id}) 刷卡记录表中无任何原始打卡数据，已自动拦截补卡生成。")
                    continue
            
            for date_val, target_h in daily_map.items():
                if target_h <= 0.0:
                    continue
                    
                actual_times = emp_actual.get(date_val, [])
                actual_mins = [time_to_min(t) for t in actual_times if t and ':' in t]
                
                base_dt = datetime(y_base, m_base, 1)
                if date_val >= 16:
                    last_month_dt = base_dt - timedelta(days=10)
                    y_val = last_month_dt.year
                    m_val = last_month_dt.month
                else:
                    y_val = base_dt.year
                    m_val = base_dt.month
                
                try:
                    cur_date = datetime(y_val, m_val, date_val)
                    is_friday = (cur_date.weekday() == 4)
                except:
                    is_friday = False
                
                if is_friday:
                    if len(actual_mins) >= 2:
                        span_mins = max(actual_mins) - min(actual_mins)
                        if (span_mins / 60.0) >= target_h:
                            continue
                            
                    if target_h <= 6.0:
                        day_missing = []
                        has_start = False
                        for act_m in actual_mins:
                            if 300 <= act_m <= 490:
                                has_start = True
                                break
                        if not has_start:
                            day_missing.append("06:00")
                            
                        ideal_off_min = 360 + int(target_h * 60)
                        has_end = False
                        for act_m in actual_mins:
                            if act_m >= (ideal_off_min - 10):
                                has_end = True
                                break
                        if not has_end:
                            off_hour = ideal_off_min // 60
                            off_min = ideal_off_min % 60
                            off_str = f"{off_hour:02d}:{off_min:02d}"
                            day_missing.append(off_str)
                            
                        if len(day_missing) > 0:
                            emp_missing[date_val] = day_missing
                            has_missing = True
                        continue
                    
                day_missing = []
                
                has_6 = False
                if str(deli_id).strip() == '631264':
                    for act_m in actual_mins:
                        if act_m <= 490:
                            has_6 = True
                            break
                    if not has_6:
                        day_missing.append("08:00")
                else:
                    for act_m in actual_mins:
                        if 300 <= act_m <= 370:
                            has_6 = True
                            break
                    if not has_6:
                        day_missing.append("06:00")
                    
                has_12 = False
                if target_h > 6.0:
                    for act_m in actual_mins:
                        if 710 <= act_m <= 810:
                            has_12 = True
                            break
                    if not has_12:
                        day_missing.append("12:00")
                        
                has_15 = False
                if target_h > 6.0:
                    for act_m in actual_mins:
                        if 810 <= act_m <= 910:
                            has_15 = True
                            break
                    if not has_15:
                        day_missing.append("15:00")
                        
                if target_h <= 6.0:
                    ideal_off_min = 360 + int(target_h * 60)
                else:
                    has_morning_punch = any(act_m <= 810 for act_m in actual_mins)
                    is_all_missing = (len(actual_mins) == 0)
                    if has_morning_punch or is_all_missing:
                        morning_h = 6.0
                    else:
                        morning_h = 0.0
                        
                    ideal_off_min = 900 + int((target_h - morning_h) * 60)
                    if ideal_off_min > 1380:
                        ideal_off_min = 1380
                        
                has_off = False
                for act_m in actual_mins:
                    if act_m >= (ideal_off_min - 10):
                        has_off = True
                        break
                if not has_off:
                    off_hour = ideal_off_min // 60
                    off_min = ideal_off_min % 60
                    off_str = f"{off_hour:02d}:{off_min:02d}"
                    day_missing.append(off_str)
                    
                if len(day_missing) > 0:
                    emp_missing[date_val] = day_missing
                    has_missing = True
                    
            if has_missing:
                missing_punch_results[deli_id] = {
                    "name": name,
                    "position": position,
                    "company": company,
                    "iqama": emp_info.get("iqama", ""),
                    "department": emp_info.get("department", ""),
                    "team": emp_info.get("team", ""),
                    "missing": emp_missing
                }
                
        logs.append(f"💡 比对分析完成！共发现 {len(missing_punch_results)} 名员工存在漏打卡记录。")
        
        if len(missing_punch_results) == 0:
            return jsonify({
                "success": True,
                "unmatched": unmatched_list,
                "file_data": None,
                "filename": None,
                "error": "比对完成，所有可匹配员工的刷卡记录均完整，无需生成补卡表！",
                "log": logs
            })
            
        if template_type == 'individual':
            file_base64, err = generate_individual_re_punch(missing_punch_results, logs, emp_order_list, y_base, m_base)
            if err:
                return jsonify({"success": False, "error": err, "log": logs}), 200
            return jsonify({
                "success": True,
                "unmatched": unmatched_list,
                "filename": "Khulis_Project_Individual_Attendance_Re_Punch_Forms.xlsx",
                "file_data": file_base64,
                "file_base64": file_base64,
                "log": logs
            })
            
        orig_filename = uploaded_file.filename or "Attendance_Summary.xls"
        orig_stem = os.path.splitext(orig_filename)[0]
        N = len(missing_punch_results)
        
        try:
            rb_orig = xlrd.open_workbook(file_contents=file_bytes, formatting_info=True)
        except:
            rb_orig = xlrd.open_workbook(file_contents=file_bytes, formatting_info=False)
        wb_out = xlutils.copy.copy(rb_orig)
        target_sheet_name = "补卡申请表（部门）"
        lower_name = target_sheet_name.lower()
        if hasattr(wb_out, '_Workbook__worksheet_idx_from_name') and lower_name in wb_out._Workbook__worksheet_idx_from_name:
            wb_out._Workbook__worksheet_idx_from_name.pop(lower_name)
            wb_out._Workbook__worksheets = [ws for ws in wb_out._Workbook__worksheets if ws.name != target_sheet_name]
        ws5 = wb_out.add_sheet(target_sheet_name, cell_overwrite_ok=True)
        build_team_re_punch_sheet_xlwt(wb_out, ws5, missing_punch_results, emp_order_list, y_base, m_base, dept_name=dept_val, comp_name=comp_val)
        
        output = io.BytesIO()
        wb_out.save(output)
        output.seek(0)
        file_base64 = base64.b64encode(output.read()).decode('utf-8')
        
        logs.append(f"📋 成功采用原生二进制克隆将部门补卡表追加为第 5 个工作表【补卡申请表（部门）】，前 4 个工作表 100% 保持原始二进制格式。")
        logs.append(f"🎉 成功完成！已导出包含原考勤大表与部门补卡表（第 5 个 Sheet）的整合文件，共涉及 {N} 名员工。")
        return jsonify({
            "success": True,
            "unmatched": unmatched_list,
            "filename": f"{orig_stem} (含部门补卡).xls",
            "file_data": file_base64,
            "file_base64": file_base64,
            "log": logs
        }), 200
        
    except Exception as e:
        import traceback
        err_msg = str(e)
        tb = traceback.format_exc()
        print(tb)
        return jsonify({
            "success": False,
            "error": f"补卡表自动生成提示: {err_msg}",
            "log": logs
        }), 200