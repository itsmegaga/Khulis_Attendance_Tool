import os
import io
import re
import math
import copy
import base64
import random
from datetime import datetime, timedelta
from flask import Flask, request, jsonify, send_from_directory, send_file
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import xlrd
import xlwt
import xlutils.copy

app = Flask(__name__, static_folder='..', static_url_path='')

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
    style_rule_val_en = get_xlwt_style(font_name='Times New Roman', font_height=400, bold=False, border_thin=True, align_h=xlwt.Alignment.HORZ_LEFT)
    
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

def clean_iqama(val):
    if val is None or val == '':
        return ""
    val_str = str(val).strip()
    if val_str.endswith('.0'):
        return val_str[:-2]
    return val_str

def get_asset_path(filename):
    current_dir = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(current_dir, 'assets', filename)

@app.route('/')
def index():
    return send_from_directory(app.static_folder, 'index.html')

@app.route('/<path:path>')
def serve_static(path):
    return send_from_directory(app.static_folder, path)

@app.after_request
def add_header(response):
    if not request.path.startswith('/api/'):
        response.headers['Cache-Control'] = 'no-cache, no-store, must-revalidate'
        response.headers['Pragma'] = 'no-cache'
        response.headers['Expires'] = '0'
    return response

def color_index_to_hex(palette, colour_idx):
    if colour_idx is None:
        return None
    rgb = palette.get(colour_idx)
    if rgb:
        r, g, b = rgb
        return f"{r:02X}{g:02X}{b:02X}"
    return None

def xls_border_to_openpyxl_style(line_style):
    style_map = {
        0: None,
        1: 'thin',
        2: 'medium',
        3: 'dashed',
        4: 'dotted',
        5: 'thick',
        6: 'double',
        7: 'hair',
        8: 'mediumDashed',
        9: 'dashDot',
        10: 'mediumDashDot',
        11: 'dashDotDot',
        12: 'mediumDashDotDot',
        13: 'slantDashDot'
    }
    return style_map.get(line_style, None)

def xls_to_openpyxl_with_styles(file_bytes):
    try:
        rb = xlrd.open_workbook(file_contents=file_bytes, formatting_info=True)
    except:
        rb = xlrd.open_workbook(file_contents=file_bytes, formatting_info=False)
        
    palette = rb.colour_map
    wb_new = openpyxl.Workbook()
    wb_new.remove(wb_new.active)
    
    font_cache = {}
    fill_cache = {}
    border_cache = {}
    align_cache = {}
    
    for sheet_idx in range(rb.nsheets):
        rs = rb.sheet_by_index(sheet_idx)
        ws_new = wb_new.create_sheet(title=rs.name)
        try:
            ws_new.views.sheetView[0].showGridLines = True
        except:
            pass
            
        has_formatting = hasattr(rs, 'cell_xf_index')
        
        for r in range(rs.nrows):
            for c in range(rs.ncols):
                cell_type = rs.cell_type(r, c)
                cell_val = rs.cell_value(r, c)
                if cell_type == xlrd.XL_CELL_DATE:
                    try:
                        date_tuple = xlrd.xldate_as_tuple(cell_val, rb.datemode)
                        cell_val = datetime(*date_tuple)
                    except:
                        pass
                elif cell_type == xlrd.XL_CELL_NUMBER:
                    if isinstance(cell_val, float) and cell_val.is_integer():
                        cell_val = int(cell_val)
                elif cell_type == xlrd.XL_CELL_BOOLEAN:
                    cell_val = bool(cell_val)
                    
                cell = ws_new.cell(row=r + 1, column=c + 1, value=cell_val)
                
                if has_formatting:
                    try:
                        xf_idx = rs.cell_xf_index(r, c)
                        xf = rb.xf_list[xf_idx]
                        
                        # 1. 字体
                        if xf_idx not in font_cache:
                            f_obj = rb.font_list[xf.font_index]
                            f_color = color_index_to_hex(palette, f_obj.colour_index)
                            font_cache[xf_idx] = Font(
                                name=f_obj.name,
                                size=max(6, f_obj.height / 20.0),
                                bold=bool(f_obj.bold),
                                italic=bool(f_obj.italic),
                                underline='single' if f_obj.underlined else None,
                                color=f_color if (f_color and f_color != '000000') else None
                            )
                        cell.font = font_cache[xf_idx]
                        
                        # 2. 单元格背景填充
                        if xf_idx not in fill_cache:
                            bg = xf.background
                            if bg.fill_pattern == 1:
                                hex_col = color_index_to_hex(palette, bg.pattern_colour_index)
                                if hex_col and hex_col != 'FFFFFF':
                                    fill_cache[xf_idx] = PatternFill(fill_type='solid', start_color=hex_col, end_color=hex_col)
                                else:
                                    fill_cache[xf_idx] = None
                            else:
                                fill_cache[xf_idx] = None
                        if fill_cache[xf_idx] is not None:
                            cell.fill = fill_cache[xf_idx]
                            
                        # 3. 对齐
                        if xf_idx not in align_cache:
                            al = xf.alignment
                            h_map = {0: None, 1: 'left', 2: 'center', 3: 'right', 4: 'fill', 5: 'justify', 6: 'centerContinuous', 7: 'distributed'}
                            v_map = {0: 'top', 1: 'center', 2: 'bottom', 3: 'justify', 4: 'distributed'}
                            h_align = h_map.get(al.hor_align, None)
                            v_align = v_map.get(al.vert_align, 'center')
                            wrap = bool(al.text_wrap_sub_fields if hasattr(al, 'text_wrap_sub_fields') else (al.wrap_text if hasattr(al, 'wrap_text') else False))
                            align_cache[xf_idx] = Alignment(horizontal=h_align, vertical=v_align, wrap_text=wrap)
                        cell.alignment = align_cache[xf_idx]
                        
                        # 4. 边框
                        if xf_idx not in border_cache:
                            bd = xf.border
                            l_st = xls_border_to_openpyxl_style(bd.left_line_style)
                            r_st = xls_border_to_openpyxl_style(bd.right_line_style)
                            t_st = xls_border_to_openpyxl_style(bd.top_line_style)
                            b_st = xls_border_to_openpyxl_style(bd.bottom_line_style)
                            
                            l_col = color_index_to_hex(palette, bd.left_colour_index) or '000000'
                            r_col = color_index_to_hex(palette, bd.right_colour_index) or '000000'
                            t_col = color_index_to_hex(palette, bd.top_colour_index) or '000000'
                            b_col = color_index_to_hex(palette, bd.bottom_colour_index) or '000000'
                            
                            left_side = Side(style=l_st, color=l_col) if l_st else None
                            right_side = Side(style=r_st, color=r_col) if r_st else None
                            top_side = Side(style=t_st, color=t_col) if t_st else None
                            bottom_side = Side(style=b_st, color=b_col) if b_st else None
                            
                            if l_st or r_st or t_st or b_st:
                                border_cache[xf_idx] = Border(left=left_side, right=right_side, top=top_side, bottom=bottom_side)
                            else:
                                border_cache[xf_idx] = None
                                
                        if border_cache[xf_idx] is not None:
                            cell.border = border_cache[xf_idx]
                    except:
                        pass
                        
            # 复制行高与隐藏属性
            if hasattr(rs, 'rowinfo_map') and r in rs.rowinfo_map:
                r_info = rs.rowinfo_map[r]
                ws_new.row_dimensions[r + 1].height = r_info.height / 20.0
                if r_info.hidden:
                    ws_new.row_dimensions[r + 1].hidden = True
                
        # 复制列宽与隐藏属性 (不强加宽度放大限制，保留精确宽度如 A 列 0.14)
        if hasattr(rs, 'colinfo_map') and len(rs.colinfo_map) > 0:
            for c, c_info in rs.colinfo_map.items():
                w = c_info.width / 256.0
                col_let = get_column_letter(c + 1)
                ws_new.column_dimensions[col_let].width = w
                if c_info.hidden:
                    ws_new.column_dimensions[col_let].hidden = True
        else:
            for c in range(rs.ncols):
                try:
                    w = rs.col(c).width / 256.0
                    ws_new.column_dimensions[get_column_letter(c + 1)].width = w
                except:
                    pass
                    
        # 复制合并单元格
        if hasattr(rs, 'merged_cells'):
            for crange in rs.merged_cells:
                rlo, rhi, clo, chi = crange
                ws_new.merge_cells(
                    start_row=rlo + 1, end_row=rhi,
                    start_column=clo + 1, end_column=chi
                )
                
    return wb_new

def append_re_punch_sheet_to_workbook(target_wb, source_ws, target_title="补卡申请表（部门）"):
    sheet_title = target_title
    if sheet_title in target_wb.sheetnames:
        target_wb.remove(target_wb[sheet_title])
        
    dest_ws = target_wb.create_sheet(title=sheet_title)
    
    # 1. 复制列宽
    for col_letter, col_dim in source_ws.column_dimensions.items():
        if col_dim.width is not None:
            dest_ws.column_dimensions[col_letter].width = col_dim.width
            
    # 2. 复制行高
    for row_idx, row_dim in source_ws.row_dimensions.items():
        if row_dim.height is not None:
            dest_ws.row_dimensions[row_idx].height = row_dim.height
            
    # 3. 复制所有单元格数据及样式
    for row in source_ws.iter_rows():
        for cell in row:
            dest_cell = dest_ws.cell(row=cell.row, column=cell.column, value=cell.value)
            if cell.has_style:
                dest_cell.font = copy.copy(cell.font)
                dest_cell.border = copy.copy(cell.border)
                dest_cell.fill = copy.copy(cell.fill)
                dest_cell.number_format = copy.copy(cell.number_format)
                dest_cell.protection = copy.copy(cell.protection)
                dest_cell.alignment = copy.copy(cell.alignment)
                
    # 4. 复制合并单元格
    for rng in source_ws.merged_cells.ranges:
        dest_ws.merge_cells(str(rng))
        
    # 5. 复制页面与打印配置
    dest_ws.page_setup.orientation = source_ws.page_setup.orientation
    dest_ws.page_setup.paperSize = source_ws.page_setup.paperSize
    dest_ws.sheet_properties.pageSetUpPr.fitToPage = source_ws.sheet_properties.pageSetUpPr.fitToPage
    dest_ws.page_setup.fitToWidth = source_ws.page_setup.fitToWidth
    dest_ws.page_setup.fitToHeight = source_ws.page_setup.fitToHeight
    if source_ws.print_area:
        dest_ws.print_area = source_ws.print_area
        
    return dest_ws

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


@app.route('/api/generate_re_punch', methods=['POST'])
def generate_re_punch_correction():
    logs = []
    logs.append("🔍 启动单文件工时智能比对与补卡生成引擎...")
    try:
        template_type = request.form.get('template_type', 'team')
        uploaded_file = request.files.get('file')
        if not uploaded_file:
            return jsonify({"success": False, "error": "必须上传考勤汇总大表文件。"}), 400
            
        # 接收前端显式指定的年份与月份，用以精准判断周五和日期星期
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
            
            # 1. 查找工时 Sheet
            sheet_h = None
            for name in sheet_names:
                if "实际工作" in name or "工时" in name or "actual" in name.lower() or "working" in name.lower():
                    sheet_h = wb[name]
                    break
            if sheet_h is None:
                return jsonify({"success": False, "error": "大表中未找到包含'实际工作'、'工时'或'Actual Working Hours'字样的 Sheet 页面。", "log": logs}), 400
                
            logs.append(f"✅ 定位工时 Sheet:【{sheet_h.title}】")
            
            # 解析工时表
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
                return jsonify({"success": False, "error": "工时 Sheet 中未找到工号列(如 Deli ID/工号)。", "log": logs}), 400
                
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
                    
                # 针对 Waqas Qamar 与 Malik Adeel Nasir 两个特定员工的内置标准资料与工时重置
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
                
            # 2. 查找打卡记录 Sheet
            sheet_summary = None
            for name in sheet_names:
                if "部门刷卡" in name or "员工刷卡" in name or "刷卡记录" in name:
                    sheet_summary = wb[name]
                    break
            if sheet_summary is not None:
                logs.append(f"✅ 定位刷卡记录 Sheet:【{sheet_summary.title}】")
                r_idx = 0
                max_r = sheet_summary.max_row
                while r_idx < max_r:
                    row_vals = [cell.value for cell in sheet_summary[r_idx + 1]]
                    is_emp_head = False
                    emp_id = None
                    for c_idx, val in enumerate(row_vals):
                        if val is not None and '工号：' in str(val):
                            is_emp_head = True
                            if c_idx + 1 < len(row_vals) and row_vals[c_idx + 1] is not None:
                                try:
                                    emp_id = int(float(str(row_vals[c_idx + 1]).strip()))
                                except:
                                    pass
                    if is_emp_head and emp_id is not None:
                        if r_idx + 1 < max_r:
                            date_row = [cell.value for cell in sheet_summary[r_idx + 2]]
                            
                            # 动态向下收集所有打卡时间行，直到遇到下一个包含 "工号：" 的行或到达表尾
                            time_rows = []
                            scan_r = r_idx + 2
                            while scan_r < max_r:
                                scan_row_vals = [cell.value for cell in sheet_summary[scan_r + 1]]
                                is_next_head = False
                                for v in scan_row_vals:
                                    if v is not None and '工号：' in str(v):
                                        is_next_head = True
                                        break
                                if is_next_head:
                                    break
                                time_rows.append(scan_row_vals)
                                scan_r += 1
                                
                            emp_punches = {}
                            for c_i in range(1, len(date_row)):
                                d_val = date_row[c_i]
                                if d_val is None:
                                    continue
                                try:
                                    date_val = int(float(str(d_val).strip()))
                                except:
                                    continue
                                    
                                raw_times = []
                                for t_row in time_rows:
                                    if c_i < len(t_row) and t_row[c_i] is not None:
                                        val_t = str(t_row[c_i]).strip()
                                        if val_t:
                                            raw_times.extend(val_t.split('\n'))
                                times = [t.strip() for t in raw_times if t.strip() and ':' in t]
                                emp_punches[date_val] = times
                            punch_records[emp_id] = emp_punches
                            r_idx = scan_r
                        else:
                            r_idx += 1
                    else:
                        r_idx += 1
            else:
                logs.append("⚠️ 大表文件中未找到包含'刷卡记录'的 Sheet。")
                
        else:
            # xls 格式 (最常用格式)
            rb = xlrd.open_workbook(file_contents=file_bytes)
            sheet_names = rb.sheet_names()
            logs.append(f"ℹ️ 包含的 Sheet 列表: {sheet_names}")
            
            # 1. 查找工时 Sheet
            sheet_h = None
            for name in sheet_names:
                if "实际工作" in name or "工时" in name or "actual" in name.lower() or "working" in name.lower():
                    sheet_h = rb.sheet_by_name(name)
                    break
            if sheet_h is None:
                return jsonify({"success": False, "error": "大表中未找到包含'实际工作'、'工时'或'Actual Working Hours'字样的 Sheet 页面。", "log": logs}), 400
                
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
                return jsonify({"success": False, "error": "工时 Sheet 中未找到工号列(如 Deli ID/工号)。", "log": logs}), 400
                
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
                    
                # 针对 Waqas Qamar 与 Malik Adeel Nasir 两个特定员工的内置标准资料与工时重置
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
                
            # 2. 查找打卡记录 Sheet
            sheet_summary = None
            for name in sheet_names:
                if "部门刷卡" in name or "员工刷卡" in name or "刷卡记录" in name:
                    sheet_summary = rb.sheet_by_name(name)
                    break
            if sheet_summary is None:
                # 兼容旧底本第0个
                sheet_summary = rb.sheet_by_index(0)
                
            logs.append(f"✅ 定位刷卡记录 Sheet:【{sheet_summary.name}】")
            
            r = 4
            while r < sheet_summary.nrows:
                row_vals = sheet_summary.row_values(r)
                is_emp_head = False
                emp_id = None
                for col_idx in range(len(row_vals)):
                    val = str(row_vals[col_idx])
                    if '工号：' in val:
                        is_emp_head = True
                        if col_idx + 1 < len(row_vals) and row_vals[col_idx + 1] != '':
                            try:
                                emp_id = int(float(str(row_vals[col_idx + 1]).strip()))
                            except:
                                pass
                if is_emp_head and emp_id is not None:
                    if r + 1 < sheet_summary.nrows:
                        date_row = sheet_summary.row_values(r + 1)
                        
                        # 动态向下收集所有打卡时间行，直到遇到下一个包含 "工号：" 的行或到达表尾
                        time_rows = []
                        scan_r = r + 2
                        while scan_r < sheet_summary.nrows:
                            scan_row_vals = sheet_summary.row_values(scan_r)
                            is_next_head = False
                            for v in scan_row_vals:
                                if '工号：' in str(v):
                                    is_next_head = True
                                    break
                            if is_next_head:
                                break
                            time_rows.append(scan_row_vals)
                            scan_r += 1
                            
                        emp_punches = {}
                        for c_idx in range(1, len(date_row)):
                            try:
                                date_val = int(float(str(date_row[c_idx]).strip()))
                            except:
                                continue
                            raw_times = []
                            for t_row in time_rows:
                                if c_idx < len(t_row):
                                    val_t = str(t_row[c_idx]).strip()
                                    if val_t:
                                        raw_times.extend(val_t.split('\n'))
                            times = [t.strip() for t in raw_times if t.strip() and ':' in t]
                            emp_punches[date_val] = times
                        punch_records[emp_id] = emp_punches
                        r = scan_r
                    else:
                        r += 1
                else:
                    r += 1
                    
        logs.append(f"✅ 成功从刷卡记录中解析出 {len(punch_records)} 名员工的实际刷卡卡片记录。")
        
        # 3. 辅助函数：将时间转换为分钟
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
                
        # 4. 执行反推与漏卡比对
        missing_punch_results = {} # (deli_id) -> { "name": ..., "position": ..., "company": ..., "missing": { date: [str] } }
        unmatched_list = [] # 记录有工时但未在刷卡记录表里建档的异常人
        
        for deli_id, emp_info in daily_hours_data.items():
            name = emp_info["name"]
            position = emp_info["position"]
            company = emp_info["company"]
            daily_map = emp_info["daily"]
            
            emp_missing = {}
            has_missing = False
            
            # 获取该员工刷卡记录
            emp_actual = punch_records.get(deli_id, {})
            
            # 安全防护拦截：若该出勤员工未在打卡汇总表中建档，或者虽然建档但没有任何原始打卡记录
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
                    
                # 实际打卡点分钟数列表
                actual_times = emp_actual.get(date_val, [])
                actual_mins = [time_to_min(t) for t in actual_times if t and ':' in t]
                
                # 判定当前 date_val 在考勤周期中对应的星期几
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
                
                # 周五特判：全天加班不强制平时的固定时间点打卡
                if is_friday:
                    # 1. 检查实际打卡跨度是否满足工时 (短班或长班打卡跨度满足工时均免除补卡)
                    if len(actual_mins) >= 2:
                        span_mins = max(actual_mins) - min(actual_mins)
                        if (span_mins / 60.0) >= target_h:
                            # 满足打卡跨度，无需补卡
                            continue
                            
                    # 2. 如果不满足跨度，且当天总工时 target_h <= 6.0 (连续短班加班)
                    #    则只需为其补录连续班次的上班和下班两卡点 (06:00 和 06:00 + target_h)
                    if target_h <= 6.0:
                        day_missing = []
                        # 早上上班卡
                        has_start = False
                        for act_m in actual_mins:
                            if 300 <= act_m <= 490: # 只要在早上 05:00 - 08:10 之间有任意打卡即视为打过上班卡
                                has_start = True
                                break
                        if not has_start:
                            day_missing.append("06:00")
                            
                        # 下班退场卡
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
                    
                    # 3. 如果不满足跨度，且当天总工时 target_h > 6.0 (即长班分段加班)
                    #    则直接退出周五特判，流向平时正常的四卡点比对逻辑进行严密核查，以精准抓出中午或下午的缺卡！
                
                day_missing = []
                
                # 1. 判定理想早班上班点 (只能提前不能延迟)
                has_6 = False
                if str(deli_id).strip() == '631264': # Waqas Qamar (HSSE MANAGER): 8:00 上班，08:10 (490分钟) 前打卡均有效
                    for act_m in actual_mins:
                        if act_m <= 490:
                            has_6 = True
                            break
                    if not has_6:
                        day_missing.append("08:00")
                else: # 普通员工: 6:00 上班，区间为 5:00 - 6:10 (允许10分钟迟到容差)
                    for act_m in actual_mins:
                        if 300 <= act_m <= 370:
                            has_6 = True
                            break
                    if not has_6:
                        day_missing.append("06:00")
                    
                # 2. 判定中午下班点 (12:00, 720分钟，允许提前10分钟至 11:50)
                has_12 = False
                if target_h > 6.0:
                    for act_m in actual_mins:
                        if 710 <= act_m <= 810:  # 11:50 - 13:30
                            has_12 = True
                            break
                    if not has_12:
                        day_missing.append("12:00")
                        
                # 3. 判定下午上班点 (15:00, 900分钟，只能提前不能延迟)
                has_15 = False
                if target_h > 6.0:
                    for act_m in actual_mins:
                        if 810 <= act_m <= 910:  # 13:30 - 15:10 (允许10分钟迟到容差)
                            has_15 = True
                            break
                    if not has_15:
                        day_missing.append("15:00")
                        
                # 4. 判定下午/晚上下班卡 (理想下午/晚上离场点为 ideal_off_min，只能延迟不能提前)
                if target_h <= 6.0:
                    ideal_off_min = 360 + int(target_h * 60)
                else:
                    # 优先补上午规则：当天总工时 > 6h
                    # 只要上午有任意打卡轨迹 (时间在中午 13:30 之前) 或 全天完全没有打卡
                    # 则默认上午已客观完成了 6.0h，让员工优先补上午的漏卡，而不是往后顺延惩罚性地补深夜下班卡
                    has_morning_punch = any(act_m <= 810 for act_m in actual_mins)
                    is_all_missing = (len(actual_mins) == 0)
                    
                    if has_morning_punch or is_all_missing:
                        morning_h = 6.0
                    else:
                        morning_h = 0.0
                        
                    ideal_off_min = 900 + int((target_h - morning_h) * 60)
                    if ideal_off_min > 1380:  # 封顶至 23:00 计
                        ideal_off_min = 1380
                        
                # 下班卡判定规则：允许提前10分钟，刷卡记录最大分钟数必须 >= 理想下班分钟数 - 10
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
            
        # 5. 加载模板并填充生成补卡申请表
        if template_type == 'individual':
            file_base64, err = generate_individual_re_punch(missing_punch_results, logs, emp_order_list, y_base, m_base)
            if err:
                return jsonify({"success": False, "error": err, "log": logs}), 500
            return jsonify({
                "success": True,
                "unmatched": unmatched_list,
                "filename": "Khulis_Project_Individual_Attendance_Re_Punch_Forms.xlsx",
                "file_data": file_base64,
                "file_base64": file_base64,
                "log": logs
            })
            
        template_path = get_asset_path("(Team)Khulis Project Attendance Re Punch Correction Application Form.xlsx")
        if not os.path.exists(template_path):
            template_path = get_asset_path("template_re_punch_correction.xlsx")
            
        if not os.path.exists(template_path):
            return jsonify({"success": False, "error": f"补卡表模板文件未找到: {template_path}", "log": logs}), 500
            
        wb_template = openpyxl.load_workbook(template_path)
        
        # 定位 '补卡申请表（部门）' Sheet
        sheet_name_target = None
        for sname in wb_template.sheetnames:
            if "部门" in sname or "Department" in sname:
                sheet_name_target = sname
                break
        if sheet_name_target is None:
            sheet_name_target = wb_template.sheetnames[0]
            
        ws = wb_template[sheet_name_target]
        logs.append(f"📂 成功加载模板 Sheet:【{sheet_name_target}】。开始进行动态行调整与填充...")
        
        # 备份原本 Row 12 中所有列的官方样式，以此实现所有填充资料格式、字体、字号的 100% 绝对一致
        col_styles = {}
        for col in range(1, ws.max_column + 1):
            c_cell = ws.cell(row=12, column=col)
            col_styles[col] = {
                "font": copy.copy(c_cell.font) if c_cell.font else None,
                "border": copy.copy(c_cell.border) if c_cell.border else None,
                "fill": copy.copy(c_cell.fill) if c_cell.fill else None,
                "number_format": copy.copy(c_cell.number_format) if c_cell.number_format else None,
                "protection": copy.copy(c_cell.protection) if c_cell.protection else None,
                "alignment": copy.copy(c_cell.alignment) if c_cell.alignment else None,
            }
            
        # 获取待填充人员列表
        if emp_order_list:
            sorted_deli_ids = [d_id for d_id in emp_order_list if d_id in missing_punch_results]
            for d_id in missing_punch_results:
                if d_id not in sorted_deli_ids:
                    sorted_deli_ids.append(d_id)
        else:
            sorted_deli_ids = sorted(missing_punch_results.keys())
        N = len(sorted_deli_ids)
        
        # 模板原始预留行数是 Row 12 到 Row 24 (共 13 行)
        original_rows = 13
        
        # 样式克隆函数
        def copy_row_style(ws, src_row, dest_row):
            ws.row_dimensions[dest_row].height = ws.row_dimensions[src_row].height
            for col in range(1, ws.max_column + 1):
                src_cell = ws.cell(row=src_row, column=col)
                dest_cell = ws.cell(row=dest_row, column=col)
                
                if src_cell.has_style:
                    dest_cell.font = copy.copy(src_cell.font)
                    dest_cell.border = copy.copy(src_cell.border)
                    dest_cell.fill = copy.copy(src_cell.fill)
                    dest_cell.number_format = copy.copy(src_cell.number_format)
                    dest_cell.protection = copy.copy(src_cell.protection)
                    dest_cell.alignment = copy.copy(src_cell.alignment)
                    
        # 动态增删行
        offset = N - original_rows  # N - 13
        
        # 备份并从表中移出 26 行及以后的合并单元格（因为移动行时 openpyxl 无法智能平移它们，导致损坏）
        merged_to_move = []
        for r in list(ws.merged_cells.ranges):
            if r.min_row >= 26:
                merged_to_move.append(r)
                
        for r in merged_to_move:
            ws.merged_cells.remove(r)
            
        # 备份并移出 26 行及以后的行高
        row_heights = {}
        for r in range(26, ws.max_row + 1):
            if ws.row_dimensions[r].height is not None:
                row_heights[r] = ws.row_dimensions[r].height
                
        if N > original_rows:
            # 需要在第 24 行后插入多余的行
            ws.insert_rows(25, offset)
            for r_idx in range(25, 12 + N):
                # 以原始模板第 12 行为模板进行样式克隆
                copy_row_style(ws, 12, r_idx)
            logs.append(f"➕ 检测到待补卡人员为 {N} 人，多于模板预留的 13 人。成功自动插入并美化 {offset} 行。")
        elif N < original_rows:
            # 删除第 12 + N 行起的空白行
            # 待删除的行数是 -offset
            ws.delete_rows(12 + N, -offset)
            logs.append(f"➖ 检测到待补卡人员为 {N} 人，少于模板预留的 13 人。成功自动物理删减 {-offset} 行多余空白，精简排版。")
        else:
            logs.append(f"ℹ️ 检测到待补卡人员正好为 13 人，保持原始模板预留行，直接填充。")
            
        # 恢复并平移 26 行及以后的行高配置
        for r in list(row_heights.keys()):
            ws.row_dimensions[r].height = None
        for r, h in row_heights.items():
            ws.row_dimensions[r + offset].height = h
            
        # 恢复并平移 26 行及以后的合并单元格配置
        for r in merged_to_move:
            new_coord = f"{get_column_letter(r.min_col)}{r.min_row + offset}:{get_column_letter(r.max_col)}{r.max_row + offset}"
            ws.merge_cells(new_coord)
            
            
        # 填充日期列索引
        # 表头日期行是第 11 行 (Row 11)
        date_header = [ws.cell(row=11, column=c).value for c in range(1, ws.max_column + 1)]
        col_date_map = {} # date_int -> col_1_indexed
        for idx, val in enumerate(date_header):
            if val is not None:
                try:
                    d_int = int(float(str(val).strip()))
                    if 1 <= d_int <= 31:
                        col_date_map[d_int] = idx + 1
                except:
                    pass
                    
        # 写入人员数据
        for i, deli_id in enumerate(sorted_deli_ids):
            target_row = 12 + i
            emp_data = missing_punch_results[deli_id]
            
            # 先对整行 1 至 max_column 的每个单元格强制套用备份的样式，确保字体字号、边框和填充色完全相同
            for col in range(1, ws.max_column + 1):
                cell = ws.cell(row=target_row, column=col)
                st = col_styles.get(col)
                if st:
                    if st["font"]: cell.font = copy.copy(st["font"])
                    if st["border"]: cell.border = copy.copy(st["border"])
                    if st["fill"]: cell.fill = copy.copy(st["fill"])
                    if st["number_format"]: cell.number_format = copy.copy(st["number_format"])
                    if st["protection"]: cell.protection = copy.copy(st["protection"])
                    if st["alignment"]: cell.alignment = copy.copy(st["alignment"])
            
            # A列 (序号)
            ws.cell(row=target_row, column=1, value=i+1)
            # B列 (姓名)
            ws.cell(row=target_row, column=2, value=emp_data["name"])
            # C列 (工号)
            ws.cell(row=target_row, column=3, value=str(deli_id))
            # D列 (职位)
            ws.cell(row=target_row, column=4, value=emp_data["position"])
            # E列 (公司)
            ws.cell(row=target_row, column=5, value=emp_data["company"])
            
            # 设置基本信息的对齐方式（保留备份的字体样式，微调 alignment）
            for col_c in range(1, 6):
                cell_c = ws.cell(row=target_row, column=col_c)
                if col_c == 2:
                    cell_c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                else:
                    cell_c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                    
            # 填充补卡日期数据
            missing_map = emp_data["missing"]
            for date_val, punches in missing_map.items():
                if date_val in col_date_map:
                    col_target = col_date_map[date_val]
                    punch_str = "\n".join(punches)
                    cell_punch = ws.cell(row=target_row, column=col_target, value=punch_str)
                    
                    # 强力统一字号为 20，并保留原单元格字体名称、颜色、粗斜体样式
                    orig_font = cell_punch.font
                    if orig_font:
                        cell_punch.font = Font(name=orig_font.name, size=20, bold=orig_font.bold, italic=orig_font.italic, color=orig_font.color)
                    else:
                        cell_punch.font = Font(size=20)
                        
                    # 样式适配：设置该格自动换行和居中对齐
                    cell_punch.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                    
            # 自动调整行高，防止多行换行时被折叠看不清 (由于字号调整为 20，行高乘数由 20 调大至 28，基准高度调大至 35)
            max_punches = 1
            for d_val, punches in missing_map.items():
                max_punches = max(max_punches, len(punches))
            ws.row_dimensions[target_row].height = max(35, max_punches * 28 + 10)
            
        # 页面打印设置：横向排版，将所有列缩放至一页宽，高度自动分页，完整置于打印区内
        ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        
        # 动态指定精确打印区域 (例如 A1 到最后一列最后一行的区域)
        try:
            max_col_let = get_column_letter(ws.max_column)
            ws.print_area = f"A1:{max_col_let}{ws.max_row}"
        except Exception as pe:
            logs.append(f"ℹ️ 设定打印区域时遇到轻微异常: {str(pe)}")
            
        # 6. 保存并返回 (针对部门表：追加在上传文件后生成第 5 个 Sheet)
        orig_filename = uploaded_file.filename or "Attendance_Summary.xls"
        orig_stem = os.path.splitext(orig_filename)[0]
        
        if not orig_filename.lower().endswith('.xlsx'):
            # 原汁原味二进制克隆：前 4 个 Sheet 100% 毫无变形，追加第 5 个 Sheet
            try:
                rb_orig = xlrd.open_workbook(file_contents=file_bytes, formatting_info=True)
            except:
                rb_orig = xlrd.open_workbook(file_contents=file_bytes, formatting_info=False)
            wb_out = xlutils.copy.copy(rb_orig)
            ws5 = wb_out.add_sheet("补卡申请表（部门）", cell_overwrite_ok=True)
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
            })
        else:
            # .xlsx 格式通过 openpyxl 追加
            wb_result = openpyxl.load_workbook(io.BytesIO(file_bytes))
            re_punch_title = ws.title if ws.title else "补卡申请表（部门）"
            append_re_punch_sheet_to_workbook(wb_result, ws, target_title=re_punch_title)
            
            logs.append(f"📋 成功将部门补卡申请表追加为上传文件的第 {len(wb_result.sheetnames)} 个 Sheet:【{re_punch_title}】。")
            
            output = io.BytesIO()
            wb_result.save(output)
            output.seek(0)
            file_base64 = base64.b64encode(output.read()).decode('utf-8')
            
            logs.append(f"🎉 成功完成！已导出包含原考勤大表与部门补卡表（第 {len(wb_result.sheetnames)} 个 Sheet）的整合文件，共涉及 {N} 名员工。")
            return jsonify({
                "success": True,
                "unmatched": unmatched_list,
                "filename": f"{orig_stem} (含部门补卡).xlsx",
                "file_data": file_base64,
                "file_base64": file_base64,
                "log": logs
            })
        
    except Exception as e:
        import traceback
        err_msg = str(e)
        tb = traceback.format_exc()
        print(tb)
        return jsonify({
            "success": False,
            "error": f"补卡表自动生成失败: {err_msg}",
            "log": logs
        }), 500

@app.route('/api/merge_re_punch', methods=['POST'])
def merge_re_punch_endpoint():
    logs = []
    logs.append("🔍 启动补卡数据回写与数据源合并引擎...")
    
    if 'file' not in request.files:
        return jsonify({"success": False, "error": "请先上传需要回写合并的考勤大表文件！"}), 400
        
    uploaded_file = request.files['file']
    if not uploaded_file.filename:
        return jsonify({"success": False, "error": "上传的文件名无效！"}), 400
        
    file_bytes = uploaded_file.read()
    orig_filename = uploaded_file.filename
    orig_stem = os.path.splitext(orig_filename)[0]
    is_xlsx = orig_filename.lower().endswith('.xlsx')
    
    logs.append(f"📂 成功接收文件【{orig_filename}】({len(file_bytes)} 字节)。开始识别内部 Sheet...")
    
    try:
        def time_to_min(t_str):
            t_str = t_str.strip()
            if ':' not in t_str:
                return 0
            p = t_str.split(':')
            return int(p[0]) * 60 + int(p[1])
            
        def clone_cell_with_row(cell_obj, new_r, c_idx):
            if cell_obj is None:
                return None
            t = type(cell_obj)
            if t == xlwt.Cell.StrCell:
                return xlwt.Cell.StrCell(new_r, c_idx, cell_obj.xf_idx, cell_obj.sst_idx)
            elif t == xlwt.Cell.NumberCell:
                return xlwt.Cell.NumberCell(new_r, c_idx, cell_obj.xf_idx, cell_obj.number)
            else:
                return xlwt.Cell.BlankCell(new_r, c_idx, cell_obj.xf_idx)

        if not is_xlsx:
            try:
                rb = xlrd.open_workbook(file_contents=file_bytes, formatting_info=True)
            except:
                rb = xlrd.open_workbook(file_contents=file_bytes, formatting_info=False)
                
            sheet_names = rb.sheet_names()
            logs.append(f"ℹ️ 包含的工作表列表: {sheet_names}")
            
            # 定位 Sheet 2 (原始刷卡记录表)
            s2 = None
            for name in sheet_names:
                if "部门刷卡" in name or "员工刷卡" in name or "刷卡记录" in name:
                    s2 = rb.sheet_by_name(name)
                    break
            if s2 is None and rb.nsheets >= 2:
                s2 = rb.sheet_by_index(1)
                
            if s2 is None:
                raise ValueError("未在文件中找到【原始刷卡记录表】（Sheet 2）！")
            logs.append(f"✅ 定位原始刷卡记录工作表:【{s2.name}】")
            
            # 定位 Sheet 5 (补卡申请表)
            s5 = None
            for name in sheet_names:
                if "补卡" in name or "Correction" in name or "Re_Punch" in name:
                    s5 = rb.sheet_by_name(name)
                    break
            if s5 is None and rb.nsheets >= 5:
                s5 = rb.sheet_by_index(4)
                
            if s5 is None:
                raise ValueError("未在文件中找到【补卡申请表】（Sheet 5）！请确保上传的文件包含第 5 个补卡工作表。")
            logs.append(f"✅ 定位部门补卡申请表:【{s5.name}】")
            
            # 1. 从 Sheet 5 提取补卡记录
            col_to_date_s5 = {}
            # 寻找日期表头行
            date_row_idx_s5 = -1
            for r in range(min(15, s5.nrows)):
                r_vals = s5.row_values(r)
                if 16 in r_vals or 16.0 in r_vals or '16' in [str(v).strip() for v in r_vals]:
                    date_row_idx_s5 = r
                    break
            if date_row_idx_s5 == -1:
                date_row_idx_s5 = 10
                
            date_row_s5 = s5.row_values(date_row_idx_s5)
            for c in range(len(date_row_s5)):
                try:
                    d_int = int(float(str(date_row_s5[c]).strip()))
                    if 1 <= d_int <= 31:
                        col_to_date_s5[c] = d_int
                except:
                    pass
                    
            re_punch_data = {}
            for r in range(date_row_idx_s5 + 1, s5.nrows):
                row_vals = s5.row_values(r)
                if len(row_vals) < 3:
                    continue
                name = str(row_vals[1]).strip()
                id_str = str(row_vals[2]).strip()
                if id_str.endswith('.0'):
                    id_str = id_str[:-2]
                if not id_str or '打卡规则' in name or '一、' in name or '二、' in name or '说明' in name:
                    continue
                    
                emp_punches = {}
                for c, d in col_to_date_s5.items():
                    if c < len(row_vals) and row_vals[c] != '':
                        raw_val = str(row_vals[c]).strip()
                        times = [t.strip() for t in raw_val.split('\n') if t.strip()]
                        for t in times:
                            if not re.match(r'^\d{1,2}:\d{2}$', t):
                                raise ValueError(f"【{s5.name}】第 {r+1} 行第 {c+1} 列员工【{name}】时间格式异常: '{t}'（必须为 HH:MM 格式）")
                        if times:
                            emp_punches[d] = times
                if emp_punches:
                    re_punch_data[id_str] = {"name": name, "punches": emp_punches}
                    
            logs.append(f"💡 成功从【{s5.name}】解析出 {len(re_punch_data)} 名需要回写补卡数据的员工。")
            
            # 2. 从 Sheet 2 扫描员工区块
            sheet2_emps = {}
            for r in range(s2.nrows):
                row_vals = s2.row_values(r)
                for c, v in enumerate(row_vals):
                    if '工号：' in str(v):
                        emp_id = str(row_vals[c+1]).strip()
                        if emp_id.endswith('.0'):
                            emp_id = emp_id[:-2]
                        name = ''
                        for c2, v2 in enumerate(row_vals):
                            if '姓名：' in str(v2) and c2 + 1 < len(row_vals):
                                name = str(row_vals[c2+1]).strip()
                        # 日期行
                        if r + 1 < s2.nrows:
                            date_row = s2.row_values(r+1)
                            col_map = {}
                            for col_idx in range(1, len(date_row)):
                                try:
                                    col_map[int(float(str(date_row[col_idx]).strip()))] = col_idx
                                except:
                                    pass
                            sheet2_emps[emp_id] = {
                                'head_row': r,
                                'date_row': r + 1,
                                'am_row': r + 2,
                                'pm_row': r + 3,
                                'name': name,
                                'col_map': col_map
                            }
                        break
                        
            # 3. 严格校验工号是否存在
            for emp_id, info in re_punch_data.items():
                if emp_id not in sheet2_emps:
                    raise ValueError(f"工号【{emp_id}】（姓名：{info['name']}）在【{s2.name}】中未找到对应的员工卡片区块！请核对两表工号是否一致。")
                    
            # 4. 克隆并创建全新的工作表: 部门刷卡记录汇总表(已补卡)
            wb_out = xlutils.copy.copy(rb)
            try:
                wb_out.set_colour_RGB(0x21, 217, 225, 242)
                wb_out.set_colour_RGB(0x22, 242, 242, 242)
            except:
                pass
                
            new_sheet_title = "部门刷卡记录汇总表(已补卡)"
            ws_merged = wb_out.add_sheet(new_sheet_title, cell_overwrite_ok=True)
            ws2_orig = wb_out.get_sheet(1)
            
            # 标准月度考勤大表有效列数为 32 列 (Col 0 ~ 31，即 A 列到 AF 列)
            MAX_COLS = 32
            
            # 复制列宽 (完整覆盖到 AF 列)
            for c_idx in range(MAX_COLS):
                if c_idx in ws2_orig._Worksheet__cols:
                    ws_merged.col(c_idx).width = ws2_orig._Worksheet__cols[c_idx].width
                else:
                    ws_merged.col(c_idx).width = int(256 * 5.71)
                    
            # 标准打卡单元格样式 (XF 索引)
            std_time_xf = ws2_orig._Worksheet__rows[6]._Row__cells[2].xf_idx if (6 in ws2_orig._Worksheet__rows and 2 in ws2_orig._Worksheet__rows[6]._Row__cells) else 0
            
            # 写入前 4 行公共头部 (Row 0 ~ 3)
            current_out_r = 0
            for r_idx in range(4):
                if r_idx in ws2_orig._Worksheet__rows:
                    r_obj = ws2_orig._Worksheet__rows[r_idx]
                    new_r = ws_merged.row(current_out_r)
                    new_r.height = r_obj.height
                    new_r._Row__cells.clear()
                    for c_idx, cell_obj in r_obj._Row__cells.items():
                        if c_idx < MAX_COLS:
                            new_r._Row__cells[c_idx] = clone_cell_with_row(cell_obj, current_out_r, c_idx)
                current_out_r += 1
                
            # 大标题合并单元格: Rows 0~3, Cols 8~24
            ws_merged.merge(0, 3, 8, 24)
                
            # 扫描 Sheet 2 的员工区块结构
            emp_blocks = []
            r_scan = 0
            while r_scan < s2.nrows:
                row_vals = s2.row_values(r_scan)
                is_head = False
                emp_id_found = None
                for c_idx, v in enumerate(row_vals):
                    if '工号：' in str(v):
                        is_head = True
                        emp_id_found = str(row_vals[c_idx+1]).strip()
                        if emp_id_found.endswith('.0'):
                            emp_id_found = emp_id_found[:-2]
                        break
                if is_head:
                    date_r = r_scan + 1
                    time_rows = []
                    scan_sub = date_r + 1
                    while scan_sub < s2.nrows:
                        s_vals = s2.row_values(scan_sub)
                        if any('工号：' in str(v) for v in s_vals):
                            break
                        time_rows.append(scan_sub)
                        scan_sub += 1
                    emp_blocks.append({
                        'head_row': r_scan,
                        'date_row': date_r,
                        'time_rows': time_rows,
                        'emp_id': emp_id_found
                    })
                    r_scan = scan_sub
                else:
                    r_scan += 1
                    
            # 5. 逐个员工自适应写入打卡行 (支持溢出行动态新增，每个单元格最多容纳 2 个卡点，严格截止于 Z 列)
            audit_count = 0
            for block in emp_blocks:
                emp_id = block['emp_id']
                
                # 1. 写入员工信息行 (过滤掉 Col 26 及之后的单元格)
                head_r_orig = ws2_orig._Worksheet__rows[block['head_row']]
                new_head_r = ws_merged.row(current_out_r)
                new_head_r.height = head_r_orig.height
                new_head_r._Row__cells.clear()
                for c_idx, cell_obj in head_r_orig._Row__cells.items():
                    if c_idx < MAX_COLS:
                        new_head_r._Row__cells[c_idx] = clone_cell_with_row(cell_obj, current_out_r, c_idx)
                current_out_r += 1
                
                # 2. 写入日期行 (过滤掉 Col 26 及之后的单元格)
                date_r_orig = ws2_orig._Worksheet__rows[block['date_row']]
                new_date_r = ws_merged.row(current_out_r)
                new_date_r.height = date_r_orig.height
                new_date_r._Row__cells.clear()
                for c_idx, cell_obj in date_r_orig._Row__cells.items():
                    if c_idx < MAX_COLS:
                        new_date_r._Row__cells[c_idx] = clone_cell_with_row(cell_obj, current_out_r, c_idx)
                current_out_r += 1
                
                # 日期列映射
                date_row_vals = s2.row_values(block['date_row'])
                col_map = {}
                for c in range(1, min(MAX_COLS, len(date_row_vals))):
                    try:
                        col_map[int(float(str(date_row_vals[c]).strip()))] = c
                    except:
                        pass
                        
                # 收集原打卡
                orig_punches = {d: [] for d in col_map}
                for tr in block['time_rows']:
                    for d, c in col_map.items():
                        val = str(s2.cell_value(tr, c)).strip()
                        for t in val.split('\n'):
                            t_c = t.strip()
                            if t_c and ':' in t_c:
                                orig_punches[d].append(t_c)
                                
                # 合并补卡
                re_p = re_punch_data.get(emp_id, {}).get('punches', {})
                merged = {}
                max_p = 0
                for d in col_map:
                    comb = list(dict.fromkeys(orig_punches[d] + re_p.get(d, [])))
                    comb.sort(key=time_to_min)
                    merged[d] = comb
                    max_p = max(max_p, len(comb))
                    
                needed_rows = max(2, math.ceil(max_p / 2))
                
                # 写入各打卡行
                for row_k in range(needed_rows):
                    new_time_r = ws_merged.row(current_out_r)
                    new_time_r.height = 560 # 28.0 pt 标准行高
                    new_time_r._Row__cells.clear()
                    
                    # 严格仅在 Col 1 到 Col 25（B~Z列）绘制标准打卡单元格样式 (带蓝色细边框与居中)
                    # Col 0 (A列) 保持空白无边框，Col 26 及其之后绝不写入任何单元格！
                    for c_idx in range(1, MAX_COLS):
                        new_time_r._Row__cells[c_idx] = xlwt.Cell.BlankCell(current_out_r, c_idx, std_time_xf)
                        
                    # 填入各日期的打卡时间 (每个单元格严格限制最多 2 个卡点)
                    for d, c_pos in col_map.items():
                        if c_pos < MAX_COLS:
                            ts = merged[d][row_k*2 : row_k*2 + 2]
                            val_str = '\n'.join(ts) if ts else ''
                            if val_str:
                                str_idx = wb_out.add_str(val_str)
                                new_time_r._Row__cells[c_pos] = xlwt.Cell.StrCell(current_out_r, c_pos, std_time_xf, str_idx)
                            
                    current_out_r += 1
                    
                if emp_id in re_punch_data:
                    audit_count += 1
                    logs.append(f"✨ 员工【{re_punch_data[emp_id]['name']}】({emp_id}) 成功完成打卡回写合并（单日最大打卡点: {max_p} 个，自适应生成 {needed_rows} 行打卡排版）。")
                    
            logs.append(f"📋 成功将合并后的数据写入全新工作表【{new_sheet_title}】（原始工作表完全保留不受影响）。共完成 {len(re_punch_data)} 名员工打卡数据合并。")
            
            output = io.BytesIO()
            wb_out.save(output)
            output.seek(0)
            file_base64 = base64.b64encode(output.read()).decode('utf-8')
            
            return jsonify({
                "success": True,
                "filename": f"{orig_stem} (已合并补卡数据).xls",
                "file_data": file_base64,
                "file_base64": file_base64,
                "log": logs
            })
            
        else:
            # .xlsx 格式处理
            wb = openpyxl.load_workbook(io.BytesIO(file_bytes))
            sheet_names = wb.sheetnames
            logs.append(f"ℹ️ 包含的工作表列表: {sheet_names}")
            
            s2 = None
            for name in sheet_names:
                if "部门刷卡" in name or "员工刷卡" in name or "刷卡记录" in name:
                    s2 = wb[name]
                    break
            if s2 is None and len(sheet_names) >= 2:
                s2 = wb[sheet_names[1]]
            if s2 is None:
                raise ValueError("未在文件中找到【原始刷卡记录表】！")
                
            s5 = None
            for name in sheet_names:
                if "补卡" in name or "Correction" in name or "Re_Punch" in name:
                    s5 = wb[name]
                    break
            if s5 is None and len(sheet_names) >= 5:
                s5 = wb[sheet_names[4]]
            if s5 is None:
                raise ValueError("未在文件中找到【补卡申请表】！")
                
            # 提取 Sheet 5 补卡
            col_to_date_s5 = {}
            date_row_idx_s5 = 11
            for r in range(1, min(15, s5.max_row + 1)):
                r_vals = [s5.cell(r, c).value for c in range(1, s5.max_column + 1)]
                if 16 in r_vals or '16' in [str(v).strip() for v in r_vals if v is not None]:
                    date_row_idx_s5 = r
                    break
            for c in range(1, s5.max_column + 1):
                val = s5.cell(date_row_idx_s5, c).value
                try:
                    d_int = int(float(str(val).strip()))
                    if 1 <= d_int <= 31:
                        col_to_date_s5[c] = d_int
                except:
                    pass
                    
            re_punch_data = {}
            for r in range(date_row_idx_s5 + 1, s5.max_row + 1):
                name = str(s5.cell(r, 2).value or "").strip()
                id_str = clean_iqama(s5.cell(r, 3).value)
                if not id_str or '打卡规则' in name or '一、' in name or '二、' in name:
                    continue
                emp_punches = {}
                for c, d in col_to_date_s5.items():
                    val = s5.cell(r, c).value
                    if val is not None and str(val).strip() != '':
                        raw_val = str(val).strip()
                        times = [t.strip() for t in raw_val.split('\n') if t.strip()]
                        for t in times:
                            if not re.match(r'^\d{1,2}:\d{2}$', t):
                                raise ValueError(f"【{s5.title}】第 {r} 行第 {c} 列员工【{name}】时间格式异常: '{t}'")
                        if times:
                            emp_punches[d] = times
                if emp_punches:
                    re_punch_data[id_str] = {"name": name, "punches": emp_punches}
                    
            logs.append(f"💡 成功从【{s5.title}】解析出 {len(re_punch_data)} 名需要回写补卡数据的员工。")
            
            # 扫描 Sheet 2
            sheet2_emps = {}
            for r in range(1, s2.max_row + 1):
                for c in range(1, s2.max_column + 1):
                    val = s2.cell(r, c).value
                    if val is not None and '工号：' in str(val):
                        emp_id = clean_iqama(s2.cell(r, c+1).value)
                        name = ""
                        for c2 in range(1, s2.max_column + 1):
                            if '姓名：' in str(s2.cell(r, c2).value or ''):
                                name = str(s2.cell(r, c2+1).value or '').strip()
                        col_map = {}
                        if r + 1 <= s2.max_row:
                            for col_idx in range(1, s2.max_column + 1):
                                try:
                                    col_map[int(float(str(s2.cell(r+1, col_idx).value).strip()))] = col_idx
                                except:
                                    pass
                        sheet2_emps[emp_id] = {
                            'head_row': r,
                            'date_row': r + 1,
                            'am_row': r + 2,
                            'pm_row': r + 3,
                            'name': name,
                            'col_map': col_map
                        }
                        break
                        
            for emp_id, info in re_punch_data.items():
                if emp_id not in sheet2_emps:
                    raise ValueError(f"工号【{emp_id}】（姓名：{info['name']}）在【{s2.title}】中未找到！")
                    
            new_sheet_title = "部门刷卡记录汇总表(已补卡)"
            ws_merged = wb.copy_worksheet(s2)
            ws_merged.title = new_sheet_title
            
            audit_count = 0
            for emp_id, info in re_punch_data.items():
                emp_loc = sheet2_emps[emp_id]
                r_am = emp_loc['am_row']
                r_pm = emp_loc['pm_row']
                col_map = emp_loc['col_map']
                
                for d, new_times in info['punches'].items():
                    if d in col_map:
                        c_pos = col_map[d]
                        orig_am = str(s2.cell(r_am, c_pos).value or '').strip()
                        orig_pm = str(s2.cell(r_pm, c_pos).value or '').strip()
                        
                        orig_all = []
                        for t in (orig_am.split('\n') + orig_pm.split('\n')):
                            t_clean = t.strip()
                            if t_clean and ':' in t_clean:
                                orig_all.append(t_clean)
                                
                        combined = list(dict.fromkeys(orig_all + new_times))
                        combined.sort(key=time_to_min)
                        
                        am_list = [t for t in combined if time_to_min(t) < 810]
                        pm_list = [t for t in combined if time_to_min(t) >= 810]
                        
                        new_am_str = '\n'.join(am_list) if am_list else None
                        new_pm_str = '\n'.join(pm_list) if pm_list else None
                        
                        ws_merged.cell(r_am, c_pos, value=new_am_str)
                        ws_merged.cell(r_pm, c_pos, value=new_pm_str)
                        
                        audit_count += 1
                        logs.append(f"✨ 员工【{info['name']}】({emp_id}) {d}日回写合并: 原[{' '.join(orig_all)}] + 补[{' '.join(new_times)}] -> 合并后[上午:{str(new_am_str).replace(chr(10), ' ')}, 下午:{str(new_pm_str).replace(chr(10), ' ')}]")
                        
            logs.append(f"📋 成功将合并后的数据写入全新工作表【{new_sheet_title}】。共完成 {audit_count} 条日期打卡点合并。")
            
            output = io.BytesIO()
            wb.save(output)
            output.seek(0)
            file_base64 = base64.b64encode(output.read()).decode('utf-8')
            
            return jsonify({
                "success": True,
                "filename": f"{orig_stem} (已合并补卡数据).xlsx",
                "file_data": file_base64,
                "file_base64": file_base64,
                "log": logs
            })
            
    except Exception as e:
        import traceback
        err_msg = str(e)
        tb = traceback.format_exc()
        print(tb)
        return jsonify({
            "success": False,
            "error": f"补卡数据回写合并失败: {err_msg}",
            "log": logs
        }), 500
