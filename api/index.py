import os
import io
import random
import copy
import base64
import xlrd
import xlwt
from xlutils.filter import XLRDReader, XLWTWriter, process
from flask import Flask, request, send_file, jsonify, send_from_directory

app = Flask(__name__, static_folder='../', static_url_path='')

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
    # 3. PM start (13:20 ~ 13:40)
    t3_min = 13 * 60 + random.randint(20, 40)
    # 4. PM end: 18:00 + (hours - 8) hours + (20 ~ 40) mins
    theory_end_min = 18 * 60 + int((hours - 8.0) * 60)
    t4_min = theory_end_min + random.randint(20, 40)
    
    # Logic check: Ensure T4 is at least 15-30 minutes after T3
    if t4_min < t3_min + 15:
        t4_min = t3_min + random.randint(15, 30)
        
    return format_time(t1_min), format_time(t2_min), format_time(t3_min), format_time(t4_min)

@app.route('/')
def index():
    return send_from_directory(app.static_folder, 'index.html')

@app.route('/<path:path>')
def serve_static(path):
    return send_from_directory(app.static_folder, path)

@app.after_request
def add_header(response):
    # Disable caching for all static files to guarantee updates on refresh
    if not request.path.startswith('/api/'):
        response.headers['Cache-Control'] = 'no-cache, no-store, must-revalidate'
        response.headers['Pragma'] = 'no-cache'
        response.headers['Expires'] = '0'
    return response

@app.route('/api/download-template')
def download_template():
    assets_dir = os.path.join(os.path.dirname(__file__), 'assets')
    template_path = os.path.join(assets_dir, 'template_employee_list.xls')
    if not os.path.exists(template_path):
        return "Template file not found", 404
    return send_file(
        template_path,
        mimetype='application/vnd.ms-excel',
        as_attachment=True,
        download_name='员工名单模板.xls'
    )

@app.route('/api/generate', methods=['POST'])
def generate_records():
    logs = []
    try:
        uploaded_file = request.files.get('file')
        if not uploaded_file:
            return jsonify({"success": False, "error": "请先选择需要上传的名单文件 (.xls)"}), 400
        
        filename = uploaded_file.filename
        if not filename.lower().endswith('.xls'):
            return jsonify({
                "success": False, 
                "error": "上传的文件格式错误！系统只支持旧版 Excel 97-2003 工作簿 (.xls) 格式。如果您是 .xlsx，请用 Excel 或 WPS 打开后「另存为」.xls 格式再重新上传。"
            }), 400
            
        logs.append(f"成功接收到上传的文件: {filename}")
        
        # 1. 读名单与工时
        file_bytes = uploaded_file.read()
        try:
            rb_list = xlrd.open_workbook(file_contents=file_bytes)
        except Exception as e:
            return jsonify({
                "success": False,
                "error": f"解析上传的 Excel 失败。请确保文件是合法的 Excel 97-2003 工作簿 (.xls) 格式。错误详情: {str(e)}"
            }), 400
            
        sheet_list = rb_list.sheet_by_index(0)
        logs.append(f"成功解析名单 Sheet，共 {sheet_list.nrows} 行数据。")
        
        # 16-31, 1-15 序列
        days_seq = [16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15]
        
        employees = []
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
                
            xm = str(vals[1]).strip() # 姓名 B列
            bm = str(vals[5]).strip() # 部门 F列
            
            hours_dict = {}
            for idx, day in enumerate(days_seq):
                h_val = vals[6 + idx] # 工时从 G列 (index 6) 开始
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
            
        logs.append(f"成功加载并筛选出 {len(employees)} 位有效员工名单。")
        
        if not employees:
            return jsonify({
                "success": False,
                "error": "名单中没有解析到有效的员工记录！请检查工号、姓名、部门及工时列（A-AK列）是否填写规范。"
            }), 400
            
        # 2. 映射模板样式
        assets_dir = os.path.join(os.path.dirname(__file__), 'assets')
        backup_path = os.path.join(assets_dir, 'template_attendance_record.xls')
        if not os.path.exists(backup_path):
            return jsonify({"success": False, "error": "服务器缺少刷卡记录表模板 (template_attendance_record.xls)"}), 500
            
        logs.append("正在载入刷卡记录表底本模板并初始化样式克隆桥梁...")
        rb_temp = xlrd.open_workbook(backup_path, formatting_info=True)
        sheet_temp = rb_temp.sheet_by_name("员工刷卡记录表")
        
        writer = XLWTWriter()
        process(XLRDReader(rb_temp, 'unknown.xls'), writer)
        wb_target = writer.output[0][1]
        style_list = writer.style_list
        w_sheet = wb_target.get_sheet(0)
        
        # 提取 96 索引开始的 4 行代表样式
        rep_start = 96
        info_styles = [style_list[sheet_temp.cell(rep_start, c).xf_index] for c in range(sheet_temp.ncols)]
        date_styles = [style_list[sheet_temp.cell(rep_start+1, c).xf_index] for c in range(sheet_temp.ncols)]
        am_styles = [style_list[sheet_temp.cell(rep_start+2, c).xf_index] for c in range(sheet_temp.ncols)]
        pm_styles = [style_list[sheet_temp.cell(rep_start+3, c).xf_index] for c in range(sheet_temp.ncols)]
        
        info_height = sheet_temp.rowinfo_map[rep_start].height if rep_start in sheet_temp.rowinfo_map else 450
        date_height = sheet_temp.rowinfo_map[rep_start+1].height if (rep_start+1) in sheet_temp.rowinfo_map else 450
        am_height = sheet_temp.rowinfo_map[rep_start+2].height if (rep_start+2) in sheet_temp.rowinfo_map else 450
        pm_height = sheet_temp.rowinfo_map[rep_start+3].height if (rep_start+3) in sheet_temp.rowinfo_map else 450
        
        # 清空目标 sheet 数据
        w_sheet.rows.clear()
        
        # 克隆列属性（包括 AG 往外的白色背景）
        for col_idx in sorted(sheet_temp.colinfo_map.keys()):
            cinfo = sheet_temp.colinfo_map[col_idx]
            w_col = w_sheet.col(col_idx)
            w_col.width = cinfo.width
            w_col.hidden = cinfo.hidden
            if cinfo.xf_index < len(style_list):
                w_col.set_style(style_list[cinfo.xf_index])
                
        # 写入前 4 行标题
        for r in range(4):
            w_row = w_sheet.row(r)
            if r in sheet_temp.rowinfo_map:
                w_row.height = sheet_temp.rowinfo_map[r].height
                w_row.height_mismatch = True
                
            for c in range(sheet_temp.ncols):
                val = sheet_temp.cell_value(r, c)
                xf_idx = sheet_temp.cell(r, c).xf_index
                w_sheet.write(r, c, val, style_list[xf_idx])
                
        logs.append("成功克隆了主标题（前 4 行）及全列样式属性，开始为每位员工写入 4 行打卡结构...")
        
        # 遍历员工并写入
        curr_row = 4
        written_count = 0
        total_days_written = 0
        
        for emp in employees:
            # 1. Info 行
            r_info = w_sheet.row(curr_row)
            r_info.height = info_height
            r_info.height_mismatch = True
            for c in range(sheet_temp.ncols):
                w_sheet.write(curr_row, c, "", info_styles[c])
            w_sheet.write(curr_row, 4, "工号：", info_styles[4])
            w_sheet.write(curr_row, 5, emp["工号"], info_styles[5])
            w_sheet.write(curr_row, 10, "姓名：", info_styles[10])
            w_sheet.write(curr_row, 11, emp["姓名"], info_styles[11])
            w_sheet.write(curr_row, 22, "部门：", info_styles[22])
            w_sheet.write(curr_row, 23, emp["部门"], info_styles[23])
            
            # 2. Date 行
            r_date = w_sheet.row(curr_row + 1)
            r_date.height = date_height
            r_date.height_mismatch = True
            for c in range(sheet_temp.ncols):
                w_sheet.write(curr_row + 1, c, "", date_styles[c])
            for d_idx, day in enumerate(days_seq):
                col_idx = 1 + d_idx
                w_sheet.write(curr_row + 1, col_idx, day, date_styles[col_idx])
                
            # 3. AM 行
            r_am = w_sheet.row(curr_row + 2)
            r_am.height = am_height
            r_am.height_mismatch = True
            for c in range(sheet_temp.ncols):
                w_sheet.write(curr_row + 2, c, "", am_styles[c])
                
            # 4. PM 行
            r_pm = w_sheet.row(curr_row + 3)
            r_pm.height = pm_height
            r_pm.height_mismatch = True
            for c in range(sheet_temp.ncols):
                w_sheet.write(curr_row + 3, c, "", pm_styles[c])
                
            # 写入打卡记录
            for d_idx, day in enumerate(days_seq):
                col_idx = 1 + d_idx
                hours = emp["工时"].get(day)
                if hours is not None and hours > 0:
                    t1, t2, t3, t4 = generate_swipe_times(hours)
                    w_sheet.write(curr_row + 2, col_idx, f"{t1}\n{t2}", get_wrap_style(am_styles[col_idx]))
                    w_sheet.write(curr_row + 3, col_idx, f"{t3}\n{t4}", get_wrap_style(pm_styles[col_idx]))
                    total_days_written += 1
                    
            curr_row += 4
            written_count += 1
            
        logs.append(f"成功为所有 {written_count} 名员工生成了打卡数据结构，共计写入了 {curr_row} 行 Excel 数据，处理了 {total_days_written} 个有工时的有效打卡工作日。")
        
        # 同步写入第二个工作表 (名单)
        logs.append("正在同步第二个工作表 (名单) 中的人员名单数据...")
        try:
            w_sheet_yrc = wb_target.get_sheet(1)
            sheet_temp_yrc = rb_temp.sheet_by_name("名单")
            
            # 1. 覆盖写入上传名单中的员工数据 (r >= 1)
            for r in range(1, sheet_list.nrows):
                r_yrc = w_sheet_yrc.row(r)
                if r < sheet_temp_yrc.nrows:
                    if r in sheet_temp_yrc.rowinfo_map:
                        r_yrc.height = sheet_temp_yrc.rowinfo_map[r].height
                        r_yrc.height_mismatch = True
                else:
                    if 1 in sheet_temp_yrc.rowinfo_map:
                        r_yrc.height = sheet_temp_yrc.rowinfo_map[1].height
                        r_yrc.height_mismatch = True
                        
                for c in range(min(sheet_list.ncols, 37)):
                    val = sheet_list.cell_value(r, c)
                    temp_r = r if r < sheet_temp_yrc.nrows else 1
                    xf_idx = sheet_temp_yrc.cell(temp_r, c).xf_index
                    w_sheet_yrc.write(r, c, val, style_list[xf_idx])
                    
            # 2. 清空多余行
            if sheet_temp_yrc.nrows > sheet_list.nrows:
                for r in range(sheet_list.nrows, sheet_temp_yrc.nrows):
                    r_yrc = w_sheet_yrc.row(r)
                    if r in sheet_temp_yrc.rowinfo_map:
                        r_yrc.height = sheet_temp_yrc.rowinfo_map[r].height
                        r_yrc.height_mismatch = True
                    for c in range(37):
                        xf_idx = sheet_temp_yrc.cell(r, c).xf_index
                        w_sheet_yrc.write(r, c, "", style_list[xf_idx])
            logs.append("第二个工作表 (名单) 人员名单同步覆盖完成。")
        except Exception as sheet_err:
            logs.append(f"警告: 同步第二个工作表 (名单) 失败: {str(sheet_err)}。但第一个主Sheet仍成功生成。")
            
        logs.append("打卡记录已随机生成完成。包含：上午通勤时间平移、下午通勤/加班时间平移、时序安全校验、极小工时防止时间倒挂安全阈值设置。")
        logs.append("正在导出为二进制字节流...")
        
        # 写入 BytesIO 并在前端以 Base64 格式接收
        output = io.BytesIO()
        wb_target.save(output)
        output.seek(0)
        file_base64 = base64.b64encode(output.read()).decode('utf-8')
        
        logs.append("生成的员工刷卡记录表已封包就绪，开始向浏览器传输！")
        return jsonify({
            "success": True,
            "filename": "员工刷卡记录表.xls",
            "file_data": file_base64,
            "log": logs
        })
        
    except Exception as e:
        import traceback
        err_msg = str(e)
        tb = traceback.format_exc()
        print(tb)
        return jsonify({
            "success": False,
            "error": f"服务器内部处理发生错误，请联系开发人员！详细错误: {err_msg}",
            "log": logs
        }), 500
