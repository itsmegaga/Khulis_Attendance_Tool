import os
import io
import json
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from flask import Flask, request, send_file, jsonify, send_from_directory

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
app = Flask(__name__, static_folder=BASE_DIR, static_url_path='')

DB_FILE = os.path.join(BASE_DIR, 'gpec_salary_db.json')
ARCHIVE_DIR = os.path.join(BASE_DIR, 'history_archives')

# 确保历史归档文件夹存在
os.makedirs(ARCHIVE_DIR, exist_ok=True)

# ==========================================
# 数据库初始化辅助函数
# ==========================================
def initialize_db_if_needed():
    """如果本地 JSON 数据库不存在，则只读取工资底本的 Salary Sheet 初始化一份人员数据库"""
    if os.path.exists(DB_FILE):
        return
        
    print("正在初始化本地 GPEC 员工薪资数据库 JSON 文件...")
    
    salary_path = os.path.join(BASE_DIR, '2026年6月沙特福里斯光伏电站工程项目部外籍员工资.xlsx')
    if not os.path.exists(salary_path):
        for fname in os.listdir(BASE_DIR):
            if '外籍员工资' in fname and fname.endswith('.xlsx'):
                if not fname.startswith('.') and not fname.startswith('~'):
                    salary_path = os.path.join(BASE_DIR, fname)
                    break
                    
    if not os.path.exists(salary_path):
        with open(DB_FILE, 'w', encoding='utf-8') as f:
            json.dump([], f, ensure_ascii=False, indent=2)
        return

    try:
        wb_sal_src = openpyxl.load_workbook(salary_path, data_only=True)
        ws_sal_sheet = None
        for sname in wb_sal_src.sheetnames:
            if 'Salary' in sname or '工资' in sname:
                ws_sal_sheet = wb_sal_src[sname]
                break
        if not ws_sal_sheet:
            ws_sal_sheet = wb_sal_src.active
            
        db_data = []
        no = 1
        
        for r in range(4, ws_sal_sheet.max_row+1):
            name = ws_sal_sheet.cell(row=r, column=2).value
            pos = ws_sal_sheet.cell(row=r, column=3).value
            iqama = ws_sal_sheet.cell(row=r, column=4).value
            
            if not name or '合计' in str(name) or 'total' in str(name).lower():
                break
                
            if no > 166:
                break
                
            try:
                iqama_str = str(int(float(iqama))).strip()
            except:
                iqama_str = str(iqama).strip()
                
            basic = ws_sal_sheet.cell(row=r, column=10).value or 0
            perf = ws_sal_sheet.cell(row=r, column=11).value or 0
            housing = ws_sal_sheet.cell(row=r, column=12).value or 0
            food = ws_sal_sheet.cell(row=r, column=13).value or 0
            other = ws_sal_sheet.cell(row=r, column=14).value or 0
            
            remark = ws_sal_sheet.cell(row=r, column=25).value or ''
            pos_str = str(pos or '')
            emp_type = ''
            if 'freelancer' in str(remark).lower() or 'freelancer' in pos_str.lower():
                emp_type = 'Freelancer'
                
            iban = ws_sal_sheet.cell(row=r, column=28).value or ''
            bank_name = ws_sal_sheet.cell(row=r, column=29).value or ''
            
            normal_h = 10
            if 'waqas qamar' in str(name).lower():
                normal_h = 8
            elif 'malik adeel' in str(name).lower():
                normal_h = 9
                
            db_data.append({
                "no": no,
                "name": str(name).strip(),
                "type": emp_type,
                "iqama": iqama_str,
                "position": str(pos or 'Helper').strip(),
                "normal_h": normal_h,
                "basic": float(basic),
                "performance": float(perf),
                "housing": float(housing),
                "food": float(food),
                "other": float(other),
                "iban": str(iban).strip(),
                "bank_name": str(bank_name).strip(),
                "backpay": 0.0,
                "bonus": 0.0,
                "remark": ""
            })
            no += 1
            
        with open(DB_FILE, 'w', encoding='utf-8') as f:
            json.dump(db_data, f, ensure_ascii=False, indent=2)
        print(f"成功仅从工资表加载了 {len(db_data)} 名外籍员工至默认数据库。")
    except Exception as e:
        print(f"提取工资表人员初始化数据库失败: {e}")
        with open(DB_FILE, 'w', encoding='utf-8') as f:
            json.dump([], f, ensure_ascii=False, indent=2)

initialize_db_if_needed()

# ==========================================
# 静态资源路由
# ==========================================
@app.route('/')
def index():
    return send_from_directory(app.static_folder, 'index.html')

@app.route('/<path:path>')
def serve_static(path):
    return send_from_directory(app.static_folder, path)

# ==========================================
# 独立的薪酬数据库管理与结算接口
# ==========================================

@app.route('/api/salary/db', methods=['GET'])
def get_salary_db():
    """获取当前默认的薪资数据库"""
    try:
        if not os.path.exists(DB_FILE):
            return jsonify([])
        with open(DB_FILE, 'r', encoding='utf-8') as f:
            data = json.load(f)
        return jsonify(data)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route('/api/salary/db/update', methods=['POST'])
def update_salary_db():
    """保存前端增删改之后的工资数据库"""
    try:
        db_list = request.get_json()
        if not isinstance(db_list, list):
            return jsonify({"success": False, "error": "数据格式不正确，必须为列表"}), 400
            
        for idx, emp in enumerate(db_list):
            emp["no"] = idx + 1
            emp["normal_h"] = int(emp.get("normal_h") or 10)
            emp["basic"] = float(emp.get("basic") or 0.0)
            emp["performance"] = float(emp.get("performance") or 0.0)
            emp["housing"] = float(emp.get("housing") or 0.0)
            emp["food"] = float(emp.get("food") or 0.0)
            emp["other"] = float(emp.get("other") or 0.0)
            emp["backpay"] = float(emp.get("backpay") or 0.0)
            emp["bonus"] = float(emp.get("bonus") or 0.0)
            emp["remark"] = str(emp.get("remark") or "").strip()
            
        with open(DB_FILE, 'w', encoding='utf-8') as f:
            json.dump(db_list, f, ensure_ascii=False, indent=2)
            
        return jsonify({"success": True, "count": len(db_list)})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route('/api/salary/calculate', methods=['POST'])
def salary_calculate():
    """结合当前 JSON 数据库与上传的考勤表，自动核算工资"""
    try:
        work_days = int(request.form.get('work_days', 26))
        is_demo = request.form.get('is_demo', 'false') == 'true'
        
        attendance_file = request.files.get('attendance_file')
        
        if not os.path.exists(DB_FILE):
            initialize_db_if_needed()
            
        with open(DB_FILE, 'r', encoding='utf-8') as f:
            db_employees = json.load(f)
            
        if not db_employees:
            return jsonify({"success": False, "error": "当前人员数据库为空，请先在界面上新增人员或上传默认配置。"}), 400

        # 读取考勤数据
        attendance_map = {}
        wb_att_src = None
        
        if is_demo or not attendance_file:
            salary_path = '2026年6月沙特福里斯光伏电站工程项目部外籍员工资.xlsx'
            for fname in os.listdir(BASE_DIR):
                if '外籍员工资' in fname and fname.endswith('.xlsx'):
                    if not fname.startswith('.') and not fname.startswith('~'):
                        salary_path = os.path.join(BASE_DIR, fname)
                        break
            if not os.path.exists(salary_path):
                return jsonify({"success": False, "error": f"未找到本地6月考勤大表 {salary_path}"}), 400
            wb_att_src = openpyxl.load_workbook(salary_path, data_only=True)
        else:
            wb_att_src = openpyxl.load_workbook(attendance_file, data_only=True)
            
        ws_att_sheet = None
        for sname in wb_att_src.sheetnames:
            if 'Attendence' in sname or '考勤' in sname:
                ws_att_sheet = wb_att_src[sname]
                break
        if not ws_att_sheet:
            ws_att_sheet = wb_att_src.active
            
        for r in range(3, ws_att_sheet.max_row+1):
            iqama = ws_att_sheet.cell(row=r, column=5).value
            if not iqama:
                continue
            try:
                iqama_str = str(int(float(iqama))).strip()
            except:
                iqama_str = str(iqama).strip()
                
            actual_h = ws_att_sheet.cell(row=r, column=39).value or 0
            normal_h = ws_att_sheet.cell(row=r, column=44).value or 10
            absent_days = ws_att_sheet.cell(row=r, column=47).value or 0
            leave_days = ws_att_sheet.cell(row=r, column=48).value or 0
            
            # 读取 31 天明细
            days_detail = []
            for c in range(8, 39):
                days_detail.append(ws_att_sheet.cell(row=r, column=c).value)
                
            attendance_map[iqama_str] = {
                "actual_h": float(actual_h),
                "normal_h": int(normal_h),
                "absent_days": float(absent_days),
                "leave_days": float(leave_days),
                "days_detail": days_detail
            }
            
        # 合并计算
        calculated_employees = []
        no = 1
        for emp in db_employees:
            iqama_str = str(emp["iqama"]).strip()
            
            att = attendance_map.get(iqama_str, {
                "actual_h": float(work_days * emp["normal_h"]),
                "normal_h": emp["normal_h"],
                "absent_days": 0.0,
                "leave_days": 0.0,
                "days_detail": []
            })
            
            H = emp["normal_h"]
            S = work_days * H
            ActualH = att["actual_h"]
            OT = ActualH - S
            
            rate_ot = (emp["basic"] + emp["performance"]) / S
            ot_pay = round(rate_ot * OT, 2)
            
            total_salary = emp["basic"] + emp["performance"] + emp["housing"] + emp["food"] + emp["other"]
            
            abs_ded = round((att["absent_days"] / work_days) * emp["food"], 2) + \
                      round((att["leave_days"] / work_days) * (emp["housing"] + emp["food"]), 2)
            abs_ded = round(abs_ded, 2)
            
            net_pay = round(total_salary + emp["backpay"] + emp["bonus"] + ot_pay - abs_ded, 2)
            
            calculated_employees.append({
                "no": no,
                "name": emp["name"],
                "type": emp.get("type") or "",
                "iqama": iqama_str,
                "position": emp.get("position") or "Helper",
                "normal_h": H,
                "should_h": S,
                "actual_h": ActualH,
                "ot_h": OT,
                "basic": emp["basic"],
                "performance": emp["performance"],
                "housing": emp["housing"],
                "food": emp["food"],
                "other": emp["other"],
                "total_salary": total_salary,
                "backpay": emp["backpay"],
                "bonus": emp["bonus"],
                "ot_payment": ot_pay,
                "abs_deduction": abs_ded,
                "net_pay": net_pay,
                "iban": emp.get("iban") or "",
                "bank_name": emp.get("bank_name") or "",
                "absent_days": att["absent_days"],
                "leave_days": att["leave_days"],
                "days_detail": att["days_detail"],
                "remark": emp.get("remark") or ""
            })
            no += 1
            
        sum_net_pay = sum(emp["net_pay"] for emp in calculated_employees)
        sum_ot_payment = sum(emp["ot_payment"] for emp in calculated_employees)
        count_freelancer = sum(1 for emp in calculated_employees if emp["type"] == "Freelancer")
        count_normal = len(calculated_employees) - count_freelancer
        
        return jsonify({
            "success": True,
            "summary": {
                "sum_net_pay": sum_net_pay,
                "sum_ot_payment": sum_ot_payment,
                "count_freelancer": count_freelancer,
                "count_normal": count_normal
            },
            "employees": calculated_employees
        })
    except Exception as e:
        import traceback
        return jsonify({"success": False, "error": f"薪酬结算执行异常: {str(e)}\n{traceback.format_exc()}"}), 500


@app.route('/api/salary/export', methods=['POST'])
def salary_export():
    """接收界面最新数据，导出带有原生 Excel 公式和多 Sheet 联动的 XLSX 文件"""
    try:
        data = request.get_json()
        work_days = int(data.get('work_days', 26))
        employees = data.get('employees', [])
        
        wb = openpyxl.Workbook()
        
        # 1. Attendence_Summary
        ws_att = wb.active
        ws_att.title = "Attendence_Summary"
        ws_att.views.sheetView[0].showGridLines = True
        
        att_headers = [
            "SN.", "Dept.", "Name", "Position", "IQAMA", "Time Sheet Situation", "Type"
        ]
        dates_seq = [str(x) for x in [16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15]]
        att_headers += dates_seq
        att_headers += [
            "Actual\nWork Hours", "Adjust Hours", "Should\nWork\nHours", "Overtime Hours", 
            "Normal\nWork Days", "Normal\nWork Hours", "Ramadan Work Day", "Ramadan Work Hours", 
            "Absent \nDays", "Leave Days", "Pubilc Days", "出勤率", "Team（6.21）", "Remark"
        ]
        ws_att.append(att_headers)
        
        for idx, emp in enumerate(employees):
            r_num = idx + 2
            row_data = [
                emp["no"], "GPEC Dept.", emp["name"], emp.get("position", "Helper"), emp["iqama"], 
                emp["type"] or "PIF6", "负责"
            ]
            
            days_detail = emp.get("days_detail")
            if not days_detail or len(days_detail) < 31:
                day_val = emp["normal_h"]
                days_detail = []
                for d in range(31):
                    if d < emp.get("leave_days", 0):
                        days_detail.append('L')
                    elif d < emp.get("leave_days", 0) + emp.get("absent_days", 0):
                        days_detail.append(None)
                    else:
                        days_detail.append(day_val)
                        
            row_data += days_detail
                    
            actual_formula = f"=SUM(H{r_num}:AL{r_num})-AN{r_num}"
            should_formula = f"=AQ{r_num}*AR{r_num}+AS{r_num}*AT{r_num}"
            ot_formula = f"=AM{r_num}-AO{r_num}"
            rate_formula = f"=ROUND(1-((AU{r_num}+AV{r_num})/(AQ{r_num}+AS{r_num})),2)"
            
            row_data += [
                actual_formula, None, should_formula, ot_formula,
                work_days, emp["normal_h"], 0, 6,
                f'=COUNTBLANK(H{r_num}:AL{r_num})', f'=COUNTIF(H{r_num}:AL{r_num},"L")', 
                f'=COUNTIF(H{r_num}:AL{r_num},"P")', rate_formula, None, emp["type"] or None
            ]
            ws_att.append(row_data)
            
        # 2. Salary_Sheet
        ws_sal = wb.create_sheet("Salary_Sheet")
        ws_sal.views.sheetView[0].showGridLines = True
        
        ws_sal.append([" Khulis Solar PV Plant Construction Project "])
        ws_sal.merge_cells("A1:AE1")
        
        sub_headers = [
            "No.", "Name", "Position", "IQAMA", "Month", "Timesheet", "", "", "", 
            "Standard Salary\n(Pay&Allowance)", "", "", "", "", "", "Backpay", "Bonus", 
            "Overtime Pay", "Absence Deduction", "Payable Wage    (SAR)", "Insurance (GOSI)", 
            "", "", "Net Pay Wage\n(SAR)", "Remark", "", "上月发放项目", "本月发放银行卡（IBAN）", 
            "本月发放银行卡（Bank Name）", "银行卡号检测", "备注"
        ]
        ws_sal.append(sub_headers)
        ws_sal.merge_cells("F2:I2")
        ws_sal.merge_cells("J2:N2")
        ws_sal.merge_cells("U2:W2")
        
        detail_headers = [
            None, None, None, None, None, "Days of Attendance", "Days of \nAbsent ", 
            "Days of \nOn Leave", "Overtime\n(Hours)", "Basic \nWage", "Performance Bonus", 
            "Housing\nAllowance", "Food \nAllowance", "Other\nAllowance", "Total", 
            None, None, None, None, None, "Annuity(9%)", "Unemployment Insurance\n(0.75%)", 
            "Total", None, None, None, None, None, None, None, None
        ]
        ws_sal.append(detail_headers)
        
        for idx, emp in enumerate(employees):
            r_num = idx + 4
            
            abs_formula = f"=VLOOKUP(D{r_num},Attendence_Summary!E:AU,43,FALSE)"
            lv_formula = f"=VLOOKUP(D{r_num},Attendence_Summary!E:AV,44,FALSE)"
            ot_h_formula = f"=VLOOKUP(D{r_num},Attendence_Summary!E:AP,38,FALSE)"
            
            total_formula = f"=SUM(J{r_num}:N{r_num})"
            ot_pay_formula = f"=ROUND((J{r_num}+K{r_num})/VLOOKUP(D{r_num},Attendence_Summary!E:AO,37,FALSE)*I{r_num}*1,2)"
            abs_ded_formula = f"=ROUND(G{r_num}/F{r_num}*M{r_num},2)+ROUND(H{r_num}/F{r_num}*(L{r_num}+M{r_num}),2)"
            payable_formula = f"=ROUND(O{r_num}+P{r_num}+Q{r_num}+R{r_num}-S{r_num},2)"
            
            gosi_tot_formula = f"=U{r_num}+V{r_num}"
            net_pay_formula = f"=T{r_num}-W{r_num}"
            len_iban_formula = f"=LEN(AB{r_num})"
            
            row_vals = [
                emp["no"], emp["name"], emp.get("position", "Helper"), emp["iqama"], "June",
                work_days, abs_formula, lv_formula, ot_h_formula,
                emp["basic"], emp["performance"], emp["housing"], emp["food"], emp["other"], total_formula,
                emp["backpay"], emp["bonus"], ot_pay_formula, abs_ded_formula, payable_formula,
                0, 0, gosi_tot_formula, net_pay_formula, emp["type"] or None, None,
                "GPEC" if emp["type"] else "PIF6", emp["iban"], emp["bank_name"], len_iban_formula, emp.get("remark") or None
            ]
            ws_sal.append(row_vals)
            
        last_row = len(employees) + 3
        tot_r = last_row + 1
        ws_sal.append([
            "-", "合计 (Totals)", "-", "-", "-", 
            f"=SUM(F4:F{last_row})", f"=SUM(G4:G{last_row})", f"=SUM(H4:H{last_row})", f"=SUM(I4:I{last_row})",
            f"=SUM(J4:J{last_row})", f"=SUM(K4:K{last_row})", f"=SUM(L4:L{last_row})", f"=SUM(M4:M{last_row})", f"=SUM(N4:N{last_row})",
            f"=SUM(O4:O{last_row})", f"=SUM(P4:P{last_row})", f"=SUM(Q4:Q{last_row})", f"=SUM(R4:R{last_row})", f"=SUM(S4:S{last_row})",
            f"=SUM(T4:T{last_row})", f"=SUM(U4:U{last_row})", f"=SUM(V4:V{last_row})", f"=SUM(W4:W{last_row})", f"=SUM(X4:X{last_row})",
            "-", "-", "-", "-", "-", f"=SUM(AD4:AD{last_row})", "-"
        ])
        
        # 优化样式
        title_font = Font(name="Microsoft YaHei", size=16, bold=True, color="FFFFFF")
        title_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        
        header_font = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
        
        data_font = Font(name="Microsoft YaHei", size=9, color="000000")
        freelancer_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
        total_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
        
        thin_border = Border(
            left=Side(style='thin', color='D9D9D9'),
            right=Side(style='thin', color='D9D9D9'),
            top=Side(style='thin', color='D9D9D9'),
            bottom=Side(style='thin', color='D9D9D9')
        )
        
        center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
        right_align = Alignment(horizontal="right", vertical="center", wrap_text=True)
        left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
        
        ws_sal.cell(row=1, column=1).font = title_font
        ws_sal.cell(row=1, column=1).fill = title_fill
        ws_sal.cell(row=1, column=1).alignment = center_align
        ws_sal.row_dimensions[1].height = 40
        
        for r in [2, 3]:
            ws_sal.row_dimensions[r].height = 25
            for col_idx in range(1, 32):
                cell = ws_sal.cell(row=r, column=col_idx)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = center_align
                cell.border = thin_border
                
        for r in range(4, last_row + 1):
            ws_sal.row_dimensions[r].height = 20
            is_freelancer = employees[r-4].get("type") == "Freelancer"
            
            for col_idx in range(1, 32):
                cell = ws_sal.cell(row=r, column=col_idx)
                cell.font = data_font
                cell.border = thin_border
                
                if col_idx in [1, 4, 5, 6, 7, 8, 9, 21, 22, 23, 27, 30]:
                    cell.alignment = center_align
                elif col_idx in [2, 3, 25, 28, 29, 31]:
                    cell.alignment = left_align
                else:
                    cell.alignment = right_align
                    if isinstance(cell.value, (int, float)):
                        cell.number_format = '#,##0.00'
                        
                if is_freelancer:
                    cell.fill = freelancer_fill
                    
        ws_sal.row_dimensions[tot_r].height = 24
        for col_idx in range(1, 32):
            cell = ws_sal.cell(row=tot_r, column=col_idx)
            cell.font = Font(name="Microsoft YaHei", size=10, bold=True, color="000000")
            cell.fill = total_fill
            cell.border = thin_border
            if col_idx in [6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24]:
                cell.alignment = right_align
                cell.number_format = '#,##0.00'
            else:
                cell.alignment = center_align
                
        for col_idx in range(1, 32):
            max_len = 0
            for r in range(1, tot_r + 1):
                val = ws_sal.cell(row=r, column=col_idx).value
                if val:
                    val_str = str(val)
                    if not val_str.startswith('='):
                        max_len = max(max_len, len(val_str))
            col_letter = get_column_letter(col_idx)
            ws_sal.column_dimensions[col_letter].width = max(10, min(max_len + 3, 30))
            
        output = io.BytesIO()
        wb.save(output)
        output.seek(0)
        
        return send_file(
            output,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name="GPEC外籍员工工资表.xlsx"
        )
    except Exception as e:
        import traceback
        return jsonify({"success": False, "error": f"导出工资表异常: {str(e)}\n{traceback.format_exc()}"}), 500


# ==========================================
# 补发扣除特殊调整模块
# ==========================================

@app.route('/api/salary/adjust/template', methods=['GET'])
def get_adjust_template():
    """生成并返回空的特殊金额调整模板，只保留格式与表头，不预填人员信息"""
    try:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "特殊金额调整明细表"
        ws.views.sheetView[0].showGridLines = True
        
        # 1. 写入精美的说明头
        ws.append(["GPEC 员工特殊金额调整模板"])
        ws.merge_cells("A1:E1")
        ws.append(["使用说明：请在此表手动输入需要调整人员的 姓名、IQAMA，在'调整金额'列填写（正数补发，负数扣减），并在'调整原因'列填入具体缘由。保存后导入系统。"])
        ws.merge_cells("A2:E2")
        
        # 2. 写入表头
        headers = ["No.", "姓名 (Name)", "IQAMA", "调整金额 (正数表示补发，负数表示扣除)", "调整原因"]
        ws.append(headers)
        
        # 3. 写入 11 行空白示范行（以便框线样式生效）
        for r in range(4, 15):
            ws.append([r-3, "", "", None, ""])
            
        # 4. 美化格式
        title_font = Font(name="Microsoft YaHei", size=14, bold=True, color="FFFFFF")
        title_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        
        desc_font = Font(name="Microsoft YaHei", size=9, italic=True, color="595959")
        desc_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
        
        header_font = Font(name="Microsoft YaHei", size=10, bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
        
        data_font = Font(name="Microsoft YaHei", size=9)
        
        thin_border = Border(
            left=Side(style='thin', color='D9D9D9'),
            right=Side(style='thin', color='D9D9D9'),
            top=Side(style='thin', color='D9D9D9'),
            bottom=Side(style='thin', color='D9D9D9')
        )
        
        center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
        left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
        right_align = Alignment(horizontal="right", vertical="center", wrap_text=True)
        
        # Style row 1
        ws.cell(row=1, column=1).font = title_font
        ws.cell(row=1, column=1).fill = title_fill
        ws.cell(row=1, column=1).alignment = center_align
        ws.row_dimensions[1].height = 35
        
        # Style row 2
        ws.cell(row=2, column=1).font = desc_font
        ws.cell(row=2, column=1).fill = desc_fill
        ws.cell(row=2, column=1).alignment = left_align
        ws.row_dimensions[2].height = 25
        
        # Style Row 3 (Headers)
        ws.row_dimensions[3].height = 25
        for col_idx in range(1, 6):
            cell = ws.cell(row=3, column=col_idx)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = center_align
            cell.border = thin_border
            
        # Style data rows
        for r in range(4, 15):
            ws.row_dimensions[r].height = 20
            for col_idx in range(1, 6):
                cell = ws.cell(row=r, column=col_idx)
                cell.font = data_font
                cell.border = thin_border
                
                if col_idx in [1, 3]:
                    cell.alignment = center_align
                elif col_idx in [2, 5]:
                    cell.alignment = left_align
                else:
                    cell.alignment = right_align
                    cell.number_format = '#,##0.00'
                    
        # Adjust Column Widths
        ws.column_dimensions['A'].width = 8
        ws.column_dimensions['B'].width = 20
        ws.column_dimensions['C'].width = 18
        ws.column_dimensions['D'].width = 35
        ws.column_dimensions['E'].width = 30
            
        output = io.BytesIO()
        wb.save(output)
        output.seek(0)
        
        return send_file(
            output,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            as_attachment=True,
            download_name="GPEC员工特殊调整模板.xlsx"
        )
    except Exception as e:
        import traceback
        return jsonify({"success": False, "error": f"生成调整模板失败: {str(e)}\n{traceback.format_exc()}"}), 500


@app.route('/api/salary/adjust/import', methods=['POST'])
def import_adjust_data():
    """导入用户填写后的调整明细表，自动识别正负数填入 backpay，原因同步填入 remark"""
    try:
        adjust_file = request.files.get('adjust_file')
        if not adjust_file:
            return jsonify({"success": False, "error": "未接收到上传的调整文件。"}), 400
            
        if not os.path.exists(DB_FILE):
            initialize_db_if_needed()
        with open(DB_FILE, 'r', encoding='utf-8') as f:
            employees = json.load(f)
            
        wb = openpyxl.load_workbook(adjust_file, data_only=True)
        ws = wb.active
        
        import_map = {}
        for r in range(4, ws.max_row+1):
            iqama = ws.cell(row=r, column=3).value
            amount = ws.cell(row=r, column=4).value or 0.0
            reason = ws.cell(row=r, column=5).value or ''
            
            if not iqama:
                continue
                
            try:
                iqama_str = str(int(float(iqama))).strip()
            except:
                iqama_str = str(iqama).strip()
                
            import_map[iqama_str] = {
                "amount": float(amount),
                "reason": str(reason).strip()
            }
            
        match_count = 0
        for emp in employees:
            iqama_key = str(emp["iqama"]).strip()
            if iqama_key in import_map:
                adjust_info = import_map[iqama_key]
                emp["backpay"] = adjust_info["amount"]
                if adjust_info["reason"]:
                    emp["remark"] = adjust_info["reason"]
                match_count += 1
                
        return jsonify({
            "success": True,
            "match_count": match_count,
            "employees": employees
        })
    except Exception as e:
        import traceback
        return jsonify({"success": False, "error": f"解析调整表格失败: {str(e)}\n{traceback.format_exc()}"}), 500


# ==========================================
# 历史结账与存档管理模块
# ==========================================

@app.route('/api/salary/archive/list', methods=['GET'])
def list_archives():
    """获取所有已归档的历史账单月份名称"""
    try:
        archives = []
        for fname in os.listdir(ARCHIVE_DIR):
            if fname.endswith('.json'):
                archives.append(fname[:-5]) # 移除 .json 后缀
        # 排序：例如可以简单排个序，方便前端呈现
        archives.sort(reverse=True)
        return jsonify(archives)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route('/api/salary/archive/save', methods=['POST'])
def save_archive():
    """归档保存当前的结算结果数据"""
    try:
        data = request.get_json()
        month_name = data.get('month_name', '').strip()
        employees = data.get('employees', [])
        work_days = int(data.get('work_days', 26))
        
        if not month_name:
            return jsonify({"success": False, "error": "存档月份名称不能为空"}), 400
            
        if not employees:
            return jsonify({"success": False, "error": "当前结算数据为空，无法归档。"}), 400
            
        archive_file = os.path.join(ARCHIVE_DIR, f"{month_name}.json")
        
        archive_payload = {
            "month_name": month_name,
            "work_days": work_days,
            "employees": employees
        }
        
        with open(archive_file, 'w', encoding='utf-8') as f:
            json.dump(archive_payload, f, ensure_ascii=False, indent=2)
            
        return jsonify({"success": True, "month_name": month_name})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


@app.route('/api/salary/archive/load', methods=['GET'])
def load_archive():
    """加载特定月份的历史账单数据"""
    try:
        month_name = request.args.get('month', '').strip()
        if not month_name:
            return jsonify({"success": False, "error": "未指定查询的月份"}), 400
            
        archive_file = os.path.join(ARCHIVE_DIR, f"{month_name}.json")
        if not os.path.exists(archive_file):
            return jsonify({"success": False, "error": f"未找到该历史账单存档: {month_name}"}), 404
            
        with open(archive_file, 'r', encoding='utf-8') as f:
            archive_data = json.load(f)
            
        return jsonify({
            "success": True,
            "month_name": archive_data.get("month_name"),
            "work_days": archive_data.get("work_days", 26),
            "employees": archive_data.get("employees", [])
        })
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


if __name__ == '__main__':
    print("==================================================")
    print("🔥 GPEC 外籍员工独立薪酬核算后台服务启动...")
    print("==================================================")
    app.run(host='0.0.0.0', port=5002, debug=True)
