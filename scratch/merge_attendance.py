import os
import glob
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def merge_attendance_data():
    input_dir = '得力考勤机数据'
    output_file = '得力考勤汇总表_总.xlsx'

    # 1. 查找所有考勤报表文件并排序
    xls_files = sorted(glob.glob(os.path.join(input_dir, '考勤报表-*.xls')))
    if not xls_files:
        print("错误: 未找到任何考勤报表文件！")
        return

    print(f"找到 {len(xls_files)} 个原始报表文件:")
    for f in xls_files:
        print(f"  - {f}")

    # 用来存储去重后的合并数据
    # key: 24个字段组成的 tuple (NaN 已转为 None)
    # value: set of source filenames (如 {'考勤报表-1', '考勤报表-2'})
    unique_records = {}

    # 用来存储全量拼接明细数据行
    # 格式: (来源报表名, row_tuple)
    detail_records = []

    # 存放各个原始报表的数据行以写入独立的 sheet
    original_sheets_data = {}

    # 从第一个文件中提取标题、日期和表头信息
    first_file = xls_files[0]
    print(f"\n正在从首个文件 {first_file} 中提取模版表头结构...")
    sample_df = pd.read_excel(first_file, sheet_name='考勤汇总表', header=None)
    
    # 提取标题和日期（第0行和第1行）
    title_text = sample_df.iloc[0, 0] if pd.notna(sample_df.iloc[0, 0]) else "考 勤 汇 总 表"
    date_text = sample_df.iloc[1, 0] if pd.notna(sample_df.iloc[1, 0]) else "统计日期：2026-05-16～2026-06-10"
    
    # 提取第 2 行主表头和第 3 行子表头，并将 NaN 转为 None
    headers_main = [None if pd.isna(x) else x for x in sample_df.iloc[2].tolist()]
    headers_sub = [None if pd.isna(x) else x for x in sample_df.iloc[3].tolist()]

    # 2. 依次读取 1-7 号报表
    for f in xls_files:
        fname = os.path.basename(f).replace('.xls', '')
        df = pd.read_excel(f, sheet_name='考勤汇总表', header=None)
        
        # 数据行从第 4 行开始 (即索引 4)
        data_rows = df.iloc[4:]
        
        original_sheet_rows = []
        for _, row in data_rows.iterrows():
            # 将 pandas 的 NaN 替换为 Python 的 None 方便去重判断和 Excel 写入空值
            row_values = [None if pd.isna(x) else x for x in row.tolist()]
            row_tuple = tuple(row_values)
            
            # 保存至分表数据列表
            original_sheet_rows.append(row_tuple)
            
            # 保存至全量明细列表
            detail_records.append((fname, row_tuple))
            
            # 智能去重并保存到字典中
            if row_tuple not in unique_records:
                unique_records[row_tuple] = {fname}
            else:
                unique_records[row_tuple].add(fname)
        
        original_sheets_data[fname] = original_sheet_rows
        print(f"  已处理 {fname}: 读取到 {len(original_sheet_rows)} 行数据")

    print(f"\n数据统计:")
    print(f"  - 原始记录总行数 (合并拼接): {len(detail_records)}")
    print(f"  - 智能去重后总行数 (合并同人同数据): {len(unique_records)}")

    # 3. 开始使用 openpyxl 构建最终的 Excel 工作簿
    wb = Workbook()
    
    # 定义全局精美样式
    font_family = "Microsoft YaHei"
    
    title_font = Font(name=font_family, size=16, bold=True, color="000000")
    date_font = Font(name=font_family, size=10, italic=True, color="555555")
    header_font = Font(name=font_family, size=10, bold=True, color="FFFFFF")
    data_font = Font(name=font_family, size=10, color="000000")
    
    # 莫兰迪蓝表头背景色
    header_fill = PatternFill(start_color="36648B", end_color="36648B", fill_type="solid")
    # 斑马纹背景（偶数行浅灰色）
    zebra_fill = PatternFill(start_color="F9FBFD", end_color="F9FBFD", fill_type="solid")
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    
    # 细边框样式
    thin_border_side = Side(style='thin', color='D3D3D3')
    thin_border = Border(left=thin_border_side, right=thin_border_side, top=thin_border_side, bottom=thin_border_side)
    
    # 对齐样式
    center_align = Alignment(horizontal='center', vertical='center')
    left_align = Alignment(horizontal='left', vertical='center')
    right_align = Alignment(horizontal='right', vertical='center')
    header_align = Alignment(horizontal='center', vertical='center', wrap_text=True)

    def write_sheet(ws, sheet_name, is_summary, data_list):
        """
        向指定的 worksheet 写入数据并排版
        is_summary = True  表示是总表或明细表（带第一列“来源报表”）
        is_summary = False 表示是分表（不带“来源报表”列）
        """
        # 设置网格线可见
        ws.views.sheetView[0].showGridLines = True
        
        # 计算总列数
        cols_count = len(headers_main) + (1 if is_summary else 0)
        
        # 1. 写入标题和日期
        ws.append([title_text] + [None] * (cols_count - 1))
        ws.append([date_text] + [None] * (cols_count - 1))
        
        # 合并标题行和日期行
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=cols_count)
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=cols_count)
        
        # 2. 写入表头
        if is_summary:
            ws.append(["来源报表"] + headers_main)
            ws.append([None] + headers_sub)
        else:
            ws.append(headers_main)
            ws.append(headers_sub)
            
        # 3. 写入数据行
        for item in data_list:
            if is_summary:
                # item 格式为 (source_name, row_tuple) 或者 (source_name_str, row_tuple)
                source, row_tuple = item
                ws.append([source] + list(row_tuple))
            else:
                ws.append(list(item))
                
        # 4. 美化标题和日期行样式
        ws.cell(row=1, column=1).font = title_font
        ws.cell(row=1, column=1).alignment = center_align
        ws.row_dimensions[1].height = 40
        
        ws.cell(row=2, column=1).font = date_font
        ws.cell(row=2, column=1).alignment = center_align
        ws.row_dimensions[2].height = 20
        
        # 5. 美化表头样式与自动合并双层表头
        ws.row_dimensions[3].height = 25
        ws.row_dimensions[4].height = 25
        
        for r in [3, 4]:
            for c in range(1, cols_count + 1):
                cell = ws.cell(row=r, column=c)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = header_align
                cell.border = thin_border
                
        # 自动合并表头逻辑
        # col_idx 从 1 到 cols_count
        col_idx = 1
        while col_idx <= cols_count:
            val_r3 = ws.cell(row=3, column=col_idx).value
            val_r4 = ws.cell(row=4, column=col_idx).value
            
            if val_r3 is not None:
                # 往右探测看是否有需要左右合并的主标题
                k = 0
                while col_idx + k + 1 <= cols_count:
                    next_r3 = ws.cell(row=3, column=col_idx + k + 1).value
                    next_r4 = ws.cell(row=4, column=col_idx + k + 1).value
                    # 如果下一列主标题为空，且下一列子标题不为空，说明下一列是当前主标题的子项，需要向右合并主标题
                    if next_r3 is None and next_r4 is not None:
                        k += 1
                    else:
                        break
                
                if k > 0:
                    # 合并主标题行的这几列
                    ws.merge_cells(start_row=3, start_column=col_idx, end_row=3, end_column=col_idx + k)
                    # 补上被合并单元格的背景色与边框（openpyxl 合并后，被合并的单元格可能丢失样式）
                    for c_merged in range(col_idx, col_idx + k + 1):
                        ws.cell(row=3, column=c_merged).fill = header_fill
                        ws.cell(row=3, column=c_merged).border = thin_border
                    col_idx += k + 1
                else:
                    # 如果不能左右合并，看子表头是否为空，若为空则进行上下合并
                    if val_r4 is None:
                        ws.merge_cells(start_row=3, start_column=col_idx, end_row=4, end_column=col_idx)
                        ws.cell(row=4, column=col_idx).fill = header_fill
                        ws.cell(row=4, column=col_idx).border = thin_border
                    col_idx += 1
            else:
                col_idx += 1

        # 6. 美化数据行样式（对齐、字体、斑马纹、边框）
        start_data_row = 5
        end_data_row = ws.max_row
        
        for r in range(start_data_row, end_data_row + 1):
            ws.row_dimensions[r].height = 20
            # 奇偶行斑马纹
            row_fill = zebra_fill if (r % 2 == 0) else white_fill
            
            for c in range(1, cols_count + 1):
                cell = ws.cell(row=r, column=c)
                cell.font = data_font
                cell.border = thin_border
                cell.fill = row_fill
                
                # 数据对齐逻辑：根据列名称进行判断
                # 在 is_summary = True 的表中，考勤数据的列索引需要 +1
                offset = 1 if is_summary else 0
                
                # c - offset 对应 headers_main 的 0-indexed 位置
                col_type_idx = c - 1 - offset
                
                if is_summary and c == 1:
                    # 来源报表列居中
                    cell.alignment = center_align
                elif col_type_idx == 0:  # 员工号
                    cell.alignment = center_align
                elif col_type_idx == 1:  # 姓名
                    cell.alignment = left_align
                elif col_type_idx == 2:  # 所属部门
                    cell.alignment = center_align
                elif col_type_idx == 23: # 备注
                    cell.alignment = left_align
                else:
                    # 考勤统计数字，居右对齐
                    cell.alignment = right_align
                    
                    # 格式化数字显示（若有浮点数，限制为最多保留两位小数，避免长精度浮点数破坏视觉）
                    if isinstance(cell.value, float):
                        cell.number_format = '0.00'
                    elif isinstance(cell.value, int):
                        cell.number_format = '#,##0'

        # 7. 冻结窗口：冻结前4行（前2行为标题/日期，3-4行为表头）
        ws.freeze_panes = 'A5'

        # 8. 自动调整列宽
        # 计算每一列的最大字符宽度
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            
            for cell in col:
                # 忽略标题合并行的宽度计算，否则列会极宽
                if cell.row in [1, 2]:
                    continue
                
                val = str(cell.value) if cell.value is not None else ""
                
                # 中文字符宽度计算（中文算2个字符宽度）
                cell_len = 0
                for char in val:
                    if '\u4e00' <= char <= '\u9fff':
                        cell_len += 2
                    else:
                        cell_len += 1
                max_len = max(max_len, cell_len)
            
            # 设置列宽，最小为 10，最大为 35，加上 3 的 padding 空间
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 10), 35)

    # Sheet 1: 总考勤汇总表 (主表 - 智能去重合并来源)
    ws_main = wb.active
    ws_main.title = "总考勤汇总表"
    
    # 转换去重字典为 write_sheet 接受的格式: (来源文件名拼接, row_tuple)
    summary_data = []
    # 按照员工号进行升序排序，使汇总表更整洁
    # 员工号是 row_tuple[0]，可能为 None，所以要安全地处理排序键
    sorted_keys = sorted(unique_records.keys(), key=lambda x: (x[0] if x[0] is not None else 999999999))
    
    for row_tuple in sorted_keys:
        sources = sorted(list(unique_records[row_tuple]))
        source_str = ", ".join(sources)
        summary_data.append((source_str, row_tuple))
        
    print(f"\n正在生成 Sheet: 总考勤汇总表...")
    write_sheet(ws_main, "总考勤汇总表", is_summary=True, data_list=summary_data)

    # Sheet 2: 全量拼接明细 (包含1301行全部拼接)
    print("正在生成 Sheet: 全量拼接明细...")
    ws_detail = wb.create_sheet(title="全量拼接明细")
    # 按来源和员工号排序
    detail_records_sorted = sorted(detail_records, key=lambda x: (x[0], x[1][0] if x[1][0] is not None else 999999999))
    write_sheet(ws_detail, "全量拼接明细", is_summary=True, data_list=detail_records_sorted)

    # Sheet 3-9: 原始各考勤报表
    for fname in sorted(original_sheets_data.keys()):
        print(f"正在生成 Sheet: {fname}...")
        ws_orig = wb.create_sheet(title=fname)
        # 原始数据按员工号排序
        orig_data_sorted = sorted(original_sheets_data[fname], key=lambda x: (x[0] if x[0] is not None else 999999999))
        write_sheet(ws_orig, fname, is_summary=False, data_list=orig_data_sorted)

    # 4. 保存文件
    wb.save(output_file)
    print(f"\n成功！所有数据已整理完成，保存至文件: '{output_file}'")

if __name__ == '__main__':
    merge_attendance_data()
