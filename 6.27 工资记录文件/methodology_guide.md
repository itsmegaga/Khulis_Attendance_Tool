# 考勤刷卡记录生成与 Excel 格式像素级无损还原方法论指南

本指南总结了从员工工时表生成真实、随机、逻辑正确的考勤打卡记录，并在无 Microsoft Excel 或 LibreOffice 软件的环境中，实现对旧版 `.xls` (BIFF8) 格式进行像素级无损克隆与重构的完整方法论。

---

## 一、 业务逻辑与打卡生成算法

### 1. 宿舍区打卡通勤规则
由于打卡机安装在宿舍区而非施工现场，打卡时间需要相对于工时对应的理论上下班时间进行车程误差的平移（车程约 25～40 分钟）。
- **上午上班**（理论 06:00）：提前 20~40 分钟打卡，实际生成区间：`05:20 ~ 05:40`。
- **中午下班**（理论 12:00）：延迟 20~40 分钟打卡，实际生成区间：`12:20 ~ 12:40`。
- **下午上班**（理论 14:00）：提前 20~40 分钟打卡，实际生成区间：`13:20 ~ 13:40`。
- **下午下班**（正常/加班，理论 18:00+）：延迟 20~40 分钟打卡，实际生成区间：`理论下班时间 + 20 ~ 40 分钟`。

> 理论下班时间的计算公式：
> $$\text{理论下班小时} = 18.0 + (\text{实际工时} - 8.0)$$

### 2. 真实性随机波动与时序保护机制
为了模拟人工打卡的真实性，并防止极小工时情况下的时间逻辑倒挂，必须引入以下保护机制：
- **随机噪声**：在允许的区间内，使用 `random.randint` 引入随机分钟级的偏差。
- **时序保护**：任何一天的 4 个打卡点在时间轴上必须满足严格的升序逻辑：
  $$T_1 \text{ (上午上班)} < T_2 \text{ (中午下班)} < T_3 \text{ (下午上班)} < T_4 \text{ (下午下班)}$$
- **極小工时安全阈值**：如果实际工时过小（如 3 小时），计算出的理论 $T_4$ 可能会早于或非常接近下午上班时间 $T_3$。因此必须强制做冲突拦截：
  $$\text{若 } T_4 < T_3 + 15\text{ 分钟，则 } T_4 = T_3 + \text{random}(15\sim30\text{ 分钟})$$

---

## 二、 格式无损还原技术方案 (在无 Office 环境中)

### 1. 核心痛点与选型
- **Pandas 局限性**：Pandas 读写 Excel 会导致原模板中所有的字体、边框、底色、行高、列宽和合并单元格彻底丢失，绝不能用于模板更新。
- **OpenPyXL 局限性**：由于原模板是旧版二进制 `.xls` (BIFF8) 格式，OpenPyXL 仅支持 `.xlsx`，无法打开或保存为真正的 `.xls` 格式，单纯修改后缀会导致外部系统（如广联达劳务系统）无法识别。
- **LibreOffice GUI 沙箱安全限制**：沙箱环境下 macOS 不允许 Terminal 进程使用 `osascript` 模拟按键对 WPS Office 执行 GUI 另存为操作。
- **最佳技术路线**：使用 **`xlrd 2.0.2`** (带 `formatting_info=True` 读格式) + **`xlutils 2.0.0`** (样式转换桥梁) + **`xlwt 1.3.0`** (物理写回 `.xls`)。

### 2. 像素级样式克隆技术细节
为了确保生成的表格外观与原版毫无二致，必须显式重构三个常被忽略的属性：

#### 2.1 行高强制生效
在 `xlwt` 中，仅仅设置 `row.height` 会被 Excel/WPS 默认忽略（转而使用系统字体默认计算出的行高，导致行高错乱）。**必须强制开启 `height_mismatch` 标志**：
```python
row = ws.row(row_idx)
row.height = orig_height_value  # 1/20 磅 (twips)
row.height_mismatch = True      # 必须设为 True
```

#### 2.2 大面积白色背景区（AG 列往外网格线的隐藏）
原模板中 `AG` 列（列索引 32）及以外的所有列通常被设置了**实体白色背景填充**（Solid White Fill， pattern=1，color_index=9），从而遮盖了 Excel 默认的灰色网格线。
新工作表只写入前 32 列（A~AF 列）时，AG 列及更外如果没有列样式，Excel 会显示默认的灰色网格线。**必须在写入数据前，遍历并拷贝整列的 Style 属性**：
```python
for col_idx in sorted(sheet_temp.colinfo_map.keys()):
    cinfo = sheet_temp.colinfo_map[col_idx]
    w_col = w_sheet.col(col_idx)
    w_col.width = cinfo.width
    w_col.hidden = cinfo.hidden
    if cinfo.xf_index < len(style_list):
        w_col.set_style(style_list[cinfo.xf_index]) # 强制继承列的白色背景
```

#### 2.3 单元格内折行与自动换行
打卡单元格中第一行为上班时间，第二行为下班时间，中间使用 `\n` 进行换行。为了防止两行重叠在一行里，**打卡列的所有单元格样式必须开启 `wrap = 1` 属性**：
```python
import copy
def get_wrap_style(style):
    new_style = copy.deepcopy(style)
    new_style.alignment.wrap = 1 # 启用自动换行
    return new_style
```

---

## 三、 方法论执行 Python 核心代码模板

以下为通用的核心处理代码结构，可直接复制作为下次执行的底座：

```python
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
    t1_min = 5 * 60 + random.randint(20, 40)
    t2_min = 12 * 60 + random.randint(20, 40)
    t3_min = 13 * 60 + random.randint(20, 40)
    theory_end_min = 18 * 60 + int((hours - 8.0) * 60)
    t4_min = theory_end_min + random.randint(20, 40)
    if t4_min < t3_min + 15:
        t4_min = t3_min + random.randint(15, 30)
    return format_time(t1_min), format_time(t2_min), format_time(t3_min), format_time(t4_min)

def main():
    base_dir = "."  # 设置为当前工作区路径
    list_path = os.path.join(base_dir, "员工名单.xls")
    # 读原模板一定要使用最原始的备份，避免覆盖写坏后造成错误循环
    backup_path = os.path.join(base_dir, "员工刷卡记录表xls_backup.xls")
    target_path = os.path.join(base_dir, "员工刷卡记录表xls.xls")
    
    # 1. 读名单与工时
    rb_list = xlrd.open_workbook(list_path)
    sheet_list = rb_list.sheet_by_index(0)
    days_seq = [16, 17, 18, 19, 20, 21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15]
    
    employees = []
    for r in range(1, sheet_list.nrows):
        vals = sheet_list.row_values(r)
        if len(vals) < 37: continue
        gh = str(int(vals[3])) if isinstance(vals[3], float) else str(vals[3]).strip().split('.')[0]
        if not gh: continue
        
        hours_dict = {}
        for idx, day in enumerate(days_seq):
            h_val = vals[6 + idx]
            if h_val != "" and h_val is not None:
                hours_dict[day] = float(h_val)
                
        employees.append({
            "工号": gh, "姓名": str(vals[1]).strip(), "部门": str(vals[5]).strip(), "工时": hours_dict
        })
        
    # 2. 映射模板样式
    rb_temp = xlrd.open_workbook(backup_path, formatting_info=True)
    sheet_temp = rb_temp.sheet_by_name("员工刷卡记录表")
    
    writer = XLWTWriter()
    process(XLRDReader(rb_temp, 'unknown.xls'), writer)
    wb_target = writer.output[0][1]
    style_list = writer.style_list
    w_sheet = wb_target.get_sheet(0)
    
    # 获取 4 行代表样式 (假设第 97 行即 96 索引开始是一个完整的 4 行结构)
    rep_start = 96
    info_styles = [style_list[sheet_temp.cell(rep_start, c).xf_index] for c in range(sheet_temp.ncols)]
    date_styles = [style_list[sheet_temp.cell(rep_start+1, c).xf_index] for c in range(sheet_temp.ncols)]
    am_styles = [style_list[sheet_temp.cell(rep_start+2, c).xf_index] for c in range(sheet_temp.ncols)]
    pm_styles = [style_list[sheet_temp.cell(rep_start+3, c).xf_index] for c in range(sheet_temp.ncols)]
    
    info_height = sheet_temp.rowinfo_map[rep_start].height if rep_start in sheet_temp.rowinfo_map else 450
    date_height = sheet_temp.rowinfo_map[rep_start+1].height if (rep_start+1) in sheet_temp.rowinfo_map else 450
    am_height = sheet_temp.rowinfo_map[rep_start+2].height if (rep_start+2) in sheet_temp.rowinfo_map else 450
    pm_height = sheet_temp.rowinfo_map[rep_start+3].height if (rep_start+3) in sheet_temp.rowinfo_map else 450
    
    # 清空行数据并重新构建
    w_sheet.rows.clear()
    
    # 2.5 克隆包括 AG 往外在内的整列样式与列宽 (关键步骤)
    for col_idx in sorted(sheet_temp.colinfo_map.keys()):
        cinfo = sheet_temp.colinfo_map[col_idx]
        w_col = w_sheet.col(col_idx)
        w_col.width = cinfo.width
        w_col.hidden = cinfo.hidden
        if cinfo.xf_index < len(style_list):
            w_col.set_style(style_list[cinfo.xf_index])
            
    # 3. 写入前 4 行标题
    for r in range(4):
        w_row = w_sheet.row(r)
        if r in sheet_temp.rowinfo_map:
            w_row.height = sheet_temp.rowinfo_map[r].height
            w_row.height_mismatch = True
        for c in range(sheet_temp.ncols):
            w_sheet.write(r, c, sheet_temp.cell_value(r, c), style_list[sheet_temp.cell(r, c).xf_index])
            
    # 4. 遍历写入员工 4 行结构
    curr_row = 4
    for idx, emp in enumerate(employees):
        # 写入 Info 行高与内容
        r_info = w_sheet.row(curr_row)
        r_info.height = info_height
        r_info.height_mismatch = True
        for c in range(sheet_temp.ncols): w_sheet.write(curr_row, c, "", info_styles[c])
        w_sheet.write(curr_row, 4, "工号：", info_styles[4])
        w_sheet.write(curr_row, 5, emp["工号"], info_styles[5])
        w_sheet.write(curr_row, 10, "姓名：", info_styles[10])
        w_sheet.write(curr_row, 11, emp["姓名"], info_styles[11])
        w_sheet.write(curr_row, 22, "部门：", info_styles[22])
        w_sheet.write(curr_row, 23, emp["部门"], info_styles[23])
        
        # 写入 Date 行高与内容
        r_date = w_sheet.row(curr_row + 1)
        r_date.height = date_height
        r_date.height_mismatch = True
        for c in range(sheet_temp.ncols): w_sheet.write(curr_row + 1, c, "", date_styles[c])
        for d_idx, day in enumerate(days_seq):
            col_idx = 1 + d_idx
            w_sheet.write(curr_row + 1, col_idx, day, date_styles[col_idx])
            
        # 写入 AM 行高
        r_am = w_sheet.row(curr_row + 2)
        r_am.height = am_height
        r_am.height_mismatch = True
        for c in range(sheet_temp.ncols): w_sheet.write(curr_row + 2, c, "", am_styles[c])
        
        # 写入 PM 行高
        r_pm = w_sheet.row(curr_row + 3)
        r_pm.height = pm_height
        r_pm.height_mismatch = True
        for c in range(sheet_temp.ncols): w_sheet.write(curr_row + 3, c, "", pm_styles[c])
        
        # 写入刷卡数据
        for d_idx, day in enumerate(days_seq):
            col_idx = 1 + d_idx
            hours = emp["工时"].get(day)
            if hours is not None and hours > 0:
                t1, t2, t3, t4 = generate_swipe_times(hours)
                w_sheet.write(curr_row + 2, col_idx, f"{t1}\n{t2}", get_wrap_style(am_styles[col_idx]))
                w_sheet.write(curr_row + 3, col_idx, f"{t3}\n{t4}", get_wrap_style(pm_styles[col_idx]))
                
        curr_row += 4
        
    wb_target.save(target_path)
    print("Updated successfully!")

if __name__ == "__main__":
    main()
```
