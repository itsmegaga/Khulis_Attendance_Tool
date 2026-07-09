import xlrd
from xlutils.filter import XLRDReader, XLWTWriter, process

rb = xlrd.open_workbook("/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.27 工资记录文件/员工刷卡记录表xls.xls", formatting_info=True)
w = XLWTWriter()
process(XLRDReader(rb, 'unknown.xls'), w)
style_list = w.style_list

sheet = rb.sheet_by_name("员工刷卡记录表")

# Find first employee with block size 4
emp_blocks = []
r = 0
while r < sheet.nrows:
    row_vals = sheet.row_values(r)
    is_emp = False
    for c in range(len(row_vals)):
        if str(row_vals[c]).strip() == "工号：":
            is_emp = True
            break
    if is_emp:
        emp_blocks.append(r)
    r += 1

target_block_idx = None
for idx, start_r in enumerate(emp_blocks):
    end_r = emp_blocks[idx+1] if idx + 1 < len(emp_blocks) else sheet.nrows
    if end_r - start_r == 4:
        target_block_idx = idx
        break

if target_block_idx is not None:
    start_r = emp_blocks[target_block_idx]
    print(f"Found 4-row employee at block index {target_block_idx+1}, starting at row {start_r+1}")
    # Inspect heights
    # In xlrd, row heights can be read from sheet.rowinfo_map or row_values
    for offset in range(4):
        row_idx = start_r + offset
        row_height = None
        if row_idx in sheet.rowinfo_map:
            row_height = sheet.rowinfo_map[row_idx].height
        print(f"  Row {row_idx+1} height: {row_height}")
else:
    print("No 4-row employee found!")
