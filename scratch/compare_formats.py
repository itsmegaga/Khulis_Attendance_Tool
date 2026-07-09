import xlrd

def get_row_height(sheet, r):
    if r in sheet.rowinfo_map:
        return sheet.rowinfo_map[r].height
    return "default"

def get_col_width(sheet, c):
    if c in sheet.colinfo_map:
        return sheet.colinfo_map[c].width
    return "default"

def inspect_format(cell_obj, book):
    xf = book.xf_list[cell_obj.xf_index]
    # Check background fill
    bg_color = xf.background.pattern_colour_index
    # Check font
    font = book.font_list[xf.font_index]
    # Check alignment
    align = xf.alignment.hor_align
    vert = xf.alignment.vert_align
    wrap = xf.alignment.text_wrapped
    # Borders
    border_top = xf.border.top_line_style
    border_bottom = xf.border.bottom_line_style
    border_left = xf.border.left_line_style
    border_right = xf.border.right_line_style
    
    return {
        "bg_color": bg_color,
        "font_name": font.name,
        "font_size": font.height // 20, # Convert to pt
        "font_bold": font.bold,
        "hor_align": align,
        "vert_align": vert,
        "wrap": wrap,
        "borders": (border_top, border_bottom, border_left, border_right)
    }

def compare():
    orig_path = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.27 工资记录文件/员工刷卡记录表xls_backup.xls"
    gen_path = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.27 工资记录文件/员工刷卡记录表xls.xls"
    
    rb_orig = xlrd.open_workbook(orig_path, formatting_info=True)
    rb_gen = xlrd.open_workbook(gen_path, formatting_info=True)
    
    sheet_orig = rb_orig.sheet_by_name("员工刷卡记录表")
    sheet_gen = rb_gen.sheet_by_name("员工刷卡记录表")
    
    print("=== COMPARE STRUCTURE ===")
    print(f"Original sheet rows: {sheet_orig.nrows}, Cols: {sheet_orig.ncols}")
    print(f"Generated sheet rows: {sheet_gen.nrows}, Cols: {sheet_gen.ncols}")
    
    print("\n=== COMPARE COL WIDTHS (First 32 columns) ===")
    mismatched_cols = []
    for c in range(32):
        w_orig = get_col_width(sheet_orig, c)
        w_gen = get_col_width(sheet_gen, c)
        if w_orig != w_gen:
            mismatched_cols.append((c, w_orig, w_gen))
    if mismatched_cols:
        for c, w_o, w_g in mismatched_cols:
            print(f"  Col {c+1} width mismatch: Orig={w_o}, Gen={w_g}")
    else:
        print("  All column widths are identical!")
        
    print("\n=== COMPARE HEADER ROW HEIGHTS (0-3) ===")
    for r in range(4):
        h_orig = get_row_height(sheet_orig, r)
        h_gen = get_row_height(sheet_gen, r)
        print(f"  Row {r+1} height: Orig={h_orig}, Gen={h_gen}")
        
    print("\n=== COMPARE REPRESENTATIVE EMPLOYEE ROW HEIGHTS ===")
    # Gen row 5 (index 4) should match orig row 97 (index 96) - Info row
    h_orig_info = get_row_height(sheet_orig, 96)
    h_gen_info = get_row_height(sheet_gen, 4)
    print(f"  Info Row height: Orig (row 97)={h_orig_info}, Gen (row 5)={h_gen_info}")
    
    h_orig_date = get_row_height(sheet_orig, 97)
    h_gen_date = get_row_height(sheet_gen, 5)
    print(f"  Date Row height: Orig (row 98)={h_orig_date}, Gen (row 6)={h_gen_date}")
    
    h_orig_am = get_row_height(sheet_orig, 98)
    h_gen_am = get_row_height(sheet_gen, 6)
    print(f"  AM Swipe Row height: Orig (row 99)={h_orig_am}, Gen (row 7)={h_gen_am}")
    
    h_orig_pm = get_row_height(sheet_orig, 99)
    h_gen_pm = get_row_height(sheet_gen, 7)
    print(f"  PM Swipe Row height: Orig (row 100)={h_orig_pm}, Gen (row 8)={h_gen_pm}")

    print("\n=== COMPARE CELL FORMAT DETAILS ===")
    # Let's compare Gen row 5 (index 4) cells format with Orig row 97 (index 96) cells format
    mismatched_formats = 0
    # Let's compare first 32 columns
    for c in range(32):
        fmt_orig = inspect_format(sheet_orig.cell(96, c), rb_orig)
        fmt_gen = inspect_format(sheet_gen.cell(4, c), rb_gen)
        # ignore wrap on swipe row, but for info row it should match
        if fmt_orig != fmt_gen:
            print(f"  Info Row Col {c+1} format mismatch:\n    Orig={fmt_orig}\n    Gen ={fmt_gen}")
            mismatched_formats += 1
            
    # Compare Date Row
    for c in range(32):
        fmt_orig = inspect_format(sheet_orig.cell(97, c), rb_orig)
        fmt_gen = inspect_format(sheet_gen.cell(5, c), rb_gen)
        if fmt_orig != fmt_gen:
            print(f"  Date Row Col {c+1} format mismatch:\n    Orig={fmt_orig}\n    Gen ={fmt_gen}")
            mismatched_formats += 1
            
    # Compare AM Swipe Row (ignore wrap difference since we explicitly set wrap=1 for T1/T2 cells, but check other things)
    for c in range(32):
        fmt_orig = inspect_format(sheet_orig.cell(98, c), rb_orig)
        fmt_gen = inspect_format(sheet_gen.cell(6, c), rb_gen)
        # remove wrap for comparison
        fmt_orig_nowrap = {k:v for k,v in fmt_orig.items() if k != 'wrap'}
        fmt_gen_nowrap = {k:v for k,v in fmt_gen.items() if k != 'wrap'}
        if fmt_orig_nowrap != fmt_gen_nowrap:
            print(f"  AM Swipe Col {c+1} format mismatch:\n    Orig={fmt_orig_nowrap}\n    Gen ={fmt_gen_nowrap}")
            mismatched_formats += 1
            
    if mismatched_formats == 0:
        print("  All representative cell formats match perfectly!")
        
    print("\n=== CHECK ORIGINAL TEMPLATE CONSISTENCY ===")
    # Let's check if different employee blocks in the original template have different styles
    # We find all employee block starts in the original template
    emp_starts = []
    for r in range(sheet_orig.nrows):
        if any(str(sheet_orig.cell_value(r, c)).strip() == "工号：" for c in range(sheet_orig.ncols)):
            emp_starts.append(r)
            
    print(f"  Found {len(emp_starts)} employee blocks in original.")
    # Check if first block (row 5 / index 4) info row has the same styles as rep block (row 97 / index 96)
    mismatches = 0
    if len(emp_starts) > 1:
        first_start = emp_starts[0]
        rep_start = 96
        for c in range(32):
            f_orig = inspect_format(sheet_orig.cell(first_start, c), rb_orig)
            f_rep = inspect_format(sheet_orig.cell(rep_start, c), rb_orig)
            if f_orig != f_rep:
                print(f"  Original inconsistency at Col {c+1} between block 1 (row {first_start+1}) and block 31 (row {rep_start+1}):\n    Block1={f_orig}\n    Block31={f_rep}")
                mismatches += 1
    if mismatches == 0:
        print("  Original template styles are consistent across blocks!")

if __name__ == "__main__":
    compare()
