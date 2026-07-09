import xlrd

orig_path = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.27 工资记录文件/员工刷卡记录表xls_backup.xls"
rb = xlrd.open_workbook(orig_path, formatting_info=True)
sheet = rb.sheet_by_name("员工刷卡记录表")

# Find the styling details of xf_index=104
xf_idx = 104
xf = rb.xf_list[xf_idx]

bg_color = xf.background.pattern_colour_index
fill_pattern = xf.background.fill_pattern
font = rb.font_list[xf.font_index]
align = xf.alignment.hor_align
wrap = xf.alignment.text_wrapped

border_top = xf.border.top_line_style
border_bottom = xf.border.bottom_line_style
border_left = xf.border.left_line_style
border_right = xf.border.right_line_style

print("=== XF 104 DETAILS ===")
print("Background pattern color index:", bg_color)
print("Fill pattern:", fill_pattern) # 1 is solid, 0 is no pattern
print("Font name:", font.name)
print("Borders (top, bottom, left, right):", border_top, border_bottom, border_left, border_right)

# Let's inspect xf_index=18 for comparison (which is Gen Col 32 xf_index)
xf_idx_18 = 18
if xf_idx_18 < len(rb.xf_list):
    xf_18 = rb.xf_list[xf_idx_18]
    print("\n=== XF 18 DETAILS ===")
    print("Background pattern color index:", xf_18.background.pattern_colour_index)
    print("Fill pattern:", xf_18.background.fill_pattern)
    print("Borders:", xf_18.border.top_line_style, xf_18.border.bottom_line_style, xf_18.border.left_line_style, xf_18.border.right_line_style)
