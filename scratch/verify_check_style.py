import xlrd

check_path = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/scratch/test_col_output.xls"
rb = xlrd.open_workbook(check_path, formatting_info=True)

# We got xf_index=18 for col 32 in check file
xf_idx = 18
xf = rb.xf_list[xf_idx]

bg_color = xf.background.pattern_colour_index
fill_pattern = xf.background.fill_pattern

print("=== Check File XF 18 ===")
print("Background pattern color index:", bg_color)
print("Fill pattern:", fill_pattern) # should be 1
