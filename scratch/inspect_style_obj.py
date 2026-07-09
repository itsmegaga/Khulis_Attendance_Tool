import xlrd
from xlutils.filter import XLRDReader, XLWTWriter, process

orig_path = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.27 工资记录文件/员工刷卡记录表xls_backup.xls"
rb = xlrd.open_workbook(orig_path, formatting_info=True)
writer = XLWTWriter()
process(XLRDReader(rb, 'unknown.xls'), writer)
style_list = writer.style_list

style = style_list[104]
print("style.pattern type:", type(style.pattern))
print("pattern_fore_colour:", style.pattern.pattern_fore_colour)
print("pattern_back_colour:", style.pattern.pattern_back_colour)
print("pattern:", style.pattern.pattern)
