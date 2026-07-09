import xlrd
from xlutils.filter import XLRDReader, XLWTWriter, process

rb = xlrd.open_workbook("/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.27 工资记录文件/员工刷卡记录表xls.xls", formatting_info=True)
w = XLWTWriter()
process(XLRDReader(rb, 'unknown.xls'), w)

print("Attributes of w:", dir(w))
if hasattr(w, 'style_list'):
    print("style_list length:", len(w.style_list))
    print("First few items in style_list:", w.style_list[:5])
