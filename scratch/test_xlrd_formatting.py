import xlrd

try:
    wb = xlrd.open_workbook("/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.27 工资记录文件/员工刷卡记录表xls.xls", formatting_info=True)
    print("formatting_info=True works!")
except Exception as e:
    print("formatting_info=True failed:", e)
