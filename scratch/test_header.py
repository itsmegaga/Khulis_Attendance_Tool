import os

file_path = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.27 工资记录文件/员工刷卡记录表xls.xls"
with open(file_path, "rb") as f:
    header = f.read(100)
    print("Header bytes:", header)
