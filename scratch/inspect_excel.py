import os
import xlrd
import openpyxl

def detect_format(file_path):
    print(f"File: {file_path}")
    print(f"Size: {os.path.getsize(file_path)} bytes")
    # Try openpyxl
    try:
        wb = openpyxl.load_workbook(file_path, read_only=True)
        print("Format: XLSX (openpyxl compatible)")
        print(f"Sheets: {wb.sheetnames}")
        return "xlsx"
    except Exception as e:
        print(f"openpyxl failed: {e}")
    
    # Try xlrd
    try:
        wb = xlrd.open_workbook(file_path)
        print("Format: XLS (xlrd compatible)")
        print(f"Sheets: {wb.sheet_names()}")
        return "xls"
    except Exception as e:
        print(f"xlrd failed: {e}")
    
    return "unknown"

if __name__ == "__main__":
    dir_path = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.27 工资记录文件"
    detect_format(os.path.join(dir_path, "员工名单.xls"))
    detect_format(os.path.join(dir_path, "员工刷卡记录表xls.xls"))
