import xlrd

def analyze_hours(file_path):
    rb = xlrd.open_workbook(file_path)
    sheet = rb.sheet_by_index(0)
    
    unique_hours = set()
    for r in range(1, sheet.nrows):
        # G列 (index 6) to AK列 (index 36)
        row_vals = sheet.row_values(r)[6:37]
        for val in row_vals:
            if val != "" and val is not None:
                try:
                    unique_hours.add(float(val))
                except ValueError:
                    pass
                    
    print("Unique hour values in employee list:", sorted(list(unique_hours)))

if __name__ == "__main__":
    file_path = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/6.27 工资记录文件/员工名单.xls"
    analyze_hours(file_path)
