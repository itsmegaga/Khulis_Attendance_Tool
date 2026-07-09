import os
import time
import subprocess
import openpyxl

def test_wps_saveas():
    dummy_xlsx = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/scratch/dummy.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "Hello WPS"
    wb.save(dummy_xlsx)
    print("Created dummy xlsx")
    
    target_xls = "/Users/gaga/Documents/01 个人/05 学习资料/02 Vibe Coding案例/04 广联达系统/scratch/dummy_output.xls"
    if os.path.exists(target_xls):
        os.remove(target_xls)
        
    applescript = f'''
    tell application id "com.kingsoft.wpsoffice.mac"
        open POSIX file "{dummy_xlsx}"
        activate
    end tell
    delay 3.0
    tell application "System Events"
        tell process "wpsoffice"
            -- Press Cmd+Shift+S to Save As
            keystroke "s" using {{command down, shift down}}
            delay 2.5
            
            -- Press Cmd+Shift+G to go to folder
            keystroke "g" using {{command down, shift down}}
            delay 1.5
            
            -- Enter the target full path
            keystroke "{target_xls}"
            delay 1.5
            
            -- Press Enter to confirm the folder sheet
            keystroke return
            delay 1.5
            
            -- Press Enter to save
            keystroke return
            delay 3.0
            
            -- Close the window with Cmd+W
            keystroke "w" using {{command down}}
            delay 1.5
        end tell
    end tell
    '''
    
    # Run AppleScript
    print("Running AppleScript...")
    proc = subprocess.run(["osascript", "-e", applescript], capture_output=True, text=True)
    print("AppleScript Output:", proc.stdout)
    print("AppleScript Error:", proc.stderr)
    
    # Check if file is created
    time.sleep(2)
    if os.path.exists(target_xls):
        print("Success! Target xls exists.")
        with open(target_xls, "rb") as f:
            header = f.read(8)
            print("Magic number:", header)
            if header == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1':
                print("Format is true XLS!")
            else:
                print("Format is NOT true XLS:", header)
    else:
        print("Failed. Target xls does not exist.")

if __name__ == "__main__":
    test_wps_saveas()
