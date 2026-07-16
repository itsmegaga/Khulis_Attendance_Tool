import pandas as pd
import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def clean_text_field(val):
    if pd.isna(val):
        return ''
    val_str = str(val).strip()
    # Remove leading/trailing dots or commas
    val_str = val_str.strip('., ')
    # Replace multiple spaces with a single space
    val_str = ' '.join(val_str.split())
    return val_str

def format_title_case(val_str, is_company=False):
    words = val_str.split()
    formatted_words = []
    acronyms = {'GPEC', 'MJC', 'YRC', 'INDEX', 'MAED', 'DIMAS', 'YRC', 'SL'}
    for w in words:
        w_upper = w.upper()
        if w_upper in acronyms:
            formatted_words.append(w_upper)
        elif is_company:
            if len(w) <= 5 and w.isupper() and w.isalpha():
                formatted_words.append(w)
            else:
                formatted_words.append(w.capitalize())
        else:
            # Person names, Positions, Departments
            if w_upper == 'MD' or w_upper == 'MD.':
                formatted_words.append('Md')
            elif w_upper.startswith('MD.'):
                formatted_words.append('Md.' + w[3:].capitalize())
            else:
                formatted_words.append(w.capitalize())
    return ' '.join(formatted_words)

def load_clean_excel(file_path, header_search_val='sl.no'):
    df = pd.read_excel(file_path, header=None)
    header_idx = None
    for idx, row in df.iterrows():
        row_vals = [str(val).strip().replace(' ', '').lower() for val in row.tolist() if pd.notna(val)]
        if any(header_search_val in val for val in row_vals):
            header_idx = idx
            break
            
    if header_idx is None:
        raise ValueError(f"Could not find header row in {file_path}")
        
    # Build unique headers to handle potential duplicates in raw columns
    raw_headers = df.iloc[header_idx]
    headers = []
    seen = {}
    for h in raw_headers:
        h_str = str(h).strip() if pd.notna(h) else 'Col'
        if h_str in seen:
            seen[h_str] += 1
            headers.append(f"{h_str}_{seen[h_str]}")
        else:
            seen[h_str] = 0
            headers.append(h_str)
            
    data_df = df.iloc[header_idx + 1:].copy()
    data_df.columns = headers
    
    # Locate columns by searching their normalized name (First-match-wins)
    name_col = None
    position_col = None
    iqama_col = None
    company_col = None
    dept_col = None
    
    for col in headers:
        col_lower = col.lower()
        if 'company' in col_lower and not company_col:
            company_col = col
        elif 'name' in col_lower and not name_col:
            name_col = col
        elif 'position' in col_lower and not position_col:
            position_col = col
        elif 'iqama' in col_lower and not iqama_col:
            iqama_col = col
        elif 'department' in col_lower and not dept_col:
            dept_col = col
            
    if not name_col or not iqama_col:
        raise ValueError(f"Name or Iqama column not found in {file_path}")
        
    # Clean rows where name is empty or represents header repeat
    data_df = data_df[data_df[name_col].notna()]
    data_df[name_col] = data_df[name_col].apply(clean_text_field)
    data_df = data_df[data_df[name_col] != '']
    data_df = data_df[~data_df[name_col].str.lower().str.contains('name')]
    
    # Map to standardized schema
    standard_df = pd.DataFrame()
    standard_df['Name'] = data_df[name_col].apply(lambda x: format_title_case(x, is_company=False))
    
    # Standardize Position
    if position_col:
        standard_df['Position'] = data_df[position_col].apply(clean_text_field).apply(lambda x: format_title_case(x, is_company=False))
    else:
        standard_df['Position'] = ''
        
    # Standardize Iqama (ensure it is parsed as integer string)
    def clean_iqama(x):
        if pd.isna(x):
            return ''
        try:
            return str(int(float(x)))
        except:
            return str(x).strip()
            
    standard_df['Iqama'] = data_df[iqama_col].apply(clean_iqama)
    standard_df = standard_df[standard_df['Iqama'] != '']
    
    # Standardize Company
    if company_col:
        standard_df['Company'] = data_df[company_col].apply(clean_text_field).apply(lambda x: format_title_case(x, is_company=True))
    else:
        standard_df['Company'] = ''
        
    # Standardize Department
    if dept_col:
        standard_df['Department'] = data_df[dept_col].apply(clean_text_field).apply(lambda x: format_title_case(x, is_company=False))
    else:
        standard_df['Department'] = ''
        
    return standard_df

def get_most_common(series):
    non_null = series.dropna()
    if len(non_null) == 0:
        return ''
    cleaned = non_null.astype(str).str.strip()
    cleaned = cleaned[cleaned != '']
    if len(cleaned) == 0:
        return ''
    return cleaned.value_counts().index[0]

def main():
    print("Loading file 1: 缺勤记录名单1.xlsx")
    df1 = load_clean_excel('缺勤记录名单1.xlsx')
    print(f"File 1 loaded. Rows: {len(df1)}")
    
    print("Loading file 2: 缺勤记录名单2.xlsx")
    df2 = load_clean_excel('缺勤记录名单2.xlsx')
    print(f"File 2 loaded. Rows: {len(df2)}")
    
    # Check total rows combined
    total_raw_rows = len(df1) + len(df2)
    print(f"Combined total rows: {total_raw_rows}")
    
    merged = pd.concat([df1, df2], ignore_index=True)
    
    # Aggregate by Iqama
    agg_dict = {
        'Name': get_most_common,
        'Position': get_most_common,
        'Company': get_most_common,
        'Department': get_most_common,
        'Iqama': 'count' # Counting occurrences for absences
    }
    
    summary = merged.groupby('Iqama').agg(agg_dict).rename(columns={'Iqama': 'Absent_Count'}).reset_index()
    
    # Reorder columns
    summary = summary[['Name', 'Position', 'Iqama', 'Company', 'Department', 'Absent_Count']]
    
    # Sort by Absent_Count descending, and then Name alphabetically
    summary = summary.sort_values(by=['Absent_Count', 'Name'], ascending=[False, True]).reset_index(drop=True)
    
    output_file = '缺勤记录汇总表.xlsx'
    
    print(f"Writing aggregated data to {output_file}")
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        summary.to_excel(writer, sheet_name='缺勤汇总', index=False)
        
    # Styling using openpyxl
    print("Applying premium design to the output spreadsheet...")
    wb = openpyxl.load_workbook(output_file)
    ws = wb['缺勤汇总']
    
    # Set sheet view gridlines to True
    ws.views.sheetView[0].showGridLines = True
    
    # Font settings (Segoe UI style)
    font_header = Font(name='Segoe UI', size=11, bold=True, color='FFFFFF')
    font_data = Font(name='Segoe UI', size=11, bold=False, color='333333')
    font_data_bold = Font(name='Segoe UI', size=11, bold=True, color='333333')
    font_alert = Font(name='Segoe UI', size=11, bold=True, color='C00000') # Dark red
    
    # Fills
    fill_header = PatternFill(start_color='1F4E78', end_color='1F4E78', fill_type='solid') # Deep blue
    fill_zebra = PatternFill(start_color='F9FBFD', end_color='F9FBFD', fill_type='solid') # Ultra light grayish blue
    fill_alert = PatternFill(start_color='FCE4D6', end_color='FCE4D6', fill_type='solid') # Soft light red/orange
    
    # Borders
    thin_side = Side(style='thin', color='D9D9D9')
    border_data = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    
    # Alignments
    align_left = Alignment(horizontal='left', vertical='center')
    align_center = Alignment(horizontal='center', vertical='center')
    
    # Style the header row (Row 1)
    ws.row_dimensions[1].height = 30
    for col_idx in range(1, 7):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = align_center
        cell.border = Border(left=Side(style='thin', color='1F4E78'),
                             right=Side(style='thin', color='1F4E78'),
                             top=Side(style='thin', color='1F4E78'),
                             bottom=Side(style='medium', color='0F2F4F'))
        
    # Translate English headers to Chinese
    headers_chinese = ['姓名', '职位', 'Iqama', '公司', '部门', '缺勤次数']
    for idx, name in enumerate(headers_chinese):
        ws.cell(row=1, column=idx+1).value = name
        
    # Style data rows
    num_rows = len(summary)
    for r_idx in range(2, num_rows + 2):
        ws.row_dimensions[r_idx].height = 22
        
        # Check if zebra striping is applied (even row indices)
        is_even = (r_idx % 2 == 0)
        
        # Absence count in column 6
        absent_cnt = int(ws.cell(row=r_idx, column=6).value)
        is_high_absence = (absent_cnt >= 5)
        
        for c_idx in range(1, 7):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.border = border_data
            
            # Alignments
            if c_idx in [3, 6]:  # Iqama, Absent_Count
                cell.alignment = align_center
            else:
                cell.alignment = align_left
                
            # Fonts and fills
            if c_idx == 6:
                if is_high_absence:
                    cell.font = font_alert
                    cell.fill = fill_alert
                else:
                    cell.font = font_data_bold
                    if is_even:
                        cell.fill = fill_zebra
            else:
                cell.font = font_data
                if is_even:
                    cell.fill = fill_zebra
                    
    # Freeze the top header row
    ws.freeze_panes = 'A2'
    
    # Apply auto filter
    ws.auto_filter.ref = f"A1:F{num_rows+1}"
    
    # Auto-adjust column widths
    def get_disp_len(val):
        if val is None:
            return 0
        val_str = str(val)
        length = 0
        for char in val_str:
            # Check if character is Chinese
            if '\u4e00' <= char <= '\u9fff':
                length += 2
            else:
                length += 1
        return length
        
    for col_idx in range(1, 7):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for r_idx in range(1, num_rows + 2):
            val = ws.cell(row=r_idx, column=col_idx).value
            max_len = max(max_len, get_disp_len(val))
        ws.column_dimensions[col_letter].width = max(max_len + 4, 12)
        
    wb.save(output_file)
    print("Aggregated and styled spreadsheet generated successfully!")
    print(f"Total entries: {num_rows}")
    print(f"Total absences verified: {summary['Absent_Count'].sum()}")

if __name__ == "__main__":
    main()
