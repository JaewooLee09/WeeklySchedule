import openpyxl
from datetime import datetime, timedelta

monthly_path = r'c:\Users\20260210\Desktop\dev\주간계획표 작성\양식\2026년 KSLV 파트별 계획_이재우.xlsx'
monthly_wb = openpyxl.load_workbook(monthly_path, data_only=True)

print("Sheetnames:", monthly_wb.sheetnames)

def test_get_task(target_date):
    target_year = target_date.year
    target_month = target_date.month
    target_day = target_date.day
    
    sheet_name_pattern = f"{str(target_year)[-2:]}년 {target_month:02d}월"
    sheet_name_pattern_alt = f"{str(target_year)[-2:]}년 {target_month}월"
    
    target_sheet = None
    for sn in monthly_wb.sheetnames:
        sn_clean = sn.replace(" ", "")
        if sn_clean == sheet_name_pattern.replace(" ", "") or sn_clean == sheet_name_pattern_alt.replace(" ", ""):
            target_sheet = monthly_wb[sn]
            break
            
    if not target_sheet:
        return f"Sheet not found for {target_year}-{target_month}"
        
    for r_idx, row in enumerate(target_sheet.iter_rows(values_only=True)):
        if row[0] and isinstance(row[0], str) and "일자" in row[0].replace(" ", ""):
            date_to_col = {}
            for c_idx, val in enumerate(row):
                if isinstance(val, int):
                    date_to_col[val] = c_idx
                elif isinstance(val, str) and val.isdigit():
                    date_to_col[int(val)] = c_idx
            
            start_search = r_idx + 1
            for search_idx in range(start_search, min(start_search + 30, target_sheet.max_row)):
                s_row = [c.value for c in target_sheet[search_idx+1]]
                found = False
                for c in s_row[:5]:
                    if c and isinstance(c, str) and "이재우" in c:
                        found = True
                        break
                
                if found:
                    if target_day in date_to_col:
                        col_idx = date_to_col[target_day]
                        if col_idx < len(s_row):
                            task = s_row[col_idx]
                            return f"Found: {task}"
                            
    return "Task not found"

for i in range(27, 32):  # April 27 to 30, May 1
    if i <= 30:
        dt = datetime(2026, 4, i)
    else:
        dt = datetime(2026, 5, 1)
    print(dt.strftime("%Y-%m-%d"), "->", test_get_task(dt))
