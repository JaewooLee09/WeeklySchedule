import openpyxl
from datetime import datetime, timedelta

monthly_path = r'c:\Users\20260210\Desktop\dev\주간계획표 작성\양식\2026년 KSLV 파트별 계획_이재우.xlsx'
monthly_wb = openpyxl.load_workbook(monthly_path, data_only=True)

def parse_sheet_dates(sheet, sy, sm):
    ilja_rows = []
    for r_idx, row in enumerate(sheet.iter_rows(values_only=True)):
        if row[0] and isinstance(row[0], str) and "일자" in row[0].replace(" ", ""):
            days = []
            for c_idx, val in enumerate(row):
                if isinstance(val, int) or (isinstance(val, str) and str(val).isdigit()):
                    days.append((c_idx, int(val)))
            ilja_rows.append((r_idx, days))
            
    if not ilja_rows:
        return {}
        
    # Find 15's exact position
    week_idx_15, day_idx_15, c_idx_15 = -1, -1, -1
    for w_idx, (r_idx, days) in enumerate(ilja_rows):
        for d_idx, (c_idx, val) in enumerate(days):
            if val == 15:
                # To be extra safe, ensure it's not a random 15 (though in "일자" row, it's just days)
                week_idx_15 = w_idx
                day_idx_15 = d_idx
                c_idx_15 = c_idx
                break
        if week_idx_15 != -1:
            break
            
    if week_idx_15 == -1:
        return {}
        
    date_15 = datetime(sy, sm, 15)
    
    # Map (r_idx, c_idx) -> datetime date
    # Also, we need to map datetime date -> (r_idx, c_idx)
    date_mapping = {}
    for w_idx, (r_idx, days) in enumerate(ilja_rows):
        for d_idx, (c_idx, val) in enumerate(days):
            day_offset = (w_idx - week_idx_15) * 7 + (d_idx - day_idx_15)
            dt = date_15 + timedelta(days=day_offset)
            date_mapping[dt.date()] = (r_idx, c_idx, val)
            
    return date_mapping

sheet = monthly_wb['26년 04월']
mapping = parse_sheet_dates(sheet, 2026, 4)

print("Dates mapped in April sheet:")
for dt, info in sorted(mapping.items()):
    if dt.month == 5 and dt.day == 1:
        print(f"FOUND MAY 1st! -> {dt} at row {info[0]}, col {info[1]}, value={info[2]}")
