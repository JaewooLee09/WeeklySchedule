import openpyxl

monthly_path = r'c:\Users\20260210\Desktop\dev\주간계획표 작성\양식\2026년 KSLV 파트별 계획_이재우.xlsx'
monthly_wb = openpyxl.load_workbook(monthly_path, data_only=True)

sheet = monthly_wb['26년 04월']

found_dates = []
for r_idx, row in enumerate(sheet.iter_rows(values_only=True)):
    if row[0] and isinstance(row[0], str) and "일자" in row[0].replace(" ", ""):
        for val in row:
            if isinstance(val, int) or (isinstance(val, str) and val.isdigit()):
                found_dates.append(int(val))

print(f"Dates in 04월: {sorted(set(found_dates))}")
