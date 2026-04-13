import openpyxl

monthly_path = r'c:\Users\20260210\Desktop\dev\주간계획표 작성\양식\2026년 KSLV 파트별 계획_이재우.xlsx'
monthly_wb = openpyxl.load_workbook(monthly_path, data_only=True)

sheet = monthly_wb['26년 05월']

for r_idx, row in enumerate(sheet.iter_rows(values_only=True)):
    if row[0] and isinstance(row[0], str) and "일자" in row[0].replace(" ", ""):
        print(f"Header row {r_idx}: {row[:15]}")
        start_search = r_idx + 1
        for search_idx in range(start_search, min(start_search + 10, sheet.max_row)):
            s_row = [c.value for c in sheet[search_idx+1]]
            print(f"Content row {search_idx}: {s_row[:5]}")
        break

