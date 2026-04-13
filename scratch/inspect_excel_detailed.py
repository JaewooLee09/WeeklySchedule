import openpyxl

path = r'c:\Users\20260210\Desktop\dev\주간계획표 작성\양식\20260410_주간업무_KSLV그룹_이재우.xlsx'
wb = openpyxl.load_workbook(path, data_only=True)
sheet = wb.active

# Find header for columns
col_prev, col_curr, col_next = None, None, None
header_row = None

for r_idx, row in enumerate(sheet.iter_rows(values_only=True), 1):
    for c_idx, val in enumerate(row, 1):
        if val and isinstance(val, str):
            if "전주" in val and "실적" in val:
                col_prev = c_idx
                header_row = r_idx
            elif "금주" in val and "계획" in val:
                col_curr = c_idx
            elif "차주" in val and "계획" in val:
                col_next = c_idx
    if col_prev and col_curr and col_next:
        break

# Find "이재우"
jaewoo_start_row = None
for r_idx, row in enumerate(sheet.iter_rows(values_only=True), 1):
    val = row[1] if row[1] is not None else row[0]
    if val and isinstance(val, str) and "이재우" in val:
        jaewoo_start_row = r_idx
        break

if jaewoo_start_row:
    for i in range(5):
        r = jaewoo_start_row + i
        # Check columns around the task columns
        # col_prev=4, col_curr=9, col_next=14
        # Let's check 3, 4, 8, 9, 13, 14
        cols_to_check = [col_prev-1, col_prev, col_curr-1, col_curr, col_next-1, col_next]
        vals = []
        for c in cols_to_check:
            val = sheet.cell(row=r, column=c).value
            vals.append(f"C{c}:{val}")
        print(f"Row {r}: {' | '.join(vals)}")
