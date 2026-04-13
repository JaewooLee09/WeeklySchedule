import os
import re
import threading
from datetime import datetime, timedelta
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter import ttk
from tkcalendar import DateEntry
import openpyxl
from tkinterdnd2 import TkinterDnD, DND_FILES

def format_mm_dd(dt):
    # '0'으로 시작하는 월/일을 제거 (예: 04/05 -> 4/5)
    return f"{dt.strftime('%m/%d').lstrip('0').replace('/0', '/')}"

def extract_all_monthly_tasks(monthly_wb):
    tasks_by_date = {}
    
    for sn in monthly_wb.sheetnames:
        m = re.search(r"(\d{2})년\s*(\d{1,2})월", sn)
        if not m:
            continue
        sy = 2000 + int(m.group(1))
        sm = int(m.group(2))
        
        sheet = monthly_wb[sn]
        
        ilja_rows = []
        for r_idx, row in enumerate(sheet.iter_rows(values_only=True)):
            if row[0] and isinstance(row[0], str) and "일자" in row[0].replace(" ", ""):
                days = []
                for c_idx, val in enumerate(row):
                    if isinstance(val, int):
                        days.append((c_idx, val))
                    elif isinstance(val, str) and str(val).isdigit():
                        days.append((c_idx, int(val)))
                ilja_rows.append((r_idx, days))
                
        if not ilja_rows:
            continue
            
        week_idx_15 = -1
        day_idx_15 = -1
        for w_idx, (r_idx, days) in enumerate(ilja_rows):
            for d_idx, (c_idx, val) in enumerate(days):
                if val == 15:
                    week_idx_15 = w_idx
                    day_idx_15 = d_idx
                    break
            if week_idx_15 != -1:
                break
                
        if week_idx_15 == -1:
            continue
            
        date_15 = datetime(sy, sm, 15).date()
        
        for w_idx, (r_idx, days) in enumerate(ilja_rows):
            start_search = r_idx + 1
            jaewoo_row_vals = None
            for search_idx in range(start_search, min(start_search + 30, sheet.max_row)):
                s_row = [c.value for c in sheet[search_idx+1]]
                found_jaewoo = False
                for c in s_row[:5]:
                    if c and isinstance(c, str) and "이재우" in c:
                        found_jaewoo = True
                        break
                if found_jaewoo:
                    jaewoo_row_vals = s_row
                    break
            
            if not jaewoo_row_vals:
                continue
                
            for d_idx, (c_idx, val) in enumerate(days):
                day_offset = (w_idx - week_idx_15) * 7 + (d_idx - day_idx_15)
                dt = date_15 + timedelta(days=day_offset)
                
                if c_idx < len(jaewoo_row_vals):
                    task = jaewoo_row_vals[c_idx]
                    if task:
                        tasks_by_date[dt] = str(task).strip()
                        
    return tasks_by_date

def process_excel(weekly_path, monthly_path, target_date):
    try:
        # 날짜 계산 (선택한 금요일 = 전주 금요일 기준)
        prev_fri = target_date
        prev_mon = prev_fri - timedelta(days=4)
        curr_mon = prev_fri + timedelta(days=3)
        curr_fri = curr_mon + timedelta(days=4)
        next_mon = curr_fri + timedelta(days=3)
        next_fri = next_mon + timedelta(days=4)
        
        if not os.path.exists(monthly_path):
            return False, "월간 계획표 파일을 찾을 수 없습니다."
        monthly_wb = openpyxl.load_workbook(monthly_path, data_only=True)
        monthly_tasks = extract_all_monthly_tasks(monthly_wb)
        
        if not os.path.exists(weekly_path):
            return False, "주간 계획표 파일을 찾을 수 없습니다."
        weekly_wb = openpyxl.load_workbook(weekly_path)
        
        # 주간보고 시트 찾기
        sheet_name = next((sn for sn in weekly_wb.sheetnames if "주간보고" in sn), weekly_wb.sheetnames[0])
        sheet = weekly_wb[sheet_name]
        
        col_prev, col_curr, col_next = None, None, None
        header_row = None
        
        for r_idx, row in enumerate(sheet.iter_rows(values_only=True), 1):
            for c_idx, val in enumerate(row, 1):
                if val and isinstance(val, str) and re.match(r"202\d\.\s*\d{1,2}\s*\.\s*\d{1,2}", val):
                    sheet.cell(row=r_idx, column=c_idx, value=curr_fri.strftime("%Y.%m.%d"))
            
            found_prev = False
            for c_idx, val in enumerate(row, 1):
                if val and isinstance(val, str):
                    if "전주" in val and "실적" in val:
                        col_prev = c_idx
                        header_row = r_idx
                        found_prev = True
                    elif "금주" in val and "계획" in val:
                        col_curr = c_idx
                    elif "차주" in val and "계획" in val:
                        col_next = c_idx
            
            if found_prev and col_curr and col_next:
                break
                
        if not (col_prev and col_curr and col_next and header_row):
             col_prev, col_curr, col_next = 4, 9, 14
             
        # 헤더 날짜 업데이트 수행
        if header_row:
            sheet.cell(row=header_row, column=col_prev, value=f"전주 업무실적({format_mm_dd(prev_mon)}~{format_mm_dd(prev_fri)})")
            sheet.cell(row=header_row, column=col_curr, value=f"금주 업무계획({format_mm_dd(curr_mon)}~{format_mm_dd(curr_fri)})")
            sheet.cell(row=header_row, column=col_next, value=f"차주 업무계획({format_mm_dd(next_mon)}~{format_mm_dd(next_fri)})")

        jaewoo_start_row = None
        for r_idx, row in enumerate(sheet.iter_rows(values_only=True), 1):
            val = row[1] if row[1] is not None else row[0]
            if val and isinstance(val, str) and "이재우" in val:
                jaewoo_start_row = r_idx
                break
                
        # 셀 데이터 교체 (이재우 주임 칸만)
        if jaewoo_start_row:
            days = ["월", "화", "수", "목", "금"]
            for i in range(5):
                curr_row = jaewoo_start_row + i
                
                # 각 주차별 해당 요일의 날짜 계산
                date_prev = prev_mon + timedelta(days=i)
                date_curr = curr_mon + timedelta(days=i)
                date_next = next_mon + timedelta(days=i)
                
                # 날짜 문자열 생성 (예: 4/13(월))
                str_prev = f"{format_mm_dd(date_prev)}({days[i]})"
                str_curr = f"{format_mm_dd(date_curr)}({days[i]})"
                str_next = f"{format_mm_dd(date_next)}({days[i]})"
                
                # 1. 금주 -> 전주로 복사
                this_week_val = sheet.cell(row=curr_row, column=col_curr).value
                sheet.cell(row=curr_row, column=col_prev, value=this_week_val)
                
                # 2. 차주 -> 금주로 복사
                next_week_val = sheet.cell(row=curr_row, column=col_next).value
                sheet.cell(row=curr_row, column=col_curr, value=next_week_val)
                
                # 3. 월간에서 해당 날짜 파싱해서 차주에 작성
                new_next_task = monthly_tasks.get(date_next, "")
                sheet.cell(row=curr_row, column=col_next, value=new_next_task)
                
        # T3 셀에 보고 날짜 업데이트
        sheet["T3"] = target_date.strftime("%Y.%m.%d")
                
        # 엑셀 파일 저장
        dir_path = os.path.dirname(weekly_path)
        new_filename = f"{target_date.strftime('%Y%m%d')}_주간업무_KSLV그룹_이재우.xlsx"
        new_filepath = os.path.join(dir_path, new_filename)
        
        weekly_wb.save(new_filepath)
        return True, new_filepath
    except Exception as e:
        return False, str(e)


import random

# ------------- GUI App -------------
class RoundedButton(tk.Canvas):
    def __init__(self, parent, text, command, radius=8, bg="#005fb8", fg="white", hover_bg="#0078d4", disabled_bg="#cccccc", width=120, height=32, **kwargs):
        tk.Canvas.__init__(self, parent, width=width, height=height, borderwidth=0, relief="flat", highlightthickness=0, bg="#f4f5f7", **kwargs)
        self.command = command
        self.radius = radius
        self.bg_color = bg
        self.fg_color = fg
        self.hover_bg = hover_bg
        self.disabled_bg = disabled_bg
        self.is_disabled = False
        self.text = text
        
        self.bind("<ButtonPress-1>", self._on_press)
        self.bind("<ButtonRelease-1>", self._on_release)
        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        
        self.update_idletasks()
        self._draw()

    def _draw(self):
        self.delete("all")
        w = int(self['width'])
        h = int(self['height'])
        r = self.radius
        color = self.disabled_bg if self.is_disabled else self.bg_color
        
        # Draw rounded rectangle
        self.create_arc(0, 0, r*2, r*2, start=90, extent=90, fill=color, outline=color)
        self.create_arc(w-r*2, 0, w, r*2, start=0, extent=90, fill=color, outline=color)
        self.create_arc(0, h-r*2, r*2, h, start=180, extent=90, fill=color, outline=color)
        self.create_arc(w-r*2, h-r*2, w, h, start=270, extent=90, fill=color, outline=color)
        self.create_rectangle(r, 0, w-r, h, fill=color, outline=color)
        self.create_rectangle(0, r, w, h-r, fill=color, outline=color)
        
        text_color = "#666666" if self.is_disabled else self.fg_color
        self.create_text(w/2, h/2, text=self.text, fill=text_color, font=("Malgun Gothic", 10, "bold"))
        
    def _on_enter(self, event):
        if not self.is_disabled:
            self._redraw_color(self.hover_bg)
            
    def _on_leave(self, event):
        if not self.is_disabled:
            self._redraw_color(self.bg_color)
            
    def _on_press(self, event):
        if not self.is_disabled:
            self._redraw_color("#004a8f")
            
    def _on_release(self, event):
        if not self.is_disabled:
            self._redraw_color(self.hover_bg)
            if self.command:
                self.command()
                
    def _redraw_color(self, color):
        w = int(self['width'])
        h = int(self['height'])
        r = self.radius
        self.delete("all")
        self.create_arc(0, 0, r*2, r*2, start=90, extent=90, fill=color, outline=color)
        self.create_arc(w-r*2, 0, w, r*2, start=0, extent=90, fill=color, outline=color)
        self.create_arc(0, h-r*2, r*2, h, start=180, extent=90, fill=color, outline=color)
        self.create_arc(w-r*2, h-r*2, w, h, start=270, extent=90, fill=color, outline=color)
        self.create_rectangle(r, 0, w-r, h, fill=color, outline=color)
        self.create_rectangle(0, r, w, h-r, fill=color, outline=color)
        text_color = "#666666" if self.is_disabled else self.fg_color
        self.create_text(w/2, h/2, text=self.text, fill=text_color, font=("Malgun Gothic", 10, "bold"))

    def config_state(self, state):
        self.is_disabled = (state == 'disabled')
        if hasattr(self, 'winfo_width'):
            self._draw()

class App(TkinterDnD.Tk):
    def __init__(self):
        super().__init__()
        self.title("주간계획표 자동 작성")
        
        # 슬림한 창 크기
        self.geometry("450x290")
        self.resizable(False, False)
        
        self._monthly_full_path = ""
        self._weekly_full_path = ""
        
        self.monthly_display = tk.StringVar()
        self.weekly_display = tk.StringVar()

        style = ttk.Style(self)
        if 'clam' in style.theme_names():
            style.theme_use('clam')
            
        bg_color = "#f4f5f7"
        self.configure(bg=bg_color)
        
        style.configure("TFrame", background=bg_color)
        style.configure("TLabel", background=bg_color, font=("Malgun Gothic", 10), foreground="#333333")
        
        style.configure("Icon.TButton", font=("Segoe UI Emoji", 10), padding=0, background="#e0e0e0", foreground="#333", borderwidth=0)
        style.map("Icon.TButton", background=[('active', '#d0d0d0')])
        
        # 윈도우 11 스타일 모던 프로그레스 바
        style.configure("Win11.Horizontal.TProgressbar", thickness=6, background="#0078d4", troughcolor="#e1dfdd", borderwidth=0)

        self.create_widgets()
        self.set_default_friday()
        
    def set_default_friday(self):
        now = datetime.today()
        d = 4 - now.weekday()
        if d < 0: d += 7
        self.cal.set_date(now + timedelta(days=d))

    def clean_path(self, path_str):
        if path_str.startswith('{') and path_str.endswith('}'):
            return path_str[1:-1]
        return path_str

    def on_drop_monthly(self, e):
        path = self.clean_path(e.data)
        self._monthly_full_path = path
        self.monthly_display.set(os.path.basename(path))

    def on_drop_weekly(self, e):
        path = self.clean_path(e.data)
        self._weekly_full_path = path
        self.weekly_display.set(os.path.basename(path))

    def browse_monthly(self):
        filename = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
        if filename:
            self._monthly_full_path = filename
            self.monthly_display.set(os.path.basename(filename))

    def browse_weekly(self):
        filename = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx")])
        if filename:
            self._weekly_full_path = filename
            self.weekly_display.set(os.path.basename(filename))

    def create_widgets(self):
        main_frame = ttk.Frame(self, padding=(20, 20))
        main_frame.pack(fill=tk.BOTH, expand=True)
        main_frame.columnconfigure(1, weight=1)
        pd_y = 10
        
        ttk.Label(main_frame, text="월간계획표").grid(row=0, column=0, sticky=tk.W, pady=pd_y)
        entry_monthly = ttk.Entry(main_frame, textvariable=self.monthly_display, state='readonly', font=("Malgun Gothic", 9))
        entry_monthly.grid(row=0, column=1, sticky="ew", padx=10, pady=pd_y)
        entry_monthly.drop_target_register(DND_FILES)
        entry_monthly.dnd_bind('<<Drop>>', self.on_drop_monthly)
        ttk.Button(main_frame, text="📁", style="Icon.TButton", width=4, command=self.browse_monthly).grid(row=0, column=2, pady=pd_y)
        
        ttk.Label(main_frame, text="이전 주간계획표").grid(row=1, column=0, sticky=tk.W, pady=pd_y)
        entry_weekly = ttk.Entry(main_frame, textvariable=self.weekly_display, state='readonly', font=("Malgun Gothic", 9))
        entry_weekly.grid(row=1, column=1, sticky="ew", padx=10, pady=pd_y)
        entry_weekly.drop_target_register(DND_FILES)
        entry_weekly.dnd_bind('<<Drop>>', self.on_drop_weekly)
        ttk.Button(main_frame, text="📁", style="Icon.TButton", width=4, command=self.browse_weekly).grid(row=1, column=2, pady=pd_y)
        
        ttk.Label(main_frame, text="보고 날짜").grid(row=2, column=0, sticky=tk.W, pady=pd_y)
        self.cal = DateEntry(main_frame, width=12, background='#005fb8', 
                             foreground='white', borderwidth=0, headersbackground='#f4f5f7',
                             headersforeground='black', selectbackground='#0078d4',
                             selectforeground='white', normalbackground='white',
                             normalforeground='black', weekendbackground='#fff0f0',
                             weekendforeground='red', othermonthforeground='#cccccc',
                             othermonthbackground='white', othermonthwebackground='white',
                             othermonthweforeground='#cccccc', date_pattern='y-mm-dd',
                             font=("Malgun Gothic", 10))
        self.cal.grid(row=2, column=1, sticky=tk.W, padx=10, pady=pd_y)
        
        # 진행상황 영역 (Win11 탐색기 느낌)
        self.progress_frame = ttk.Frame(main_frame)
        self.progress_frame.grid(row=3, column=0, columnspan=3, sticky="ew", pady=(10, 0))
        self.progress_frame.columnconfigure(0, weight=1)
        
        self.status_lbl = ttk.Label(self.progress_frame, text=" ", font=("Malgun Gothic", 8), foreground="#666666")
        self.status_lbl.grid(row=0, column=0, sticky=tk.W, pady=(0, 3))
        
        self.progress = ttk.Progressbar(self.progress_frame, mode='determinate', style="Win11.Horizontal.TProgressbar", maximum=100)
        self.progress.grid(row=1, column=0, sticky="ew")
        
        # 하단 라운드 버튼
        btn_frame = ttk.Frame(main_frame)
        btn_frame.grid(row=4, column=0, columnspan=3, pady=(15, 0))
        
        self.run_btn = RoundedButton(btn_frame, text="생성", command=self.start_process_thread, width=120, height=32, bg="#005fb8")
        self.run_btn.pack(anchor="center")

    def start_process_thread(self):
        if not self._monthly_full_path or not self._weekly_full_path:
            messagebox.showwarning("입력 필요", "엑셀 파일을 모두 선택해주세요.")
            return
            
        target_date = self.cal.get_date()
        if target_date.weekday() != 4:
            res = messagebox.askyesno("요일 확인", "선택하신 날짜가 '금요일'이 아닙니다. 이대로 진행하시겠습니까?")
            if not res:
                return
                
        self.run_btn.config_state('disabled')
        self.status_lbl.config(text="데이터 복사 및 추출 중... 0%")
        self.progress['value'] = 0
        
        def animate_progress():
            val = self.progress['value']
            if val < 90:
                val += random.randint(2, 6)
                self.progress['value'] = min(val, 90)
                self.status_lbl.config(text=f"데이터 복사 및 추출 중... {int(val)}%")
                self._anim_id = self.after(30, animate_progress)
                
        animate_progress()
        threading.Thread(target=self.run_process, args=(target_date,), daemon=True).start()
            
    def run_process(self, target_date):
        success, res = process_excel(self._weekly_full_path, self._monthly_full_path, target_date)
        
        # GUI 업데이트는 메인 스레드에서 수행해야 안전
        self.after(0, self.on_process_complete, success, res)
        
    def on_process_complete(self, success, res):
        if hasattr(self, '_anim_id'):
            self.after_cancel(self._anim_id)
        
        self.progress['value'] = 100
        self.status_lbl.config(text="생성 완료! 100%")
        self.run_btn.config_state('normal')
        
        if success:
            messagebox.showinfo("완료", f"새로운 주간계획표가 생성되었습니다!\n\n저장 위치: {res}")
        else:
            messagebox.showerror("오류 발생", f"문제가 발생했습니다:\n{res}")

if __name__ == "__main__":
    app = App()
    app.mainloop()

