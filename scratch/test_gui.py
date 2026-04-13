import os
from datetime import datetime, timedelta
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter import ttk
from tkcalendar import DateEntry
from tkinterdnd2 import TkinterDnD, DND_FILES

class App(TkinterDnD.Tk):
    def __init__(self):
        super().__init__()
        self.title("주간계획표 자동 작성")
        
        # 8. 여백 최소화 및 깔끔한 창 크기
        self.geometry("450x260")
        self.resizable(False, False)
        
        # 실제 경로를 저장하는 변수
        self._monthly_full_path = ""
        self._weekly_full_path = ""
        
        # UI 표출용 변수 (파일명만)
        self.monthly_display = tk.StringVar()
        self.weekly_display = tk.StringVar()

        # 테마 변경 (깔끔한 이어진 프로그레스바 및 UI 플랫화)
        style = ttk.Style(self)
        if 'clam' in style.theme_names():
            style.theme_use('clam')
            
        # 메인 색상 및 폰트 설정
        bg_color = "#f4f5f7"
        self.configure(bg=bg_color)
        
        style.configure("TFrame", background=bg_color)
        style.configure("TLabel", background=bg_color, font=("Malgun Gothic", 10), foreground="#333333")
        
        # 버튼 스타일 (모던)
        style.configure("TButton", font=("Malgun Gothic", 10, "bold"), background="#005fb8", foreground="white", borderwidth=0, padding=5)
        style.map("TButton", background=[('active', '#0078d4')])
        
        # 파일 선택 버튼 (아이콘)
        style.configure("Icon.TButton", font=("Segoe UI Emoji", 12), padding=0, background="#e0e0e0", foreground="#333")
        style.map("Icon.TButton", background=[('active', '#d0d0d0')])
        
        # 프로그레스바 (연속적인 모양을 위해 clam 테마 사용 중)
        style.configure("Horizontal.TProgressbar", thickness=8, background="#0078d4", troughcolor="#e1dfdd")

        self.create_widgets()
        self.set_default_friday()

    def set_default_friday(self):
        # 9. 이번 주 금요일로 날짜 설정 (월=0, ..., 일=6)
        today = datetime.today()
        # 오늘 요일
        weekday = today.weekday()
        # 금요일(4)까지 남은 날짜 계산
        days_ahead = 4 - weekday
        if days_ahead < 0:
            days_ahead += 7 # 이미 토,일이면 다음주 금요일로? 아니면 "이번주" 니까 +7
        
        friday = today + timedelta(days=days_ahead)
        self.cal.set_date(friday)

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
        
        # Grid 설정
        main_frame.columnconfigure(1, weight=1)
        
        pd_y = 12
        
        # 1. 월간계획표
        ttk.Label(main_frame, text="월간계획표").grid(row=0, column=0, sticky=tk.W, pady=pd_y)
        entry_monthly = ttk.Entry(main_frame, textvariable=self.monthly_display, state='readonly')
        entry_monthly.grid(row=0, column=1, sticky="ew", padx=10, pady=pd_y)
        entry_monthly.drop_target_register(DND_FILES)
        entry_monthly.dnd_bind('<<Drop>>', self.on_drop_monthly)
        # 5. 아이콘 간소화
        ttk.Button(main_frame, text="📁", style="Icon.TButton", width=3, command=self.browse_monthly).grid(row=0, column=2, pady=pd_y)
        
        # 1. 이전 주간계획표
        ttk.Label(main_frame, text="이전 주간계획표").grid(row=1, column=0, sticky=tk.W, pady=pd_y)
        entry_weekly = ttk.Entry(main_frame, textvariable=self.weekly_display, state='readonly')
        entry_weekly.grid(row=1, column=1, sticky="ew", padx=10, pady=pd_y)
        entry_weekly.drop_target_register(DND_FILES)
        entry_weekly.dnd_bind('<<Drop>>', self.on_drop_weekly)
        ttk.Button(main_frame, text="📁", style="Icon.TButton", width=3, command=self.browse_weekly).grid(row=1, column=2, pady=pd_y)
        
        # 2. 보고 날짜 & 10. 예쁜 디자인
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
        
        # 6. 문구 삭제됨
        
        # 7. 진행 바 (이어진 상태)
        self.progress = ttk.Progressbar(main_frame, mode='indeterminate', style="Horizontal.TProgressbar")
        self.progress.grid(row=3, column=0, columnspan=3, sticky="ew", pady=(15, 0))
        
        # 7. 버튼
        self.run_btn = ttk.Button(main_frame, text="생성", command=self.run_process)
        self.run_btn.grid(row=4, column=0, columnspan=3, pady=(15, 0), sticky="ew", ipady=5)

    def run_process(self):
        # UI 테스트용 임시 메서드
        self.progress.start(10)
        self.after(2000, lambda: self.progress.stop())

if __name__ == "__main__":
    app = App()
    app.mainloop()
