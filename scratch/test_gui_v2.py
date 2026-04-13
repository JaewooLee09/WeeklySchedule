import os
import re
import random
import threading
from datetime import datetime, timedelta
import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter import ttk
from tkcalendar import DateEntry
from tkinterdnd2 import TkinterDnD, DND_FILES

# Mock process_excel for testing
def process_excel(w, m, d):
    import time
    time.sleep(1.2)
    return True, "C:/Fake/Path/result.xlsx"

class RoundedButton(tk.Canvas):
    def __init__(self, parent, text, command, radius=8, bg="#005fb8", fg="white", hover_bg="#0078d4", disabled_bg="#cccccc", width=120, height=32, **kwargs):
        tk.Canvas.__init__(self, parent, width=width, height=height, borderwidth=0, relief="flat", highlightthickness=0, bg=parent["bg"], **kwargs)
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
        
        self.geometry("460x300")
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
        
        style.configure("Win11.Horizontal.TProgressbar", thickness=6, background="#0078d4", troughcolor="#e1dfdd", borderwidth=0)

        self.create_widgets()
        self.set_default_friday()
        
    def set_default_friday(self):
        now = datetime.today()
        d = 4 - now.weekday()
        if d < 0: d += 7
        self.cal.set_date(now + timedelta(days=d))

    def create_widgets(self):
        main_frame = ttk.Frame(self, padding=(20, 20))
        main_frame.pack(fill=tk.BOTH, expand=True)
        main_frame.columnconfigure(1, weight=1)
        pd_y = 10
        
        ttk.Label(main_frame, text="월간계획표").grid(row=0, column=0, sticky=tk.W, pady=pd_y)
        entry_monthly = ttk.Entry(main_frame, textvariable=self.monthly_display, state='readonly', font=("Malgun Gothic", 9))
        entry_monthly.grid(row=0, column=1, sticky="ew", padx=10, pady=pd_y)
        ttk.Button(main_frame, text="📁", style="Icon.TButton", width=4).grid(row=0, column=2, pady=pd_y)
        
        ttk.Label(main_frame, text="이전 주간계획표").grid(row=1, column=0, sticky=tk.W, pady=pd_y)
        entry_weekly = ttk.Entry(main_frame, textvariable=self.weekly_display, state='readonly', font=("Malgun Gothic", 9))
        entry_weekly.grid(row=1, column=1, sticky="ew", padx=10, pady=pd_y)
        ttk.Button(main_frame, text="📁", style="Icon.TButton", width=4).grid(row=1, column=2, pady=pd_y)
        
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
        
        # 3. 진행상황 영역 (Win11 탐색기 느낌)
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
        self.run_btn.config_state('disabled')
        self.status_lbl.config(text="항목 복사 및 병합 중... 0%")
        self.progress['value'] = 0
        
        def animate_progress():
            val = self.progress['value']
            if val < 90:
                val += random.randint(2, 6)
                self.progress['value'] = min(val, 90)
                self.status_lbl.config(text=f"항목 복사 및 병합 중... {int(val)}%")
                self._anim_id = self.after(30, animate_progress)
                
        animate_progress()
        threading.Thread(target=self._run, daemon=True).start()
        
    def _run(self):
        success, res = process_excel("", "", None)
        self.after(0, self.on_complete, success, res)
        
    def on_complete(self, success, res):
        if hasattr(self, '_anim_id'):
            self.after_cancel(self._anim_id)
        self.progress['value'] = 100
        self.status_lbl.config(text="완료! 100%")
        self.run_btn.config_state('normal')

if __name__ == "__main__":
    app = App()
    app.mainloop()
