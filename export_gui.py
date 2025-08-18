# export_gui.py
import os
import sys
import csv
import sqlite3
import logging
import calendar
from datetime import datetime, date, timedelta, timezone

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import subprocess

# ---------------------------
# 日志：exe 同级目录 app.log
# ---------------------------
APP_DIR = os.path.dirname(os.path.abspath(sys.argv[0]))
LOG_FILE = os.path.join(APP_DIR, "app_db_export.log")
logging.basicConfig(
    filename=LOG_FILE,
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s"
)

# ---------------------------
# 时间戳工具
# ---------------------------
def ts_to_seconds(ts_val):
    """把可能是秒/毫秒/微秒的时间戳转换成秒(float)。解析失败返回 None。"""
    if ts_val is None:
        return None
    try:
        ts_int = int(ts_val)
    except Exception:
        try:
            ts_int = int(float(ts_val))
        except Exception:
            return None

    if ts_int > 10**14:          # 微秒
        return ts_int / 1_000_000.0
    elif ts_int > 10**12:        # 毫秒
        return ts_int / 1_000.0
    elif ts_int > 10**10:        # 边界，通常毫秒
        return ts_int / 1_000.0
    else:                        # 秒
        return float(ts_int)

def ts_to_str(ts_val):
    sec = ts_to_seconds(ts_val)
    if sec is None:
        return ""
    try:
        return datetime.fromtimestamp(sec).strftime("%Y-%m-%d %H:%M:%S")
    except Exception:
        try:
            return datetime.fromtimestamp(sec, tz=timezone.utc).strftime("%Y-%m-%d %H:%M:%S")
        except Exception:
            return ""

def ts_to_date(ts_val):
    sec = ts_to_seconds(ts_val)
    if sec is None:
        return None
    try:
        return datetime.fromtimestamp(sec).date()
    except Exception:
        try:
            return datetime.fromtimestamp(sec, tz=timezone.utc).date()
        except Exception:
            return None

def to_text(value):
    if value is None:
        return ""
    if isinstance(value, bytes):
        try:
            return value.decode("utf-8")
        except Exception:
            return value.decode("latin-1", errors="replace")
    return str(value)

# ---------------------------
# 扫描目录寻找 MSG.db
# ---------------------------
def find_msg_db(start_dir):
    for root, dirs, files in os.walk(start_dir):
        if "MSG.db" in files:
            return os.path.join(root, "MSG.db")
    return None

# ---------------------------
# 读取数据库可用日期集合
# ---------------------------
def load_available_dates(db_path):
    """
    读取 MSG.CreateTime，返回：
    - dates: set[date]  存在消息的日期集合（按本地时间换算）
    - min_d, max_d:     最早/最晚日期（没有数据则为 None）
    """
    dates = set()
    min_d = None
    max_d = None
    try:
        conn = sqlite3.connect(db_path)
        conn.row_factory = sqlite3.Row
        cur = conn.cursor()
        rows = cur.execute("SELECT CreateTime FROM MSG").fetchall()
        for r in rows:
            d = ts_to_date(r["CreateTime"])
            if d:
                dates.add(d)
                if (min_d is None) or (d < min_d):
                    min_d = d
                if (max_d is None) or (d > max_d):
                    max_d = d
        conn.close()
        logging.info("可用日期加载完成：%d 天，范围 %s ～ %s", len(dates), min_d, max_d)
    except Exception as e:
        logging.error("可用日期加载失败：%s", e, exc_info=True)
        messagebox.showerror("错误", f"读取数据库日期失败：\n{e}")
    return dates, min_d, max_d

# ---------------------------
# 日期范围选择对话框（仅标准库）
# ---------------------------
class DateRangeDialog(tk.Toplevel):
    def __init__(self, master, available_dates, min_date=None, max_date=None):
        super().__init__(master)
        self.title("选择导出的日期范围")
        self.resizable(False, False)
        self.available_dates = available_dates  # set of date
        self.start_date = None
        self.end_date = None

        # 年月范围：基于可用日期，若为空则给今天
        today = date.today()
        self.min_date = min_date or today
        self.max_date = max_date or today

        self.year_var = tk.IntVar(value=self.min_date.year)
        self.month_var = tk.IntVar(value=self.min_date.month)

        top = ttk.Frame(self)
        top.pack(padx=10, pady=10, fill="x")

        ttk.Label(top, text="年份").grid(row=0, column=0, padx=4)
        self.year_box = ttk.Combobox(top, width=6, state="readonly")
        years = list(range(self.min_date.year, self.max_date.year + 1))
        if not years:
            years = [today.year]
        self.year_box["values"] = years
        self.year_box.set(self.year_var.get())
        self.year_box.grid(row=0, column=1, padx=4)

        ttk.Label(top, text="月份").grid(row=0, column=2, padx=4)
        self.month_box = ttk.Combobox(top, width=4, state="readonly")
        self.month_box["values"] = list(range(1, 12 + 1))
        self.month_box.set(self.month_var.get())
        self.month_box.grid(row=0, column=3, padx=4)

        self.year_box.bind("<<ComboboxSelected>>", self._on_year_month_change)
        self.month_box.bind("<<ComboboxSelected>>", self._on_year_month_change)

        # 日历区
        self.calendar_frame = ttk.Frame(self)
        self.calendar_frame.pack(padx=10, pady=6)

        # 选择显示
        self.sel_label = ttk.Label(self, text="未选择范围")
        self.sel_label.pack(padx=10, pady=4)

        # 按钮区
        btns = ttk.Frame(self)
        btns.pack(padx=10, pady=8)
        ttk.Button(btns, text="确定", command=self._ok).grid(row=0, column=0, padx=6)
        ttk.Button(btns, text="清空", command=self._clear).grid(row=0, column=1, padx=6)
        ttk.Button(btns, text="取消", command=self._cancel).grid(row=0, column=2, padx=6)

        # 画网格
        self._build_calendar()

        self.grab_set()
        self.transient(master)

    def _on_year_month_change(self, _event=None):
        try:
            self.year_var.set(int(self.year_box.get()))
            self.month_var.set(int(self.month_box.get()))
        except Exception:
            return
        self._build_calendar()

    def _build_calendar(self):
        # 清空旧部件
        for w in self.calendar_frame.winfo_children():
            w.destroy()

        y = self.year_var.get()
        m = self.month_var.get()
        # 表头：周一到周日
        headers = ["一", "二", "三", "四", "五", "六", "日"]
        for i, h in enumerate(headers):
            ttk.Label(self.calendar_frame, text=h, width=4, anchor="center").grid(row=0, column=i, padx=2, pady=2)

        first_weekday, days_in_month = calendar.monthrange(y, m)  # first_weekday: 0=Mon
        # 计算第一天所在列（我们表头以周一开头；calendar.monthrange 也是周一=0）
        start_col = first_weekday

        # 绘制天
        r = 1
        c = start_col
        for d in range(1, days_in_month + 1):
            this_date = date(y, m, d)
            enabled = this_date in self.available_dates
            btn = ttk.Button(
                self.calendar_frame,
                text=f"{d:02d}",
                width=4,
                command=lambda dd=this_date: self._pick_date(dd)
            )
            btn.grid(row=r, column=c, padx=2, pady=2)

            if not enabled:
                # 不存在的日期→禁用
                btn.state(["disabled"])

            # 高亮当前已选范围
            if self.start_date and self.end_date and self.start_date <= this_date <= self.end_date:
                btn.state(["!disabled"])  # 确保可显示样式
                btn.configure(style="InRange.TButton")
            elif self.start_date == this_date or self.end_date == this_date:
                btn.configure(style="Edge.TButton")

            c += 1
            if c >= 7:
                c = 0
                r += 1

        # 样式（简单强调）
        style = ttk.Style(self)
        style.configure("InRange.TButton")
        style.map("InRange.TButton", background=[("!disabled", "#d7f0ff")])
        style.configure("Edge.TButton")
        style.map("Edge.TButton", background=[("!disabled", "#9fd6ff")])

        self._refresh_sel_label()

    def _pick_date(self, d):
        if (self.start_date is None) or (self.end_date is not None):
            self.start_date = d
            self.end_date = None
        else:
            if d < self.start_date:
                self.end_date, self.start_date = self.start_date, d
            else:
                self.end_date = d
        self._build_calendar()

    def _refresh_sel_label(self):
        if self.start_date and self.end_date:
            self.sel_label.config(text=f"已选范围：{self.start_date} ～ {self.end_date}")
        elif self.start_date:
            self.sel_label.config(text=f"已选开始：{self.start_date}（再点一个日期作为结束）")
        else:
            self.sel_label.config(text="未选择范围")

    def _clear(self):
        self.start_date = None
        self.end_date = None
        self._build_calendar()

    def _ok(self):
        if not (self.start_date and self.end_date):
            messagebox.showwarning("提示", "请先选择开始和结束日期")
            return
        self.destroy()

    def _cancel(self):
        self.start_date = None
        self.end_date = None
        self.destroy()

# ---------------------------
# 导出 CSV
# ---------------------------
def export_csv(db_path, out_csv, progress_var, start_d=None, end_d=None):
    """
    start_d / end_d: date 或 None（None 表示不过滤）
    """
    try:
        conn = sqlite3.connect(db_path)
        conn.row_factory = sqlite3.Row
        cur = conn.cursor()
        rows = cur.execute("SELECT CreateTime, StrContent FROM MSG").fetchall()

        # 构造时间范围（秒）
        start_sec = None
        end_sec = None
        if start_d:
            start_sec = datetime.combine(start_d, datetime.min.time()).timestamp()
        if end_d:
            end_sec = datetime.combine(end_d, datetime.max.time()).timestamp()

        # 预过滤并统计总行数，用于进度条
        filtered = []
        for r in rows:
            s = ts_to_seconds(r["CreateTime"])
            if s is None:
                continue
            if start_sec is not None and s < start_sec:
                continue
            if end_sec is not None and s > end_sec:
                continue
            filtered.append(r)

        total = len(filtered)
        if total == 0:
            messagebox.showinfo("提示", "选择的日期范围内没有可导出的数据。")
            return

        with open(out_csv, "w", newline="", encoding="gbk", errors="replace") as f:
            writer = csv.writer(f)
            writer.writerow(["时间", "内容"])
            for i, r in enumerate(filtered, 1):
                writer.writerow([ts_to_str(r["CreateTime"]), to_text(r["StrContent"])])
                if i % 50 == 0 or i == total:
                    progress_var.set(int(i / max(total, 1) * 100))
                    root.update_idletasks()

        logging.info("导出成功：%d 行 → %s", total, out_csv)
        # 打开所在目录并选中导出的文件
        open_folder_and_select(out_csv)
        messagebox.showinfo("成功", f"导出完成，共 {total} 行\n已保存到：\n{out_csv}")
    except Exception as e:
        logging.error("导出失败：%s", e, exc_info=True)
        messagebox.showerror("失败", f"导出失败：\n{e}")

# ---------------------------
# GUI 事件
# ---------------------------
def choose_db_file():
    path = filedialog.askopenfilename(title="选择数据库文件", filetypes=[("SQLite DB", "*.db")])
    if path:
        db_var.set(path)
        out_var.set(os.path.join(os.path.dirname(path), "msg.csv"))
        refresh_available_dates()

def choose_db_dir():
    d = filedialog.askdirectory(title="选择数据库所在目录")
    if d:
        db_file = find_msg_db(d)
        if db_file:
            db_var.set(db_file)
            out_var.set(os.path.join(os.path.dirname(db_file), "msg.csv"))
            messagebox.showinfo("找到数据库", f"已找到 MSG.db：\n{db_file}")
            refresh_available_dates()
        else:
            messagebox.showwarning("未找到", "该目录下未找到 MSG.db 文件。")

def choose_out_path():
    path = filedialog.asksaveasfilename(
        title="选择导出文件",
        defaultextension=".csv",
        filetypes=[("CSV 文件", "*.csv")]
    )
    if path:
        out_var.set(path)

def refresh_available_dates():
    global AVAILABLE_DATES, MIN_D, MAX_D, RANGE_TEXT
    db_path = db_var.get()
    if not db_path or not os.path.exists(db_path):
        AVAILABLE_DATES = set()
        MIN_D = MAX_D = None
        range_text_var.set("日期范围：--")
        return
    AVAILABLE_DATES, MIN_D, MAX_D = load_available_dates(db_path)
    if MIN_D and MAX_D:
        range_text_var.set(f"日期范围：{MIN_D} ～ {MAX_D}（可选日期仅限有消息的日子）")
    else:
        range_text_var.set("日期范围：--")

def pick_date_range():
    if not AVAILABLE_DATES:
        messagebox.showwarning("提示", "请先选择有效的数据库文件。")
        return
    dlg = DateRangeDialog(root, AVAILABLE_DATES, MIN_D, MAX_D)
    root.wait_window(dlg)
    # 选择结果
    if dlg.start_date and dlg.end_date:
        start_date_var.set(dlg.start_date.strftime("%Y-%m-%d"))
        end_date_var.set(dlg.end_date.strftime("%Y-%m-%d"))
    else:
        start_date_var.set("")
        end_date_var.set("")

def confirm_export():
    db_path = db_var.get()
    out_csv = out_var.get().strip()
    if not db_path or not os.path.exists(db_path):
        messagebox.showwarning("提示", "请选择数据库文件")
        return
    if not out_csv:
        out_csv = os.path.join(os.path.dirname(db_path), "msg.csv")
        out_var.set(out_csv)

    # 解析日期范围
    sd_txt = start_date_var.get().strip()
    ed_txt = end_date_var.get().strip()
    start_d = datetime.strptime(sd_txt, "%Y-%m-%d").date() if sd_txt else None
    end_d = datetime.strptime(ed_txt, "%Y-%m-%d").date() if ed_txt else None
    if (start_d and not end_d) or (end_d and not start_d):
        messagebox.showwarning("提示", "请正确选择开始和结束日期，或两者都留空（表示不过滤）。")
        return
    if start_d and end_d and start_d > end_d:
        messagebox.showwarning("提示", "开始日期不能大于结束日期")
        return

    progress_var.set(0)
    export_csv(db_path, out_csv, progress_var, start_d, end_d)

def open_folder_and_select(file_path):
    try:
        abs_path = os.path.abspath(file_path)
        if os.path.exists(abs_path):
            subprocess.Popen(["explorer", "/select,", abs_path])
        else:
            subprocess.Popen(["explorer", os.path.dirname(abs_path)])
    except Exception as e:
        logging.error(f"打开文件夹失败: {e}", exc_info=True)

# ---------------------------
# GUI 构建
# ---------------------------
root = tk.Tk()
root.title("DB 导出工具（时间/内容 → CSV）")

db_var = tk.StringVar()
out_var = tk.StringVar()
progress_var = tk.IntVar(value=0)

start_date_var = tk.StringVar(value="")
end_date_var = tk.StringVar(value="")
range_text_var = tk.StringVar(value="日期范围：--")

# 行0：数据库选择
row = 0
ttk.Label(root, text="数据库文件：").grid(row=row, column=0, sticky="w", padx=6, pady=6)
ttk.Entry(root, textvariable=db_var, width=58).grid(row=row, column=1, padx=4, pady=6)
# ttk.Button(root, text="选择文件", command=choose_db_file).grid(row=row, column=2, padx=4)
ttk.Button(root, text="选择目录", command=choose_db_dir).grid(row=row, column=2, padx=4)

# 行1：导出路径
row += 1
ttk.Label(root, text="导出路径：").grid(row=row, column=0, sticky="w", padx=6, pady=6)
ttk.Entry(root, textvariable=out_var, width=58).grid(row=row, column=1, padx=4, pady=6)
ttk.Button(root, text="选择路径", command=choose_out_path).grid(row=row, column=2, padx=4)

# 行2：可用日期范围文本
row += 1
ttk.Label(root, textvariable=range_text_var).grid(row=row, column=0, columnspan=4, sticky="w", padx=6)

# 行3：日期范围选择按钮与显示
row += 1
ttk.Button(root, text="选择日期范围", command=pick_date_range).grid(row=row, column=0, padx=6, pady=8)
ttk.Label(root, text="开始：").grid(row=row, column=1, sticky="e")
ttk.Entry(root, textvariable=start_date_var, width=12, state="readonly").grid(row=row, column=1, sticky="w", padx=(40,2))
ttk.Label(root, text="结束：").grid(row=row, column=2, sticky="e")
ttk.Entry(root, textvariable=end_date_var, width=12, state="readonly").grid(row=row, column=2, sticky="w", padx=(40,2))

# 行4：确认导出按钮
row += 1
ttk.Button(root, text="确认导出", command=confirm_export).grid(row=row, column=1, pady=10)

# 行5：进度条
row += 1
ttk.Progressbar(root, orient="horizontal", length=520, mode="determinate", variable=progress_var)\
    .grid(row=row, column=0, columnspan=4, padx=6, pady=10)

# 初始化全局日期集
AVAILABLE_DATES, MIN_D, MAX_D = set(), None, None

root.mainloop()
