import sqlite3
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, Scrollbar
from datetime import datetime, date
from typing import Self


import matplotlib
import pandas as pd
from tkcalendar import DateEntry
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
# 导入matplotlib嵌入依赖
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
plt.rcParams["font.family"] = ["SimHei", "Microsoft YaHei"]  # 解决中文乱码
plt.rcParams["axes.unicode_minus"] = False

matplotlib.use("TkAgg")

import sqlitecloud
import os
from dotenv import load_dotenv
import tkinter as tk
from tkinter import messagebox
from datetime import datetime

# 加载云端密钥
load_dotenv()
CLOUD_CONN_STR = os.getenv("SQLITECLOUD_CONN_STR")




# ===================== 数据库工具类 =====================
class AccountDB:
    def __init__(self):
        try:
            # 连接云端SQLite
            self.conn = sqlitecloud.connect(CLOUD_CONN_STR)
            self.cursor = self.conn.cursor()
            self._create_table()
            # 兼容旧表bill_date字段（云端首次建表无需处理）
            self.cursor.execute("PRAGMA table_info(bill)")
            columns = [col[1] for col in self.cursor.fetchall()]
            if "bill_date" not in columns:
                self.cursor.execute("ALTER TABLE bill ADD COLUMN bill_date TEXT NOT NULL DEFAULT ''")
                self.conn.commit()
        except Exception as e:
            messagebox.showerror("云端数据库连接失败", f"无法连接云数据库：{str(e)}")
            raise

    def _create_table(self):
        # 表结构完全和本地一致，云端自动持久化
        self.cursor.execute('''
        CREATE TABLE IF NOT EXISTS bill (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            type TEXT NOT NULL,
            category TEXT NOT NULL,
            amount REAL NOT NULL CHECK(amount > 0),
            remark TEXT,
            create_time TEXT NOT NULL,
            bill_date TEXT NOT NULL
        )
        ''')
        self.cursor.execute('''
        CREATE TABLE IF NOT EXISTS budget_config (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            month_budget REAL NOT NULL DEFAULT 0,
            update_time TEXT NOT NULL
        )
        ''')
        self.conn.commit()

    # ============ 下面所有方法和本地SQLite完全一致，无需修改 ============
    def set_month_budget(self, budget):
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self.cursor.execute("DELETE FROM budget_config")
        self.cursor.execute("INSERT INTO budget_config(month_budget, update_time) VALUES (?, ?)", (budget, now))
        self.conn.commit()

    def get_month_budget(self):
        self.cursor.execute("SELECT month_budget FROM budget_config ORDER BY id DESC LIMIT 1")
        res = self.cursor.fetchone()
        return res[0] if res else 0

    def add_bill(self, bill_type, category, amount, remark, bill_date):
        try:
            now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            sql = '''INSERT INTO bill(type, category, amount, remark, create_time, bill_date)
                     VALUES (?, ?, ?, ?, ?, ?)'''
            self.cursor.execute(sql, (bill_type, category, amount, remark, now, bill_date))
            self.conn.commit() # 新增账单直接提交云端，实时保存
            return True
        except Exception as e:
            messagebox.showerror("云端写入失败", f"添加账单失败：{str(e)}")
            return False

    def get_all_bills(self):
        try:
            self.cursor.execute(
                "SELECT id, type, category, amount, remark, bill_date, create_time FROM bill ORDER BY bill_date DESC, create_time DESC")
            return self.cursor.fetchall()
        except Exception as e:
            messagebox.showerror("云端查询失败", f"查询账单失败：{str(e)}")
            return []

    def get_bills_by_date_range(self, start_date, end_date):
        import pandas as pd
        df = pd.read_sql('''
            SELECT id, bill_date as 记账日期, type as 收支类型, category as 分类,
            amount as 金额, remark as 备注, create_time as 创建时间
            FROM bill
            WHERE bill_date BETWEEN ? AND ?
            ORDER BY bill_date DESC, create_time DESC
        ''', self.conn, params=(start_date, end_date))
        return df

    def get_statistics_by_date_range(self, start_date, end_date):
        try:
            self.cursor.execute(
                "SELECT COALESCE(SUM(amount), 0) FROM bill WHERE type='收入' AND bill_date BETWEEN ? AND ?",
                (start_date, end_date)
            )
            income = self.cursor.fetchone()[0]

            self.cursor.execute(
                "SELECT COALESCE(SUM(amount), 0) FROM bill WHERE type='支出' AND bill_date BETWEEN ? AND ?",
                (start_date, end_date)
            )
            expend = self.cursor.fetchone()[0]

            self.cursor.execute(
                "SELECT category, COALESCE(SUM(amount), 0) FROM bill WHERE type='收入' AND bill_date BETWEEN ? AND ? GROUP BY category",
                (start_date, end_date)
            )
            income_by_cat = dict(self.cursor.fetchall())

            self.cursor.execute(
                "SELECT category, COALESCE(SUM(amount), 0) FROM bill WHERE type='支出' AND bill_date BETWEEN ? AND ? GROUP BY category",
                (start_date, end_date)
            )
            expend_by_cat = dict(self.cursor.fetchall())

            return {
                '总收入': income,
                '总支出': expend,
                '结余': income - expend,
                '收入分类统计': income_by_cat,
                '支出分类统计': expend_by_cat
            }
        except Exception as e:
            messagebox.showerror("统计错误", f"统计收支失败：{str(e)}")
            return {'总收入': 0, '总支出': 0, '结余': 0, '收入分类统计': {}, '支出分类统计': {}}

    def get_current_month_expense_stat(self):
        from datetime import date
        today = date.today()
        start_month = date(today.year, today.month, 1).strftime("%Y-%m-%d")
        end_month = today.strftime("%Y-%m-%d")
        stat = self.get_statistics_by_date_range(start_month, end_month)
        return stat

    def get_daily_bill_data(self):
        import pandas as pd
        df = pd.read_sql('''
            SELECT bill_date,
            SUM(CASE WHEN type='收入' THEN amount ELSE 0 END) as daily_income,
            SUM(CASE WHEN type='支出' THEN amount ELSE 0 END) as daily_expense
            FROM bill
            GROUP BY bill_date
            ORDER BY bill_date ASC
        ''', self.conn)
        return df

    def delete_bill(self, bill_id):
        try:
            self.cursor.execute("DELETE FROM bill WHERE id=?", (bill_id,))
            self.conn.commit()
            return self.cursor.rowcount > 0
        except Exception as e:
            messagebox.showerror("云端删除失败", f"删除账单失败：{str(e)}")
            return False

    def update_bill(self, bill_id, bill_type, category, amount, remark, bill_date):
        try:
            sql = '''UPDATE bill SET type=?, category=?, amount=?, remark=?, bill_date=? WHERE id=?'''
            self.cursor.execute(sql, (bill_type, category, amount, remark, bill_date, bill_id))
            self.conn.commit()
            return self.cursor.rowcount > 0
        except Exception as e:
            messagebox.showerror("云端修改失败", f"修改账单失败：{str(e)}")
            return False

    def get_statistics(self):
        try:
            self.cursor.execute("SELECT COALESCE(SUM(amount), 0) FROM bill WHERE type='收入'")
            income = self.cursor.fetchone()[0]
            self.cursor.execute("SELECT COALESCE(SUM(amount), 0) FROM bill WHERE type='支出'")
            expend = self.cursor.fetchone()[0]
            return income, expend, income - expend
        except Exception as e:
            messagebox.showerror("统计错误", f"统计收支失败：{str(e)}")
            return 0, 0, 0

    def close(self):
        if hasattr(self, 'conn'):
            self.conn.close()


# ===================== 时间范围选择弹窗 =====================
class DateRangeDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("选择导出时间范围")
        self.geometry("350x200")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()
        self.start_date = None
        self.end_date = None

        tk.Label(self, text="请选择导出的时间范围：", font=("", 11)).pack(pady=10)

        frame_start = tk.Frame(self)
        frame_start.pack(pady=5)
        tk.Label(frame_start, text="开始日期：", font=("", 10)).pack(side=tk.LEFT, padx=5)
        self.start_cal = DateEntry(frame_start, width=14, background='darkblue', foreground='white',
                                   borderwidth=2, date_pattern='yyyy-MM-dd', font=("", 10))
        self.start_cal.set_date(date.today().replace(day=1))
        self.start_cal.pack(side=tk.LEFT)

        frame_end = tk.Frame(self)
        frame_end.pack(pady=5)
        tk.Label(frame_end, text="结束日期：", font=("", 10)).pack(side=tk.LEFT, padx=5)
        self.end_cal = DateEntry(frame_end, width=14, background='darkblue', foreground='white',
                                 borderwidth=2, date_pattern='yyyy-MM-dd', font=("", 10))
        self.end_cal.set_date(date.today())
        self.end_cal.pack(side=tk.LEFT)

        frame_btn = tk.Frame(self)
        frame_btn.pack(pady=10)
        tk.Button(frame_btn, text="确认", command=self.on_confirm, width=10, font=("", 10)).pack(side=tk.LEFT, padx=5)
        tk.Button(frame_btn, text="取消", command=self.on_cancel, width=10, font=("", 10)).pack(side=tk.LEFT, padx=5)

        self.update_idletasks()
        x = parent.winfo_x() + (parent.winfo_width() - self.winfo_width()) // 2
        y = parent.winfo_y() + (parent.winfo_height() - self.winfo_height()) // 2
        self.geometry(f"+{x}+{y}")

    def on_confirm(self):
        self.start_date = self.start_cal.get()
        self.end_date = self.end_cal.get()
        try:
            s = datetime.strptime(self.start_date, "%Y-%m-%d")
            e = datetime.strptime(self.end_date, "%Y-%m-%d")
            if s > e:
                messagebox.showwarning("提示", "开始日期不能晚于结束日期！", parent=self)
                return
        except:
            messagebox.showwarning("提示", "日期格式错误！", parent=self)
            return
        self.destroy()

    def on_cancel(self):
        self.start_date = self.end_date = None
        self.destroy()


# ===================== 预算设置弹窗 =====================
class BudgetSetDialog(tk.Toplevel):
    # 新增app参数接收AccountApp实例
    def __init__(self, parent_win, app, old_budget):
        super().__init__(parent_win)
        self.app = app  # 保存app实例，用来操作db
        self.title("设置月度消费预算")
        self.geometry("320x160")
        self.resizable(False, False)
        self.transient(parent_win)
        self.grab_set()

        tk.Label(self, text="请设置本月预算金额(元)：", font=("", 11)).pack(pady=15)
        self.entry_budget = tk.Entry(self, font=("", 12), width=15)
        self.entry_budget.insert(0, str(old_budget))
        self.entry_budget.pack()

        frame_btn = tk.Frame(self)
        frame_btn.pack(pady=20)
        tk.Button(frame_btn, text="保存", command=self.save_budget, width=8).pack(side=tk.LEFT, padx=10)
        tk.Button(frame_btn, text="取消", command=self.destroy, width=8).pack(side=tk.LEFT)

    def save_budget(self):
        try:
            budget = float(self.entry_budget.get().strip())
            if budget < 0:
                messagebox.showwarning("提示", "预算不能为负数！", parent=self)
                return
            # 从app实例操作数据库
            self.app.db.set_month_budget(budget)
            messagebox.showinfo("成功", f"本月预算已设置为：{budget:.2f} 元", parent=self)
            self.app.refresh_table()
            self.destroy()
        except ValueError:
            messagebox.showwarning("提示", "请输入合法数字！", parent=self)

# ===================== 数据图表弹窗 =====================
class ChartDialog(tk.Toplevel):
    def __init__(self, parent_win, app, db):
        super().__init__(parent_win)
        self.app = app
        self.db = db
        self.title("消费数据分析图表（支持时间筛选）")
        self.geometry("1200x780")
        self.transient(parent_win)
        self.grab_set()

        # 统一grid布局
        self.columnconfigure(0, weight=1)
        self.columnconfigure(1, weight=1)
        self.rowconfigure(2, weight=1)

        # ========== 第一行：时间筛选区域 ==========
        filter_frame = tk.Frame(self)
        filter_frame.grid(row=0, column=0, columnspan=2, sticky="ew", padx=10, pady=5)

        tk.Label(filter_frame, text="统计开始日期：").pack(side=tk.LEFT, padx=5)
        self.start_date_entry = DateEntry(filter_frame, width=12, background='darkblue',
                                          foreground='white', borderwidth=2, date_pattern='yyyy-MM-dd')
        # 默认当月第一天
        today = date.today()
        self.start_date_entry.set_date(date(today.year, today.month, 1))
        self.start_date_entry.pack(side=tk.LEFT, padx=5)

        tk.Label(filter_frame, text="统计结束日期：").pack(side=tk.LEFT, padx=5)
        self.end_date_entry = DateEntry(filter_frame, width=12, background='darkblue',
                                        foreground='white', borderwidth=2, date_pattern='yyyy-MM-dd')
        self.end_date_entry.set_date(today)
        self.end_date_entry.pack(side=tk.LEFT, padx=5)

        tk.Button(filter_frame, text="刷新筛选图表", command=self.refresh_chart_by_time,
                  bg="#4169E1", fg="white", width=12).pack(side=tk.LEFT, padx=15)

        # ========== 第二行：图表保存按钮区域 ==========
        btn_frame = tk.Frame(self)
        btn_frame.grid(row=1, column=0, columnspan=2, sticky="ew", padx=10, pady=5)
        tk.Button(btn_frame, text="保存饼图到本地", command=self.save_pie_chart, bg="#90EE90", width=15).pack(side="left", padx=10)
        tk.Button(btn_frame, text="保存柱状图到本地", command=self.save_bar_chart, bg="#87CEEB", width=15).pack(side="left")

        # 左侧饼图容器
        frame_pie = tk.Frame(self)
        frame_pie.grid(row=2, column=0, sticky="nsew", padx=10, pady=10)
        # 右侧柱状图容器
        frame_bar = tk.Frame(self)
        frame_bar.grid(row=2, column=1, sticky="nsew", padx=10, pady=10)

        # 保存画布容器，用于刷新销毁旧画布
        self.frame_pie = frame_pie
        self.frame_bar = frame_bar
        self.canvas1 = None
        self.canvas2 = None
        self.fig1 = None
        self.fig2 = None
        self.expend_data = None
        self.daily_df = None

        # 初始化加载默认当月图表
        self.refresh_chart_by_time()

        # 窗口关闭销毁画布
        def close_window():
            if self.fig1 is not None:
                plt.close(self.fig1)
            if self.fig2 is not None:
                plt.close(self.fig2)
            self.destroy()
        self.protocol("WM_DELETE_WINDOW", close_window)

    # 根据选择的时间刷新两张图表
    def refresh_chart_by_time(self):
        # 先销毁旧画布，防止叠加闪烁
        for widget in self.frame_pie.winfo_children():
            widget.destroy()
        for widget in self.frame_bar.winfo_children():
            widget.destroy()

        # 获取筛选时间
        start_str = self.start_date_entry.get()
        end_str = self.end_date_entry.get()
        try:
            start_dt = datetime.strptime(start_str, "%Y-%m-%d")
            end_dt = datetime.strptime(end_str, "%Y-%m-%d")
            if start_dt > end_dt:
                messagebox.showwarning("时间错误", "开始日期不能晚于结束日期！", parent=self)
                return
        except:
            messagebox.showwarning("格式错误", "日期格式不正确！", parent=self)
            return

        # 1、筛选时间段收支统计（饼图数据）
        stat = self.db.get_statistics_by_date_range(start_str, end_str)
        self.expend_data = stat["支出分类统计"]

        # 绘制饼图
        self.fig1, self.ax1 = plt.subplots(figsize=(6, 6))
        if not self.expend_data:
            self.ax1.text(0.5, 0.5, f"{start_str} ~ {end_str}\n该时间段暂无支出数据",
                          ha="center", va="center", fontsize=14)
        else:
            labels = list(self.expend_data.keys())
            values = list(self.expend_data.values())
            self.ax1.pie(values, labels=labels, autopct="%1.2f%%", startangle=90)
            self.ax1.set_title(f"支出分类占比（{start_str} 至 {end_str}）", fontsize=14, pad=20)

        self.canvas1 = FigureCanvasTkAgg(self.fig1, master=self.frame_pie)
        self.canvas1.draw()
        self.canvas1.get_tk_widget().pack(expand=True, fill="both")

        # 2、筛选时间段每日收支（并列双柱状图）
        self.daily_df = self.db.get_daily_bill_data()
        # 筛选时间范围内的数据
        self.daily_df["bill_date"] = pd.to_datetime(self.daily_df["bill_date"])
        mask = (self.daily_df["bill_date"] >= start_dt) & (self.daily_df["bill_date"] <= end_dt)
        filter_daily = self.daily_df[mask].copy()
        # 转回字符串用于x轴展示
        filter_daily["bill_date"] = filter_daily["bill_date"].dt.strftime("%Y-%m-%d")

        self.fig2, self.ax2 = plt.subplots(figsize=(7, 6))
        if filter_daily.empty:
            self.ax2.text(0.5, 0.5, f"{start_str} ~ {end_str}\n该时间段暂无每日收支数据",
                          ha="center", va="center", fontsize=14)
        else:
            x = range(len(filter_daily["bill_date"]))
            bar_width = 0.35
            # 收入柱状图（绿色）
            self.ax2.bar([i - bar_width/2 for i in x], filter_daily["daily_income"],
                         width=bar_width, color="#019724", label="当日收入")
            # 支出柱状图（红色）
            self.ax2.bar([i + bar_width/2 for i in x], filter_daily["daily_expense"],
                         width=bar_width, color="#a70314", label="当日支出")

            # X轴刻度设置，消除警告
            self.ax2.set_xticks(x)
            self.ax2.set_xticklabels(filter_daily["bill_date"], rotation=45, ha="right")

            self.ax2.set_title(f"每日收支柱状分析图（{start_str} 至 {end_str}）", fontsize=14, pad=20)
            self.ax2.set_ylabel("金额(元)")
            self.ax2.legend()
            self.ax2.grid(axis="y", alpha=0.3)

        self.canvas2 = FigureCanvasTkAgg(self.fig2, master=self.frame_bar)
        self.canvas2.draw()
        self.canvas2.get_tk_widget().pack(expand=True, fill="both")

    # 保存饼图
    def save_pie_chart(self):
        if not self.expend_data or len(self.expend_data) == 0:
            messagebox.showwarning("提示", "当前筛选时间段暂无饼图数据，无法保存！", parent=self)
            return
        save_path = filedialog.asksaveasfilename(
            defaultextension=".png",
            filetypes=[("PNG图片", "*.png")],
            initialfile="时间段支出分类饼图.png"
        )
        if save_path:
            self.fig1.savefig(save_path, dpi=300, bbox_inches="tight")
            messagebox.showinfo("保存成功", f"饼图已保存至：{save_path}", parent=self)

    # 保存柱状图
    def save_bar_chart(self):
        if self.daily_df is None or self.daily_df.empty:
            messagebox.showwarning("提示", "当前筛选时间段暂无收支数据，无法保存柱状图！", parent=self)
            return
        save_path = filedialog.asksaveasfilename(
            defaultextension=".png",
            filetypes=[("PNG图片", "*.png")],
            initialfile="时间段每日收支柱状图.png"
        )
        if save_path:
            self.fig2.savefig(save_path, dpi=300, bbox_inches="tight")
            messagebox.showinfo("保存成功", f"收支柱状图已保存至：{save_path}", parent=self)

# ===================== 主界面 =====================
class AccountApp:
    def __init__(self, root, db):
        self.root = root
        self.db = db
        self.root.title("个人记账系统 V3.0")
        self.root.geometry("1100x650")
        self.root.resizable(True, True)
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
        self.select_id = None
        self.style = ttk.Style()
        self.style.configure("Treeview", rowheight=25)
        self.style.configure("Treeview.Heading", font=("", 10, "bold"))
        # 预算变量
        self.current_budget = 0
        self._create_widgets()
        self.refresh_table()

    def _create_widgets(self):
        # 1.顶部输入区域
        frame_input = tk.Frame(self.root, pady=10, padx=10)
        frame_input.pack(fill="x")

        tk.Label(frame_input, text="记账日期:", font=("", 10)).grid(row=0, column=0, padx=5, sticky="e")
        self.date_select = DateEntry(frame_input, width=14, background='darkblue', foreground='white',
                                     borderwidth=2, date_pattern='yyyy-MM-dd', font=("", 10))
        self.date_select.grid(row=0, column=1, padx=5)

        tk.Label(frame_input, text="收支类型:", font=("", 10)).grid(row=0, column=2, padx=5, sticky="e")
        self.var_type = tk.StringVar(value="支出")
        cbx_type = ttk.Combobox(frame_input, textvariable=self.var_type, width=10, font=("", 10))
        cbx_type["values"] = ["收入", "支出"]
        cbx_type.state(["readonly"])
        cbx_type.grid(row=0, column=3, padx=5)

        tk.Label(frame_input, text="消费分类:", font=("", 10)).grid(row=0, column=4, padx=5, sticky="e")
        self.var_category = tk.StringVar()
        cbx_cat = ttk.Combobox(frame_input, textvariable=self.var_category, width=12, font=("", 10))
        cbx_cat["values"] = ["餐饮", "交通", "房租", "购物", "工资", "兼职", "理财", "其他"]
        cbx_cat.state(["readonly"])
        cbx_cat.grid(row=0, column=5, padx=5)

        tk.Label(frame_input, text="金额(元):", font=("", 10)).grid(row=0, column=6, padx=5, sticky="e")
        self.entry_amount = tk.Entry(frame_input, width=12, font=("", 10))
        self.entry_amount.grid(row=0, column=7, padx=5)

        tk.Label(frame_input, text="备注:", font=("", 10)).grid(row=0, column=8, padx=5, sticky="e")
        self.entry_remark = tk.Entry(frame_input, width=25, font=("", 10))
        self.entry_remark.grid(row=0, column=9, padx=5)

        # 功能按钮行
        btn_frame = tk.Frame(frame_input)
        btn_frame.grid(row=1, column=0, columnspan=10, pady=10)
        btn_style = {"width": 10, "font": ("", 10), "relief": tk.RAISED}
        tk.Button(btn_frame, text="新增账单", command=self.add_bill, **btn_style, bg="#90EE90").grid(row=0, column=0, padx=5)
        tk.Button(btn_frame, text="修改账单", command=self.edit_bill, **btn_style, bg="#FFE4B5").grid(row=0, column=1, padx=5)
        tk.Button(btn_frame, text="删除账单", command=self.del_bill, **btn_style, bg="#FFB6C1").grid(row=0, column=2, padx=5)
        tk.Button(btn_frame, text="清空输入", command=self.clear_input, **btn_style, bg="#F0F0F0").grid(row=0, column=3, padx=5)
        tk.Button(btn_frame, text="刷新数据", command=self.refresh_table, **btn_style, bg="#87CEEB").grid(row=0, column=4, padx=5)
        tk.Button(btn_frame, text="导出Excel", command=self.export_to_excel, **btn_style, bg="#DDA0DD").grid(row=0, column=5, padx=5)
        # 新增两个按钮：设置预算、查看数据分析图表
        tk.Button(btn_frame, text="设置月度预算", command=self.open_budget_setting, **btn_style, bg="#FF7F50").grid(row=0, column=6, padx=5)
        tk.Button(btn_frame, text="消费数据分析", command=self.open_chart_window, **btn_style, bg="#9370DB").grid(row=0, column=7, padx=5)

        # 2.总收支统计区域
        frame_stat = tk.Frame(self.root, pady=8, bg="#F5F5F5")
        frame_stat.pack(fill="x", padx=10)
        stat_font = ("", 11, "bold")
        self.label_income = tk.Label(frame_stat, text=f"总收入：0.00 元", fg="#228B22", font=stat_font, bg="#F5F5F5")
        self.label_income.pack(side="left", padx=25)
        self.label_expend = tk.Label(frame_stat, text=f"总支出：0.00 元", fg="#DC143C", font=stat_font, bg="#F5F5F5")
        self.label_expend.pack(side="left", padx=25)
        self.label_balance = tk.Label(frame_stat, text=f"当前结余：0.00 元", fg="#4169E1", font=stat_font, bg="#F5F5F5")
        self.label_balance.pack(side="left", padx=25)
        # 预算预警标签
        self.label_budget_warn = tk.Label(frame_stat, text="", fg="white", bg="#DC143C", font=stat_font, padx=10)
        self.label_budget_warn.pack(side="left", padx=30)

        # 3.【新增】分类消费统计卡片区域
        frame_category_stat = tk.LabelFrame(self.root, text="本月支出分类统计（按花费降序）", padx=10, pady=8, bg="#FAFAFA")
        frame_category_stat.pack(fill="x", padx=10, pady=5)
        # 表头
        tk.Label(frame_category_stat, text="消费分类", font=("", 10, "bold"), bg="#FAFAFA", width=12).grid(row=0, column=0)
        tk.Label(frame_category_stat, text="总花费(元)", font=("", 10, "bold"), bg="#FAFAFA", width=15).grid(row=0, column=1)
        tk.Label(frame_category_stat, text="支出占比", font=("", 10, "bold"), bg="#FAFAFA", width=12).grid(row=0, column=2)
        # 动态刷新的标签容器
        self.category_label_list = []
        self.frame_cat_content = tk.Frame(frame_category_stat, bg="#FAFAFA")
        self.frame_cat_content.grid(row=1, column=0, columnspan=3, pady=5)

        # 4.账单表格区域
        frame_table = tk.Frame(self.root, relief=tk.GROOVE, borderwidth=1)
        frame_table.pack(expand=True, fill="both", padx=10, pady=8)
        columns = ("id", "type", "category", "amount", "remark", "bill_date", "create_time")
        self.tree = ttk.Treeview(frame_table, columns=columns, show="headings", selectmode="browse")
        self.tree.heading("id", text="编号")
        self.tree.heading("type", text="收支类型")
        self.tree.heading("category", text="分类")
        self.tree.heading("amount", text="金额(元)")
        self.tree.heading("remark", text="备注")
        self.tree.heading("bill_date", text="记账日期")
        self.tree.heading("create_time", text="录入时间")
        self.tree.column("id", width=60, anchor="center")
        self.tree.column("type", width=90, anchor="center")
        self.tree.column("category", width=90, anchor="center")
        self.tree.column("amount", width=100, anchor="e")
        self.tree.column("remark", width=200, anchor="w")
        self.tree.column("bill_date", width=110, anchor="center")
        self.tree.column("create_time", width=180, anchor="center")
        self.tree.bind("<<TreeviewSelect>>", self.on_select)
        v_scroll = ttk.Scrollbar(frame_table, orient="vertical", command=self.tree.yview)
        h_scroll = ttk.Scrollbar(frame_table, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)
        v_scroll.pack(side="right", fill="y")
        h_scroll.pack(side="bottom", fill="x")
        self.tree.pack(expand=True, fill="both")

    # 打开预算设置弹窗
    def open_budget_setting(self):
        old_budget = self.db.get_month_budget()
        BudgetSetDialog(self.root,self, old_budget)

    # 打开数据分析图表弹窗
    def open_chart_window(self):
        ChartDialog(self.root, self, self.db)

    # 刷新分类统计卡片数据
    def refresh_category_stat_card(self, month_expend, expend_dict):
        # 清空原有标签
        for widget in self.frame_cat_content.winfo_children():
            widget.destroy()
        if month_expend <= 0:
            tk.Label(self.frame_cat_content, text="本月暂无支出记录", bg="#FAFAFA", font=("", 10)).grid(row=0, column=0, columnspan=3)
            return
        # 按金额降序排序
        sorted_expend = sorted(expend_dict.items(), key=lambda x: x[1], reverse=True)
        row_idx = 0
        for cat_name, spend in sorted_expend:
            percent = (spend / month_expend) * 100
            tk.Label(self.frame_cat_content, text=cat_name, bg="#FAFAFA", width=12).grid(row=row_idx, column=0)
            tk.Label(self.frame_cat_content, text=f"{spend:.2f}", bg="#FAFAFA", width=15).grid(row=row_idx, column=1)
            tk.Label(self.frame_cat_content, text=f"{percent:.2f}%", bg="#FAFAFA", width=12).grid(row=row_idx, column=2)
            row_idx += 1

    # 预算预警校验
    def check_budget_warning(self, month_expend):
        self.current_budget = self.db.get_month_budget()
        if self.current_budget <= 0:
            self.label_budget_warn.config(text="未设置月度预算", bg="#808080")
            return
        if month_expend > self.current_budget:
            warn_text = f"⚠️ 警告：本月已超预算！已支出{month_expend:.2f}元 / 预算{self.current_budget:.2f}元"
            self.label_budget_warn.config(text=warn_text, bg="#DC143C")
            # 弹窗强提醒
            messagebox.showwarning("月度预算超支提醒", warn_text, parent=self.root)
        else:
            surplus = self.current_budget - month_expend
            self.label_budget_warn.config(text=f"本月剩余预算：{surplus:.2f}元", bg="#228B22")

    def on_select(self, event):
        sel = self.tree.selection()
        if not sel:
            self.select_id = None
            return
        row = self.tree.item(sel[0], "values")
        self.select_id = row[0]
        self.var_type.set(row[1])
        self.var_category.set(row[2])
        self.entry_amount.delete(0, tk.END)
        self.entry_amount.insert(0, row[3])
        self.entry_remark.delete(0, tk.END)
        self.entry_remark.insert(0, row[4] if row[4] else "")
        try:
            dt = datetime.strptime(row[5], "%Y-%m-%d").date()
            self.date_select.set_date(dt)
        except:
            self.date_select.set_date(date.today())

    def _validate_input(self):
        cat = self.var_category.get().strip()
        if not cat:
            messagebox.showwarning("校验", "分类不能为空！", parent=self.root)
            return False
        amt_str = self.entry_amount.get().strip()
        if not amt_str:
            messagebox.showwarning("校验", "金额不能为空！", parent=self.root)
            return False
        try:
            amt = float(amt_str)
            if amt <= 0:
                messagebox.showwarning("校验", "金额必须大于0！", parent=self.root)
                return False
        except:
            messagebox.showwarning("校验", "请输入合法数字金额！", parent=self.root)
            return False
        return True

    def add_bill(self):
        if not self._validate_input():
            return
        try:
            tp = self.var_type.get()
            cat = self.var_category.get().strip()
            amt = float(self.entry_amount.get())
            remark = self.entry_remark.get().strip()
            dt = self.date_select.get()
            if self.db.add_bill(tp, cat, amt, remark, dt):
                messagebox.showinfo("成功", "账单添加完成", parent=self.root)
                self.clear_input()
                self.refresh_table()
        except Exception as e:
            messagebox.showerror("错误", str(e), parent=self.root)

    def edit_bill(self):
        if not self.select_id:
            messagebox.showwarning("提示", "请先选中账单", parent=self.root)
            return
        if not self._validate_input():
            return
        try:
            tp = self.var_type.get()
            cat = self.var_category.get().strip()
            amt = float(self.entry_amount.get())
            remark = self.entry_remark.get().strip()
            dt = self.date_select.get()
            if self.db.update_bill(self.select_id, tp, cat, amt, remark, dt):
                messagebox.showinfo("成功", "账单修改完成", parent=self.root)
                self.clear_input()
                self.refresh_table()
        except Exception as e:
            messagebox.showerror("错误", str(e), parent=self.root)

    def del_bill(self):
        if not self.select_id:
            messagebox.showwarning("提示", "请先选中账单", parent=self.root)
            return
        if messagebox.askyesno("确认", "确定删除该账单？", parent=self.root):
            if self.db.delete_bill(self.select_id):
                messagebox.showinfo("成功", "删除完成", parent=self.root)
                self.clear_input()
                self.refresh_table()

    def clear_input(self):
        self.var_type.set("支出")
        self.var_category.set("")
        self.entry_amount.delete(0, tk.END)
        self.entry_remark.delete(0, tk.END)
        self.date_select.set_date(date.today())
        self.select_id = None
        self.tree.selection_remove(self.tree.selection())

    def refresh_table(self):
        # 刷新账单表格
        for item in self.tree.get_children():
            self.tree.delete(item)
        rows = self.db.get_all_bills()
        for r in rows:
            amt = f"{r[3]:.2f}"
            self.tree.insert("", "end", values=(r[0], r[1], r[2], amt, r[4], r[5], r[6]))
        # 全局收支统计
        income, expend, balance = self.db.get_statistics()
        self.label_income.config(text=f"总收入：{income:.2f} 元")
        self.label_expend.config(text=f"总支出：{expend:.2f} 元")
        self.label_balance.config(text=f"当前结余：{balance:.2f} 元")

        # 获取本月统计，用于分类卡片+预算预警
        month_stat = self.db.get_current_month_expense_stat()
        month_expend_total = month_stat["总支出"]
        expend_category_dict = month_stat["支出分类统计"]

        # 1.刷新分类消费统计卡片
        self.refresh_category_stat_card(month_expend_total, expend_category_dict)
        # 2.校验预算并展示预警
        self.check_budget_warning(month_expend_total)

    def export_to_excel(self):
        try:
            dlg = DateRangeDialog(self.root)
            self.root.wait_window(dlg)
            if not dlg.start_date:
                return
            df_bills = self.db.get_bills_by_date_range(dlg.start_date, dlg.end_date)
            if df_bills.empty:
                messagebox.showwarning("提示", "该时间段无账单数据", parent=self.root)
                return
            stats = self.db.get_statistics_by_date_range(dlg.start_date, dlg.end_date)
            save_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel文件", "*.xlsx")],
                initialfile=f"账单_{dlg.start_date}至{dlg.end_date}.xlsx"
            )
            if not save_path:
                return

            with pd.ExcelWriter(save_path, engine="openpyxl") as writer:
                df_bills.to_excel(writer, sheet_name="账单明细", index=False)
                ws = writer.sheets["账单明细"]

                # 样式定义
                header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
                income_fill = PatternFill(start_color="E6F3FF", end_color="E6F3FF", fill_type="solid")
                expend_fill = PatternFill(start_color="FFF2E6", end_color="FFF2E6", fill_type="solid")
                thin = Border(left=Side('thin'), right=Side('thin'), top=Side('thin'), bottom=Side('thin'))
                header_font = Font(color="FFFFFF", bold=True)
                center = Alignment(horizontal="center", vertical="center")

                # 表头样式
                for col_idx, col_name in enumerate(df_bills.columns, start=1):
                    cell = ws.cell(row=1, column=col_idx, value=col_name)
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = center
                    cell.border = thin

                # 表格内容样式
                for row_idx, (_, row_data) in enumerate(df_bills.iterrows(), start=2):
                    for col_idx, val in enumerate(row_data, start=1):
                        cell = ws.cell(row=row_idx, column=col_idx, value=val)
                        cell.border = thin
                        col_name = df_bills.columns[col_idx - 1]
                        if col_name == "金额":
                            cell.number_format = "#,##0.00"
                            cell.alignment = center
                        elif col_name in ["编号", "记账日期", "收支类型", "分类", "创建时间"]:
                            cell.alignment = center

                        # 收支背景色
                        if col_name == "收支类型":
                            if val == "收入":
                                cell.fill = income_fill
                            elif val == "支出":
                                cell.fill = expend_fill

                # 列宽
                col_width = {"编号":8,"记账日期":12,"收支类型":10,"分类":10,"金额":12,"备注":30,"创建时间":20}
                for idx, name in enumerate(df_bills.columns,1):
                    ws.column_dimensions[chr(64+idx)].width = col_width.get(name,15)

                # 统计工作表
                stat_data = [
                    ["收支统计汇总"],
                    [f"统计时间：{dlg.start_date} ~ {dlg.end_date}"],
                    [],
                    ["总收入", f"{stats['总收入']:.2f}", "元"],
                    ["总支出", f"{stats['总支出']:.2f}", "元"],
                    ["结余", f"{stats['结余']:.2f}", "元"],
                    [],
                    ["收入分类明细"],
                ]
                for k,v in stats["收入分类统计"].items():
                    stat_data.append([k, f"{v:.2f}", "元"])
                stat_data.append([])
                stat_data.append(["支出分类明细"])
                for k,v in stats["支出分类统计"].items():
                    stat_data.append([k, f"{v:.2f}", "元"])

                df_stat = pd.DataFrame(stat_data, columns=["项目","金额","单位"])
                df_stat.to_excel(writer, sheet_name="收支统计", index=False)
                ws_stat = writer.sheets["收支统计"]
                title_fill = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")
                title_font = Font(bold=True, size=12)
                for r in range(1, len(stat_data)+2):
                    for c in range(1,4):
                        cell = ws_stat.cell(row=r, column=c)
                        cell.border = thin
                        if r == 1:
                            cell.fill = title_fill
                            cell.font = title_font
                            cell.alignment = center
                        elif r in [4,5,6,8,11]:
                            cell.font = Font(bold=True)
                ws_stat.column_dimensions["A"].width=22
                ws_stat.column_dimensions["B"].width=16
                ws_stat.column_dimensions["C"].width=8

            messagebox.showinfo("导出成功",
                                f"文件已保存：{save_path}\n"
                                f"总收入：{stats['总收入']:.2f} 元\n"
                                f"总支出：{stats['总支出']:.2f} 元\n"
                                f"结余：{stats['结余']:.2f} 元", parent=self.root)
        except PermissionError:
            messagebox.showerror("导出失败", "请关闭已打开的Excel文件后重试", parent=self.root)
        except Exception as e:
            messagebox.showerror("导出失败", f"导出Excel出错：{str(e)}", parent=self.root)

    def on_closing(self):
        if messagebox.askokcancel("退出", "确定退出记账系统？", parent=self.root):
            self.db.close()
            self.root.destroy()


if __name__ == "__main__":
    # 先安装依赖：pip install matplotlib
    try:
        db = AccountDB()
        root = tk.Tk()
        app = AccountApp(root, db)
        root.mainloop()
    except Exception as e:
        messagebox.showerror("程序异常", str(e))
    finally:
        if "db" in locals():
            db.close()