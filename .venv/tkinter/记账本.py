import sqlite3
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime, date
import pandas as pd
from tkcalendar import DateEntry
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side


# ===================== 数据库工具类 =====================
class AccountDB:
    def __init__(self, db_file="account.db"):
        try:
            self.conn = sqlite3.connect(db_file)
            self.conn.execute("PRAGMA foreign_keys = ON")
            self.cursor = self.conn.cursor()
            self._create_table()
            # 兼容旧数据库，自动新增bill_date字段
            self.cursor.execute("PRAGMA table_info(bill)")
            columns = [col[1] for col in self.cursor.fetchall()]
            if "bill_date" not in columns:
                self.cursor.execute("ALTER TABLE bill ADD COLUMN bill_date TEXT NOT NULL DEFAULT ''")
                self.cursor.execute("UPDATE bill SET bill_date = substr(create_time,1,10)")
                self.conn.commit()
        except sqlite3.Error as e:
            messagebox.showerror("数据库错误", f"连接数据库失败：{str(e)}")
            raise

    def _create_table(self):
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
        self.conn.commit()

    def add_bill(self, bill_type, category, amount, remark, bill_date):
        try:
            now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            sql = '''INSERT INTO bill(type, category, amount, remark, create_time, bill_date)
                     VALUES (?, ?, ?, ?, ?, ?)'''
            self.cursor.execute(sql, (bill_type, category, amount, remark, now, bill_date))
            self.conn.commit()
            return True
        except sqlite3.Error as e:
            messagebox.showerror("数据库错误", f"添加账单失败：{str(e)}")
            return False

    def get_all_bills(self):
        try:
            self.cursor.execute(
                "SELECT id, type, category, amount, remark, bill_date, create_time FROM bill ORDER BY bill_date DESC, create_time DESC")
            return self.cursor.fetchall()
        except sqlite3.Error as e:
            messagebox.showerror("数据库错误", f"查询账单失败：{str(e)}")
            return []

    def get_bills_by_date_range(self, start_date, end_date):
        try:
            df = pd.read_sql('''
                SELECT id, bill_date as 记账日期, type as 收支类型, category as 分类,
                amount as 金额, remark as 备注, create_time as 创建时间
                FROM bill
                WHERE bill_date BETWEEN ? AND ?
                ORDER BY bill_date DESC, create_time DESC
            ''', self.conn, params=(start_date, end_date))
            return df
        except sqlite3.Error as e:
            messagebox.showerror("数据库错误", f"查询账单失败：{str(e)}")
            return pd.DataFrame()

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
        except sqlite3.Error as e:
            messagebox.showerror("统计错误", f"统计收支失败：{str(e)}")
            return {'总收入': 0, '总支出': 0, '结余': 0, '收入分类统计': {}, '支出分类统计': {}}

    def delete_bill(self, bill_id):
        try:
            self.cursor.execute("DELETE FROM bill WHERE id=?", (bill_id,))
            self.conn.commit()
            return self.cursor.rowcount > 0
        except sqlite3.Error as e:
            messagebox.showerror("数据库错误", f"删除账单失败：{str(e)}")
            return False

    def update_bill(self, bill_id, bill_type, category, amount, remark, bill_date):
        try:
            sql = '''UPDATE bill SET type=?, category=?, amount=?, remark=?, bill_date=? WHERE id=?'''
            self.cursor.execute(sql, (bill_type, category, amount, remark, bill_date, bill_id))
            self.conn.commit()
            return self.cursor.rowcount > 0
        except sqlite3.Error as e:
            messagebox.showerror("数据库错误", f"修改账单失败：{str(e)}")
            return False

    def get_statistics(self):
        try:
            self.cursor.execute("SELECT COALESCE(SUM(amount), 0) FROM bill WHERE type='收入'")
            income = self.cursor.fetchone()[0]
            self.cursor.execute("SELECT COALESCE(SUM(amount), 0) FROM bill WHERE type='支出'")
            expend = self.cursor.fetchone()[0]
            return income, expend, income - expend
        except sqlite3.Error as e:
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


# ===================== 主界面 =====================
class AccountApp:
    def __init__(self, root, db):
        self.root = root
        self.db = db
        self.root.title("个人记账系统 V3.0")
        self.root.geometry("900x600")
        self.root.resizable(True, True)
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
        self.select_id = None
        self.style = ttk.Style()
        self.style.configure("Treeview", rowheight=25)
        self.style.configure("Treeview.Heading", font=("", 10, "bold"))
        self._create_widgets()
        self.refresh_table()

    def _create_widgets(self):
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

        btn_frame = tk.Frame(frame_input)
        btn_frame.grid(row=1, column=0, columnspan=10, pady=10)
        btn_style = {"width": 10, "font": ("", 10), "relief": tk.RAISED}
        tk.Button(btn_frame, text="新增账单", command=self.add_bill, **btn_style, bg="#90EE90").grid(row=0, column=0, padx=5)
        tk.Button(btn_frame, text="修改账单", command=self.edit_bill, **btn_style, bg="#FFE4B5").grid(row=0, column=1, padx=5)
        tk.Button(btn_frame, text="删除账单", command=self.del_bill, **btn_style, bg="#FFB6C1").grid(row=0, column=2, padx=5)
        tk.Button(btn_frame, text="清空输入", command=self.clear_input, **btn_style, bg="#F0F0F0").grid(row=0, column=3, padx=5)
        tk.Button(btn_frame, text="刷新数据", command=self.refresh_table, **btn_style, bg="#87CEEB").grid(row=0, column=4, padx=5)
        tk.Button(btn_frame, text="导出Excel", command=self.export_to_excel, **btn_style, bg="#DDA0DD").grid(row=0, column=5, padx=5)

        frame_stat = tk.Frame(self.root, pady=8, bg="#F5F5F5")
        frame_stat.pack(fill="x", padx=10)
        stat_font = ("", 11, "bold")
        self.label_income = tk.Label(frame_stat, text=f"总收入：0.00 元", fg="#228B22", font=stat_font, bg="#F5F5F5")
        self.label_income.pack(side="left", padx=25)
        self.label_expend = tk.Label(frame_stat, text=f"总支出：0.00 元", fg="#DC143C", font=stat_font, bg="#F5F5F5")
        self.label_expend.pack(side="left", padx=25)
        self.label_balance = tk.Label(frame_stat, text=f"当前结余：0.00 元", fg="#4169E1", font=stat_font, bg="#F5F5F5")
        self.label_balance.pack(side="left", padx=25)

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
        self.tree.column("amount", width=100, anchor="center")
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
        for item in self.tree.get_children():
            self.tree.delete(item)
        rows = self.db.get_all_bills()
        for r in rows:
            amt = f"{r[3]:.2f}"
            self.tree.insert("", "end", values=(r[0], r[1], r[2], amt, r[4], r[5]))
        income, expend, balance = self.db.get_statistics()
        self.label_income.config(text=f"总收入：{income:.2f} 元")
        self.label_expend.config(text=f"总支出：{expend:.2f} 元")
        self.label_balance.config(text=f"当前结余：{balance:.2f} 元")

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

                # 【修复点：直接遍历df行，不再用dataframe_to_rows】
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

                # ========== 统计工作表 ==========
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

