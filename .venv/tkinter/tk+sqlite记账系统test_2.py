import sqlite3
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime, date
import pandas as pd
from tkcalendar import DateEntry  # 单独导入，提高可读性


# ===================== 数据库工具类（优化版） =====================
class AccountDB:
    def __init__(self, db_file="account.db"):
        """初始化数据库连接并创建表"""
        try:
            self.conn = sqlite3.connect(db_file)
            self.conn.execute("PRAGMA foreign_keys = ON")  # 开启外键约束
            self.cursor = self.conn.cursor()
            self._create_table()
        except sqlite3.Error as e:
            messagebox.showerror("数据库错误", f"连接数据库失败：{str(e)}")
            raise

    def _create_table(self):
        """创建账单表（优化字段，增加记账日期字段）"""
        self.cursor.execute('''
        CREATE TABLE IF NOT EXISTS bill (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            type TEXT NOT NULL,
            category TEXT NOT NULL,
            amount REAL NOT NULL CHECK(amount > 0),
            remark TEXT,
            create_time TEXT NOT NULL,  -- 记录创建时间
            bill_date TEXT NOT NULL     -- 记账日期
        )
        ''')
        self.conn.commit()

    def add_bill(self, bill_type, category, amount, remark, bill_date):
        """添加账单（新增记账日期参数）"""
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
        """查询所有账单（返回包含记账日期的完整数据）"""
        try:
            self.cursor.execute(
                "SELECT id, type, category, amount, remark, bill_date, create_time FROM bill ORDER BY bill_date DESC, create_time DESC")
            return self.cursor.fetchall()
        except sqlite3.Error as e:
            messagebox.showerror("数据库错误", f"查询账单失败：{str(e)}")
            return []

    def get_all_bills_df(self):
        """用于Excel导出：读取整张表并返回DataFrame"""
        try:
            df = pd.read_sql(
                "SELECT id, bill_date as 记账日期, type as 收支类型, category as 分类, "
                "amount as 金额, remark as 备注, create_time as 创建时间 FROM bill "
                "ORDER BY bill_date DESC, create_time DESC",
                self.conn
            )
            return df
        except Exception as e:
            messagebox.showerror("数据读取错误", f"读取数据失败：{str(e)}")
            return pd.DataFrame()

    def delete_bill(self, bill_id):
        """删除指定ID的账单"""
        try:
            self.cursor.execute("DELETE FROM bill WHERE id=?", (bill_id,))
            self.conn.commit()
            return self.cursor.rowcount > 0
        except sqlite3.Error as e:
            messagebox.showerror("数据库错误", f"删除账单失败：{str(e)}")
            return False

    def update_bill(self, bill_id, bill_type, category, amount, remark, bill_date):
        """修改账单（新增记账日期参数）"""
        try:
            sql = '''UPDATE bill SET type=?, category=?, amount=?, remark=?, bill_date=?
                     WHERE id=?'''
            self.cursor.execute(sql, (bill_type, category, amount, remark, bill_date, bill_id))
            self.conn.commit()
            return self.cursor.rowcount > 0
        except sqlite3.Error as e:
            messagebox.showerror("数据库错误", f"修改账单失败：{str(e)}")
            return False

    def get_bill_by_id(self, bill_id):
        """根据ID查询单条账单信息"""
        try:
            self.cursor.execute("SELECT * FROM bill WHERE id=?", (bill_id,))
            return self.cursor.fetchone()
        except sqlite3.Error as e:
            messagebox.showerror("数据库错误", f"查询账单失败：{str(e)}")
            return None

    def get_statistics(self):
        """统计收支情况"""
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
        """关闭数据库连接"""
        if hasattr(self, 'conn'):
            self.conn.close()


# ===================== GUI界面类（优化版） =====================
class AccountApp:
    def __init__(self, root, db):
        self.root = root
        self.db = db
        self.root.title("个人记账系统 V2.0（优化版）")
        self.root.geometry("900x600")
        self.root.resizable(True, True)  # 允许窗口缩放
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)  # 处理窗口关闭

        # 当前选中行ID
        self.select_id = None

        # 设置界面样式
        self.style = ttk.Style()
        self.style.configure("Treeview", rowheight=25)
        self.style.configure("Treeview.Heading", font=("", 10, "bold"))

        self._create_widgets()  # 创建界面组件
        self.refresh_table()  # 初始化表格数据

    def _create_widgets(self):
        """创建所有界面组件"""
        # 1. 顶部输入区域
        frame_input = tk.Frame(self.root, pady=10, padx=10)
        frame_input.pack(fill="x")

        # 记账日期
        tk.Label(frame_input, text="记账日期:", font=("", 10)).grid(row=0, column=0, padx=5, sticky="e")
        self.date_select = DateEntry(
            frame_input,
            width=14,
            background='darkblue',
            foreground='white',
            borderwidth=2,
            date_pattern='yyyy-MM-dd',
            font=("", 10)
        )
        self.date_select.grid(row=0, column=1, padx=5)

        # 收支类型
        tk.Label(frame_input, text="收支类型:", font=("", 10)).grid(row=0, column=2, padx=5, sticky="e")
        self.var_type = tk.StringVar(value="支出")
        cbx_type = ttk.Combobox(frame_input, textvariable=self.var_type, width=10, font=("", 10))
        cbx_type["values"] = ["收入", "支出"]
        cbx_type.state(["readonly"])  # 设置为只读
        cbx_type.grid(row=0, column=3, padx=5)

        # 消费分类
        tk.Label(frame_input, text="消费分类:", font=("", 10)).grid(row=0, column=4, padx=5, sticky="e")
        self.var_category = tk.StringVar()
        cbx_cat = ttk.Combobox(frame_input, textvariable=self.var_category, width=12, font=("", 10))
        cbx_cat["values"] = ["餐饮", "交通", "房租", "购物", "工资", "兼职", "理财", "其他"]
        cbx_cat.state(["readonly"])  # 设置为只读
        cbx_cat.grid(row=0, column=5, padx=5)

        # 金额输入
        tk.Label(frame_input, text="金额(元):", font=("", 10)).grid(row=0, column=6, padx=5, sticky="e")
        self.entry_amount = tk.Entry(frame_input, width=12, font=("", 10))
        self.entry_amount.grid(row=0, column=7, padx=5)

        # 备注输入
        tk.Label(frame_input, text="备注:", font=("", 10)).grid(row=0, column=8, padx=5, sticky="e")
        self.entry_remark = tk.Entry(frame_input, width=25, font=("", 10))
        self.entry_remark.grid(row=0, column=9, padx=5)

        # 操作按钮行
        btn_frame = tk.Frame(frame_input)
        btn_frame.grid(row=1, column=0, columnspan=10, pady=10)

        # 按钮样式优化
        btn_style = {"width": 10, "font": ("", 10), "relief": tk.RAISED}
        tk.Button(btn_frame, text="新增账单", command=self.add_bill, **btn_style, bg="#90EE90").grid(row=0, column=0,
                                                                                                     padx=5)
        tk.Button(btn_frame, text="修改账单", command=self.edit_bill, **btn_style, bg="#FFE4B5").grid(row=0, column=1,
                                                                                                      padx=5)
        tk.Button(btn_frame, text="删除账单", command=self.del_bill, **btn_style, bg="#FFB6C1").grid(row=0, column=2,
                                                                                                     padx=5)
        tk.Button(btn_frame, text="清空输入", command=self.clear_input, **btn_style, bg="#F0F0F0").grid(row=0, column=3,
                                                                                                        padx=5)
        tk.Button(btn_frame, text="刷新数据", command=self.refresh_table, **btn_style, bg="#87CEEB").grid(row=0,
                                                                                                          column=4,
                                                                                                          padx=5)
        tk.Button(btn_frame, text="导出Excel", command=self.export_to_excel, **btn_style, bg="#DDA0DD").grid(row=0,
                                                                                                             column=5,
                                                                                                             padx=5)

        # 2. 统计面板
        frame_stat = tk.Frame(self.root, pady=8, bg="#F5F5F5")
        frame_stat.pack(fill="x", padx=10)

        stat_font = ("", 11, "bold")
        self.label_income = tk.Label(frame_stat, text=f"总收入：0.00 元", fg="#228B22", font=stat_font, bg="#F5F5F5")
        self.label_income.pack(side="left", padx=25)

        self.label_expend = tk.Label(frame_stat, text=f"总支出：0.00 元", fg="#DC143C", font=stat_font, bg="#F5F5F5")
        self.label_expend.pack(side="left", padx=25)

        self.label_balance = tk.Label(frame_stat, text=f"当前结余：0.00 元", fg="#4169E1", font=stat_font, bg="#F5F5F5")
        self.label_balance.pack(side="left", padx=25)

        # 3. 表格区域
        frame_table = tk.Frame(self.root, relief=tk.GROOVE, borderwidth=1)
        frame_table.pack(expand=True, fill="both", padx=10, pady=8)

        # 表格列定义
        columns = ("id", "type", "category", "amount", "remark", "bill_date", "create_time")
        self.tree = ttk.Treeview(frame_table, columns=columns, show="headings", selectmode="browse")

        # 设置表头
        self.tree.heading("id", text="编号")
        self.tree.heading("type", text="收支类型")
        self.tree.heading("category", text="分类")
        self.tree.heading("amount", text="金额(元)")
        self.tree.heading("remark", text="备注")
        self.tree.heading("bill_date", text="记账日期")
        self.tree.heading("create_time", text="录入时间")

        # 设置列宽
        self.tree.column("id", width=60, anchor="center")
        self.tree.column("type", width=90, anchor="center")
        self.tree.column("category", width=90, anchor="center")
        self.tree.column("amount", width=100, anchor="center")
        self.tree.column("remark", width=200, anchor="w")
        self.tree.column("bill_date", width=110, anchor="center")
        self.tree.column("create_time", width=180, anchor="center")

        # 绑定选中事件
        self.tree.bind("<<TreeviewSelect>>", self.on_select)

        # 滚动条
        v_scroll = ttk.Scrollbar(frame_table, orient="vertical", command=self.tree.yview)
        h_scroll = ttk.Scrollbar(frame_table, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)

        # 布局表格和滚动条
        v_scroll.pack(side="right", fill="y")
        h_scroll.pack(side="bottom", fill="x")
        self.tree.pack(expand=True, fill="both")

    def on_select(self, event):
        """表格选中行事件处理"""
        sel = self.tree.selection()
        if not sel:
            self.select_id = None
            return

        row = self.tree.item(sel[0], "values")
        if not row:
            return

        # 回填数据到输入框
        self.select_id = row[0]
        self.var_type.set(row[1])
        self.var_category.set(row[2])
        self.entry_amount.delete(0, tk.END)
        self.entry_amount.insert(0, row[3])
        self.entry_remark.delete(0, tk.END)
        self.entry_remark.insert(0, row[4] if row[4] else "")

        # 设置记账日期
        if row[5]:
            try:
                bill_date = datetime.strptime(row[5], "%Y-%m-%d").date()
                self.date_select.set_date(bill_date)
            except ValueError:
                self.date_select.set_date(date.today())

    def add_bill(self):
        """新增账单"""
        # 输入验证
        if not self._validate_input():
            return

        try:
            bill_type = self.var_type.get()
            category = self.var_category.get().strip()
            amount = float(self.entry_amount.get().strip())
            remark = self.entry_remark.get().strip()
            bill_date = self.date_select.get()

            # 添加账单到数据库
            if self.db.add_bill(bill_type, category, amount, remark, bill_date):
                messagebox.showinfo("成功", "账单添加完成！", parent=self.root)
                self.clear_input()
                self.refresh_table()
            else:
                messagebox.showerror("失败", "账单添加失败！", parent=self.root)

        except ValueError:
            messagebox.showerror("输入错误", "请输入合法的数字金额！", parent=self.root)
        except Exception as e:
            messagebox.showerror("错误", f"添加账单出错：{str(e)}", parent=self.root)

    def edit_bill(self):
        """修改账单"""
        if not self.select_id:
            messagebox.showwarning("提示", "请先在表格中选中一条记录！", parent=self.root)
            return

        if not self._validate_input():
            return

        try:
            bill_id = self.select_id
            bill_type = self.var_type.get()
            category = self.var_category.get().strip()
            amount = float(self.entry_amount.get().strip())
            remark = self.entry_remark.get().strip()
            bill_date = self.date_select.get()

            # 更新账单
            if self.db.update_bill(bill_id, bill_type, category, amount, remark, bill_date):
                messagebox.showinfo("成功", "账单修改完成！", parent=self.root)
                self.clear_input()
                self.refresh_table()
            else:
                messagebox.showwarning("提示", "账单修改失败，记录可能已被删除！", parent=self.root)

        except ValueError:
            messagebox.showerror("输入错误", "请输入合法的数字金额！", parent=self.root)
        except Exception as e:
            messagebox.showerror("错误", f"修改账单出错：{str(e)}", parent=self.root)

    def del_bill(self):
        """删除账单"""
        if not self.select_id:
            messagebox.showwarning("提示", "请先选中要删除的记录！", parent=self.root)
            return

        if messagebox.askyesno("确认删除", "确定要删除这条账单记录吗？\n此操作不可恢复！", parent=self.root):
            if self.db.delete_bill(self.select_id):
                messagebox.showinfo("成功", "账单删除完成！", parent=self.root)
                self.clear_input()
                self.refresh_table()
            else:
                messagebox.showerror("失败", "账单删除失败！", parent=self.root)

    def _validate_input(self):
        """输入验证"""
        # 验证分类
        category = self.var_category.get().strip()
        if not category:
            messagebox.showwarning("输入验证", "分类不能为空！", parent=self.root)
            return False

        # 验证金额
        amount_str = self.entry_amount.get().strip()
        if not amount_str:
            messagebox.showwarning("输入验证", "金额不能为空！", parent=self.root)
            return False

        try:
            amount = float(amount_str)
            if amount <= 0:
                messagebox.showwarning("输入验证", "金额必须大于0！", parent=self.root)
                return False
        except ValueError:
            messagebox.showwarning("输入验证", "金额必须是有效的数字！", parent=self.root)
            return False

        return True

    def clear_input(self):
        """清空输入框"""
        self.var_type.set("支出")
        self.var_category.set("")
        self.entry_amount.delete(0, tk.END)
        self.entry_remark.delete(0, tk.END)
        self.date_select.set_date(date.today())  # 重置为今日
        self.select_id = None
        self.tree.selection_remove(self.tree.selection())  # 取消表格选中

    def refresh_table(self):
        """刷新表格数据和统计信息"""
        # 清空表格
        for item in self.tree.get_children():
            self.tree.delete(item)

        # 获取账单数据
        rows = self.db.get_all_bills()

        # 插入数据到表格
        if rows:
            for r in rows:
                # 格式化金额显示
                amount = f"{r[3]:.2f}" if isinstance(r[3], (int, float)) else r[3]
                # 只显示必要的列（隐藏create_time）
                display_row = (r[0], r[1], r[2], amount, r[4], r[5])
                self.tree.insert("", "end", values=display_row)
        else:
            # 空数据提示
            messagebox.showinfo("提示", "暂无账单数据", parent=self.root)

        # 更新统计信息
        income, expend, balance = self.db.get_statistics()
        self.label_income.config(text=f"总收入：{income:.2f} 元")
        self.label_expend.config(text=f"总支出：{expend:.2f} 元")
        self.label_balance.config(text=f"当前结余：{balance:.2f} 元")

    def export_to_excel(self):
        """导出账单到Excel文件"""
        try:
            # 获取数据
            df = self.db.get_all_bills_df()
            if df.empty:
                messagebox.showwarning("提示", "暂无数据可导出！", parent=self.root)
                return

            # 选择保存路径
            save_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel文件 (*.xlsx)", "*.xlsx"), ("所有文件 (*.*)", "*.*")],
                initialfile=f"账单数据_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
                title="保存账单数据"
            )

            if not save_path:
                return  # 用户取消保存

            # 导出Excel
            with pd.ExcelWriter(save_path, engine="openpyxl") as writer:
                df.to_excel(writer, sheet_name="账单数据", index=False)

            messagebox.showinfo("导出成功", f"账单数据已成功导出到：\n{save_path}", parent=self.root)

        except PermissionError:
            messagebox.showerror("导出失败", "权限不足！请关闭已打开的Excel文件后重试。", parent=self.root)
        except ImportError:
            messagebox.showerror("导出失败", "缺少Excel导出依赖！请安装：pip install openpyxl", parent=self.root)
        except Exception as e:
            messagebox.showerror("导出失败", f"导出Excel出错：{str(e)}", parent=self.root)

    def on_closing(self):
        """窗口关闭事件处理"""
        if messagebox.askokcancel("退出", "确定要退出记账系统吗？", parent=self.root):
            self.db.close()  # 关闭数据库连接
            self.root.destroy()  # 销毁窗口


if __name__ == "__main__":
    # 主程序入口
    try:
        db = AccountDB()
        root = tk.Tk()
        app = AccountApp(root, db)
        root.mainloop()
    except Exception as e:
        messagebox.showerror("程序错误", f"程序启动失败：{str(e)}")
    finally:
        # 确保数据库连接关闭
        if 'db' in locals():
            db.close()