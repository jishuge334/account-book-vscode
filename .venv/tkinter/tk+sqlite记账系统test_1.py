import sqlite3
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime
import pandas as pd

# ===================== 数据库工具类 =====================
class AccountDB:
    def __init__(self, db_file="account.db"):
        self.conn = sqlite3.connect(db_file)
        self.cursor = self.conn.cursor()
        # 创建收支表
        self.cursor.execute('''
        CREATE TABLE IF NOT EXISTS bill (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            type TEXT NOT NULL,
            category TEXT NOT NULL,
            amount REAL NOT NULL,
            remark TEXT,
            create_time TEXT NOT NULL
        )
        ''')
        self.conn.commit()

    # 添加账单
    def add_bill(self, bill_type, category, amount, remark):
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        sql = '''INSERT INTO bill(type, category, amount, remark, create_time)
                 VALUES (?, ?, ?, ?, ?)'''
        self.cursor.execute(sql, (bill_type, category, amount, remark, now))
        self.conn.commit()

    # 查询所有账单
    def get_all_bills(self):
        self.cursor.execute("SELECT * FROM bill ORDER BY create_time DESC")
        return self.cursor.fetchall()

    # 用于pandas导出：直接读取整张表
    def get_all_bills_df(self):
        df = pd.read_sql("SELECT * FROM bill ORDER BY create_time DESC", self.conn)
        return df

    # 删除账单
    def delete_bill(self, bill_id):
        self.cursor.execute("DELETE FROM bill WHERE id=?", (bill_id,))
        self.conn.commit()

    # 修改账单
    def update_bill(self, bill_id, bill_type, category, amount, remark):
        sql = '''UPDATE bill SET type=?, category=?, amount=?, remark=?
                 WHERE id=?'''
        self.cursor.execute(sql, (bill_type, category, amount, remark, bill_id))
        self.conn.commit()

    # 统计收支
    def get_statistics(self):
        self.cursor.execute("SELECT SUM(amount) FROM bill WHERE type='收入'")
        income = self.cursor.fetchone()[0] or 0
        self.cursor.execute("SELECT SUM(amount) FROM bill WHERE type='支出'")
        expend = self.cursor.fetchone()[0] or 0
        return income, expend, income - expend

    def close(self):
        self.conn.close()

# ===================== GUI界面类 =====================
class AccountApp:
    def __init__(self, root, db):
        self.root = root
        self.db = db
        self.root.title("个人记账系统 V1.0（支持Excel导出）")
        self.root.geometry("820x580")

        # 当前选中行ID
        self.select_id = None

        # 1. 顶部输入区域
        frame_input = tk.Frame(root, pady=10)
        frame_input.pack(fill="x")

        from tkcalendar import DateEntry

        # 时间：日历选择控件
        tk.Label(frame_input, text="记账日期:").grid(row=0, column=0, padx=5)
        # 日历选择框，格式 年-月-日
        self.date_select = DateEntry(
            frame_input,
            width=12,
            background='darkblue',
            foreground='white',
            borderwidth=2,
            date_pattern='yyyy-MM-dd'
        )
        self.date_select.grid(row=0, column=1, padx=5)

        # 收支类型（列号往后挪2列）
        tk.Label(frame_input, text="类型:").grid(row=0, column=2, padx=5)
        self.var_type = tk.StringVar(value="支出")
        cbx_type = ttk.Combobox(frame_input, textvariable=self.var_type, width=8)
        cbx_type["values"] = ["收入", "支出"]
        cbx_type.grid(row=0, column=3, padx=5)

        tk.Label(frame_input, text="分类:").grid(row=0, column=2, padx=5)
        self.var_category = tk.StringVar()
        cbx_cat = ttk.Combobox(frame_input, textvariable=self.var_category, width=12)
        cbx_cat["values"] = ["餐饮", "交通", "房租", "购物", "工资", "兼职", "理财", "其他"]
        cbx_cat.grid(row=0, column=3, padx=5)

        tk.Label(frame_input, text="金额:").grid(row=0, column=4, padx=5)
        self.entry_amount = tk.Entry(frame_input, width=10)
        self.entry_amount.grid(row=0, column=5, padx=5)

        tk.Label(frame_input, text="备注:").grid(row=0, column=6, padx=5)
        self.entry_remark = tk.Entry(frame_input, width=20)
        self.entry_remark.grid(row=0, column=7, padx=5)

        # 操作按钮行
        btn_frame = tk.Frame(frame_input)
        btn_frame.grid(row=1, column=0, columnspan=8, pady=8)
        tk.Button(btn_frame, text="新增", command=self.add_bill, width=6).grid(row=0, column=0, padx=4)
        tk.Button(btn_frame, text="修改", command=self.edit_bill, width=6).grid(row=0, column=1, padx=4)
        tk.Button(btn_frame, text="删除", command=self.del_bill, width=6).grid(row=0, column=2, padx=4)
        tk.Button(btn_frame, text="刷新", command=self.refresh_table, width=6).grid(row=0, column=3, padx=4)
        # 新增导出Excel按钮
        tk.Button(btn_frame, text="导出Excel", command=self.export_to_excel, width=8, bg="#66ccff").grid(row=0, column=4, padx=10)

        # 2. 统计面板
        frame_stat = tk.Frame(root, pady=5)
        frame_stat.pack(fill="x")
        self.label_income = tk.Label(frame_stat, text=f"总收入：0.00 元", fg="green", font=("",11))
        self.label_expend = tk.Label(frame_stat, text=f"总支出：0.00 元", fg="red", font=("",11))
        self.label_balance = tk.Label(frame_stat, text=f"当前结余：0.00 元", fg="blue", font=("",11))
        self.label_income.pack(side="left", padx=20)
        self.label_expend.pack(side="left", padx=20)
        self.label_balance.pack(side="left", padx=20)

        # 3. 表格区域
        frame_table = tk.Frame(root)
        frame_table.pack(expand=True, fill="both", padx=10, pady=5)

        columns = ("id", "type", "category", "amount", "remark", "time")
        self.tree = ttk.Treeview(frame_table, columns=columns, show="headings")
        self.tree.heading("id", text="编号")
        self.tree.heading("type", text="收支类型")
        self.tree.heading("category", text="分类")
        self.tree.heading("amount", text="金额")
        self.tree.heading("remark", text="备注")
        self.tree.heading("time", text="记录时间")

        self.tree.column("id", width=50)
        self.tree.column("type", width=80)
        self.tree.column("category", width=80)
        self.tree.column("amount", width=80)
        self.tree.column("remark", width=220)
        self.tree.column("time", width=180)

        self.tree.bind("<<TreeviewSelect>>", self.on_select)

        scroll = ttk.Scrollbar(frame_table, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        self.tree.pack(expand=True, fill="both")

        self.refresh_table()

    # 表格选中回填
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
        self.entry_remark.insert(0, row[4])

    # 新增账单
    def add_bill(self):
        try:
            bill_type = self.var_type.get()
            category = self.var_category.get().strip()
            amount = float(self.entry_amount.get().strip())
            remark = self.entry_remark.get().strip()
            if not category or amount <= 0:
                messagebox.showwarning("提示", "分类不能为空，金额必须大于0")
                return
            self.db.add_bill(bill_type, category, amount, remark)
            messagebox.showinfo("成功", "账单添加完成")
            self.clear_input()
            self.refresh_table()
        except ValueError:
            messagebox.showerror("错误", "请输入合法数字金额")

    # 修改账单
    def edit_bill(self):
        if not self.select_id:
            messagebox.showwarning("提示", "请先在表格选中一条记录")
            return
        try:
            bill_type = self.var_type.get()
            category = self.var_category.get().strip()
            amount = float(self.entry_amount.get().strip())
            remark = self.entry_remark.get().strip()
            self.db.update_bill(self.select_id, bill_type, category, amount, remark)
            messagebox.showinfo("成功", "账单修改完成")
            self.clear_input()
            self.refresh_table()
        except ValueError:
            messagebox.showerror("错误", "金额格式错误")

    # 删除账单
    def del_bill(self):
        if not self.select_id:
            messagebox.showwarning("提示", "请先选中记录")
            return
        if messagebox.askyesno("确认", "确定要删除这条账单吗？"):
            self.db.delete_bill(self.select_id)
            self.clear_input()
            self.refresh_table()

    # 清空输入框
    def clear_input(self):
        self.var_category.set("")
        self.entry_amount.delete(0, tk.END)
        self.entry_remark.delete(0, tk.END)
        self.select_id = None

    # 刷新表格+统计
    def refresh_table(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        rows = self.db.get_all_bills()
        for r in rows:
            self.tree.insert("", "end", values=r)
        income, expend, balance = self.db.get_statistics()
        self.label_income.config(text=f"总收入：{income:.2f} 元")
        self.label_expend.config(text=f"总支出：{expend:.2f} 元")
        self.label_balance.config(text=f"当前结余：{balance:.2f} 元")

    # ========== 新增：导出全部账单为XLSX ==========
    def export_to_excel(self):
        try:
            # 选择保存路径
            save_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel文件", "*.xlsx"), ("所有文件", "*.*")],
                initialfile=f"账单备份_{datetime.now().strftime('%Y%m%d')}.xlsx"
            )
            if not save_path:
                return  # 用户取消保存

            # 读取数据库所有数据
            df = self.db.get_all_bills_df()
            # 重命名表头为中文
            df.columns = ["编号", "收支类型", "分类", "金额", "备注", "记录时间"]
            # 导出
            df.to_excel(save_path, index=False, engine="openpyxl")
            messagebox.showinfo("导出成功", f"账单已保存至：\n{save_path}")
        except Exception as e:
            messagebox.showerror("导出失败", f"异常信息：{str(e)}")

if __name__ == "__main__":
    db = AccountDB()
    root = tk.Tk()
    app = AccountApp(root, db)
    root.mainloop()
    db.close()