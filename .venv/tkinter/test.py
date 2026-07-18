import sqlite3
from tkinter import Tk, Entry, Button, Label, ttk

# 数据库封装类
class SQLiteDB:
    def __init__(self, db_name="test.db"):
        # 连接数据库，文件不存在自动创建
        self.conn = sqlite3.connect(db_name)
        self.cursor = self.conn.cursor()
        # 创建用户表
        self.cursor.execute('''
        CREATE TABLE IF NOT EXISTS user(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT,
            age INTEGER
        )
        ''')
        self.conn.commit()

    # 新增数据
    def insert(self, name, age):
        self.cursor.execute("INSERT INTO user(name,age) VALUES(?,?)", (name, age))
        self.conn.commit()

    # 查询所有
    def query_all(self):
        self.cursor.execute("SELECT * FROM user")
        return self.cursor.fetchall()

    # 关闭连接
    def close(self):
        self.conn.close()

# 2. GUI界面逻辑
class App:
    def __init__(self, root, db):
        self.db = db
        self.root = root
        self.root.title("Tkinter+SQLite")

        # 输入框
        Label(root, text="姓名").grid(row=0, column=0)
        self.name_entry = Entry(root)
        self.name_entry.grid(row=0, column=1)

        Label(root, text="年龄").grid(row=1, column=0)
        self.age_entry = Entry(root)
        self.age_entry.grid(row=1, column=1)

        # 按钮绑定事件
        Button(root, text="添加数据", command=self.add_data).grid(row=2, column=0)
        Button(root, text="刷新表格", command=self.show_table).grid(row=2, column=1)

        # 表格控件展示数据库数据
        self.tree = ttk.Treeview(root, columns=("id", "name", "age"), show="headings")
        self.tree.heading("id", text="编号")
        self.tree.heading("name", text="姓名")
        self.tree.heading("age", text="年龄")
        self.tree.grid(row=3, column=0, columnspan=2)

    # 按钮事件：写入SQLite
    def add_data(self):
        name = self.name_entry.get()
        age = self.age_entry.get()
        self.db.insert(name, age)
        self.show_table()  # 添加后刷新表格

    # 从SQLite查数据，渲染到GUI表格
    def show_table(self):
        # 清空旧数据
        for row in self.tree.get_children():
            self.tree.delete(row)
        # 查询数据库
        data_list = self.db.query_all()
        # 插入表格
        for row in data_list:
            self.tree.insert("", "end", values=row)

if __name__ == "__main__":
    db = SQLiteDB()
    root = Tk()
    app = App(root, db)
    root.mainloop()
    db.close()