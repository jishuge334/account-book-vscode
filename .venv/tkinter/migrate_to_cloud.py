import sqlite3
import sqlitecloud
import pandas as pd
import os
from dotenv import load_dotenv

# 加载云端连接配置
load_dotenv()
CLOUD_CONN_STR = os.getenv("SQLITECLOUD_CONN_STR")
LOCAL_DB_PATH = "D:/编程项目/学习版/.venv/tkinter/dist/account.db"  # 你的本地sqlite文件名，改对路径

def migrate_sqlite_to_sqlitecloud():
    # 1. 连接本地旧数据库
    local_conn = sqlite3.connect(LOCAL_DB_PATH)
    # 2. 连接云端数据库
    cloud_conn = sqlitecloud.connect(CLOUD_CONN_STR)

    # 迁移第一张表：bill 账单记录
    print("正在读取本地账单数据...")
    df_bill = pd.read_sql("SELECT * FROM bill", local_conn)
    # if_exists="append" 追加写入云端，不会清空现有云数据
    df_bill.to_sql(
        name="bill",
        con=cloud_conn,
        if_exists="append",
        index=False
    )
    print(f"账单表迁移完成，共 {len(df_bill)} 条历史记录")

    # 迁移第二张表：budget_config 月度预算
    print("正在读取预算配置...")
    df_budget = pd.read_sql("SELECT * FROM budget_config", local_conn)
    df_budget.to_sql(
        name="budget_config",
        con=cloud_conn,
        if_exists="append",
        index=False
    )
    print(f"预算配置迁移完成，共 {len(df_budget)} 条")

    # 校验：查询云端总数核对
    cloud_cursor = cloud_conn.cursor()
    cloud_cursor.execute("SELECT COUNT(*) FROM bill")
    cloud_total = cloud_cursor.fetchone()[0]
    print(f"\n迁移校验：云端账单总条数 = {cloud_total}")

    # 关闭连接
    local_conn.close()
    cloud_conn.close()
    print("全部数据迁移完毕！打开记账软件即可加载所有历史记录")

if __name__ == "__main__":
    migrate_sqlite_to_sqlitecloud()