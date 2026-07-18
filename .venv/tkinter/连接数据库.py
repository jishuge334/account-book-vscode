# pip install sqlitecloud

import sqlitecloud

# Open the connection to SQLite Cloud
conn = sqlitecloud.connect("sqlitecloud://cbfdjcfavz.g1.sqlite.cloud:8860/account.db?apikey=RAjCqvG2OCO0uAzKiUgqT25uOA6WSZ1DBzdMBJPnBs4")
cursor = conn.execute('SELECT * FROM bill;')
result = cursor.fetchone()

print(result)

conn.close()