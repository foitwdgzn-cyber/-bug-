import pandas as pd
import mysql.connector
from mysql.connector import Error

file_path='     '

try:
    data=pd.read_excel(file_path,engine='openpyxl')
    print('数据处理成功：')
    print(data.head())
    
except FileNotFoundError:
    print(f'文件{file_path}未找到，请检查路径是否正确')
    
except Exception as e:
    print(f'读取Excel文件时出现错误：{e}')



data_cleaned=data.dropna()
print('删除空值后：')
print(data_cleaned.head())

data_cleaned=data_cleaned.drop_duplicates()
print('删除重复数据后：')
print(data_cleaned.head())

try:
    data_cleaned['Data']=pd.to_datetime(data_cleaned['Data'],errors='coerce')
    print('日期格式转换：')
    print(data_cleaned.head())
except KeyError:
    print('未找到‘Date’列，请检查结构')

if not pd. api. types. is_numeric_dtype(data_cleaned['Value']):
    print('警告：'Value'列含非数值数据，请检查更正')
    
    

# 数据库连接参数
host = 'localhost'  # 数据库主机地址
database = 'database_name'  # 数据库名称
user = 'username'  # 数据库用户名
password = 'password'  # 数据库密码
try:
    connection = mysql.connector.connect(
        host=host,
        database=database,
        user=user,
        password=password
    )
    if connection.is_connected():
        print("成功连接到MySQL数据库")
    except Error as e:
        print(f"数据库连接失败：{e}")







# 数据插入操作
insert_query = """
 INSERT INTO table_name (ID, Name, Date, Value) 
VALUES (%s, %s, %s, %s)
 """
try:
    cursor = connection.cursor()  # 创建游标对象
    cursor. executemany(insert_query, data_cleaned.
values.tolist())  # 批量插入数据
    connection.commit()  # 提交事务
    print(f"{cursor.rowcount} 条记录成功插入到数据库")
except Error as e:
    print(f"数据插入失败：{e}")
finally:
    if connection.is_connected():
        cursor.close()  # 关闭游标
        connection.close()  # 关闭数据库连接
        print("数据库连接已关闭")


