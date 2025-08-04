import pandas as pd

#   1，r''取消转义  2，路径均可  3，\文件名 + .xlsx

file_path=r"C:\Users\31918\OneDrive\桌面\上汽通用\8775 双周问题Reopen清单0621-0704.xlsx"

try:
    data=pd.read_excel(file_path,engine='openpyxl')
    print('数据处理成功：')
    print(data.head())
    
except FileNotFoundError:
    print(f'文件{file_path}未找到，请检查路径是否正确')
    
except Exception as e:
    print(f'读取Excel文件时出现错误：{e}')

