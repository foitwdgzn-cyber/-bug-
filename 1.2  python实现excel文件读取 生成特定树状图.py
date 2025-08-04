import pandas as pd
import matplotlib.pyplot as plt


file_name=r"C:\my飞书\8775 双周问题解决清单0621-0704.xlsx"

orders_aa=pd.read_excel(file_name,sheet_name="Sheet4")
print(orders_aa)



plt.rcParams['font.sans-serif']=['SimHei']
plt.rcParams['axes.unicode_minus'] = False




plt.bar(orders_aa.Summary,orders_aa.Id,width=0.5,align="center")

plt.title("@@@@柱状图@@@@")

for a,b in zip(orders_aa.Summary,orders_aa.Id):
    plt.text(a,b,b,ha="center",va="bottom",fontsize=15)

plt.xlabel("Summary")
plt.ylabel("Id")

plt.show()

plt.savefig(r"C:\Users\31918\OneDrive\桌面\上汽通用\1")
