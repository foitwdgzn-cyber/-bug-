import pandas as pd
import matplotlib.pyplot as plt


classification_criteria = {
    '重复问题': ['重复Bug(共版)','重复Bug','重复Bug(非共版)'],
    '软件实现类问题': ['代码逻辑问题','BOSCH问题','需求分析错误','功能遗漏'],    
    'WAD': ['WAD符合需求'],
     '按计划尚未发布': ['按计划尚未发布的功能'] ,
    '其他问题': ['其他供应商问题','泛亚对手件的问题','IT问题','无法复现','对手模块接口变更','Kanzi车模问题','GM问题'] ,
    '测试问题': ['测试环境-工具/设备问题','测试用例-文档/执行问题','测试对象-软硬件/版本问题','测试配置-手推标定/配置问题'],
     '需求变更': ['需求变更'],
    '标定问题': ['DPS标定错误'],
    '需求文档问题': ['需求文档错误','UI设计问题','UE设计问题'],
}

def classify_bug_cause(cause):
    for category, keywords in classification_criteria.items():
        for keyword in keywords:
            if keyword in cause:
                return category
    return '其他'



file_path =r'C:\my飞书\8775 双周问题解决清单0621-0704.xlsx'


data = pd.ExcelFile(file_path).parse('8775 近两周解决的问题清单 (8)')


data['Bug Introduce Cause'] = data['Bug Introduce Cause'].astype(str)


data['主要问题分类'] = data['Bug Introduce Cause'].apply(classify_bug_cause)


category_counts = data['主要问题分类'].value_counts().reset_index(name='数量')


plt.rcParams['figure.dpi'] = 150


plt.rcParams['font.sans-serif'] = ['SimHei']


plt.figure(figsize=(12, 6))


plt.bar(category_counts['主要问题分类'], category_counts['数量'])


plt.title('主要问题分类数量统计')
plt.xlabel('主要问题分类')
plt.ylabel('数量')


plt.show()
