import pandas as pd
def generate_classification_criteria(csv_file_path):
    # 读取 CSV 文件
    df = pd.read_csv(csv_file_path)
    # 初始化一个字典来存储分类和对应的 RTC 描述
    classification_criteria = {}
    # 遍历每一行数据
    for index, row in df.iterrows():
        rtc_description = row['RTC 描述']
        category = row['分类']
        # 如果分类不在字典中，就初始化一个空列表
        if category not in classification_criteria:
            classification_criteria[category] = []
        # 将 RTC 描述添加到对应的分类列表中
        classification_criteria[category].append(rtc_description)
    return classification_criteria
# 示例使用
csv_file_path = r"C:\my飞书\8775 双周问题解决清单0621-0704.xlsx"
classification_criteria = generate_classification_criteria(csv_file_path)
# 打印生成的 classification_criteria
print("classification_criteria = {")
for category, descriptions in classification_criteria.items():
    print(f"    '{category}': {descriptions},")
print("}")