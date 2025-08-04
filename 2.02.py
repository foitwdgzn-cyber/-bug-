import pandas as pd

def load_matching_data(excel_path, sheet_name="匹配关系", key_col="键列名", value_col="值列名"):
    """从Excel中加载匹配关系数据，返回键值对字典"""
    try:
        df = pd.read_excel(excel_path, sheet_name=sheet_name)
        # 去除空值并转换为字典
        return dict(df[[key_col, value_col]].dropna().values)
    except Exception as e:
        print(f"加载匹配关系失败: {e}")
        return {}

def classify_bug_cause(cause, classification_dict):
    """根据匹配关系字典对Bug原因进行分类"""
    for category, keywords in classification_dict.items():
        for keyword in keywords:
            if keyword in str(cause):
                return category
    return "其他"

def process_bug_data(input_excel, output_excel, matching_sheet="匹配关系", 
                     bug_sheet="8775 近两周解决的问题清单 (8)",
                     key_col="分类", value_col="关键词"):
    """处理Bug数据并生成分类统计结果"""
    # 1. 加载匹配关系（分类标准）
    classification_dict = load_matching_data(
        excel_path=input_excel, 
        sheet_name=matching_sheet,
        key_col=key_col,
        value_col=value_col
    )
    
    if not classification_dict:
        print("未找到匹配关系数据，程序终止")
        return
    
    # 2. 加载Bug数据
    try:
        bug_df = pd.read_excel(input_excel, sheet_name=bug_sheet)
        print(f"已加载 {len(bug_df)} 条Bug数据")
    except Exception as e:
        print(f"加载Bug数据失败: {e}")
        return
    
    # 3. 执行分类
    bug_df['主要问题分类'] = bug_df['Bug Introduce Cause'].apply(
        lambda x: classify_bug_cause(x, classification_dict)
    )
    
    # 4. 统计分类结果
    category_counts = bug_df['主要问题分类'].value_counts().reset_index()
    category_counts.columns = ['分类', '数量']
    
    # 5. 保存结果
    with pd.ExcelWriter(output_excel, engine='openpyxl') as writer:
        bug_df.to_excel(writer, sheet_name='分类后数据', index=False)
        category_counts.to_excel(writer, sheet_name='问题分类统计', index=False)
    
    print(f"处理完成，结果已保存至 {output_excel}")
    return bug_df, category_counts

# --------------------------
# 主程序入口
# --------------------------
if __name__ == "__main__":
    # 配置参数（根据实际Excel文件修改）
    INPUT_FILE = r'C:\my飞书\8775 双周问题解决清单0621-0704.xlsx' # 包含匹配关系和Bug数据的Excel文件
    OUTPUT_FILE = r"C:\Users\31918\OneDrive\桌面\上汽通用\实验数据缓存\11111111.xlsx"  # 保存结果的Excel文件
    
    # 可选：修改为实际列名
    MATCHING_KEY_COL = "分类"  # 匹配关系表中的分类列名
    MATCHING_VALUE_COL = "RTC 描述"  # 匹配关系表中的关键词列名
    
    # 执行处理
    process_bug_data(
        input_excel=INPUT_FILE,
        output_excel=OUTPUT_FILE,
        key_col=MATCHING_KEY_COL,
        value_col=MATCHING_VALUE_COL
    )
