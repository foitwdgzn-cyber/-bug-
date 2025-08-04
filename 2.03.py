import pandas as pd
import re
import os

def load_matching_data(excel_path, sheet_name="匹配关系", key_col="分类", value_col="关键词"):
    """从Excel中加载匹配关系数据，返回分类到关键词列表的映射"""
    try:
        df = pd.read_excel(excel_path, sheet_name=sheet_name)
        # 清洗数据：去除空格、转换为小写
        df[key_col] = df[key_col].astype(str).str.strip()
        df[value_col] = df[value_col].astype(str).str.strip()
        
        # 构建分类到关键词列表的映射
        classification_dict = {}
        for _, row in df.iterrows():
            category = row[key_col]
            keyword = row[value_col]
            if category and keyword:  # 忽略空值
                if category not in classification_dict:
                    classification_dict[category] = []
                classification_dict[category].append(keyword)
        
        return classification_dict
    except Exception as e:
        print(f"加载匹配关系失败: {e}")
        return {}

def classify_bug_cause(cause, classification_dict, strict_mode=True):
    """根据匹配关系字典对Bug原因进行分类，支持严格匹配模式"""
    if not isinstance(cause, str) or not cause.strip():
        return "其他"
    
    # 清洗Bug原因：去除空格、转换为小写
    cause_cleaned = cause.strip().lower()
    
    for category, keywords in classification_dict.items():
        for keyword in keywords:
            keyword_cleaned = keyword.strip().lower()
            if strict_mode:
                # 严格匹配：使用正则表达式确保关键词是独立的单词
                pattern = r'\b{}\b'.format(re.escape(keyword_cleaned))
                if re.search(pattern, cause_cleaned):
                    return category
            else:
                # 宽松匹配：简单包含判断
                if keyword_cleaned in cause_cleaned:
                    return category
    return "其他"

def process_bug_data(input_excel, output_excel, matching_sheet="匹配关系", 
                     bug_sheet="8775近两周解决的问题清单",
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
    
    # 3. 执行分类（使用严格匹配模式）
    bug_df['主要问题分类'] = bug_df['Bug Introduce Cause'].apply(
        lambda x: classify_bug_cause(x, classification_dict, strict_mode=True)
    )
    
    # 4. 统计分类结果
    category_counts = bug_df['主要问题分类'].value_counts().reset_index()
    category_counts.columns = ['分类', '数量']
    
    # 5. 确保输出目录存在
    output_dir = os.path.dirname(output_excel)
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
        print(f"已创建目录: {output_dir}")
    
    # 6. 保存结果
    try:
        with pd.ExcelWriter(output_excel, engine='openpyxl') as writer:
            bug_df.to_excel(writer, sheet_name='分类后数据', index=False)
            category_counts.to_excel(writer, sheet_name='问题分类统计', index=False)
        print(f"处理完成，结果已保存至 {output_excel}")
    except PermissionError:
        print(f"权限错误: 无法写入文件 {output_excel}，请确保文件未被打开且路径有效")
        return None, classification_dict
    
    # 返回分类结果，方便调试
    return bug_df, classification_dict

# --------------------------
# 主程序入口
# --------------------------
if __name__ == "__main__":
    # 配置参数（根据实际Excel文件修改）
    INPUT_FILE =r"C:\my飞书\8775 双周问题解决清单0621-0704.xlsx" # 包含匹配关系和Bug数据的Excel文件
    OUTPUT_FILE = r"C:\Users\31918\OneDrive\桌面\上汽通用\实验数据缓存\11111113.xlsx" # 保存结果的Excel文件
    
    # 可选：修改为实际列名
    MATCHING_KEY_COL = "分类"  # 匹配关系表中的分类列名
    MATCHING_VALUE_COL = "RTC 描述"  # 匹配关系表中的关键词列名
    
    # 执行处理
    bug_data, classification_dict = process_bug_data(
        input_excel=INPUT_FILE,
        output_excel=OUTPUT_FILE,
        key_col=MATCHING_KEY_COL,
        value_col=MATCHING_VALUE_COL
    )
    
    # 打印分类标准，用于调试
    if classification_dict:
        print("\n=== 加载的分类标准 ===")
        for category, keywords in classification_dict.items():
            print(f"{category}: {keywords}")
    
    # 打印分类统计结果
    if bug_data is not None:
        print("\n=== 分类统计结果 ===")
        print(bug_data['主要问题分类'].value_counts())
        
        # 打印未分类的数据（如果有）
        other_cases = bug_data[bug_data['主要问题分类'] == '其他']
        if not other_cases.empty:
            print(f"\n注意：有 {len(other_cases)} 条数据未分类，占比 {len(other_cases)/len(bug_data):.2%}")
            print("=== 未分类的Bug原因示例 ===")
            for cause in other_cases['Bug Introduce Cause'].head(10):
                print(f"- {cause}")
            print("提示：请检查'匹配关系'表是否包含上述原因的关键词")



def process_excel(input_file, output_file):
    # 读取原Excel文件
    df = pd.read_excel(input_file, sheet_name="8775近两周解决的问题清单")
    
    # ==============================================
    # 新增模块：统计Subsystem列数据
    # ==============================================
    # 统计每个Subsystem出现的次数
    subsystem_counts = df['Subsystem'].value_counts().reset_index()
    # 重命名列名
    subsystem_counts.columns = ['Subsystem', '出现次数']
    # 按出现次数降序排列
    subsystem_counts = subsystem_counts.sort_values(by='出现次数', ascending=False)
    # ==============================================
    
    # 写入到新的Excel文件
    with pd.ExcelWriter(output_file, engine='openpyxl', mode='w') as writer:
       
        # 新增模块：写入Subsystem统计结果到新工作表
        # ==============================================
        subsystem_counts.to_excel(writer, sheet_name="Subsystem统计", index=False)
        # ==============================================

if __name__ == "__main__":
    input_file =r'C:\my飞书\8775 双周问题解决清单0621-0704.xlsx'  # 输入文件路径
    output_file = r"C:\Users\31918\OneDrive\桌面\上汽通用\实验数据缓存\11111113.xlsx"   # 输出文件路径
    process_excel(input_file, output_file)
    print("处理完成！统计结果已写入新工作表'Subsystem统计'")
