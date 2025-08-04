import pandas as pd
import openpyxl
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
        with pd.ExcelWriter(output_excel, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            bug_df.to_excel(writer, sheet_name='分类后数据', index=False)
            category_counts.to_excel(writer, sheet_name='问题分类统计', index=False)
        print(f"处理完成，结果已保存至 {output_excel}")
    except PermissionError:
        print(f"权限错误: 无法写入文件 {output_excel}，请确保文件未被打开且路径有效")
        return None, classification_dict

    # 返回分类结果，方便调试
    return bug_df, classification_dict

def process_excel(input_file, output_file):
    # 读取原Excel文件
    df = pd.read_excel(input_file, sheet_name="8775近两周解决的问题清单")

    # 统计每个Subsystem出现的次数
    subsystem_counts = df['Subsystem'].value_counts().reset_index()
    # 重命名列名
    subsystem_counts.columns = ['Subsystem', '出现次数']
    # 按出现次数降序排列
    subsystem_counts = subsystem_counts.sort_values(by='出现次数', ascending=False)

    # 以追加模式打开已有的Excel文件
    try:
        with pd.ExcelWriter(output_file, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            subsystem_counts.to_excel(writer, sheet_name="Subsystem统计", index=False)
        print("处理完成！统计结果已写入新工作表'Subsystem统计'")
    except PermissionError:
        print(f"权限错误: 无法写入文件 {output_file}，请确保文件未被打开且路径有效")

# ==============================================
# 修改：按Reviewer Group统计，基于软件问题匹配关系
# ==============================================
def process_software_issues(input_file, output_file, software_category="软件实现类问题"):
    """
    提取分类为软件实现类的问题，并按Reviewer Group分类统计（基于软件问题匹配关系）
    """
    try:
        # 读取软件问题匹配关系表
        try:
            match_df = pd.read_excel(input_file, sheet_name="软件问题匹配关系")
            print(f"已加载软件问题匹配关系表，共{len(match_df)}条记录")
        except Exception as e:
            print(f"加载软件问题匹配关系表失败: {e}")
            return
        
        # 构建Reviewer Group映射字典（假设表中有Reviewer和Group两列）
        reviewer_to_group = {}
        for _, row in match_df.iterrows():
            reviewer = str(row.get('Group', '')).strip()
            group = str(row.get('Group分类', '')).strip()
            if reviewer and group:
                reviewer_to_group[reviewer] = group
        
        if not reviewer_to_group:
            print("未找到有效的Group到Group分类的映射关系")
            return
        
        # 读取分类后的数据
        df = pd.read_excel(output_file, sheet_name="分类后数据")
        
        # 提取软件实现类问题
        software_issues = df[df['主要问题分类'] == software_category].copy()
        
        if software_issues.empty:
            print(f"未找到分类为'{software_category}'的问题")
            return
        
        # 根据映射关系添加Group列
        software_issues['Group分类'] = software_issues['34 Reviewer'].apply(
            lambda x: reviewer_to_group.get(str(x).strip(), '未分类')
        )
        
        # 按Group列统计
        group_stats = software_issues['Group分类'].value_counts().reset_index()
        group_stats.columns = ['Group', '问题数量']
        group_stats = group_stats.sort_values(by='问题数量', ascending=False)
        
        # 计算并添加总计行
        total = pd.DataFrame([['总计', group_stats['问题数量'].sum()]], columns=group_stats.columns)
        group_stats = pd.concat([group_stats, total], ignore_index=True)
        
        # 保存统计结果到新工作表
        with pd.ExcelWriter(output_file, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            software_issues.to_excel(writer, sheet_name=f"{software_category}明细", index=False)
            group_stats.to_excel(writer, sheet_name=f"{software_category}按Reviewer统计", index=False)
            
            # 美化统计工作表格式
            workbook = writer.book
            stats_sheet = workbook[f"{software_category}按Reviewer统计"]
            # 设置列宽自适应
            for column in stats_sheet.columns:
                max_length = 0
                column_letter = openpyxl.utils.get_column_letter(column[0].column)
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = (max_length + 2) * 1.2
                stats_sheet.column_dimensions[column_letter].width = adjusted_width
                
        print(f"处理完成！软件实现类问题按Reviewer Group统计结果已写入新工作表")
    except Exception as e:
        print(f"处理软件实现类问题按Reviewer Group统计时出错: {e}")

def process_software_subsystem(input_file, output_file, software_category="软件实现类问题"):
    """
    提取分类为软件实现类的问题，并按Subsystem列统计
    """
    try:
        # 读取分类后的数据
        df = pd.read_excel(output_file, sheet_name="分类后数据")
        
        # 提取软件实现类问题
        software_issues = df[df['主要问题分类'] == software_category].copy()
        
        if software_issues.empty:
            print(f"未找到分类为'{software_category}'的问题")
            return
        
        # 按Subsystem列统计
        subsystem_stats = software_issues['Subsystem'].value_counts().reset_index()
        subsystem_stats.columns = ['Subsystem', '问题数量']
        subsystem_stats = subsystem_stats.sort_values(by='问题数量', ascending=False)
        
        # 计算并添加总计行
        total = pd.DataFrame([['总计', subsystem_stats['问题数量'].sum()]], columns=subsystem_stats.columns)
        subsystem_stats = pd.concat([subsystem_stats, total], ignore_index=True)
        
        # 保存统计结果到新工作表
        with pd.ExcelWriter(output_file, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            subsystem_stats.to_excel(writer, sheet_name=f"{software_category}按Subsystem统计", index=False)
            
            # 美化统计工作表格式
            workbook = writer.book
            stats_sheet = workbook[f"{software_category}按Subsystem统计"]
            # 设置列宽自适应
            for column in stats_sheet.columns:
                max_length = 0
                column_letter = openpyxl.utils.get_column_letter(column[0].column)
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = (max_length + 2) * 1.2
                stats_sheet.column_dimensions[column_letter].width = adjusted_width
                
        print(f"处理完成！软件实现类问题按Subsystem统计结果已写入新工作表")
    except Exception as e:
        print(f"处理软件实现类问题按Subsystem统计时出错: {e}")

def process_software_reviewer(input_file, output_file, software_category="软件实现类问题"):
    """
    提取分类为软件实现类的问题，并按34 Reviewer列统计
    """
    try:
        # 读取分类后的数据
        df = pd.read_excel(output_file, sheet_name="分类后数据")
        
        # 提取软件实现类问题
        software_issues = df[df['主要问题分类'] == software_category].copy()
        
        if software_issues.empty:
            print(f"未找到分类为'{software_category}'的问题")
            return
        
        # 按34 Reviewer列统计
        reviewer_stats = software_issues['34 Reviewer'].value_counts().reset_index()
        reviewer_stats.columns = ['Reviewer', '问题数量']
        reviewer_stats = reviewer_stats.sort_values(by='问题数量', ascending=False)
        
        # 计算并添加总计行
        total = pd.DataFrame([['总计', reviewer_stats['问题数量'].sum()]], columns=reviewer_stats.columns)
        reviewer_stats = pd.concat([reviewer_stats, total], ignore_index=True)
        
        # 保存统计结果到新工作表
        with pd.ExcelWriter(output_file, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            reviewer_stats.to_excel(writer, sheet_name=f"{software_category}按Reviewer明细统计", index=False)
            
            # 美化统计工作表格式
            workbook = writer.book
            stats_sheet = workbook[f"{software_category}按Reviewer明细统计"]
            # 设置列宽自适应
            for column in stats_sheet.columns:
                max_length = 0
                column_letter = openpyxl.utils.get_column_letter(column[0].column)
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = (max_length + 2) * 1.2
                stats_sheet.column_dimensions[column_letter].width = adjusted_width
                
        print(f"处理完成！软件实现类问题按Reviewer统计结果已写入新工作表")
    except Exception as e:
        print(f"处理软件实现类问题按Reviewer统计时出错: {e}")

# --------------------------
# 主程序入口
# --------------------------
if __name__ == "__main__":
    # 配置参数（根据实际Excel文件修改）
    INPUT_FILE = r"C:\my飞书\8775 双周问题解决清单0621-0704.xlsx"  # 包含匹配关系和Bug数据的Excel文件
    OUTPUT_FILE = r"C:\Users\31918\OneDrive\桌面\上汽通用\实验数据缓存\11111113.xlsx"  # 保存结果的Excel文件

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

    # 执行第二次处理
    process_excel(INPUT_FILE, OUTPUT_FILE)
    
    # 执行软件实现类问题按Reviewer Group统计（基于软件问题匹配关系）
    process_software_issues(OUTPUT_FILE, OUTPUT_FILE)
    
    # 执行软件实现类问题按Subsystem统计
    process_software_subsystem(OUTPUT_FILE, OUTPUT_FILE)
    
    # 执行软件实现类问题按Reviewer统计
    process_software_reviewer(OUTPUT_FILE, OUTPUT_FILE)
