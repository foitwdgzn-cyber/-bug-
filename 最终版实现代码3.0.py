import pandas as pd
import openpyxl
import re
import os

def load_matching_data(excel_path, sheet_name, key_col, value_col):
    try:
        df = pd.read_excel(excel_path, sheet_name=sheet_name)
        df[key_col] = df[key_col].astype(str).str.strip()
        df[value_col] = df[value_col].astype(str).str.strip()
        classification_dict = {}
        for _, row in df.iterrows():
            category = row[key_col]
            keyword = row[value_col]
            if category and keyword:
                if category not in classification_dict:
                    classification_dict[category] = []
                classification_dict[category].append(keyword)
        return classification_dict
    except Exception as e:
        print(f"加载匹配关系失败: {e}")
        return {}

def classify_bug_cause(cause, classification_dict, strict_mode=True):
    if not isinstance(cause, str) or not cause.strip():
        return "其他"
    cause_cleaned = cause.strip().lower()
    for category, keywords in classification_dict.items():
        for keyword in keywords:
            keyword_cleaned = keyword.strip().lower()
            if strict_mode:
                pattern = r'\b{}\b'.format(re.escape(keyword_cleaned))
                if re.search(pattern, cause_cleaned):
                    return category
            else:
                if keyword_cleaned in cause_cleaned:
                    return category
    return "其他"

def process_bug_data(input_excel, output_excel, matching_sheet="匹配关系", bug_sheet="8775 近一周解决问题清单 (4)", key_col="分类", value_col="关键词"):
    classification_dict = load_matching_data(
        excel_path=input_excel,
        sheet_name=matching_sheet,
        key_col=key_col,
        value_col=value_col
    )
    if not classification_dict:
        print("未找到匹配关系数据，程序终止")
        return
    try:
        bug_df = pd.read_excel(input_excel, sheet_name=bug_sheet)
        print(f"已加载 {len(bug_df)} 条Bug数据")
    except Exception as e:
        print(f"加载Bug数据失败: {e}")
        return
    
    # 处理34 Reviewer列：去除逗号及后面的部分
    bug_df['34 Reviewer'] = bug_df['34 Reviewer'].apply(
        lambda x: str(x).split(',')[0].strip() if isinstance(x, str) and ',' in x else str(x).strip()
    )
    
    # 合并34 Reviewer和34 Reviewer Group列
    bug_df['Reviewer_Group_Merged'] = bug_df['34 Reviewer'] + '_' + bug_df['34 Reviewer Group']
    
    bug_df['主要问题分类'] = bug_df['Bug Introduce Cause'].apply(
        lambda x: classify_bug_cause(x, classification_dict, strict_mode=True)
    )


    category_counts = bug_df['主要问题分类'].value_counts().reset_index()
    category_counts.columns = ['分类', '数量']
    
    # 自定义排序顺序
    desired_order = ["软件实现类问题", "重复问题", "按计划尚未发布", "测试问题", "WAD", "需求文档问题", "需求变更", "标定问题"]
    category_counts['排序'] = category_counts['分类'].apply(lambda x: desired_order.index(x) if x in desired_order else len(desired_order))
    category_counts = category_counts.sort_values(by='排序').drop(columns='排序')



    output_dir = os.path.dirname(output_excel)
    if not os.path.exists(output_dir):
        os.makedirs(output_dir)
        print(f"已创建目录: {output_dir}")
    try:
        with pd.ExcelWriter(output_excel, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            bug_df.to_excel(writer, sheet_name='分类后数据', index=False)
            category_counts.to_excel(writer, sheet_name='问题分类统计', index=False)
        print(f"处理完成，结果已保存至 {output_excel}")
    except PermissionError:
        print(f"权限错误: 无法写入文件 {output_excel}，请确保文件未被打开且路径有效")
        return None, classification_dict
    return bug_df, classification_dict

def process_excel(input_file, output_file):
    df = pd.read_excel(input_file, sheet_name="8775 近一周解决问题清单 (4)")
    
    df['Subsystem'] = df['Subsystem'].apply(
        lambda x: "SGM_Navigation750" if isinstance(x, str) and "SGM_Navigation750" in x else x
    )
    
    subsystem_counts = df['Subsystem'].value_counts().reset_index()
    subsystem_counts.columns = ['Subsystem', '出现次数']
    subsystem_counts = subsystem_counts.sort_values(by='出现次数', ascending=False)
    try:
        with pd.ExcelWriter(output_file, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            subsystem_counts.to_excel(writer, sheet_name="Subsystem统计", index=False)
        print("处理完成！统计结果已写入新工作表'Subsystem统计'")
    except PermissionError:
        print(f"权限错误: 无法写入文件 {output_file}，请确保文件未被打开且路径有效")

def process_software_issues(input_file, output_file, software_category="软件实现类问题"):
    try:
        df = pd.read_excel(output_file, sheet_name="分类后数据")
        software_issues = df[df['主要问题分类'] == software_category].copy()
        if software_issues.empty:
            print(f"未找到分类为'{software_category}'的问题")
            return
        reviewer_group_dict = load_matching_data(
            excel_path=input_file,
            sheet_name="软件问题匹配关系",
            key_col="Group分类",
            value_col="Group"
        )
        if not reviewer_group_dict:
            print("未找到 Reviewer Group 分类匹配关系，跳过统计")
            return
        software_issues['Reviewer Group 分类'] = software_issues['34 Reviewer Group'].apply(
            lambda x: classify_bug_cause(x, reviewer_group_dict, strict_mode=True)
        )


        reviewer_stats = software_issues['Reviewer Group 分类'].value_counts().reset_index()
        reviewer_stats.columns = ['Reviewer Group 分类', '问题数量']
        
        # 自定义排序顺序（注意顺序与拼写要与表格一致）
        desired_group_order = ["SGM_APP1", "SGM_APP2", "PATAC_BaseSoftware", "PATAC_Framework", "SGM_APP3", "BOSCH", "PATAC_SoftwareArch", "SGM_Baidu", "SGM_IS"]
        order_mapping = {name: i for i, name in enumerate(desired_group_order)}
        reviewer_stats['排序'] = reviewer_stats['Reviewer Group 分类'].map(order_mapping).fillna(len(desired_group_order)).astype(int)
        reviewer_stats = reviewer_stats.sort_values(by='排序').drop(columns='排序')
        
        # 添加总计
        total = pd.DataFrame([["总计", reviewer_stats['问题数量'].sum()]], columns=reviewer_stats.columns)
        reviewer_stats = pd.concat([reviewer_stats, total], ignore_index=True)

        with pd.ExcelWriter(output_file, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            software_issues.to_excel(writer, sheet_name=f"{software_category}明细", index=False)
            reviewer_stats.to_excel(writer, sheet_name=f"{software_category}按Reviewer统计", index=False)
            workbook = writer.book
            stats_sheet = workbook[f"{software_category}按Reviewer统计"]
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
        print(f"处理完成！已按 Reviewer Group 分类统计软件实现类问题")
    except Exception as e:
        print(f"处理软件实现类问题按Reviewer统计时出错: {e}")

def process_software_subsystem(input_file, output_file, software_category="软件实现类问题"):
    try:
        df = pd.read_excel(output_file, sheet_name="分类后数据")
        software_issues = df[df['主要问题分类'] == software_category].copy()
        if software_issues.empty:
            print(f"未找到分类为'{software_category}'的问题")
            return
        subsystem_stats = software_issues['Subsystem'].value_counts().reset_index()
        subsystem_stats.columns = ['Subsystem', '问题数量']
        subsystem_stats = subsystem_stats.sort_values(by='问题数量', ascending=False)
        total = pd.DataFrame([["总计", subsystem_stats['问题数量'].sum()]], columns=subsystem_stats.columns)
        subsystem_stats = pd.concat([subsystem_stats, total], ignore_index=True)
        with pd.ExcelWriter(output_file, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            subsystem_stats.to_excel(writer, sheet_name=f"{software_category}按Subsystem统计", index=False)
            workbook = writer.book
            stats_sheet = workbook[f"{software_category}按Subsystem统计"]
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
    try:
        df = pd.read_excel(output_file, sheet_name="分类后数据")
        software_issues = df[df['主要问题分类'] == software_category].copy()
        if software_issues.empty:
            print(f"未找到分类为'{software_category}'的问题")
            return
        reviewer_stats = software_issues['Reviewer_Group_Merged'].value_counts().reset_index()
        reviewer_stats.columns = ['Reviewer', '问题数量']
        reviewer_stats = reviewer_stats.sort_values(by='问题数量', ascending=False)
        total = pd.DataFrame([["总计", reviewer_stats['问题数量'].sum()]], columns=reviewer_stats.columns)
        reviewer_stats = pd.concat([reviewer_stats, total], ignore_index=True)
        with pd.ExcelWriter(output_file, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
            reviewer_stats.to_excel(writer, sheet_name=f"{software_category}按Reviewer明细统计", index=False)
            workbook = writer.book
            stats_sheet = workbook[f"{software_category}按Reviewer明细统计"]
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

if __name__ == "__main__":
    INPUT_FILE = r"C:\my飞书\上汽\原始数据\30\8775 近一周解决问题清单.xlsx"
    OUTPUT_FILE = r"C:\my飞书\上汽\原始数据\30\8775 近一周解决问题清单.sta.xlsx"
    MATCHING_KEY_COL = "分类"
    MATCHING_VALUE_COL = "RTC 描述"
    bug_data, classification_dict = process_bug_data(
        input_excel=INPUT_FILE,
        output_excel=OUTPUT_FILE,
        key_col=MATCHING_KEY_COL,
        value_col=MATCHING_VALUE_COL
    )
    if classification_dict:
        print("\n=== 加载的分类标准 ===")
        for category, keywords in classification_dict.items():
            print(f"{category}: {keywords}")
    if bug_data is not None:
        print("\n=== 分类统计结果 ===")
        print(bug_data['主要问题分类'].value_counts())
        other_cases = bug_data[bug_data['主要问题分类'] == '其他']
        if not other_cases.empty:
            print(f"\n注意：有 {len(other_cases)} 条数据未分类，占比 {len(other_cases)/len(bug_data):.2%}")
            print("=== 未分类的Bug原因示例 ===")
            for cause in other_cases['Bug Introduce Cause'].head(10):
                print(f"- {cause}")
            print("提示：请检查'匹配关系'表是否包含上述原因的关键词")
    process_excel(INPUT_FILE, OUTPUT_FILE)
    process_software_issues(INPUT_FILE, OUTPUT_FILE)
    process_software_subsystem(OUTPUT_FILE, OUTPUT_FILE)
    process_software_reviewer(OUTPUT_FILE, OUTPUT_FILE)

