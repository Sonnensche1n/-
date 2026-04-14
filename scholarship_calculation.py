import pandas as pd
import numpy as np

def convert_ai_grades(grade):
    """转换人工智能课程等级成绩为数值"""
    grade_mapping = {
        '优': 90,
        '良': 80,
        '中': 70,
        '及格': 60
    }
    score = grade_mapping.get(grade, grade)
    
    # 如果成绩是数值且小于60分，记为0分（不及格）
    if isinstance(score, (int, float)) and score < 60:
        return 0
    
    return score

def calculate_course_standardization(df, course_name):
    """
    按照附录1算法计算每门课程的成绩标准化
    X_A' = X_A + 80 - X_bar
    其中X_bar是该课程所有学生的平均分（排除不及格成绩，即0分）
    """
    course_data = df[df['课程名称'] == course_name]
    if course_data.empty:
        return df
    
    # 计算该课程的平均分 X_bar（排除不及格成绩，即0分）
    valid_scores = course_data[course_data['成绩'] > 0]['成绩']
    if valid_scores.empty:
        # 如果所有成绩都是0分，则保持原样
        df.loc[df['课程名称'] == course_name, '标准化成绩'] = df.loc[df['课程名称'] == course_name, '成绩']
        return df
    
    X_bar = valid_scores.mean()
    
    # 对每个学生的该课程成绩进行标准化
    # 注意：这里需要保持原始成绩的差异，只是将平均分调整到80
    # 按照附录1要求，转换后的成绩精确到小数点后两位
    # 不及格成绩（0分）保持为0分
    course_mask = df['课程名称'] == course_name
    original_scores = df.loc[course_mask, '成绩']
    
    # 只对非0分成绩进行标准化
    standardized_scores = original_scores.copy()
    non_zero_mask = original_scores > 0
    standardized_scores[non_zero_mask] = (original_scores[non_zero_mask] + (80 - X_bar)).round(2)
    
    df.loc[course_mask, '标准化成绩'] = standardized_scores
    
    return df

def main():
    # 读取Excel文件
    file_path = "毕业成绩单20250930110718.xlsx"  # 请替换为实际的Excel文件路径
    try:
        xls = pd.ExcelFile(file_path)
    except FileNotFoundError:
        print(f"找不到文件: {file_path}，请确保文件存在并放置在脚本同级目录下。")
        return
    
    print("正在处理文件...")
    print(f"发现 {len(xls.sheet_names)} 个工作表")
    
    # 定义课程类别（只计算这些类别的课程）
    course_categories = ['学位基础课', '学位公共课', '学位专业课']
    
    # 存储所有电子信息专业学生的数据
    all_electronic_students = []
    
    # 遍历每个Sheet
    for sheet_name in xls.sheet_names:
        print(f"处理工作表: {sheet_name}")
        
        try:
            # 读取数据，第5行是表头（索引为5）
            df = pd.read_excel(xls, sheet_name=sheet_name, header=5)
            
            # 检查列名
            print(f"列名: {list(df.columns)}")
            
            # 检查是否有数据
            if df.empty:
                print(f"工作表 {sheet_name} 为空，跳过")
                continue
            
            # 从学号列中提取学号（格式：学号：1224077001）
            if '学分' in df.columns and '课程性质' in df.columns and '成绩' in df.columns:
                # 这个工作表包含课程数据，需要从sheet_name中提取学号
                student_id = sheet_name
                if student_id.startswith(('12240770', '12240771')):
                    df_electronic = df.copy()
                    df_electronic['学号'] = student_id
                    # 从原始数据中提取姓名（需要重新读取前几行）
                    name_df = pd.read_excel(xls, sheet_name=sheet_name, header=None, nrows=10)
                    # 查找姓名行
                    name_row = name_df[name_df.iloc[:, 0].astype(str).str.contains('姓名：', na=False)]
                    if not name_row.empty:
                        name_text = name_row.iloc[0, 0]
                        student_name = name_text.split('姓名：')[1].split('学号：')[0].strip()
                        df_electronic['姓名'] = student_name
                    else:
                        df_electronic['姓名'] = f"学生{student_id}"
                else:
                    print(f"工作表 {sheet_name} 不是电子信息专业学生，跳过")
                    continue
            else:
                print(f"工作表 {sheet_name} 格式不正确，跳过")
                continue
            
            if df_electronic.empty:
                print(f"工作表 {sheet_name} 中没有电子信息专业学生，跳过")
                continue
            
            # 筛选指定课程类别
            if '课程性质' in df_electronic.columns:
                df_filtered = df_electronic[df_electronic['课程性质'].isin(course_categories)].copy()
            else:
                print(f"工作表 {sheet_name} 中没有找到'课程性质'列，跳过")
                continue
            
            if df_filtered.empty:
                print(f"工作表 {sheet_name} 中没有符合条件的课程，跳过")
                continue
            
            # 处理人工智能课程成绩转换
            if '课程名称' in df_filtered.columns and '成绩' in df_filtered.columns:
                ai_mask = df_filtered['课程名称'].str.contains('不确定性人工智能', na=False)
                df_filtered.loc[ai_mask, '成绩'] = df_filtered.loc[ai_mask, '成绩'].apply(convert_ai_grades)
            
            # 确保成绩列为数值类型
            df_filtered['成绩'] = pd.to_numeric(df_filtered['成绩'], errors='coerce')
            df_filtered['学分'] = pd.to_numeric(df_filtered['学分'], errors='coerce')
            
            # 添加标准化成绩列
            df_filtered['标准化成绩'] = 0.0
            
            all_electronic_students.append(df_filtered)
            
        except Exception as e:
            print(f"处理工作表 {sheet_name} 时出错: {str(e)}")
            continue
    
    if not all_electronic_students:
        print("没有找到符合条件的电子信息专业学生数据")
        return
    
    # 合并所有数据
    combined_df = pd.concat(all_electronic_students, ignore_index=True)
    
    print(f"总共找到 {len(combined_df)} 条电子信息专业学生成绩记录")
    
    # 对每门课程进行成绩标准化（所有班级一起计算）
    print("正在计算每门课程的标准化成绩...")
    unique_courses = combined_df['课程名称'].unique()
    for course in unique_courses:
        combined_df = calculate_course_standardization(combined_df, course)
    
    # 计算加权成绩（标准化成绩 * 学分）
    combined_df['加权成绩'] = combined_df['标准化成绩'] * combined_df['学分']
    
    # 计算每门课程的平均成绩（原始成绩）
    course_avg_original = combined_df.groupby('课程名称')['成绩'].agg(['mean', 'count']).round(2)
    course_avg_original.columns = ['原始平均分', '选课人数']
    
    # 计算每门课程的平均成绩（标准化后）
    course_avg_standardized = combined_df.groupby('课程名称')['标准化成绩'].agg(['mean', 'count']).round(2)
    course_avg_standardized.columns = ['标准化平均分', '选课人数']
    
    # 输出选课平均成绩统计
    print("\n" + "="*80)
    print("选课平均成绩统计")
    print("="*80)
    
    # 合并原始成绩和标准化成绩统计
    course_stats = pd.concat([course_avg_original, course_avg_standardized], axis=1)
    course_stats = course_stats[['原始平均分', '标准化平均分', '选课人数']]  # 重新排列列顺序
    
    print(course_stats.to_string())
    print(f"\n总课程数: {len(course_stats)}")
    print(f"总选课人次: {course_stats['选课人数'].sum()}")
    print(f"原始成绩总体平均: {course_stats['原始平均分'].mean():.2f}")
    print(f"标准化成绩总体平均: {course_stats['标准化平均分'].mean():.2f}")
    print("="*80)
    
    # 计算每个学生的加权平均分（按照附录1公式：P_exam = Σ(X_i' * m_i) / Σ(m_i)）
    student_scores = combined_df.groupby(['学号', '姓名']).agg({
        '加权成绩': 'sum',
        '学分': 'sum'
    }).round(2)
    
    # 计算加权平均分
    student_scores['加权平均分'] = (student_scores['加权成绩'] / student_scores['学分']).round(2)
    
    # 添加学分是否满足要求的标记
    student_scores['学分满足要求'] = student_scores['学分'] >= 18
    
    # 按学分满足要求和加权平均分排序
    # 先按学分是否满足要求排序（满足的在前），再按加权平均分降序排序
    student_scores = student_scores.sort_values(['学分满足要求', '加权平均分'], ascending=[False, False]).reset_index()
    student_scores['排名'] = range(1, len(student_scores) + 1)
    
    # 创建输出Excel文件
    with pd.ExcelWriter('电子信息专业奖学金评定成绩.xlsx', engine='openpyxl') as writer:
        # 学生成绩排名表
        student_output = student_scores[['排名', '学号', '姓名', '加权平均分', '学分', '学分满足要求']].copy()
        student_output.to_excel(writer, sheet_name='学生成绩排名', index=False)
        
        # 课程平均成绩表（原始成绩）
        course_avg_original.to_excel(writer, sheet_name='课程原始平均成绩')
        
        # 课程平均成绩表（标准化后）
        course_avg_standardized.to_excel(writer, sheet_name='课程标准化平均成绩')
        
        # 详细成绩记录
        detailed_output = combined_df[['学号', '姓名', '课程名称', '课程性质', '学分', '成绩', '标准化成绩', '加权成绩']].copy()
        detailed_output.to_excel(writer, sheet_name='详细成绩记录', index=False)
    
    print("\n=== 计算结果 ===")
    print(f"电子信息专业学生总数: {len(student_scores)}")
    print(f"参与计算的课程总数: {len(course_avg_original)}")
    print(f"总学分: {student_scores['学分'].sum()}")
    
    # 统计学分满足情况
    qualified_students = student_scores[student_scores['学分满足要求']]
    unqualified_students = student_scores[~student_scores['学分满足要求']]
    print(f"学分满足要求(≥18分)的学生: {len(qualified_students)} 人")
    print(f"学分不满足要求(<18分)的学生: {len(unqualified_students)} 人")
    
    print("\n=== 学分满足要求的学生排名（前10名） ===")
    print(qualified_students[['排名', '学号', '姓名', '加权平均分', '学分']].head(10).to_string(index=False))
    
    if len(unqualified_students) > 0:
        print("\n=== 学分不满足要求的学生（排名靠后） ===")
        print(unqualified_students[['排名', '学号', '姓名', '加权平均分', '学分']].to_string(index=False))
    
    print("\n=== 课程平均成绩（前10门） ===")
    print(course_avg_original.head(10).to_string())
    
    print(f"\n结果已保存到: 电子信息专业奖学金评定成绩.xlsx")

if __name__ == "__main__":
    main()
