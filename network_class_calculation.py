#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
10240720班（信息网络专业）单独成绩计算脚本
专门计算10240720班学生的加权平均分和排名
"""

import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
import warnings
warnings.filterwarnings('ignore')

def calculate_weighted_average(df):
    """
    计算加权平均分（使用标准化成绩）
    按照附录1公式：P_考试 = (Σ(X_i' * m_i)) / (Σ(m_i))
    其中X_i'是标准化成绩，m_i是学分
    """
    # 过滤掉空值
    valid_grades = df.dropna(subset=['标准化成绩', '学分'])
    
    if len(valid_grades) == 0:
        return 0, 0
    
    # 使用标准化成绩计算加权平均分
    total_points = (valid_grades['标准化成绩'] * valid_grades['学分']).sum()
    total_credits = valid_grades['学分'].sum()
    
    if total_credits == 0:
        return 0, 0
    
    weighted_avg = total_points / total_credits
    return weighted_avg, total_credits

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
    其中X_bar是该课程所有学生的平均分（排除挂科成绩，即0分）
    """
    course_data = df[df['课程名称'] == course_name]
    if course_data.empty:
        return df
    
    # 计算该课程的平均分 X_bar（排除挂科成绩，即0分）
    valid_scores = course_data[course_data['成绩'] > 0]['成绩']
    if valid_scores.empty:
        # 如果所有成绩都是0分，则保持原样
        df.loc[df['课程名称'] == course_name, '标准化成绩'] = df.loc[df['课程名称'] == course_name, '成绩']
        return df
    
    X_bar = valid_scores.mean()
    
    # 对每个学生的该课程成绩进行标准化
    # 按照附录1要求，转换后的成绩精确到小数点后两位
    # 挂科成绩（0分）保持为0分
    course_mask = df['课程名称'] == course_name
    original_scores = df.loc[course_mask, '成绩']
    
    # 只对非0分成绩进行标准化
    standardized_scores = original_scores.copy()
    non_zero_mask = original_scores > 0
    standardized_scores[non_zero_mask] = (original_scores[non_zero_mask] + (80 - X_bar)).round(2)
    
    df.loc[course_mask, '标准化成绩'] = standardized_scores
    
    return df

def standardize_course_scores(df):
    """
    对课程成绩进行标准化处理
    将每门课程的平均分标准化为80分
    """
    df = df.copy()
    
    # 统一课程名称：将"跨文化交际"合并到"跨文化交流"
    df['课程名称'] = df['课程名称'].replace('跨文化交际', '跨文化交流')
    
    # 先处理不确定性人工智能课程成绩转换（特殊规则）
    if '课程名称' in df.columns and '成绩' in df.columns:
        ai_mask = df['课程名称'].str.contains('不确定性人工智能', na=False)
        df.loc[ai_mask, '成绩'] = df.loc[ai_mask, '成绩'].apply(convert_ai_grades)
    
    # 确保成绩列为数值类型（其他课程直接转换）
    df['成绩'] = pd.to_numeric(df['成绩'], errors='coerce')
    
    # 过滤掉空值
    df = df.dropna(subset=['成绩'])
    
    # 只保留学位课程（学位公共课、学位专业课、学位基础课）
    degree_courses = ['学位公共课', '学位专业课', '学位基础课']
    df = df[df['课程性质'].isin(degree_courses)]
    
    print(f"过滤后保留 {len(df)} 条学位课程记录")
    
    # 添加标准化成绩列
    df['标准化成绩'] = 0.0
    
    # 对每门课程进行成绩标准化（排除不及格成绩计算平均分）
    unique_courses = df['课程名称'].unique()
    for course in unique_courses:
        df = calculate_course_standardization(df, course)
    
    return df

def main():
    # 读取Excel文件
    file_path = "2024级研一学年成绩.xlsx"  # 请替换为实际的Excel文件路径
    try:
        xls = pd.ExcelFile(file_path)
    except FileNotFoundError:
        print(f"找不到文件: {file_path}，请确保文件存在并放置在脚本同级目录下。")
        return
    
    print("正在处理10240720班（信息网络专业）学生成绩...")
    print(f"发现 {len(xls.sheet_names)} 个工作表")
    
    # 筛选10240720班的学生
    network_sheets = [sheet for sheet in xls.sheet_names if sheet.startswith('10240720')]
    print(f"找到 {len(network_sheets)} 个10240720班学生")
    
    all_student_data = []
    course_stats = []
    
    # 处理每个学生的工作表
    for sheet_name in network_sheets:
        print(f"处理工作表: {sheet_name}")
        try:
            # 读取Excel文件，跳过前5行，使用第5行作为header
            df = pd.read_excel(file_path, sheet_name=sheet_name, header=5)
            
            # 检查列名
            if '课程名称' not in df.columns or '成绩' not in df.columns:
                print(f"  跳过 {sheet_name}: 缺少必要列")
                continue
            
            # 添加学号列
            df['学号'] = sheet_name
            
            # 从第2行获取姓名（跳过header后的第一行）
            name = "未知"
            try:
                # 重新读取原始数据来获取姓名
                raw_df = pd.read_excel(file_path, sheet_name=sheet_name, header=None)
                if len(raw_df) > 2:
                    name_cell = raw_df.iloc[2, 0]  # 第3行第1列
                    if isinstance(name_cell, str) and '姓名：' in name_cell:
                        name = name_cell.split('姓名：')[1].split('学号：')[0].strip()
            except:
                pass
            
            df['姓名'] = name
            all_student_data.append(df)
            
        except Exception as e:
            print(f"  处理 {sheet_name} 时出错: {e}")
            continue
    
    if not all_student_data:
        print("没有找到有效的学生数据")
        return
    
    # 合并所有学生数据
    combined_df = pd.concat(all_student_data, ignore_index=True)
    print(f"总共找到 {len(combined_df)} 条10240720班学生成绩记录")
    
    # 标准化课程成绩
    print("正在计算每门课程的标准化成绩...")
    combined_df = standardize_course_scores(combined_df)
    
    # 计算课程统计信息
    course_stats = combined_df.groupby('课程名称').agg({
        '成绩': ['mean', 'count'],
        '标准化成绩': 'mean'
    }).round(2)
    
    course_stats.columns = ['原始平均分', '选课人数', '标准化平均分']
    course_stats = course_stats.reset_index()
    
    print(f"10240720班学生总数: {len(network_sheets)}")
    print(f"参与计算的课程总数: {len(course_stats)}")
    print(f"总学分: {combined_df['学分'].sum()}")
    
    # 显示课程统计
    print("\n" + "="*80)
    print("10240720班选课平均成绩统计")
    print("="*80)
    print(course_stats.to_string(index=False))
    print(f"\n总课程数: {len(course_stats)}")
    print(f"总选课人次: {course_stats['选课人数'].sum()}")
    print(f"原始成绩总体平均: {combined_df['成绩'].mean():.2f}")
    print(f"标准化成绩总体平均: {combined_df['标准化成绩'].mean():.2f}")
    print("="*80)
    
    # 计算每个学生的加权平均分
    student_scores = []
    
    for sheet_name in network_sheets:
        student_df = combined_df[combined_df['学号'] == sheet_name]
        
        if len(student_df) == 0:
            continue
        
        # 使用标准化成绩计算加权平均分
        weighted_avg, total_credits = calculate_weighted_average(student_df)
        
        # 获取学生姓名
        name = student_df['姓名'].iloc[0] if len(student_df) > 0 else "未知"
        
        student_scores.append({
            '学号': sheet_name,
            '姓名': name,
            '加权平均分': round(weighted_avg, 2),
            '学分': total_credits
        })
    
    # 按加权平均分排序
    student_scores.sort(key=lambda x: x['加权平均分'], reverse=True)
    
    # 添加排名
    for i, student in enumerate(student_scores, 1):
        student['排名'] = i
    
    # 输出结果
    print("\n=== 计算结果 ===")
    print(f"10240720班学生总数: {len(student_scores)}")
    print(f"参与计算的课程总数: {len(course_stats)}")
    print(f"总学分: {combined_df['学分'].sum()}")
    
    print(f"\n=== 10240720班学生成绩排名 ===")
    print(f"{'排名':>4} {'学号':>12} {'姓名':>8} {'加权平均分':>10} {'学分':>6}")
    print("-" * 50)
    
    for student in student_scores:
        print(f"{student['排名']:>4} {student['学号']:>12} {student['姓名']:>8} {student['加权平均分']:>10.2f} {student['学分']:>6.1f}")
    
    # 显示课程平均成绩（前10门）
    print(f"\n=== 课程平均成绩（前10门） ===")
    top_courses = course_stats.nlargest(10, '原始平均分')
    print(top_courses[['课程名称', '原始平均分', '选课人数']].to_string(index=False))
    
    # 保存到Excel文件
    output_file = "信息网络研一学年成绩_更新.xlsx"
    
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        # 学生成绩排名表
        student_df = pd.DataFrame(student_scores)
        student_df = student_df[['排名', '学号', '姓名', '加权平均分', '学分']]
        student_df.to_excel(writer, sheet_name='学生成绩排名', index=False)
        
        # 课程原始平均成绩
        course_stats_original = course_stats[['课程名称', '原始平均分', '选课人数']].copy()
        course_stats_original.to_excel(writer, sheet_name='课程原始平均成绩', index=False)
        
        # 课程标准化平均成绩
        course_stats_standardized = course_stats[['课程名称', '标准化平均分', '选课人数']].copy()
        course_stats_standardized.to_excel(writer, sheet_name='课程标准化平均成绩', index=False)
        
        # 详细成绩记录
        detailed_df = combined_df[['学号', '姓名', '课程名称', '成绩', '标准化成绩', '学分']].copy()
        detailed_df.to_excel(writer, sheet_name='详细成绩记录', index=False)
    
    print(f"\n结果已保存到: {output_file}")

if __name__ == "__main__":
    main()
