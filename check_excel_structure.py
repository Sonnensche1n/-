import pandas as pd

# 读取Excel文件
file_path = "2024级研一学年成绩.xlsx"  # 请替换为实际的Excel文件路径
try:
    xls = pd.ExcelFile(file_path)
except FileNotFoundError:
    print(f"找不到文件: {file_path}，请确保文件存在并放置在脚本同级目录下。")
    exit(1)

# 检查第一个工作表的结构
first_sheet = xls.sheet_names[0]
print(f"检查第一个工作表: {first_sheet}")

# 读取前20行数据，不设置header
df = pd.read_excel(xls, sheet_name=first_sheet, header=None, nrows=20)
print("前20行数据:")
print(df)

print("\n" + "="*50)

# 尝试不同的header行
for header_row in range(0, 10):
    try:
        df_with_header = pd.read_excel(xls, sheet_name=first_sheet, header=header_row, nrows=10)
        print(f"\n使用第{header_row}行作为header:")
        print("列名:", list(df_with_header.columns))
        print("前5行数据:")
        print(df_with_header.head())
        print("-" * 30)
    except Exception as e:
        print(f"使用第{header_row}行作为header时出错: {e}")
