import pandas as pd

# 读取Excel文件
file_path = r'D:\panze（用户分身）\user\信宜\信宜市经济数据分析报告_v5.xlsx'

print('正在读取Excel文件...')

# 获取工作表名称
xls = pd.ExcelFile(file_path)
sheet_names = xls.sheet_names

print('文件包含的工作表:')
for name in sheet_names:
    print(f'- {name}')

# 预览每个工作表的数据
print('\n各工作表数据预览:')
for sheet in sheet_names:
    print(f'\n=== {sheet} ===')
    df = pd.read_excel(xls, sheet_name=sheet)
    print('数据形状:', df.shape)
    print('列名:', list(df.columns))
    print('前5行数据:')
    print(df.head())
    print('\n数据类型:')
    print(df.dtypes)
