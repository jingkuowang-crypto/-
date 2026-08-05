import pandas as pd
import os
import glob

# 设置路径（替换为你的实际路径）
folder_path = r"C:\Users\Admin\Desktop\回款明细-20260804" # 当前目录，你也可以改成具体路径如 '/path/to/files/'

# 获取所有 .csv 文件
csv_files = glob.glob(os.path.join(folder_path, '*.csv'))

# 定义需要保持为字符串的列
string_columns = ['settlement-id', 'order-item-code', 'merchant-adjustment-item-id', 'sku']

# 存储所有数据的列表
dataframes = []

for file in csv_files:
    # 提取文件名（不含路径和扩展名）
    filename = os.path.basename(file)
    # 提取前两部分作为“主体”（如 Cooideamoto-ca -> Cooideamoto-ca）
    subject = filename.split('-')[0] + '-' + filename.split('-')[1]

    # 读取 CSV 文件，指定某些列为字符串
    df = pd.read_csv(file, dtype={col: str for col in string_columns})

    # 添加主体列
    df['主体'] = subject
    print(1212)

    dataframes.append(df)

# 合并所有数据框
merged_df = pd.concat(dataframes, ignore_index=True)

# 可选：保存结果到新文件
output_file = '合并表格.xlsx'
merged_df.to_csv(output_file, index=False, encoding='utf-8-sig')

print(f"合并完成，已保存至 {output_file}")