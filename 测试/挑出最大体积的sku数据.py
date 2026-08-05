import pandas as pd

# 读取两个 Excel 文件
file1 = r"C:\Users\Admin\Desktop\马帮体积.xlsx"  # 图一
file2 = r"C:\Users\Admin\Desktop\2026.1-2月尺寸差异.xlsx"    # 图二

# 读取图一：标准表
df1 = pd.read_excel(file1)
# 重命名列以避免混淆
df1.rename(columns={'库存SKU': 'SKU', '体积': '体积2'}, inplace=True)

# 读取图二：主表
df2 = pd.read_excel(file2)
# 确保列名正确
df2.rename(columns={'SKU': 'SKU', '体积(立方米）': '体积1'}, inplace=True)

# 转换体积为浮点数（处理可能的空格或单位）
df1['体积2'] = pd.to_numeric(df1['体积2'], errors='coerce')
df2['体积1'] = pd.to_numeric(df2['体积1'], errors='coerce')

# 对图二按 SKU 分组，获取每个 SKU 的最大体积1
max_volume1 = df2.groupby('SKU')['体积1'].max().reset_index()
max_volume1.rename(columns={'体积1': '最大体积1'}, inplace=True)

# 合并：图一 + 图二的最大体积1
merged = df1.merge(max_volume1, on='SKU', how='left')

# 计算体积差
merged['体积差'] = (merged['体积2'] - merged['最大体积1']).abs()

# 筛选体积差 > 0.005 的行
result_df = merged[merged['体积差'] > 0.005]

# 选择需要输出的列（可选）
output_columns = ['SKU', '体积2', '最大体积1', '体积差']
result_df = result_df[output_columns]

# 写入新 Excel 文件，新建 sheet
output_path = '体积差异对比.xlsx'
with pd.ExcelWriter(output_path, engine='openpyxl', mode='w') as writer:
    result_df.to_excel(writer, sheet_name='体积差异', index=False)

print(f"✅ 已提取 {len(result_df)} 条体积差异数据，保存至 {output_path}")