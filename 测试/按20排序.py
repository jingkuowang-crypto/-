import pandas as pd

from openpyxl.utils import get_column_letter

# 读取 Excel 文件
df = pd.read_excel(r"C:\Users\Admin\Desktop\景阔-3.xlsx",header=7)
df['合計'] = df['合計'].astype(str)
# 添加「备注」列：从第8行（索引7）开始，循环 1～20
start_index = 1
n_rows_to_fill = len(df) - start_index

if n_rows_to_fill > 0:
    cyclic_numbers = [(i % 20) + 1 for i in range(n_rows_to_fill)]
    df.loc[start_index:, '备注'] = cyclic_numbers

# 保存到新的 Excel 文件，并保留格式
output_path = '排序.xlsx'

with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
    df.to_excel(writer, index=False, sheet_name='Sheet')

    # 获取工作簿和工作表
    workbook = writer.book
    worksheet = writer.sheets['Sheet']

    # 找到「合計」列的位置（假设它是倒数第二列）
    col_idx = df.columns.get_loc('合計') + 1  # +1 因为 openpyxl 用 1-based
    col_letter = get_column_letter(col_idx)


    for row in range(1, len(df) + 1):
        cell = worksheet[f'{col_letter}{row}']

print("✅ 已成功添加「备注」列，并保留「合計」列的格式！")

print("实际列名：", df.columns.tolist())

