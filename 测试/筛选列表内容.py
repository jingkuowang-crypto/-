import pandas as pd

# 读取Excel文件（假设文件名为 report_2026-01-19_02-54-40.xlsx）
file_path = r"C:\Users\Admin\Desktop\report_2026-01-19_02-54-40.csv"
sheet_name = 'Sheet1'  # 如果是第一个工作表，可以写 'Sheet1' 或 0

df = pd.read_csv(file_path)

# 提取 Currency 列，并去除空值/NaN，去重后转为列表
currency_list = list(dict.fromkeys(df['Currency'].dropna().astype(str)))

# 输出结果
print(currency_list)