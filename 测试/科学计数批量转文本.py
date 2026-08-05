import pandas as pd

# 假设原始数据在 data.csv 中
df = pd.read_excel(r"C:\Users\Admin\Desktop\总后台.xlsx", dtype={'地址': str})  # 关键：指定列为 str



df.to_excel('修复后.xlsx', index=False)