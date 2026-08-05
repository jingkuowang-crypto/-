import pandas as pd

# 直接读取 Excel 文件（无需改后缀！）
df = pd.read_excel(
    r"C:\Users\Admin\Desktop\2026.2月美客多.xlsx",  # ← 真实 .xlsx 文件
    sheet_name=0,  # 第一个工作表
    engine='openpyxl'  # 推荐引擎
)
df.to_excel(r"C:\Users\Admin\Desktop\2026.2月美客多.xlsx", index=False)
print(df.head())