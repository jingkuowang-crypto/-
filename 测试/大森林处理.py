import pandas as pd


df = pd.read_excel(r"C:\Users\Admin\Desktop\物流数据下载\大森林海外仓+2026-05\大森林海外仓.xlsx", header=2)


print("列名:", df.columns.tolist())


def fill_with_first_nonnull(group):
    non_null_series = group.dropna()
    if non_null_series.empty:
        return group  # 全为空则保持原样，不传 None 给 fillna
    return group.fillna(non_null_series.iloc[0])


df['客户单号'] = df.groupby('交易单号')['客户单号'].transform(fill_with_first_nonnull)




df.to_excel('资金流水-新_已补齐.xlsx', index=False)

print("客户单号已按交易单号补齐！")