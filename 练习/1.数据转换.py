import pandas as pd
import re


def build_month_sales_df(sales_path, year=2026):
    """
    从销量明细 CSV 生成按月汇总表 df2
    """

    df = pd.read_csv(sales_path, encoding='utf-8-sig')
    df.rename(
        columns={"msku":"MSKU"},inplace=True)
    key_cols = ['MSKU', '店铺', '国家']

    missing_cols = [col for col in key_cols if col not in df.columns]
    if missing_cols:
        raise ValueError(f"缺少必要列: {missing_cols}")

    sales_cols = [
        col for col in df.columns
        if re.match(r'^\d{2}-\d{2}销量$', str(col))
    ]

    if not sales_cols:
        raise ValueError("没有找到格式为 MM-DD销量 的销量列")

    print(f"找到 {len(sales_cols)} 个销量列")
    print(f"示例列名: {sales_cols[:5]}")

    df[sales_cols] = df[sales_cols].apply(pd.to_numeric, errors='coerce').fillna(0)

    result_df = df[key_cols].copy()

    month_groups = {}
    for col in sales_cols:
        month = col.split('-')[0]
        month_groups.setdefault(month, []).append(col)

    month_cols = []

    for month in sorted(month_groups.keys()):
        month_col_name = f'{year}-{month}'
        month_cols.append(month_col_name)

        result_df[month_col_name] = df[month_groups[month]].sum(axis=1)

    # 如果同一个 MSKU / 店铺 / 国家 有多行，这里再汇总一次，避免 merge 后重复
    result_df = result_df.groupby(key_cols, as_index=False)[month_cols].sum()

    return result_df, month_cols


def merge_month_sales(old_path, sales_path, year=2026):
    """
    把新月份销量数据外连接到原表 df1
    """
    df1 = pd.read_excel(old_path)
    df1["MSKU"] = df1["MSKU"].astype(str)
    key_cols = ['MSKU', '店铺', '国家']

    df2, month_cols = build_month_sales_df(sales_path, year=year)

    missing_cols = [col for col in key_cols if col not in df1.columns]
    if missing_cols:
        raise ValueError(f"原表 df1 缺少必要列: {missing_cols}")

    # 删除原表中已有的同名月份列，避免 merge 后出现 _x / _y
    df1 = df1.drop(columns=month_cols, errors='ignore')

    final_df = pd.merge(
        df1,
        df2,
        on=key_cols,
        how='outer'
    ).fillna(0)

    # 只把新月份销量列的空值填 0
    final_df[month_cols] = final_df[month_cols]
    final_df.to_excel(r"\\ds220\影刀开发组\数据下载\精益部\亚马逊\MSKU维度月销量.xlsx", index=False)
    return final_df



final_df = merge_month_sales(
    r"\\ds220\影刀开发组\数据下载\精益部\亚马逊\MSKU维度月销量.xlsx",
    r"C:\Users\Admin\Desktop\销量统计新_2026-05-11 ~ 2026-06-10_598903635159412736377982314454.csv",
    year=2026
)

print(final_df.head())