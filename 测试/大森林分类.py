import pandas as pd
import numpy as np


def merge(file1, file2, path):
    df1 = pd.read_excel(file1, sheet_name='Sheet1')
    df2 = pd.read_excel(file2, header=2)

    def fill_with_first_nonnull(group):
        # 找到该组中第一个非空的客户单号
        non_null_val = group.dropna().iloc[0] if not group.dropna().empty else None
        return group.fillna(non_null_val)

    df2['客户单号'] = df2.groupby('交易单号')['客户单号'].transform(fill_with_first_nonnull)

    SKIP_TYPES = ['入库单']

    # 重命名 df1 的键列，确保与 df2 一致
    if '货运单号' in df1.columns:
        df1.rename(columns={'订单编号': '客户单号'}, inplace=True)

    mask_need_merge = ~df2['交易类型'].isin(SKIP_TYPES)

    df2_to_merge = df2[mask_need_merge].copy()
    df2_skip = df2[~mask_need_merge].copy()

    print(f" 数据统计:")
    print(f"   - 总行数: {len(df2)}")
    print(f"   - 需匹配行数: {len(df2_to_merge)} (排除: {SKIP_TYPES})")
    print(f"   - 跳过行数: {len(df2_skip)} (包含: {SKIP_TYPES})")

    df1_unique = df1.drop_duplicates(subset=['客户单号'], keep='first')
    print(f"   - df1 去重后有效行数: {len(df1_unique)}")

    if len(df2_to_merge) > 0:
        result_merge = df2_to_merge.merge(
            df1_unique[['客户单号', '交易编号', '店铺名', '平台']],
            on='客户单号',
            how='left'
        )
    else:
        # 如果没有需要匹配的行，初始化一个空结构
        result_merge = pd.DataFrame(columns=list(df2_to_merge.columns) + ['交易编号', '店铺名', '平台'])

    for col in ['交易编号', '店铺名', '平台']:
        df2_skip[col] = np.nan

    result = pd.concat([result_merge, df2_skip], ignore_index=False)

    # 【重要】如果希望结果行的顺序和原始 df2 完全一致，需要根据索引排序
    result = result.sort_index().reset_index(drop=True)

    result.rename(columns={
        '交易编号': '订单号',
        '店铺名': '店铺',
        '平台': '平台'
    }, inplace=True)

    result.to_excel(path, index=False)

    print("处理完成！结果已保存至：", path)


merge(r"C:\Users\Admin\Desktop\马帮合并_2026-04\马帮合并表.xlsx",r"C:\Users\Admin\Desktop\资金流水.xls",
      r"C:\Users\Admin\Desktop\匹配马帮处理后数据\大森林合并.xlsx")