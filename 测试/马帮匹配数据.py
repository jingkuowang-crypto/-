import pandas as pd
import numpy as np
def merge(file1, file2,path):

    df1 = pd.read_excel(file1, sheet_name='Sheet1')
    df2 = pd.read_excel(file2)

    SKIP_TYPES = ['仓储费', '退货仓储费', 'RMA', '退货resend出库单', '充值', 'NonRma', '退单VAS', '增值服务',
                  '批量出库单', '入库单', 'ASN']

    # === 数据预处理 ===
    # 1. 重命名 df1 (图二) 的键列，确保与 df2 (图三) 一致
    if '货运单号' in df1.columns:
        df1.rename(columns={'货运单号': '尾程单号'}, inplace=True)

    # 2. 清理 df2，去除单据类型为空的行
    df2 = df2[df2['单据类型'].notna()]

    # === 分离数据 ===
    mask_need_merge = ~df2['单据类型'].isin(SKIP_TYPES)
    df2_to_merge = df2[mask_need_merge].copy()
    df2_skip = df2[~mask_need_merge].copy()

    print(f"数据统计:")
    print(f"总行数: {len(df2)}")
    print(f"需匹配行数: {len(df2_to_merge)}")
    print(f"跳过行数: {len(df2_skip)}")

    # === 第一步：基于【尾程单号】执行合并 ===
    df1_unique_tracking = df1.drop_duplicates(subset=['尾程单号'], keep='first')
    print(f"df1 (按尾程单号) 去重后有效行数: {len(df1_unique_tracking)}")

    if len(df2_to_merge) > 0:
        result_merge = df2_to_merge.merge(
            df1_unique_tracking[['尾程单号', '交易编号', '店铺名', '平台']],
            on='尾程单号',
            how='left'
        )
    else:
        result_merge = pd.DataFrame(columns=list(df2_to_merge.columns) + ['交易编号', '店铺名', '平台'])

    # 定义需要填充的列
    cols_to_fill = ['交易编号', '店铺名', '平台']

    # === 第二步：基于【卖家订单编号】补全缺失值 ===
    has_seller_id = result_merge['卖家订单编号'].notna() & (result_merge['卖家订单编号'].astype(str).str.strip() != '')
    is_missing_info = result_merge['交易编号'].isna()
    mask_secondary = is_missing_info & has_seller_id

    if mask_secondary.any():
        print(f"发现 {mask_secondary.sum()} 行首次匹配缺失，尝试通过【卖家订单编号】二次补全...")
        df_missing_part = result_merge.loc[mask_secondary].copy()

        if '订单编号' in df1.columns:
            df1_unique_order = df1.drop_duplicates(subset=['订单编号'], keep='first')
            df_filled = df_missing_part.merge(
                df1_unique_order[['订单编号', '交易编号', '店铺名', '平台']],
                left_on='卖家订单编号',
                right_on='订单编号',
                how='left',
                suffixes=('', '_new')
            )
            for col in cols_to_fill:
                new_col = f"{col}_new"
                if new_col in df_filled.columns:
                    result_merge.loc[mask_secondary, col] = df_filled[new_col].values
            print("二次补全完成。")
        else:
            print("警告: df1 中未找到 '订单编号' 列。")

    # === 第三步：基于【eBay订单编号】补全剩余缺失值 (新增逻辑) ===
    # 1. 重新筛选：此时只关注经过前两步后，交易编号仍然为空，且 eBay订单编号不为空的行
    has_ebay_id = result_merge['eBay订单编号'].notna() & (result_merge['eBay订单编号'].astype(str).str.strip() != '')
    # 再次检查是否仍缺失信息 (防止前两步已经补全的情况)
    is_still_missing = result_merge['交易编号'].isna()

    mask_tertiary = is_still_missing & has_ebay_id

    if mask_tertiary.any():
        count_tertiary = mask_tertiary.sum()
        print(f"发现 {count_tertiary} 行前两次匹配仍缺失，尝试通过【eBay订单编号】三次补全...")

        # 提取需要补全的子集
        df_missing_tertiary = result_merge.loc[mask_tertiary].copy()

        # 准备用于三次匹配的 df1 数据 (基于交易编号去重)
        # 注意：这里是用图三的 'eBay订单编号' 去匹配图二的 '交易编号'
        if '交易编号' in df1.columns:
            df1_unique_trans = df1.drop_duplicates(subset=['交易编号'], keep='first')

            # 执行三次合并
            df_filled_tertiary = df_missing_tertiary.merge(
                df1_unique_trans[['交易编号', '店铺名', '平台']],  # 这里不需要再取交易编号列来覆盖，因为key就是它，但为了取店铺和平台需要保留
                left_on='eBay订单编号',
                right_on='交易编号',
                how='left',
                suffixes=('', '_ebay')
            )

            # 回填数据
            # 注意：这次匹配的关键字本身就是 '交易编号'，所以 '交易编号' 列也会从 _ebay 后缀列回填
            target_cols = ['交易编号', '店铺名', '平台']
            for col in target_cols:
                new_col_name = f"{col}_ebay"
                if new_col_name in df_filled_tertiary.columns:
                    result_merge.loc[mask_tertiary, col] = df_filled_tertiary[new_col_name].values

            print("三次补全完成。")
        else:
            print("警告: df1 中未找到 '交易编号' 列，无法进行三次补全。")
    else:
        print("无需三次补全 (没有剩余缺失值或没有可用的 eBay 订单编号)。")

    # === 处理跳过的部分 ===
    for col in ['交易编号', '店铺名', '平台']:
        df2_skip[col] = np.nan

    # === 合并结果并恢复顺序 ===
    result = pd.concat([result_merge, df2_skip], ignore_index=False)
    result = result.sort_index().reset_index(drop=True)

    # === 重命名列 ===
    result.rename(columns={
        '交易编号': '订单号',
        '店铺名': '店铺',
        '平台': '平台'
    }, inplace=True)

    print("\n最终结果前5行预览:")
    print(result.head())

    # 1. 找出最终 '订单号' 仍然为空的行
    final_missing_mask = result['订单号'].isna()

    missing_tracking_list = []
    missing_index_list = []

    if final_missing_mask.any():
        # 获取这些行的子集
        df_final_missing = result.loc[final_missing_mask]

        print(f"\n⚠ 警告：经过三级匹配后，仍有 {len(df_final_missing)} 行数据缺失订单信息。")
        print("正在筛选有效的【尾程单号】及对应行位置 (自动跳过尾程单号为空的行)...")

        # 2. 筛选条件：'尾程单号' 不为空 且 不是纯空格
        valid_tracking_mask = df_final_missing['尾程单号'].notna() & \
                              (df_final_missing['尾程单号'].astype(str).str.strip() != '')

        # 3. 提取数据
        # 提取单号列表
        missing_tracking_list = df_final_missing.loc[valid_tracking_mask, '流水号/单据号'].tolist()

        # 提取对应的索引列表 (result 表的 index)
        # df_final_missing.loc[valid_tracking_mask].index 获取的是在 result 表中的真实索引
        missing_index_list = df_final_missing.loc[valid_tracking_mask].index.tolist()

        skipped_count = len(df_final_missing) - len(missing_tracking_list)
        a = []
        for i in missing_index_list:
            i = i + 2
            a.append(i)

        print("-" * 60)
        if skipped_count > 0:
            print(f"已跳过 {skipped_count} 行 (因 '尾程单号' 单元格为空)。")

        print(f" 最终提取到 {len(missing_tracking_list)} 条有效缺失记录：")
        print("-" * 60)

        print(" 缺失的【尾程单号】列表:")
        print(missing_tracking_list)

        print("\n 对应的【行位置索引】列表 (Python Index, 从0开始):")
        print(a)

        print("\n 提示: 如果您需要在 Excel 中定位，请将上述索引值 + 2 (假设第一行是标题行，Excel行号从1开始)。")
        print("-" * 60)
    else:
        print("\n 恭喜！所有需匹配的数据均已成功补充，无缺失值。")

    # === 保存到新的 Excel 文件 ===
    result.to_excel(path, index=False)

    print(" 处理完成！结果已保存至：", path)
    return missing_tracking_list

merge(
    r"C:\Users\Admin\Desktop\马帮合并_2026-03\马帮合并表.xlsx",
    r"C:\Users\Admin\Desktop\物流数据下载\橙联\橙联合并的表.xlsx",
    r"C:\Users\Admin\Desktop\橙联合并.xlsx",
)



