import pandas as pd
import os


def data_dialysis(path):
    target_keywords = ['仓储费', '退货费', '自发货物流分摊']

    exclude_keywords = ['充值']

    # ---  数据清洗函数 ---
    def transformation_zero(value):
        if pd.isna(value):
            return 0.0
        s_val = str(value).strip()
        if s_val == '--' or s_val == '':
            return 0.0
        try:
            return float(s_val.replace(',', ''))
        except ValueError:
            return 0.0

    try:
        # ---  读取与预处理 ---
        df = pd.read_excel(path)

        # 清洗列名空格
        df.columns = df.columns.str.strip()

        # 检查必要列
        required_cols = ['钱包', '店铺', '平台', '合计', '备注2']
        missing_cols = [c for c in required_cols if c not in df.columns]
        if missing_cols:
            raise ValueError(f" 缺少必要列：{missing_cols}。\n当前可用列：{df.columns.tolist()}")

        # 清洗数值列
        df['合计'] = df['合计'].apply(transformation_zero)

        # 确保'备注2'是字符串类型，防止数字或空值导致匹配失败
        df['备注2'] = df['备注2'].astype(str).str.strip()

        # --- 任务一：明细占比分析 (保持不变) ---
        print(" 正在计算明细占比...")
        detail_df = df.groupby(['钱包', '店铺', '平台'], as_index=False)['合计'].sum()

        detail_df['币种总合计'] = detail_df.groupby('钱包')['合计'].transform('sum')
        detail_df['占比'] = detail_df.apply(
            lambda row: abs(row['合计']) / abs(row['币种总合计']) if row['币种总合计'] != 0 else 0.0,
            axis=1
        )
        detail_df['占比'] = detail_df['占比'].apply(lambda x: f"{x:.2%}")
        result_detail = detail_df[['钱包', '平台', '店铺', '合计', '占比']]

        # ---  任务二：基于【备注2】内容的透视分析 ---
        print(" 正在生成基于【备注2】的费用透视表...")

        # A 先执行完整透视：行=钱包，列=备注2的所有内容
        full_pivot = pd.pivot_table(
            data=df,
            index=['钱包'],
            columns='备注2',  # 关键点：列标签是'备注2'这一列
            values='合计',
            aggfunc='sum',
            fill_value=0,
            observed=True
        )

        # B. 筛选需要的列
        # 获取透视后的所有列名（即'备注2'里出现过的所有内容）
        all_columns = full_pivot.columns.tolist()

        selected_columns = []
        print(f"    【备注2】列共发现 {len(all_columns)} 种不同类型。")

        for col_name in all_columns:
            # 转成字符串处理，防止列名是数字
            col_str = str(col_name)

            # 1. 检查是否包含目标关键词 (只要包含其中一个即可)
            is_target = any(keyword in col_str for keyword in target_keywords)

            # 2. 检查是否包含排除关键词 (只要包含其中一个就剔除)
            is_excluded = any(exclude in col_str for exclude in exclude_keywords)

            if is_target and not is_excluded:
                selected_columns.append(col_name)
            elif is_target and is_excluded:
                print(f"    跳过列 '{col_name}' (命中排除规则：含'充值')")

        if not selected_columns:
            print(f"\n 警告：在【备注2】列中未找到包含 {target_keywords} 且不含 '充值' 的内容。")
            print(f"   当前【备注2】列的所有内容示例：{all_columns[:10]}...")  # 打印前10个示例
            result_pivot = result_detail
        else:
            print(f"    成功筛选出 {len(selected_columns)} 个列：{selected_columns}")

            # 只保留筛选后的列
            result_pivot = full_pivot[selected_columns].reset_index()
            result_pivot.columns.name = None  # 清除列索引名称

        # ---  结果输出 ---
        with pd.ExcelWriter(path, engine='openpyxl',mode='a') as writer:
            result_detail.to_excel(writer, sheet_name='明细占比分析', index=False)
            result_pivot.to_excel(writer, sheet_name='费用项透视', index=False)

        print(" 处理成功完成！")


    except Exception as e:
        print(f"\n 发生严重错误：{e}")
        import traceback
        traceback.print_exc()


# 运行
data_dialysis(r"C:\Users\Admin\Desktop\橙联_处理完成.xlsx")