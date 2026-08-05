import pandas as pd

def classification(path):
    try:
        # 读取Excel文件
        print("正在读取文件...")
        df = pd.read_excel(path)

        # 检查必需列是否存在，防止报错
        required_cols = ['钱包', '尾程单号', '单据类型']
        for col in required_cols:
            if col not in df.columns:
                raise ValueError(f"错误：表格中缺少必需的列 '{col}'，请检查表头名称是否正确。")

        # ---------------- 第一步：处理 '备注' 列 (基于你原有的逻辑) ----------------

        # 定义列名 (如果你想用 '备注1'，请在这里修改)
        col_note = '备注1'

        # 如果列已存在，先清空或跳过插入；如果不存在则插入到 '钱包' 右侧
        if col_note not in df.columns:
            wallet_col_index = df.columns.get_loc('钱包')
            df.insert(wallet_col_index + 1, col_note, '')
            print(f"已新建列：{col_note}")
        else:
            print(f"列 '{col_note}' 已存在，将重置内容。")
            df[col_note] = ''

        # 筛选条件：'尾程单号' 为空 (包括 NaN 和 空字符串)
        # 使用 .astype(str).str.strip() 更稳健地处理可能存在的空格
        mask_empty_tracking = df['尾程单号'].isna() | (df['尾程单号'].astype(str).str.strip() == '')

        # 填充逻辑
        df.loc[mask_empty_tracking, col_note] = '分摊'
        # 剩余的空值填充为 '自发货订单'
        df.loc[df[col_note] == '', col_note] = '自发货订单'

        print(f"'{col_note}' 列处理完成。")

        # ---------------- 第二步：新增 '备注2' 列并根据 '单据类型' 填充 ----------------

        col_note2 = '备注2'
        col_type = '单据类型'

        # 1. 在 '备注' 列右侧插入 '备注2'
        # 获取 '备注' 列的最新位置
        note_col_index = df.columns.get_loc(col_note)

        if col_note2 not in df.columns:
            df.insert(note_col_index + 1, col_note2, '')
            print(f"已新建列：{col_note2} (位于 {col_note} 右侧)")
        else:
            print(f"列 '{col_note2}' 已存在，将重置内容。")
            df[col_note2] = ''

        # 2. 确保 '单据类型' 是字符串类型，防止数字格式导致匹配失败
        df[col_type] = df[col_type].astype(str)

        # 3. 定义筛选条件 (使用 str.contains 进行模糊匹配)
        # na=False 表示如果遇到空值，视为不匹配，而不是报错
        condition_warehouse = df[col_type].str.contains('仓储费', na=False)
        cond_has_return = df[col_type].str.contains('退货|退单', na=False, regex=True)
        cond_no_return_warehouse = ~df[col_type].str.contains('退货仓储费', na=False)
        cond_return_fee = cond_has_return & cond_no_return_warehouse
        condition_recharge = df[col_type].str.contains('充值', na=False)

        # 4. 自发货物流分摊：
        # 逻辑：不满足以上任何条件 (即剩下的数据) 且 (不包含 '出库单')
        # 先计算“不满足以上任何条件”的掩码
        cond_others = ~(condition_warehouse | cond_return_fee | condition_recharge)
        # 再计算“不包含出库单”的掩码
        cond_no_outbound = (df[col_type] != '出库单')
        # 最终条件
        cond_default = cond_others & cond_no_outbound

        # --- 执行填充 ---

        # 初始化列为空 (或者你可以先填默认值，这里为了逻辑清晰，我们按优先级赋值)
        df[col_note2] = ''

        # 按优先级赋值 (后面的不会覆盖前面的，因为条件是互斥的，或者我们可以直接赋值)
        df.loc[condition_warehouse, col_note2] = '仓储费'
        df.loc[cond_return_fee, col_note2] = '退货费'
        df.loc[condition_recharge, col_note2] = '充值'
        df.loc[cond_default, col_note2] = '自发货物流分摊'

        print(f"'{col_note2}' 列处理完成。")

        # ---------------- 第三步：保存结果 ----------------
        df.to_excel(path, index=False)


    except Exception as e:
        print(f" 发生错误: {e}")
        # 打印详细错误 traceback 以便调试
        import traceback

        traceback.print_exc()