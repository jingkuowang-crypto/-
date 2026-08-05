import pandas as pd

# 假设你的数据在 Excel 文件中，名为 'data.xlsx'，sheet 名为 '1月'
# 或者你可以直接读取 DataFrame，比如 df = pd.read_excel('your_file.xlsx', sheet_name='1月')

# 示例：从剪贴板读取（如果你是从 Excel 复制的）
# df = pd.read_clipboard()

# 这里假设你已经有一个 DataFrame 叫 df
# 列名注意：根据你的截图，“商品编码”列是 D 列，“订单号”是 E 列

# 确保列名正确（根据你的截图调整）
df = pd.read_excel(r"C:\Users\Admin\Desktop\11.xlsx", sheet_name='2月')  # 替换为你的文件路径和 sheet 名

# 检查列名是否匹配（可选调试）
print(df.columns)
df['订单号'] = df['订单号'].round().astype(int).astype(str)
# 1. 先转为支持空值的整数类型 (Int64)
df['商品ID'] = df['商品ID'].round().astype('Int64')

# 2. 再转为字符串，空值会自动变成 ' <NA> '，我们需要把它换成空字符串 ''
df['商品ID'] = df['商品ID'].astype(str).replace('<NA>', '')

# 关键列
order_col = '订单号'
item_code_col = '商品编码'

# 步骤1：按订单号分组
grouped = df.groupby(order_col)

# 创建一个新 DataFrame 存储结果
result_dfs = []

for order_id, group in grouped:
    # 获取该订单号下的所有商品编码（去重、忽略 NaN）
    codes = group[item_code_col].dropna().unique()

    if len(codes) == 0:
        # 全部为空，保留原样或跳过？这里选择保留
        result_dfs.append(group)
    elif len(codes) == 1:
        # 只有一个唯一商品编码 → 填充所有空值
        code_to_fill = codes[0]
        group[item_code_col] = group[item_code_col].fillna(code_to_fill)
        result_dfs.append(group)
    else:
        # 多个不同商品编码 → 删除整个订单号的所有行
        continue  # 不添加到结果中

# 合并所有保留的组
if result_dfs:
    result_df = pd.concat(result_dfs, ignore_index=True)
else:
    result_df = pd.DataFrame(columns=df.columns)

# 输出结果
print(result_df)

# 可选：保存回 Excel
result_df.to_excel('2月.xlsx', index=False)