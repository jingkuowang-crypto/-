import pandas as pd

dtype_dict = {
    '订单号': str,
    '商品编码': str,
    '商品ID': str
}

df = pd.read_excel(
    r"C:\Users\Admin\Desktop\2026.6月AE销售额 - 亏本数据(1).xlsx",
    dtype=dtype_dict,
    keep_default_na=True
)

# 清理空值和前后空格
for col in ['订单号', '商品编码', '商品ID']:
    df[col] = df[col].fillna('').astype(str).str.strip()

# 去掉可能出现的 nan 字符串
for col in ['订单号', '商品编码', '商品ID']:
    df[col] = df[col].replace({'nan': '', 'NaN': '', 'None': ''})

# Step 1: 统计每个订单号下，非空商品编码的唯一值数量
code_unique_count = (
    df[df['商品编码'] != '']
    .groupby('订单号')['商品编码']
    .nunique()
)

# 找出商品编码不一致的订单号：同一订单号下存在多个不同商品编码
bad_order_ids = code_unique_count[code_unique_count > 1].index

# Step 2: 删除这些订单号的全部数据
df_result = df[~df['订单号'].isin(bad_order_ids)].copy()

# Step 3: 对剩余数据，获取每个订单号唯一的非空商品编码
code_fill_map = (
    df_result[df_result['商品编码'] != '']
    .drop_duplicates(subset=['订单号', '商品编码'])
    .set_index('订单号')['商品编码']
)

# 仅填充空商品编码
mask_code_empty = df_result['商品编码'] == ''
df_result.loc[mask_code_empty, '商品编码'] = (
    df_result.loc[mask_code_empty, '订单号']
    .map(code_fill_map)
    .fillna('')
)

# 如果你仍然需要按订单号填充商品ID，可以保留这一段
id_fill_map = (
    df_result[df_result['商品ID'] != '']
    .drop_duplicates(subset=['订单号', '商品ID'])
    .groupby('订单号')['商品ID']
    .first()
)

mask_id_empty = df_result['商品ID'] == ''
df_result.loc[mask_id_empty, '商品ID'] = (
    df_result.loc[mask_id_empty, '订单号']
    .map(id_fill_map)
    .fillna('')
)

# 移除可能残留的 ".0"
def clean_trailing_dot_zero(s):
    if isinstance(s, str) and s.endswith('.0'):
        try:
            f_val = float(s)
            if f_val == int(f_val):
                return str(int(f_val))
        except (ValueError, OverflowError):
            pass
    return s

df_result['商品ID'] = df_result['商品ID'].apply(clean_trailing_dot_zero)
df_result['商品编码'] = df_result['商品编码'].apply(clean_trailing_dot_zero)

# 保存结果
df_result.to_excel(r"C:\Users\Admin\Desktop\AE-2026.7月(1).xlsx", index=False)

print("处理完成！")
print(f"已删除商品编码不一致的订单号数量：{len(bad_order_ids)}")
print(f"已删除数据行数：{len(df) - len(df_result)}")