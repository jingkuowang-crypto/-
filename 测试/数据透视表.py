import pandas as pd

# 1. 读取数据
df = pd.read_excel(r"C:\Users\Admin\Desktop\AU.AU.xlsx", sheet_name="AU.AU")

# 2. 确保“訂單標籤”列存在（图二的行标签）
# 如果原始数据没有“訂單標籤”，你需要根据“類型”或其他列生成
# 假设你已有“自訂標籤”或可从“類型”判断，这里先假设有一列叫 "訂單標籤"
# 如果没有，请告诉我，我可以帮你创建！

# 如果没有“訂單標籤”，可以用“類型”代替（常见值如：Order, Refund, Other等）
if '訂單標籤' not in df.columns:
    df['訂單標籤'] = df['類型']  # 或者用其他逻辑

# 3. 定义要聚合的列（使用你提供的真实列名）
value_columns = [
    '物品小計',
    '運費與處理費',
    '交易總額',
    '成交費 — 固定',
    '成交費 — 因類別而異',
    '非常高「物品與說明不符」率的費用',
    '表現低於標準的費用',
    '跨國交易費',
    '淨額'
]

# 4. 将这些列转为数值（处理非数字内容）
for col in value_columns:
    if col in df.columns:
        df[col] = pd.to_numeric(df[col], errors='coerce')
    else:
        print(f"警告：列 '{col}' 不存在于数据中！")

# 5. 分组汇总（按“訂單標籤”）
group_col = '訂單標籤'
existing_cols = [col for col in value_columns if col in df.columns]
summary = df.groupby(group_col)[existing_cols].sum(numeric_only=True)

# 6. 添加总计行
summary.loc['总计'] = summary.sum()

# 7. 重命名列，匹配图二的显示名称
column_mapping_output = {
    '物品小計': '求和项:售价(账)',
    '運費與處理費': '求和项:运费(账)',
    '交易總額': '求和项:交易金额',
    '成交費 — 固定': '求和项:成交费-固定',
    '成交費 — 因類別而異': '求和项:成交费-因品类而异',
    '非常高「物品與說明不符」率的費用': '求和项:成交费-其他',  # 合并到“其他”
    '表現低於標準的費用': '求和项:成交费-其他2',            # 可选：单独或合并
    '跨國交易費': '求和项:跨国交易费',
    '淨額': '求和项:结算金额 (USD)'
}

# 合并两个“其他”成交费（如果需要）
if '非常高「物品與說明不符」率的費用' in summary.columns and '表現低於標準的費用' in summary.columns:
    summary['求和项:成交费-其他'] = (
        summary['非常高「物品與說明不符」率的費用'] +
        summary['表現低於標準的費用']
    )
    # 删除原始两列
    summary.drop(columns=[
        '非常高「物品與說明不符」率的費用',
        '表現低於標準的費用'
    ], inplace=True, errors='ignore')
else:
    # 如果只有一列，直接重命名
    if '非常高「物品與說明不符」率的費用' in summary.columns:
        summary.rename(columns={'非常高「物品與說明不符」率的費用': '求和项:成交费-其他'}, inplace=True)
    if '表現低於標準的費用' in summary.columns:
        summary.rename(columns={'表現低於標準的費用': '求和项:成交费-其他'}, inplace=True)

# 重命名其余列
summary.rename(columns={
    '物品小計': '求和项:售价(账)',
    '運費與處理費': '求和项:运费(账)',
    '交易總額': '求和项:交易金额',
    '成交費 — 固定': '求和项:成交费-固定',
    '成交費 — 因類別而異': '求和项:成交费-因品类而异',
    '跨國交易費': '求和项:跨国交易费',
    '淨額': '求和项:结算金额 (USD)'
}, inplace=True)

# 8. 重置索引，设置行标签
summary.index.name = '行标签'
summary.reset_index(inplace=True)

# 9. 导出到 Excel
summary.to_excel('eBay_透视表结果.xlsx', index=False)

print("✅ 透视表已生成并保存为 'eBay_透视表结果.xlsx'")