import pandas as pd

def transformation_zero(value):
    if str(value) == '--':
        return 0.0
    value = str(value).replace(',', '').strip()
    return float(value)


df = pd.read_excel(r'C:\Users\Admin\Desktop\HC\2026-02\CM．US交易明细.xlsx')
for col in ['運費與處理費', '物品小計','交易總額','成交費 — 固定','成交費 — 因類別而異','非常高「物品與說明不符」率的費用','跨國交易費','表現低於標準的費用','淨額']:
    df[col] = df[col].apply(transformation_zero)
pivot_df = pd.pivot_table(
    data=df,
    index=['類型', '說明'],          # 行标签（多级索引）
    values=['運費與處理費', '物品小計','交易總額','成交費 — 固定','成交費 — 因類別而異','非常高「物品與說明不符」率的費用','跨國交易費','表現低於標準的費用','淨額'],               # 要聚合的列
    aggfunc='sum'                   # 聚合函数：求和
)
pivot_df = pivot_df.reset_index()

total_row = pivot_df[['運費與處理費', '物品小計','交易總額','成交費 — 固定','成交費 — 因類別而異','非常高「物品與說明不符」率的費用','跨國交易費','表現低於標準的費用','淨額']].sum()
total_row['類型'] = '总计'
total_row['說明'] = ''  # 或 '-'、'合计' 等

# 将总计行追加到 DataFrame
pivot_with_total = pd.concat([pivot_df, total_row.to_frame().T], ignore_index=True)
pivot_with_total = pivot_with_total.rename(columns={"物品小計": "求和项:售价", "類型": "类型", "說明": "说明","運費與處理費":"运费","交易總額":" 交易金额","成交費 — 固定":"成交费 — 固定","成交費 — 因類別而異":" 成交费-因品类而异",
                                    "非常高「物品與說明不符」率的費用":" 成交费-其他","跨國交易費":"跨国交易费","表現低於標準的費用":"其他","淨額":" 结算金额（USD）"})
pivot_with_total.to_excel('a.xlsx', index=False)




