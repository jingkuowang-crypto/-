import pandas as pd


def hc(file_path, output_path, dp):
    temp_df = pd.read_csv(file_path, header=None, encoding='gbk')
    header_row_index = 0

    for i, row in temp_df.iterrows():
        row_values = row.to_list()

        if '交易建立日期' in row_values and '發款編號' in row_values:
            header_row_index = i
            print(f"找到表头在第 {i} 行 (索引从0开始)")
            break

    df = pd.read_csv(file_path, skiprows=header_row_index, encoding='gbk')

    df['店铺'] = dp.replace('．', '.')

    cols_to_convert = [
        '淨額', '數量', '物品小計', '運費與處理費', '賣家收取的稅款',
        'eBay 收取的稅款', '賣家指定的增值稅稅率', '成交費 — 固定',
        '成交費 — 因類別而異', '規管營運費', '非常高「物品與說明不符」率的費用',
        '表現低於標準的費用', '跨國交易費', '交易總額'
    ]

    for col in cols_to_convert:
        if col in df.columns:

            df[col] = df[col].astype(str).str.strip().str.replace(',', '')
            df[col] = pd.to_numeric(df[col], errors='coerce')
        else:
            print(f"警告：列 '{col}' 未找到")

    # 5. 保存结果
    df.to_excel(output_path, index=False)
    print(f"处理完成：{output_path}")


# 调用
hc(
    r"C:\Users\Admin\Desktop\Transaction-May-05-2026-00_31_04-0700-11304508632.csv",
    r"C:\Users\Admin\Desktop\Transaction-May-05-2026-00_31_04-0700-11304508631.xlsx",
    "11"
)