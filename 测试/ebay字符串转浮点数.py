import pandas as pd


def hc(file_path, output_path, dp):
    # 1. 寻找表头行数 (针对 Excel 文件)
    # 我们先用 pandas 读取所有数据（不指定表头），用来探测哪一行是真正的表头
    # 注意：这里暂时不指定 header，让 pandas 把每一行都读进来
    temp_df = pd.read_excel(file_path, header=None)

    header_row_index = 0  # 记录表头所在的索引，默认为0

    # 遍历每一行数据，寻找包含 '交易建立日期' 和 '發款編號' 的行
    # iterrows() 会返回索引(i)和行数据(row)
    for i, row in temp_df.iterrows():
        # 将行数据转换为字符串列表进行检查
        row_values = row.astype(str).values

        # 检查这两个关键列名是否都在这一行里
        # 注意：因为我们要找的是表头文字，所以要确保 row 里的内容匹配
        if '交易建立日期' in row_values and '發款編號' in row_values:
            header_row_index = i
            print(f"找到表头在第 {i} 行 (索引从0开始)")
            break

    # 2. 正式读取 Excel
    # skiprows=header_row_index 表示跳过前 N 行，让第 N+1 行作为表头
    # 注意：pandas 的 skiprows 是跳过“行号”，header=0 是指使用第一行数据作为列名
    df = pd.read_excel(file_path, skiprows=header_row_index)

    # 3. 添加店铺列
    df['店铺'] = dp

    # 4. 数据类型转换 (复用之前的逻辑)
    # 定义需要转换的列
    cols_to_convert = [
        '淨額', '數量', '物品小計', '運費與處理費', '賣家收取的稅款',
        'eBay 收取的稅款', '賣家指定的增值稅稅率', '成交費 — 固定',
        '成交費 — 因類別而異', '規管營運費', '非常高「物品與說明不符」率的費用',
        '表現低於標準的費用', '跨國交易費', '交易總額'
    ]

    for col in cols_to_convert:
        if col in df.columns:
            # 清洗并转换
            df[col] = df[col].astype(str).str.strip().str.replace(',', '')
            df[col] = pd.to_numeric(df[col], errors='coerce')
        else:
            print(f"警告：列 '{col}' 未找到")

    # 5. 保存结果
    df.to_excel(output_path, index=False)
    print(f"处理完成：{output_path}")


# --- 调用 ---
hc(r"C:\Users\Admin\Desktop\YM．US交易明细.xlsx", 'output.xlsx', 'YS_US')