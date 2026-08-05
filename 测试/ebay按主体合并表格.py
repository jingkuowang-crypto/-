import pandas as pd


def hb(hb_file, new_film):
    # 定义需要转换的列名列表
    target_cols = [
        '淨額', '數量', '物品小計', '運費與處理費', '賣家收取的稅款',
        'eBay 收取的稅款', '賣家指定的增值稅稅率', '成交費 — 固定',
        '成交費 — 因類別而異', '規管營運費', '非常高「物品與說明不符」率的費用',
        '表現低於標準的費用', '跨國交易費', '交易總額'
    ]


    def convert_types(df, file_name):
        print(f"正在处理文件: {file_name}")

        try:
            df[target_cols] = df[target_cols].apply(lambda x: x.str.replace(',', ''))
            df[target_cols] = df[target_cols].apply(pd.to_numeric, errors='coerce')

            print(f" -> {file_name} 类型转换成功")

        except KeyError as e:
            print(f" -> 错误：在 {file_name} 中找不到列 {e}")
        except Exception as e:
            print(f" -> 错误：{file_name} 发生未知错误。详情: {e}")
        return df

    if len(hb_file) == 1:
        df = pd.read_excel(hb_file[0], dtype=str)
        df = convert_types(df, hb_file[0])  # 调用转换函数
        df.to_excel(new_film, index=False)

    else:
        # 读取并合并
        df_list = []
        for file in hb_file:
            df = pd.read_excel(file, dtype=str)
            df = convert_types(df, file)  # 调用转换函数
            df_list.append(df)

        # 合并所有 DataFrame（纵向堆叠）
        combined_df = pd.concat(df_list, ignore_index=True)

        # 保存结果
        combined_df.to_excel(new_film, index=False)


hb([r"C:\Users\Admin\Desktop\YS．US交易明细.xlsx",r"C:\Users\Admin\Desktop\YM．US交易明细.xlsx"],r"C:\Users\Admin\Desktop\交易明细.xlsx")