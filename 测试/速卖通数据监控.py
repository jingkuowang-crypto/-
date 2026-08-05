import pandas as pd
import numpy as np

def monitoring(old_path,new_path,price,ranking,inventory,save_table):

    file1 = old_path
    file2 = new_path

    df_old = pd.read_excel(file1, header=0)
    df_new = pd.read_excel(file2, header=0)

    df_old.columns = df_old.columns.str.strip()
    df_new.columns = df_new.columns.str.strip()

    cols_old = ['库存SKU', '商品地址', '180天销量', '7天销量', '日常价格']
    cols_new = ['库存SKU', '商品地址', '180天销量', '7天销量', '日常价格']
    df_old = df_old[cols_old].copy()
    df_new = df_new[cols_new].copy()

    df_old.rename(columns={
        '180天销量': '前一次180天销量',
        '7天销量': '前一次7天销量',
        '日常价格': '前一次日常价格',
    }, inplace=True)

    df_new.rename(columns={
        '180天销量': '当前180天销量',      # 用于判断状态
        '7天销量': '当前7天销量',
        '日常价格': '当前日常价格',
    }, inplace=True)

    # ✅ 清理字符串并判断
    df_new['当前180天销量'] = df_new['当前180天销量'].astype(str).str.strip()

    # ✅ 状态：下架
    df_new['状态'] = np.where(df_new['当前180天销量'] == '商品暂未收录', '商品暂未收录', '')



    # 转为数值
    for col in ['前一次180天销量', '前一次7天销量', '前一次日常价格']:
        df_old[col] = pd.to_numeric(df_old[col], errors='coerce')
    for col in ['当前180天销量', '当前7天销量', '当前日常价格']:
        df_new[col] = pd.to_numeric(df_new[col], errors='coerce')



    # 合并
    merged = pd.merge(df_old, df_new, on=['库存SKU', '商品地址'], how='inner')


    # 计算数值型变化率（用于判断）
    merged['180天销量变化'] = merged['当前180天销量'] - merged['前一次180天销量']


    # 格式化为百分比字符串（用于显示）

    # 计算7天销量变化：如果前一次为空，则用当前销量；否则做差
    merged['7天销量变化'] = np.where(
        merged['前一次7天销量'].isna(),  # 条件：前一次为空
        merged['当前7天销量'],  # 真：返回当前销量
        merged['当前7天销量'] - merged['前一次7天销量']  # 假：返回差值
    )
    merged['日常价格变化'] = merged['当前日常价格'] - merged['前一次日常价格']



    #  构建筛选条件（阈值）
    price_changed = abs(merged['180天销量变化']) >= price      # ≥5%
    rank_changed = abs(merged['7天销量变化']) >= ranking         # ≥500
    stock_changed = abs(merged['日常价格变化']) >= inventory      # ≥5
    status_down = merged['状态'] == '商品暂未收录'

    # 合并所有条件（满足任一即保留）
    mask = (
            price_changed |
            rank_changed |
            stock_changed |
            status_down
    )

    # 筛选结果
    result = merged[mask].copy()

    # 选择输出列
    output_columns = [
        '库存SKU', '商品地址',
        '前一次180天销量', '当前180天销量', '180天销量变化',
        '前一次7天销量', '当前7天销量', '7天销量变化',
        '前一次日常价格', '当前日常价格', '日常价格变化',
        '状态'
    ]

    result = result[output_columns]

    # 保存
    result.to_excel(save_table, index=False, na_rep='')

    print(f"✅ 筛选完成！共 {len(result)} 条商品满足变化阈值，已保存为 {save_table}")


if __name__ == '__main__':
    monitoring(
        r"C:\Users\Admin\Desktop\测试.xlsx",
        r"C:\Users\Admin\Desktop\测试2.xlsx",
        0.02,
        500,
        5,
        r"C:\Users\Admin\Desktop\最新的表.xlsx"
    )

