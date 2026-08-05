import pandas as pd
import numpy as np

def monitoring(old_path,new_path,price,ranking,inventory,save_table):

    file1 = old_path
    file2 = new_path

    df_old = pd.read_excel(file1, header=0)
    df_new = pd.read_excel(file2, header=0)

    df_old.columns = df_old.columns.str.strip()
    df_new.columns = df_new.columns.str.strip()

    cols_old = ['商品编码', '商品地址', '现价', '小类排名', '库存数量', '配送方式']
    cols_new = ['商品编码', '商品地址', '原价', '现价', '小类排名', '库存数量', '配送方式']
    df_old = df_old[cols_old].copy()
    df_new = df_new[cols_new].copy()

    df_old.rename(columns={
        '现价': '前一次价格',
        '小类排名': '前一次小类排名',
        '库存数量': '前一次库存数量',
        '配送方式': '前一次配送方式'
    }, inplace=True)

    df_new.rename(columns={
        '原价': '当前原价原始',      # 用于判断状态
        '现价': '当前价格',
        '小类排名': '当前小类排名',
        '库存数量': '当前库存数量',
        '配送方式': '当前配送方式'
    }, inplace=True)

    # ✅ 清理字符串并判断
    df_new['当前原价原始'] = df_new['当前原价原始'].astype(str).str.strip()

    # ✅ 状态：下架
    df_new['状态'] = np.where(df_new['当前原价原始'] == '下架', '下架', '')

    # ✅ 库存状态：库存为0
    df_new['库存状态'] = np.where(df_new['当前原价原始'] == '库存为0','库为0','')

    # 转为数值
    for col in ['前一次价格', '前一次小类排名', '前一次库存数量']:
        df_old[col] = pd.to_numeric(df_old[col], errors='coerce')
    for col in ['当前价格', '当前小类排名', '当前库存数量']:
        df_new[col] = pd.to_numeric(df_new[col], errors='coerce')

    # 库存无数据 → 0
    df_old['前一次库存数量'] = df_old['前一次库存数量'].fillna(0).astype(int)
    df_new['当前库存数量'] = df_new['当前库存数量'].fillna(0).astype(int)

    # 合并
    merged = pd.merge(df_old, df_new, on=['商品编码', '商品地址'], how='inner')

    # 计算数值型变化率（用于判断）
    merged['变化率_num'] = np.where(
        merged['前一次价格'].isna() | merged['当前价格'].isna() |
        (merged['前一次价格'] == merged['当前价格']) |
        (merged['前一次价格'] == 0),  # 防止除零
        0.0,
        (merged['当前价格'] - merged['前一次价格']) / merged['前一次价格']
    )

    # 格式化为百分比字符串（用于显示）
    merged['变化率'] = merged['变化率_num'].apply(lambda x: f"{x:.0%}")

    # 其他指标
    merged['排名变化'] = merged['前一次小类排名'] - merged['当前小类排名']
    merged['库存数量变化'] = merged['当前库存数量'] - merged['前一次库存数量']

    # 清理配送方式列：NaN → ''
    merged['前一次配送方式'] = merged['前一次配送方式'].fillna('').astype(str).str.strip()
    merged['当前配送方式'] = merged['当前配送方式'].fillna('').astype(str).str.strip()

    # 计算配送方式变化
    condition = (
            (merged['前一次配送方式'] != '') &
            (merged['当前配送方式'] != '') &
            (merged['当前配送方式'] != merged['前一次配送方式'])
    )
    merged['配送方式变化'] = np.where(condition, '是', '')

    #  构建筛选条件（阈值）
    price_changed = abs(merged['变化率_num']) >= price      # ≥5%
    rank_changed = abs(merged['排名变化']) >= ranking         # ≥500
    stock_changed = abs(merged['库存数量变化']) >= inventory      # ≥5
    delivery_changed = merged['配送方式变化'] == '是'
    status_down = merged['状态'] == '下架'
    stock_status_zero = merged['库存状态'] == '库为0'

    # 合并所有条件（满足任一即保留）
    mask = (
            price_changed |
            rank_changed |
            stock_changed |
            delivery_changed |
            status_down |
            stock_status_zero
    )

    # 筛选结果
    result = merged[mask].copy()

    # 选择输出列
    output_columns = [
        '商品编码', '商品地址',
        '前一次价格', '当前价格', '变化率',
        '前一次小类排名', '当前小类排名', '排名变化',
        '前一次库存数量', '当前库存数量', '库存数量变化',
        '前一次配送方式', '当前配送方式', '配送方式变化',
        '状态','库存状态'
    ]

    result = result[output_columns]

    # 保存
    result.to_excel(save_table, index=False, na_rep='')

    print(f"✅ 筛选完成！共 {len(result)} 条商品满足变化阈值，已保存为 {save_table}")


if __name__ == '__main__':
    monitoring(
        r"C:\Users\Admin\Desktop\数据监控666.xlsx",
        r"C:\Users\Admin\Desktop\当前表格.xlsx",
        0.02,
        500,
        5,
        r"C:\Users\Admin\Desktop\最新的表.xlsx"
    )

