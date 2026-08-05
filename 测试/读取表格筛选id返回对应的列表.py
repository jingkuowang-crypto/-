import pandas as pd
import re

def process_settlement_data(file_path):
    # 1. 读取Excel文件
    df = pd.read_excel(file_path)

    # 2. 定义日期解析函数，处理两种格式
    def parse_date_mixed_format(date_str):
        date_str = str(date_str).strip()

        # 检查是否是 DD.MM.YYYY 格式
        dd_mm_yyyy_match = re.match(r'^(\d{2})\.(\d{2})\.(\d{4})\s+', date_str)
        if dd_mm_yyyy_match:
            day, month, year = dd_mm_yyyy_match.groups()
            return f"{year}/{month}/{day}"

        # 检查是否是 YYYY/MM/DD 格式
        yyyy_mm_dd_match = re.match(r'^(\d{4})[/](\d{2})[/](\d{2})\s+', date_str)
        if yyyy_mm_dd_match:
            year, month, day = yyyy_mm_dd_match.groups()
            return f"{year}/{month}/{day}"

        # 如果都无法匹配，返回原始值
        return date_str

    # . 应用日期解析函数
    df['结算开始日期'] = df['结算开始日期'].apply(parse_date_mixed_format)

    # 3. 清洗金额
    df['金额'] = df['金额'].round(2)

    # 4. 获取所有唯一的主体值
    all_entities = df['主体'].unique().tolist()

    # 5. 检查是否包含'濠昶'并设置排序顺序
    if '濠昶' in all_entities:
        # 将'濠昶'放在第一位，其余按原顺序或字母顺序排列
        other_entities = [e for e in all_entities if e != '濠昶']
        sorted_entities = ['濠昶'] + sorted(other_entities)
    else:
        # 如果没有'濠昶'，按字母顺序排序
        sorted_entities = sorted(all_entities)
        print("警告：未找到主体'濠昶'")

    # 6. 创建结果字典
    result = {}

    # 7. 按指定顺序处理每个主体
    for entity in sorted_entities:
        entity_data = df[df['主体'] == entity]

        # 按settlement-id分组
        entity_dict = {}
        for settlement_id, group in entity_data.groupby('settlement-id'):
            records = group[['金额', '币种', '结算开始日期']].to_dict('records')
            entity_dict[settlement_id] = records

        result[entity] = entity_dict
    print(result.keys())
    return result


# 使用方法
result = process_settlement_data(r"C:\Users\Admin\Desktop\2025.07亚马逊广告费-RE.xlsx")

