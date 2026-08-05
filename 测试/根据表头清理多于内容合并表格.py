import pandas as pd
import csv


def hb(file_list):
    file_paths = [file_list]
    # 循环前定义一个空列表，用于装每个excel的df
    df_list = []
    for file_path in file_paths:
        # 默认第一行为表头，为0
        header = 0
        # 读取csv
        with open(file_path, 'r', encoding='utf-8') as f:
            # 以csv库转换
            csv_read = csv.reader(f)
            # 循环每一行，每一行是个列表，看看【时间】和【流水号】两个字段在不在这个列表，如果在，这行就是表头，header不需要加1，直接break退出循环
            for row in csv_read:
                if '时间' in row and '流水号' in row:
                    break
                header += 1
        # 正常读取即可
        df = pd.read_csv(file_path, skiprows=header)
        df_list.append(df)
    ad_all = pd.concat(df_list, ignore_index=True)
    ad_all.to_excel('合并表.xlsx', index=False)