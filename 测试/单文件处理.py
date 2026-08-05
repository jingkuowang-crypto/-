import pandas as pd
import csv
def de(file_path,new_file):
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
    df.to_excel(new_file, index=False,)
    