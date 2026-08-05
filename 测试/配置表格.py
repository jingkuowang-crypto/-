import pandas as pd
import os


def parse_data(path, new_path, country):
    """解析需要循环表格的数据"""
    cols = ['商品编码', '商品ID', '商品地址', '商品模式', '活动备注', '国家', '价格', '运费']

    # 判断需要保存的文件地址是否已经有文件了
    if os.path.exists(new_path):
        # 文件存在
        new_df = pd.read_excel(new_path)
        # 获取已存在文件表头，判断是否符合条件，避免其他文件干扰
        new_cols = new_df.columns.tolist()
        if list(set(cols) - set(new_cols)).__len__() > 0:
            # 说明不符合标准表头,该表格需重新创建
            new_df = pd.DataFrame(columns=cols)
    else:
        # 文件不存在,重新创建表格
        new_df = pd.DataFrame(columns=cols)
    new_df['商品ID'] = new_df['商品ID'].astype(str)

    df = pd.read_excel(path, sheet_name="测试链接")
    df = df.fillna("")
    data_list = []
    # 循环需要抓取的表格的每一行，去新表格里判断是否抓过了
    for i, row in df.iterrows():
        row_dic = row.to_dict()
        if new_df[(new_df['商品ID'] == row_dic['商品ID']) & (new_df['国家'] == country)].__len__() > 0:
                # 说明新表格已经有该数据了，不需要再次爬取，跳过
            continue
        # 走到这说明if条件不成立，可以放到列表里
        data_list.append(row_dic)
    # 无论新表是刚创建的还是已经就有的，把新生成的对象重新保存到本地，算做新表已经创建了
    new_df.to_excel(new_path, index=False)
    return data_list


print(parse_data(
    r"\\Ds220\影刀开发组\影刀开发\速卖通\商品价格\测试商品.xlsx",
    r"C:\Users\Admin\Desktop\99.xlsx",
    '德国'
))
