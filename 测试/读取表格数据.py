import pandas as pd


def process_forms(year1,path):
    df = pd.ExcelFile(path)
    sheet_names = df.sheet_names
    sheet = ''
    for item in sheet_names:
        if "销量分年对比" in item:
            sheet = item

    name = pd.read_excel(path, sheet_name=sheet)
    asin_value = name['ASIN'].iloc[1]
    if f'{int(year1)-2}年' in name.columns:
        column_data = name[f'{int(year1)-2}年'].tolist()
    else:
        column_data = []
        for i in range(12):
            column_data.append(None)
    if f'{int(year1)-1}年' in name.columns:
        column_data1 = name[f'{int(year1)-1}年'].tolist()
    else:
        column_data1 = []
        for i in range(12):
            column_data1.append(None)
    if f'{year1}年' in name.columns:
        column_data2 = name[f'{year1}年'].tolist()
    else:
        column_data2 = []
        for i in range(12):
            column_data2.append(None)
    list_a = [asin_value] + column_data + column_data1 + column_data2
    return list_a

if __name__ == '__main__':
    process_forms(
        2026,
        r"C:\Users\Admin\Desktop\临时数据\B00RW58NBE.xlsx"
    )