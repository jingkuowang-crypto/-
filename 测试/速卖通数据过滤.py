import pandas as pd


def excel_():
    df = pd.read_excel(r'C:\Users\Administrator\Desktop\新建文件夹\SMT06对账表2025-12-24.xlsx')
    print("读取成功！")
    # df['付款时间'] = df['付款时间'].astype(str).str.replace('.', '/')
    # df['临时时间'] = pd.to_datetime(df['付款时间'], format='%m/%d/%Y %H:%M')
    df['临时时间'] = pd.to_datetime(df['付款时间'], infer_datetime_format=True)
    df['临时时间'] = df['临时时间'].dt.strftime('%Y-%m-%d %H:%M:%S')
    filtered_df = df[df['临时时间'].str.startswith('2025-11')]
    filtered_df['订单号'] = filtered_df['订单号'].astype(str)
    filtered_df['店铺'] ='STM06'
    filtered_df = filtered_df.drop(columns='临时时间')
    filtered_df.to_excel("SMT06对账表2025-12-24.xlsx", index=False)
    print("数据处理完成，已保存！")


if __name__ == "__main__":
    excel_()



