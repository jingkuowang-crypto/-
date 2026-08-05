import pandas as pd
import re



df = pd.read_csv(r"C:\Users\Admin\Desktop\物流数据下载\濠昶公司EDIS+2026-02\濠昶公司EDIS充值流水.csv")


pattern = r'ES\d+(?:UN|SX)\d+[NSX]?'


def extract_tracking_number(note):
    if pd.isna(note):
        return None
    match = re.search(pattern, str(note))
    return match.group(0) if match else None

df['运单号'] = df['备注'].apply(extract_tracking_number)


df.to_excel('output.xlsx', index=False, sheet_name='淙昶公司EDIS充值流水')

print("处理完成！运单号已提取到‘运单号’列。")