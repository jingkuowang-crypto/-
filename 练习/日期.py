import pandas as pd

def fenlie(old_path, new_path):

    file_path = old_path

    df = pd.read_csv(file_path, sep='\t', encoding='utf-8', on_bad_lines='skip')
    print(f"成功读取数据，共 {df.shape[0]} 行，{df.shape[1]} 列。")

    df.columns = [f"{col}_{i}" if col in df.columns[:i] else col
                  for i, col in enumerate(df.columns)]

    df.to_excel(new_path, index=False)

fenlie(r"C:\Users\Admin\Desktop\613756020591.txt",r"C:\Users\Admin\Desktop\666.xlsx")
