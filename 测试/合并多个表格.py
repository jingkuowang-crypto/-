import pandas as pd
import os


def hb(file_list, new_list):

    path = []
    folder_path = file_list  # 替换为你的文件夹路径
    for item in os.listdir(folder_path):
        full_path = os.path.join(folder_path, item)
        if os.path.isfile(full_path):  # 只保留文件
            path.append(full_path)

    dataframes = []

    for file_path in path:
        if not os.path.exists(file_path):
            print(f"⚠️ 文件不存在，跳过: {file_path}")
            continue

        try:
            df = pd.read_excel(file_path)
            df = df.astype(str)

            dataframes.append(df)
            print(f"✅ 已读取: {file_path}")
        except Exception as e:
            print(f"❌ 读取失败: {file_path}，错误: {e}")

    # 合并所有 DataFrame
    if dataframes:
        merged_df = pd.concat(dataframes, ignore_index=True)
        print(f"\n🎉 合并成功！总行数: {len(merged_df)}，总列数: {len(merged_df.columns)}")

        # 保存结果
        output_file = new_list
        merged_df.to_excel(output_file, index=False)
        print(f"💾 已保存至: {output_file}")
    else:
        print("❌ 没有有效数据可合并。")


hb(r"C:\Users\Admin\Desktop\新建文件夹 (2)","znbzz.xlsx")


