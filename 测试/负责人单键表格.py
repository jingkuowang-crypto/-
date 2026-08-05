import pandas as pd
import os

def split_and_save_fixed():
    # ================= 配置区域 =================
    # 图一数据源
    input_file = r'C:\Users\Admin\Desktop\2026.3月-景阔-1.xlsx'
    # 图二路径列表（包含完整网络路径的那个表）
    path_mapping_file = r'C:\Users\Admin\Desktop\景阔.xlsx'

    new_folder_name = "2026_04_销售数据"
    # ============================================

    print("🚀 正在读取数据...")

    # 1. 读取数据
    df = pd.read_excel(input_file)
    # 读取图二的路径列表（假设在第一列）
    path_df = pd.read_excel(path_mapping_file, header=None)
    root_paths = path_df[0].astype(str).str.strip().tolist()

    # 2. 【关键修改】按 "负责人" 和 "对应路径" 双重分组
    # 这样 "黎展" 在 "亚马逊" 的数据 和 "黎展" 在 "速卖通" 的数据就会被分开处理
    grouped = df.groupby(['负责人', '对应路径'])

    print(f"共发现 {len(grouped)} 个不同的 (负责人+路径) 组合，开始生成文件...")

    for (person_name, path_name), group_df in grouped:
        # path_name 此时已经是具体的 "财务部-xxx" 了

        # 3. 在图二列表中查找匹配的根路径
        # 逻辑：看图二的哪个路径包含了图一的 path_name
        found_root = None
        for root in root_paths:
            if path_name in root:
                found_root = root
                break

        if not found_root:
            print(f"⚠️ 警告: 未在图二列表中找到路径 [{path_name}]，已跳过。")
            continue

        # 4. 创建目标文件夹
        final_folder = os.path.join(found_root, new_folder_name)
        if not os.path.exists(final_folder):
            os.makedirs(final_folder)

        # 5. 保存文件
        # 文件名建议加上路径名，防止同一个负责人在同一个文件夹下有重名文件被覆盖
        safe_path_name = "".join(c for c in path_name if c.isalnum() or c in (' ', '_', '-'))
        output_filename = f"{safe_path_name}.xlsx"
        output_path = os.path.join(final_folder, output_filename)

        try:
            group_df.to_excel(output_path, index=False)
            print(f"✅ 成功: {output_path}")
        except Exception as e:
            print(f"❌ 保存失败: {e}")

    print("🎉 全部处理完成！")

if __name__ == '__main__':
    split_and_save_fixed()