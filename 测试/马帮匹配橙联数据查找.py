import pandas as pd
import os


def fill_blank_cells_by_id(file_path, id_list, info_matrix, id_column_name='尾程单号'):
    """
    根据定位号，将信息填入原表格的空缺单元格中。
    修复了因重复ID导致的数据错乱问题，确保相同ID的所有记录都填充为相同的值。
    """

    # 1. 检查文件是否存在
    if not os.path.exists(file_path):
        print(f" 错误：文件 '{file_path}' 不存在！")
        return

    # 2. 准备新数据并处理重复ID - 保留每个ID的第一个对应值
    if len(id_list) != len(info_matrix):
        raise ValueError("定位列表与信息列表长度不一致！")

    # 创建唯一ID映射 - 每个ID只保留第一次出现的信息
    id_to_info = {}
    for i, current_id in enumerate(id_list):
        if current_id not in id_to_info:  # 只保留第一次出现的对应关系
            id_to_info[current_id] = info_matrix[i]

    # 创建新的唯一ID列表和信息矩阵
    unique_ids = list(id_to_info.keys())
    unique_info = list(id_to_info.values())

    print(f"原始ID数量: {len(id_list)}, 去重后ID数量: {len(unique_ids)}")

    df_new = pd.DataFrame({
        id_column_name: unique_ids,
        '订单号': [x[0] for x in unique_info],
        '店铺': [x[1] for x in unique_info],
        '平台': [x[2] for x in unique_info]
    })

    # 【重要】将所有匹配列强制转为字符串，并去除首尾空格，防止匹配失败
    df_new[id_column_name] = df_new[id_column_name].astype(str).str.strip()

    print(f" 准备写入的新数据行数: {len(df_new)}")

    # 3. 读取原表格
    try:
        # 读取时将匹配列强制设为字符串
        df_old = pd.read_excel(file_path, dtype={id_column_name: str})
        df_old[id_column_name] = df_old[id_column_name].astype(str).str.strip()
        print(f" 已读取原文件，总行数: {len(df_old)}")
    except Exception as e:
        print(f" 读取文件失败: {e}")
        return

    # 4. 确保原表包含目标列
    target_cols = ['订单号', '店铺', '平台']
    for col in target_cols:
        if col not in df_old.columns:
            print(f" 提示：原表中没有列 '{col}'，已自动创建。")
            df_old[col] = None

    # 5. 执行合并操作
    df_merged = pd.merge(
        df_old,
        df_new,
        on=id_column_name,
        how='left',
        suffixes=('', '_new')
    )

    # 6. 填充空值 - 只对原表中为空的单元格进行填充
    for col in target_cols:
        new_col_name = f"{col}_new"
        if new_col_name in df_merged.columns:
            # 对于原表中为空值的位置，使用新值填充
            mask_empty = df_merged[col].isna() | (df_merged[col] == '') | (df_merged[col] == 'nan') | (
                        df_merged[col] == 'None')
            df_merged.loc[mask_empty, col] = df_merged.loc[mask_empty, new_col_name]

            # 删除临时列
            df_merged.drop(columns=[new_col_name], inplace=True)

    # 7. 保存结果
    try:
        # 覆盖原文件 (index=False 防止写入行号)
        df_merged.to_excel(file_path, index=False)
        print(f" 成功！数据已回填至: {file_path}")
        print(" 提示：请打开 Excel 检查 '订单号'、'店铺'、'平台' 列，确认是否已填入数据。")

    except PermissionError:
        print(" 错误：文件正在被打开！请先关闭 Excel 文件后再运行代码。")
    except Exception as e:
        print(f" 保存失败: {e}")


# 使用您的数据
fill_blank_cells_by_id(
    r"C:\Users\Admin\Desktop\2026.4月美元橙联数据2222.xlsx",
    ['OCO2300950051622DE', 'OCO2300950051614DE', 'OCO2000956130195US', 'OCO2000956130187US', 'OCO2000956130202US',
     'OCO2000956056514US', 'OCO2000954473808US', 'OCO2000952873890US', 'OCO2000951936259US', 'OCO2000950071779US',
     'OCO2000950077022US', 'OCO2000950074277US', 'OCO2000948995020US', 'OCO2000948992259US', 'OCO1000946701049US',
     'OCO2000945100766US', 'OCO2000944101536US', 'OCO2000939648536US', 'OCO2000935521950US', 'OCO2000935556879US',
     'OCO2000934554232US', 'OCO2000934439612US', 'OCO2000934440555US', 'OCO2000931132443US', 'OCO2000930162376US',
     'OCO2000930159415US', 'OCO2000929417721US', 'OCO2000928024910US', 'OCO2000926853542US', 'OCO2000926853386US',
     'OCO2000926793666US', 'OCO2000928024928US', 'OCO2000904986272US', 'OCO2000974199485US', 'OCO2000974199485US',
     'OCO2000974199518US', 'OCO2000974199518US', 'OCO2000974199500US', 'OCO2000974199500US', 'OCO2000974199493US',
     'OCO2000974199493US', 'OCO1000959946292US', 'OCO1000959946292US', 'OCO1000959946292US'],
    [
        ["13-14403-53136", "TUDE", "ebay 海外仓"],
        ["13-14403-53136", "TUDE", "ebay 海外仓"],
        ["HC1536102410", "HCmotorku", "Shopify"],
        ["HC1536102410", "HCmotorku", "Shopify"],
        ["HC1536102410", "HCmotorku", "Shopify"],
        ["23-14413-40005", "USYS", "ebay"],
        ["17-14417-76473", "USSU", "ebay 海外仓"],
        ["114-1676164-4410605", "RE-us", "Amazon"],
        ["114-5601099-4093055", "RE-us", "Amazon"],
        ["SHMA-6595", "Mactions", "Shopify"],
        ["HC1536102390", "HCmotorku", "Shopify"],
        ["HC1536102388", "HCmotorku", "Shopify"],
        ["HC1536102379", "HCmotorku", "Shopify"],
        ["HC1536102378", "HCmotorku", "Shopify"],
        ["295585590501028956", "HC国际站", "阿里巴巴国际站"],
        ["21-14364-09856", "USYM", "ebay"],
        ["HC1536102370", "HCmotorku", "Shopify"],
        ["05-14369-41495", "USCO", "ebay 海外仓"],
        ["112-3346321-9852262", "RE-us", "Amazon"],
        ["HC1536102338", "HCmotorku", "Shopify"],
        ["26-14304-82501", "USYH", "ebay"],
        ["SHMA-6318", "Mactions", "Shopify"],
        ["HC1536102321", "HCmotorku", "Shopify"],
        ["17-14316-17363", "USSU", "ebay 海外仓"],
        ["HC1536102318", "HCmotorku", "Shopify"],
        ["SHMA-6264", "Mactions", "Shopify"],
        ["26-14290-16077", "USYH", "ebay"],
        ["HC1536102310", "HCmotorku", "Shopify"],
        ["SHMA-6219", "Mactions", "Shopify"],
        ["HC1536102309", "HCmotorku", "Shopify"],
        ["05-14308-97413", "USKU", "ebay"],
        ["HC1536102310", "HCmotorku", "Shopify"],
        ["Mike260124", "线下收款-外贸(停)", "Other"],
        ["PO-211-11597159567992970", "MESMOTOR（半托）", "TeMu半托管"],
        ["PO-211-11597159567992970", "MESMOTOR（半托）", "TeMu半托管"],
        ["PO-211-15275015404151592", "MESMOTOR（半托）", "TeMu半托管"],
        ["PO-211-15275015404151592", "MESMOTOR（半托）", "TeMu半托管"],
        ["PO-211-11334038231670634", "MESMOTOR（半托）", "TeMu半托管"],
        ["PO-211-11334038231670634", "MESMOTOR（半托）", "TeMu半托管"],
        ["PO-211-11310383667830713", "MESMOTOR（半托）", "TeMu半托管"],
        ["PO-211-11310383667830713", "MESMOTOR（半托）", "TeMu半托管"],
        ["在马帮系统不存在！", "", ""],
        ["在马帮系统不存在！", "", ""],
        ["在马帮系统不存在！", "", ""]
    ],
    "流水号/单据号"
)