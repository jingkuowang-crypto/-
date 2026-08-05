# -*- coding: utf-8 -*-
"""
按需求表 sku 回填 sku2：
1. 需求表 sku 清洗后，先匹配 SKU导出数据.xlsx 的 平台sku，返回 库存sku。
2. 第一步没有匹配到的行，再匹配表三的 MSKU，返回 本地SKU。
3. 需求表 sku 可重复；相同清洗结果会回填同一个匹配值。
4. 匹配表只取非空结果的第一条，防止一对多导致需求表行数膨胀。
"""

from pathlib import Path
import re
import shutil

import pandas as pd
from openpyxl import load_workbook


# ===== 文件路径 =====
DEMAND_FILE = Path(r"C:\Users\Admin\Desktop\2026.6月AMZ结算数据_已链接(1).xlsx")
TABLE2_FILE = Path(r"C:\Users\Admin\Desktop\znbzz.xlsx")
TABLE3_FILE = Path(r"C:\Users\Admin\Desktop\1109305BZHCF00LMMh178341282893852500451.xlsx")

OUTPUT_FILE = Path(
    r"C:\Users\Admin\Desktop\6月AMZ结算数据_sku2回填结果.xlsx"
)


def normalize_sku(value):
    """
    SKU 匹配规则：
    - 空值返回空字符串，不参与匹配。
    - 只保留英文和数字，去掉括号、横杠、空格、中文、标点等字符。
    - 英文统一转大写，避免大小写差异导致漏匹配。
    """
    if pd.isna(value):
        return ""

    text = str(value).strip()
    if text == "" or text.lower() in {"nan", "none", "nat"}:
        return ""

    return re.sub(r"[^A-Za-z0-9]", "", text).upper()


def is_non_empty(value):
    """判断返回值是否为非空，空字符串、nan、none 都视为空。"""
    if pd.isna(value):
        return False

    text = str(value).strip()
    return text != "" and text.lower() not in {"nan", "none", "nat"}


def build_first_match_map(df, key_col, value_col):
    """
    根据 key_col -> value_col 生成匹配字典：
    - key 按 normalize_sku 清洗。
    - value 必须非空。
    - 同一个 key 有多条数据时，保留 Excel 原始顺序中的第一条非空数据。
    """
    temp = df[[key_col, value_col]].copy()
    temp["_match_key"] = temp[key_col].map(normalize_sku)
    temp = temp[(temp["_match_key"] != "") & temp[value_col].map(is_non_empty)].copy()
    temp = temp.drop_duplicates(subset=["_match_key"], keep="first")
    return temp.set_index("_match_key")[value_col].to_dict()


def find_header_column(ws, header_name):
    """在第一行查找指定表头，返回 1-based 列号。"""
    for cell in ws[1]:
        if cell.value == header_name:
            return cell.column
    return None


def main():
    OUTPUT_FILE.parent.mkdir(parents=True, exist_ok=True)

    # 读取三个表。dtype=object 避免 SKU 被 pandas 自动转成数字。
    demand_df = pd.read_excel(DEMAND_FILE, sheet_name="Sheet1", dtype={"sku": object})
    table2_df = pd.read_excel(TABLE2_FILE, sheet_name="Sheet1", dtype={"平台sku": object, "库存sku": object})
    table3_df = pd.read_excel(TABLE3_FILE, sheet_name="mskulist", dtype={"MSKU": object, "本地SKU": object})

    required_demand_cols = {"sku", "sku2"}
    missing_demand_cols = required_demand_cols - set(demand_df.columns)
    if missing_demand_cols:
        raise ValueError(f"需求表缺少列：{sorted(missing_demand_cols)}")

    # 建立两个匹配字典：表二优先，表三补充。
    table2_map = build_first_match_map(table2_df, "平台sku", "库存sku")
    table3_map = build_first_match_map(table3_df, "MSKU", "本地SKU")

    demand_df["_match_key"] = demand_df["sku"].map(normalize_sku)

    # 第一步：用表二 平台sku -> 库存sku 回填。
    demand_df["_table2_result"] = demand_df["_match_key"].map(table2_map)

    # 第二步：只对第一步仍为空的行，用表三 MSKU -> 本地SKU 补充。
    demand_df["_table3_result"] = None
    need_table3 = ~demand_df["_table2_result"].map(is_non_empty)
    demand_df.loc[need_table3, "_table3_result"] = demand_df.loc[need_table3, "_match_key"].map(table3_map)

    # 最终 sku2：表二结果优先，表三结果补充，其余为空。
    demand_df["_final_sku2"] = demand_df["_table2_result"]
    fill_from_table3 = ~demand_df["_final_sku2"].map(is_non_empty) & demand_df["_table3_result"].map(is_non_empty)
    demand_df.loc[fill_from_table3, "_final_sku2"] = demand_df.loc[fill_from_table3, "_table3_result"]

    source_rows = len(demand_df)
    table2_hit_rows = int(demand_df["_table2_result"].map(is_non_empty).sum())
    table3_hit_rows = int(fill_from_table3.sum())
    final_hit_rows = int(demand_df["_final_sku2"].map(is_non_empty).sum())
    unmatched_rows = int(source_rows - final_hit_rows)

    # 复制原需求表到输出文件，再只更新 sku2 列，尽量保留原工作簿格式。
    shutil.copy2(DEMAND_FILE, OUTPUT_FILE)

    wb = load_workbook(OUTPUT_FILE)
    ws = wb["Sheet1"]

    sku2_col = find_header_column(ws, "sku2")
    if sku2_col is None:
        sku2_col = ws.max_column + 1
        ws.cell(row=1, column=sku2_col).value = "sku2"

    for excel_row, value in enumerate(demand_df["_final_sku2"], start=2):
        ws.cell(row=excel_row, column=sku2_col).value = "" if not is_non_empty(value) else str(value).strip()

    # 增加检查表，方便核对本次回填结果。
    if "匹配检查" in wb.sheetnames:
        del wb["匹配检查"]

    check_ws = wb.create_sheet("匹配检查")
    check_rows = [
        ["项目", "数量"],
        ["需求表行数", source_rows],
        ["需求表 sku 清洗后非空行数", int((demand_df["_match_key"] != "").sum())],
        ["表二可用匹配键数量", len(table2_map)],
        ["表三可用匹配键数量", len(table3_map)],
        ["表二回填行数", table2_hit_rows],
        ["表三补充回填行数", table3_hit_rows],
        ["最终 sku2 非空行数", final_hit_rows],
        ["最终 sku2 为空行数", unmatched_rows],
    ]

    for row in check_rows:
        check_ws.append(row)

    # 输出部分未匹配样例，便于后续排查。
    check_ws.append([])
    check_ws.append(["未匹配样例 sku", "清洗后匹配键"])
    unmatched_sample = demand_df[~demand_df["_final_sku2"].map(is_non_empty)][["sku", "_match_key"]].head(100)
    for _, row in unmatched_sample.iterrows():
        check_ws.append([row["sku"], row["_match_key"]])

    wb.save(OUTPUT_FILE)

    print(f"处理完成：{OUTPUT_FILE}")
    print(f"需求表行数：{source_rows}")
    print(f"表二回填行数：{table2_hit_rows}")
    print(f"表三补充回填行数：{table3_hit_rows}")
    print(f"最终 sku2 非空行数：{final_hit_rows}")
    print(f"最终 sku2 为空行数：{unmatched_rows}")


if __name__ == "__main__":
    main()
