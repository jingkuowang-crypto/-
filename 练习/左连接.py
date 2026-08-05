# -*- coding: utf-8 -*-
from decimal import Decimal, InvalidOperation
import re

import pandas as pd


file_4px = r"C:\Users\Admin\Desktop\递四方-CNY.xlsx"
file_mabang = r"C:\Users\Admin\Desktop\马帮合并_2026-05\马帮合并表.xlsx"


def clean_key(value):
    """清洗用于匹配的单号：空值不参与匹配，123.0 转成 123。"""
    if pd.isna(value):
        return pd.NA

    text = str(value).strip()
    if text == "" or text.lower() in {"nan", "none", "nat"}:
        return pd.NA

    if re.fullmatch(r"\d+\.0", text):
        return text[:-2]

    return text


def clean_identifier(value):
    """清洗客户单号，避免写回 Excel 后出现 .0 或科学计数法文本。"""
    if pd.isna(value):
        return ""

    text = str(value).strip()
    if text == "" or text.lower() in {"nan", "none", "nat"}:
        return ""

    if re.fullmatch(r"\d+\.0", text):
        return text[:-2]

    if re.fullmatch(r"[+-]?\d+(?:\.\d+)?[eE][+-]?\d+", text):
        try:
            decimal_value = Decimal(text)
            if decimal_value == decimal_value.to_integral_value():
                return format(decimal_value.quantize(Decimal(1)), "f")
        except InvalidOperation:
            pass

    return text


def join_unique(values):
    """同一个内部单号有多条马帮记录时，把不同值合并到同一个单元格。"""
    result = []

    for value in values:
        if pd.isna(value):
            continue

        text = str(value).strip()
        if text and text.lower() not in {"nan", "none", "nat"} and text not in result:
            result.append(text)

    return ",".join(result)


df1 = pd.read_excel(
    file_4px,
    sheet_name="账单明细",
    dtype={"客户单号": object, "4px单号": object},
)
df2 = pd.read_excel(file_mabang, dtype={"内部单号": object})

source_rows = len(df1)

# 如果之前已经跑过脚本，先删除旧的匹配结果列，避免重复生成同名列。
for col in ["交易编号", "店铺名", "平台"]:
    if col in df1.columns:
        df1 = df1.drop(columns=[col])

df1["客户单号"] = df1["客户单号"].map(clean_identifier)
df1["_merge_key"] = df1["4px单号"].map(clean_key)

df2_match = df2[["内部单号", "交易编号", "店铺名", "平台"]].copy()
df2_match["_merge_key"] = df2_match["内部单号"].map(clean_key)

# 关键修正：马帮内部单号为空的行不能参与 merge。
# 否则 pandas 会把空值和空值匹配，导致账单明细空 4px 单号的行被大量复制。
df2_match = df2_match[df2_match["_merge_key"].notna()].copy()

# 关键修正：同一个内部单号只保留一行匹配结果，防止一对多导致行数膨胀。
df2_match = (
    df2_match
    .groupby("_merge_key", as_index=False)
    .agg({
        "内部单号": "first",
        "交易编号": join_unique,
        "店铺名": join_unique,
        "平台": join_unique,
    })
)

df_life = pd.merge(
    df1,
    df2_match[["_merge_key", "内部单号", "交易编号", "店铺名", "平台"]],
    on="_merge_key",
    how="left",
    validate="many_to_one",
)

result = df_life.drop(columns=["_merge_key", "内部单号"])

if len(result) != source_rows:
    raise RuntimeError(f"合并后行数异常：原始 {source_rows} 行，结果 {len(result)} 行")

with pd.ExcelWriter(file_4px, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
    result.to_excel(writer, sheet_name="账单明细", index=False)

print(f"处理完成：原始 {source_rows} 行，写回 {len(result)} 行。")
