import os
import re
import openpyxl
from openpyxl.utils import get_column_letter

DESKTOP = r"C:\Users\Admin\Desktop"
FIELD_TABLE = r"C:\Users\Admin\Desktop\支付宝备注对应关系字段表.xlsx"
SRC = r"C:\Users\Admin\Desktop\裕品禧\账务动账\账务动账2026-07.xlsx"
OUT = DESKTOP + r"\2026.7裕品禧店全托管支付宝OK.xlsx"


def extract_field(b):

    if b is None:
        return "(备注为空)"
    s = str(b).strip()
    if not s:
        return "(备注为空)"
    seg = s.split("\t", 1)[0].strip()
    if not seg:
        return "(备注为空)"
    seg = re.sub(r"\d{6,}.*$", "", seg).strip()
    seg = seg.rstrip(":： ").strip()
    return seg if seg else "(备注为空)"


def build_field_map(field_table):
    """字段表: 备注字段 -> 备注1 (同字段取首条)"""
    wb = openpyxl.load_workbook(field_table, read_only=True, data_only=True)
    ws = wb["对应关系明细"]
    header = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
    ci = {h: i for i, h in enumerate(header)}
    ib1, ifield = ci["备注1"], ci["备注字段"]
    m = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        b1 = row[ib1]
        field = row[ifield]
        if field is None:
            continue
        key = str(field).strip()
        if key not in m:
            m[key] = b1
    wb.close()
    return m


def main(field_table=FIELD_TABLE, src=SRC, out=OUT):
    print("读取字段表映射...")
    fmap = build_field_map(field_table)
    print(f"  字段->备注1 映射 {len(fmap)} 条")

    print("打开待匹配表(保留原始数据)...")
    wb = openpyxl.load_workbook(src)
    ws = wb["Sheet1"]
    header = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
    if "备注" not in header:
        raise ValueError("找不到'备注'列")
    c_bz = header.index("备注") + 1

    # 新增'备注1'列: 优先复用表头中已有的空列(原备注1位置), 否则追加到末尾
    none_idx = None
    for i, h in enumerate(header):
        if h is None:
            none_idx = i + 1
            break
    if none_idx:
        c_b1 = none_idx
        ws.cell(1, c_b1, "备注1")
    else:
        c_b1 = ws.max_column + 1
        ws.cell(1, c_b1, "备注1")

    max_row = ws.max_row
    total = max_row - 1
    print(f"开始匹配: {total} 行, 备注1列={get_column_letter(c_b1)}(第{c_b1}列)")

    src_vals = []
    for row in ws.iter_rows(min_row=2, max_row=max_row, values_only=True):
        src_vals.append(row[c_bz - 1])

    matched = empty = 0
    for i, b in enumerate(src_vals):
        r = i + 2
        field = extract_field(b)
        b1 = fmap.get(field, "")
        if b1:
            matched += 1
        else:
            empty += 1
        ws.cell(r, c_b1, b1)
        if (i + 1) % 20000 == 0:
            print(f"  已处理 {i+1}/{total} 行")

    print(f"匹配完成: {total} 行 | 匹配成功 {matched} | 留空 {empty}")
    print(f"保存到: {out} ...")
    wb.save(out)
    wb.close()
    print("保存完成")
    print(f"\n匹配率: {matched/total*100:.2f}% ({matched}/{total})")
    return out


if __name__ == "__main__":
    main()
