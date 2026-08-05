# -*- coding: utf-8 -*-
"""
P卡流水备注回填工具（修复版）
=============================
修复内容：
1. 跨 sheet 查找：当对应 sheet 里没找到时，再到表格2的所有 sheet 里查找
   （解决 "Payment to FOREST SHIPPING INTERNATIONAL LTD" 在濠昶贸易亚马逊P卡 sheet 有，
    但出现在香港德昇达P卡文件里导致漏匹配的问题）
2. 处理公式：备注列如果有 VLOOKUP 公式，匹配成功时覆盖为纯文本值
3. CSV 兼容：流水文件如果实际是 CSV（扩展名为 .xlsx 但内容为逗号分隔文本），
   自动识别并以 CSV 方式读取，处理完保存为真正的 xlsx 格式。

功能说明：
    1. 读取 "P卡字段.xlsx"（表格2），构建字段→备注映射。
    2. 遍历 "P卡流水-5月" 文件夹中的所有 Excel 文件（表格1）。
    3. 用表格1的 Description 列匹配表格2的字段列，回填备注。
    4. 匹配规则：精确匹配 > 前缀匹配 > 包含匹配（字段越长优先级越高）。
    5. 特殊规则：
       - "Maintenance fee, May 2026" 按 "Maintenance fee" 前缀匹配。
       - "Card charge (FACEBK *XXX)" 按 "Card charge (FACEBK)" 前缀匹配。
       - "Card charge (Google ADS...)" 按 "Card charge (Google)" 前缀匹配。

日期：2026-06-27
"""

import os
import re
import csv
import io
import shutil
import openpyxl
from datetime import datetime


# ============================================================
# 配置区域
# ============================================================

FIELD_FILE = r'C:\Users\Admin\Desktop\P卡字段.xlsx'
FLOW_FOLDER = r"C:\Users\Admin\Desktop\p"
BACKUP_BEFORE_MODIFY = True
BACKUP_SUFFIX = '_备份'
TARGET_SHEETS = None  # None = 处理所有含 Description 列的 sheet


# ============================================================
# 第一步：读取表格2，构建字段映射
# ============================================================

def load_field_mappings(field_file):
    """
    读取表格2，返回：
    - by_sheet: { sheet名: [ (字段, 备注), ... ] } 按sheet分组
    - global_pairs: 所有sheet合并的字段列表，按长度排序（用于跨sheet查找）

    :param field_file: 表格2路径
    :return: (by_sheet, global_pairs)
    """
    print(f'[1] 正在读取字段对照表：{os.path.basename(field_file)}')

    wb = openpyxl.load_workbook(field_file, read_only=True, data_only=True)
    by_sheet = {}
    global_pairs = []
    global_seen = set()  # 去重用

    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        pairs = []

        for row_idx, row in enumerate(ws.iter_rows(min_row=1, values_only=True), start=1):
            if row_idx == 1:
                continue  # 跳过表头

            if len(row) >= 2:
                field = row[0]
                remark = row[1]
                if field is not None and str(field).strip() and remark is not None and str(remark).strip():
                    f = str(field).strip()
                    r = str(remark).strip()
                    pairs.append((f, r))
                    # 添加到全局列表（去重）
                    if f not in global_seen:
                        global_seen.add(f)
                        global_pairs.append((f, r))

        # 按字段长度从长到短排序（长字段优先匹配）
        pairs.sort(key=lambda x: len(x[0]), reverse=True)
        by_sheet[sheet_name] = pairs
        print(f'    Sheet "{sheet_name}": {len(pairs)} 条字段映射')

    # 全局列表也按长度排序
    global_pairs.sort(key=lambda x: len(x[0]), reverse=True)
    print(f'    全局合计（去重后）：{len(global_pairs)} 条字段映射')

    wb.close()
    return by_sheet, global_pairs


# ============================================================
# 第二步：文件名映射到表格2的 sheet 名
# ============================================================

def match_file_to_sheet(filename, sheet_names):
    """
    根据表格1的文件名，找到表格2中对应的 sheet 名。

    文件名格式示例：
      "P卡-香港德昇达P卡2026.5月.xlsx"  →  sheet "香港德昇达P卡"
      "P卡-泉富遇亚马逊P卡（3585)2026.5月.xlsx"  →  sheet "泉富遇亚马逊P卡"
    """
    name = os.path.splitext(filename)[0]
    if name.startswith('P卡-'):
        name = name[3:]
    name = re.sub(r'\d{4}\.\d{1,2}月$', '', name)

    # 第一轮：精确匹配
    if name in sheet_names:
        return name

    # 第二轮：去掉末尾括号编号后匹配
    name_no_paren = re.sub(r'[（(][^）)]*[）)]$', '', name).strip()
    if name_no_paren in sheet_names:
        return name_no_paren

    # 第三轮：包含关系
    for sn in sheet_names:
        if sn in name or name in sn:
            return sn
    for sn in sheet_names:
        if sn in name_no_paren or name_no_paren in sn:
            return sn

    return None


# ============================================================
# 第三步：匹配逻辑
# ============================================================

def match_description(description, field_pairs):
    """
    用 Description 匹配字段列表，返回备注。

    匹配规则（按优先级，field_pairs 已按字段长度从长到短排序）：
    1. 精确匹配：Description == 字段
    2. 前缀匹配：Description 以字段开头（字段末尾 ')' 去除以兼容括号变体）
    3. 包含匹配：Description 中包含字段内容

    长字段优先，确保 "Card charge (FACEBK)" 优先于 "Card charge"。
    """
    if not description:
        return None

    desc = str(description).strip()
    if not desc:
        return None

    # 第1级：精确匹配
    for field, remark in field_pairs:
        if desc == field:
            return remark

    # 第2级：前缀匹配（字段末尾去掉 ')' 以兼容 "Card charge (FACEBK *XXX)"）
    for field, remark in field_pairs:
        field_stripped = field.rstrip(')').rstrip()
        if field_stripped and desc.startswith(field_stripped):
            return remark

    # 第3级：包含匹配
    for field, remark in field_pairs:
        if field and field in desc:
            return remark

    return None


def match_with_fallback(description, sheet_pairs, global_pairs):
    """
    先在对应 sheet 的字段里匹配，没找到再到全局字段里查找。

    :param description: Description 值
    :param sheet_pairs: 对应 sheet 的字段列表
    :param global_pairs: 所有 sheet 合并的字段列表
    :return: 匹配到的备注，或 None
    """
    # 先查对应 sheet
    result = match_description(description, sheet_pairs)
    if result:
        return result

    # 再查全局
    result = match_description(description, global_pairs)
    if result:
        return result

    return None


# ============================================================
# 第三步半：文件格式检测与 CSV 读取
# ============================================================

def is_real_xlsx(filepath):
    """
    检测文件是否为真正的 xlsx（zip 格式）。
    xlsx/zip 文件以 PK（0x50 0x4B）开头；CSV 文件以 BOM 或纯文本开头。
    """
    try:
        with open(filepath, 'rb') as f:
            header = f.read(4)
        return header[:2] == b'PK'
    except Exception:
        return False


def csv_to_workbook(filepath):
    """
    读取 CSV 文件（可能是 UTF-8 BOM 编码），返回 openpyxl Workbook。

    处理要点：
    - 自动检测 BOM 编码
    - 去除每个字段首尾空白（CSV 末尾常有制表符/空格）
    - 去除行尾空列（制表符导致的幽灵列）
    - 跳过空行
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Sheet1'

    with open(filepath, 'rb') as f:
        raw = f.read()

    # 检测编码
    if raw.startswith(b'\xef\xbb\xbf'):
        encoding = 'utf-8-sig'
    else:
        encoding = 'utf-8'

    text = raw.decode(encoding, errors='replace')
    reader = csv.reader(io.StringIO(text))

    for row_idx, row in enumerate(reader, start=1):
        # 跳过空行
        if not row:
            continue
        # 去除行尾空列（CSV 末尾的制表符/空格会产生空字段）
        while row and (row[-1] is None or row[-1].strip() == ''):
            row.pop()
        # 整行为空则跳过
        if not row:
            continue

        for col_idx, value in enumerate(row, start=1):
            v = value.strip() if isinstance(value, str) else value
            ws.cell(row=row_idx, column=col_idx, value=v)

    return wb


# ============================================================
# 第四步：处理单个文件
# ============================================================

def process_flow_file(filepath, sheet_field_pairs, global_pairs, target_sheets=None):
    """
    处理一个流水文件，对每个含 Description 列的 sheet 回填备注。

    文件格式：
    - 真正的 xlsx：用 openpyxl 直接加载
    - 伪装成 xlsx 的 CSV：用 csv 模块读取后转为 Workbook

    匹配逻辑：
    1. 先用对应 sheet 的字段匹配
    2. 没找到再用全局字段匹配（跨 sheet 查找）

    回填逻辑：
    - 匹配成功：覆盖备注（包括覆盖原有的公式和 #N/A）
    - 匹配失败：保留原值不动

    保存：统一保存为真正的 xlsx 格式。
    """
    filename = os.path.basename(filepath)

    # 检测文件格式
    if is_real_xlsx(filepath):
        wb = openpyxl.load_workbook(filepath)
    else:
        print(f'           → 检测到 CSV 格式，将以 CSV 方式读取')
        wb = csv_to_workbook(filepath)

    total_matched = 0
    total_unmatched = 0
    sheets_processed = 0

    for sheet_name in wb.sheetnames:
        if target_sheets is not None and sheet_name not in target_sheets:
            continue

        ws = wb[sheet_name]

        # 找 Description 列和 备注 列
        header_row = list(ws.iter_rows(min_row=1, max_row=1, values_only=True))
        if not header_row or not header_row[0]:
            continue

        headers = header_row[0]
        desc_col = None
        remark_col = None
        for col_idx, h in enumerate(headers, start=1):
            if h and 'Description' in str(h):
                desc_col = col_idx
            if h and '备注' in str(h):
                remark_col = col_idx

        if desc_col is None:
            continue

        # 如果没有备注列，新增一列
        if remark_col is None:
            remark_col = ws.max_column + 1
            ws.cell(row=1, column=remark_col, value='备注')

        # 遍历数据行
        for row_idx in range(2, ws.max_row + 1):
            desc_cell = ws.cell(row=row_idx, column=desc_col)
            desc_value = desc_cell.value

            # 跳过空行
            if desc_value is None or not str(desc_value).strip():
                continue

            # 匹配（先查对应 sheet，再查全局）
            remark = match_with_fallback(desc_value, sheet_field_pairs, global_pairs)

            if remark:
                # 匹配成功，写入备注（覆盖公式、#N/A、旧值）
                ws.cell(row=row_idx, column=remark_col, value=remark)
                total_matched += 1
            else:
                total_unmatched += 1

        sheets_processed += 1

    # 保存为真正的 xlsx 格式（覆盖原文件）
    wb.save(filepath)
    wb.close()

    print(f'    [完成] {filename}: 处理 {sheets_processed} 个 sheet，'
          f'匹配 {total_matched} 行，未匹配 {total_unmatched} 行')

    return sheets_processed, total_matched, total_unmatched


# ============================================================
# 第五步：主流程
# ============================================================

def main():
    print('=' * 60)
    print('P卡流水备注回填工具（修复版）')
    print('=' * 60)
    print()

    # Step 1: 读取表格2
    if not os.path.exists(FIELD_FILE):
        print(f'[错误] 字段对照表不存在：{FIELD_FILE}')
        return

    by_sheet, global_pairs = load_field_mappings(FIELD_FILE)
    sheet_names = list(by_sheet.keys())
    print()

    # Step 2: 备份
    if BACKUP_BEFORE_MODIFY:
        backup_folder = FLOW_FOLDER + BACKUP_SUFFIX + '_' + datetime.now().strftime('%Y%m%d_%H%M%S')
        print(f'[2] 正在备份原文件夹到：{os.path.basename(backup_folder)}')
        shutil.copytree(FLOW_FOLDER, backup_folder)
        print(f'    备份完成')
        print()

    # Step 3: 处理流水文件
    print(f'[3] 正在处理流水文件夹：{os.path.basename(FLOW_FOLDER)}')
    print()

    if not os.path.exists(FLOW_FOLDER):
        print(f'[错误] 流水文件夹不存在：{FLOW_FOLDER}')
        return

    flow_files = sorted([
        f for f in os.listdir(FLOW_FOLDER)
        if f.endswith('.xlsx') and not f.startswith('~$')
    ])

    if not flow_files:
        print('[错误] 流水文件夹中没有找到 .xlsx 文件')
        return

    total_files = 0
    total_matched_all = 0
    total_unmatched_all = 0
    unmatched_files = []

    for filename in flow_files:
        filepath = os.path.join(FLOW_FOLDER, filename)
        matched_sheet = match_file_to_sheet(filename, sheet_names)

        if matched_sheet is None:
            print(f'    [跳过] {filename} → 未找到对应的字段 sheet')
            unmatched_files.append(filename)
            continue

        print(f'    [处理] {filename}')
        print(f'           → 匹配到字段 sheet: "{matched_sheet}"')

        field_pairs = by_sheet[matched_sheet]

        _, matched, unmatched = process_flow_file(
            filepath, field_pairs, global_pairs, target_sheets=TARGET_SHEETS
        )

        total_files += 1
        total_matched_all += matched
        total_unmatched_all += unmatched

    # Step 4: 汇总
    print()
    print('=' * 60)
    print('处理完成！汇总报告：')
    print(f'  处理文件数：{total_files}')
    print(f'  匹配成功行数：{total_matched_all}')
    print(f'  未匹配行数：{total_unmatched_all}')
    if unmatched_files:
        print(f'  未匹配文件（跳过）：{len(unmatched_files)}')
        for f in unmatched_files:
            print(f'    - {f}')
    print('=' * 60)


if __name__ == '__main__':
    main()
