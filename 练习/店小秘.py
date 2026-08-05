# -*- coding: utf-8 -*-
"""
店小蜜数据 合并去重处理脚本
功能：
  1. 合并指定文件夹下所有 Excel 表
  2. 提取「所属店铺」「创建时间」「平台产品ID」三列
  3. 根据「所属店铺」后两位（如 5店）生成新列「店铺」，填充 SMT05
  4. 追加到目标文件，按「平台产品ID」去重，仅保留创建时间最早的一条

依赖：pandas、openpyxl
安装：pip install pandas openpyxl
运行：python 店小蜜数据处理.py
"""
import os
import re
import shutil
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ============ 配置区（按需修改） ============
# 源文件夹：存放待合并的 Excel 文件
SOURCE_FOLDER = r"C:\Users\Admin\Desktop\新建文件夹 (2)"
# 目标文件：数据将追加到此处（先自动备份）
DEST_FILE = r"\\ds220\影刀开发组\数据下载\精益部\速卖通\运营表\店小蜜数据.xlsx"
# 需要提取的列
TARGET_COLS = ['所属店铺', '创建时间', '平台产品ID']
# 新列名称（与目标表已有列一致）
NEW_COL = '店铺'
# 目标工作表：0 = 第一个工作表；也可填工作表名字符串
DEST_SHEET = 0
# ==========================================


def make_store_code(name):
    """
    根据「所属店铺」生成店铺编号。
    取店铺名末尾的「数字+店」（如 5店、12店），格式化为 SMT05 / SMT12。
    """
    if pd.isna(name):
        return None
    s = str(name).strip()
    # 优先匹配末尾的「数字+店」
    m = re.search(r'(\d+)\s*店\s*$', s)
    if m:
        return f"SMT{int(m.group(1)):02d}"
    # 兜底：取后两位里的数字
    digits = re.findall(r'\d', s[-2:])
    if digits:
        return f"SMT{int(''.join(digits)):02d}"
    return None


def data(DEST_FILE):
    # ---------- 第1步：合并文件夹下所有 Excel ----------
    print("=" * 60)
    print("【第1步】合并源文件夹下所有 Excel")
    print("=" * 60)
    all_dfs = []
    for fname in sorted(os.listdir(SOURCE_FOLDER)):
        if not fname.lower().endswith(('.xlsx', '.xls')):
            continue
        fpath = os.path.join(SOURCE_FOLDER, fname)
        print(f"  读取: {fname}")
        all_dfs.append(pd.read_excel(fpath))

    if not all_dfs:
        raise FileNotFoundError(f"未在文件夹找到 Excel 文件:\n  {SOURCE_FOLDER}")

    merged = pd.concat(all_dfs, ignore_index=True)
    print(f"  → 合并完成，共 {len(merged)} 行\n")

    # ---------- 第2步：提取三列 ----------
    print("=" * 60)
    print("【第2步】提取「所属店铺」「创建时间」「平台产品ID」")
    print("=" * 60)
    missing = [c for c in TARGET_COLS if c not in merged.columns]
    if missing:
        raise KeyError(f"以下列不存在: {missing}\n实际列名: {list(merged.columns)}")

    result = merged[TARGET_COLS].copy()
    # 平台产品ID 统一为字符串，避免前导零丢失
    result['平台产品ID'] = result['平台产品ID'].astype(str).str.strip()
    # 过滤空值
    result = result[
        result['平台产品ID'].notna()
        & (result['平台产品ID'] != '')
        & (result['平台产品ID'].str.lower() != 'nan')
    ]
    # 创建时间统一为时间类型，便于比较早晚
    result['创建时间'] = pd.to_datetime(result['创建时间'], errors='coerce')
    print(f"  → 提取完成，共 {len(result)} 行\n")

    # ---------- 第3步：生成新列「店铺」----------
    print("=" * 60)
    print("【第3步】根据所属店铺后两位生成「店铺」编号")
    print("=" * 60)
    result[NEW_COL] = result['所属店铺'].apply(make_store_code)
    print("  店铺编号示例:")
    print(result[[NEW_COL, '所属店铺']]
          .drop_duplicates('所属店铺')
          .to_string(index=False))
    print()

    # ---------- 第4步：追加到目标文件并去重 ----------
    print("=" * 60)
    print("【第4步】追加到目标文件并按平台产品ID去重")
    print("=" * 60)

    keep_cols = ['平台产品ID', '创建时间', '所属店铺', NEW_COL]

    if os.path.exists(DEST_FILE):
        # 备份原文件
        backup = os.path.splitext(DEST_FILE)[0] + '_备份.xlsx'
        shutil.copy2(DEST_FILE, backup)
        print(f"  已备份原文件到: {backup}")

        # 读取目标文件全部工作表
        xl = pd.ExcelFile(DEST_FILE)
        sheet_names = xl.sheet_names
        sheets_data = {s: xl.parse(s) for s in sheet_names}

        # 确定目标工作表
        if isinstance(DEST_SHEET, int):
            target_sheet = sheet_names[DEST_SHEET]
        else:
            target_sheet = DEST_SHEET if DEST_SHEET in sheet_names else sheet_names[0]

        existing = sheets_data[target_sheet]
        print(f"  目标工作表「{target_sheet}」原有 {len(existing)} 行")

        # 补齐缺失列
        for c in keep_cols:
            if c not in existing.columns:
                existing[c] = pd.NA
        existing = existing[keep_cols].copy()
        existing['平台产品ID'] = existing['平台产品ID'].astype(str).str.strip()
        existing['创建时间'] = pd.to_datetime(existing['创建时间'], errors='coerce')
        # 已有数据中店铺编号为空的补算
        mask = existing[NEW_COL].isna() | (existing[NEW_COL].astype(str).str.strip() == '')
        existing.loc[mask, NEW_COL] = existing.loc[mask, '所属店铺'].apply(make_store_code)
        # 过滤无效ID
        existing = existing[
            existing['平台产品ID'].notna()
            & (existing['平台产品ID'] != '')
            & (existing['平台产品ID'].str.lower() != 'nan')
        ]

        # 合并新数据
        combined = pd.concat([existing, result[keep_cols]], ignore_index=True)
    else:
        print(f"  目标文件不存在，将新建: {DEST_FILE}")
        combined = result[keep_cols].copy()
        target_sheet = 'Sheet1'
        sheets_data = {}

    combined['平台产品ID'] = combined['平台产品ID'].astype(str).str.strip()

    # 去重：按平台产品ID，保留创建时间最早的一条
    combined = combined.sort_values('创建时间', na_position='last')
    before = len(combined)
    combined = combined.drop_duplicates(subset=['平台产品ID'], keep='first')
    print(f"  去重: {before} → {len(combined)} 行（按平台产品ID保留最早创建时间）\n")

    # 排序输出：按店铺、平台产品ID
    combined = combined.sort_values(['店铺', '平台产品ID']).reset_index(drop=True)

    # ---------- 写回目标文件（保留其它工作表）----------
    sheets_data[target_sheet] = combined
    with pd.ExcelWriter(DEST_FILE, engine='openpyxl') as writer:
        for s, d in sheets_data.items():
            d.to_excel(writer, sheet_name=s, index=False)

    # ---------- 美化目标工作表样式 ----------
    print("=" * 60)
    print("美化样式...")
    print("=" * 60)
    wb = load_workbook(DEST_FILE)
    ws = wb[target_sheet]
    # 表头样式
    header_font = Font(name='Arial', bold=True, color='FFFFFF')
    header_fill = PatternFill('solid', start_color='4472C4')
    thin = Border(
        left=Side(style='thin', color='D9DEE7'),
        right=Side(style='thin', color='D9DEE7'),
        top=Side(style='thin', color='D9DEE7'),
        bottom=Side(style='thin', color='D9DEE7'),
    )
    for c in range(1, len(keep_cols) + 1):
        cell = ws.cell(1, c)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = thin
    # 斑马纹 + 边框
    zebra1 = PatternFill('solid', start_color='FFFFFF')
    zebra2 = PatternFill('solid', start_color='F7F9FC')
    max_row = ws.max_row
    for r in range(2, max_row + 1):
        fill = zebra1 if r % 2 == 0 else zebra2
        for c in range(1, len(keep_cols) + 1):
            cell = ws.cell(r, c)
            cell.fill = fill
            cell.border = thin
            cell.alignment = Alignment(horizontal='left', vertical='center')
    # 列宽
    widths = {'平台产品ID': 20, '创建时间': 20, '所属店铺': 26, '店铺': 10}
    for col_name, w in widths.items():
        if col_name in keep_cols:
            col_letter = ws.cell(1, keep_cols.index(col_name) + 1).column_letter
            ws.column_dimensions[col_letter].width = w
    ws.freeze_panes = 'A2'
    wb.save(DEST_FILE)

    # ---------- 汇总 ----------
    print("\n" + "=" * 60)
    print("✅ 全部完成!")
    print("=" * 60)
    print(f"  输出文件: {DEST_FILE}")
    print(f"  最终数据: {len(combined)} 行")
    print("\n  店铺分布:")
    print(combined['店铺'].value_counts().to_string())



