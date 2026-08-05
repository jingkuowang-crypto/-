import os
import re
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# ===================== 路径配置 =====================

SRC_FILE = os.path.join(r"C:\Users\Admin\Desktop\2026.6月WF数据.xlsx")
RELATION_FILE = os.path.join(r"C:\Users\Admin\Desktop\wf对应关系表.xlsx")
OUTPUT_FILE = os.path.join(r"C:\Users\Admin\Desktop\2026.6月WF数据_已完成.xlsx")


# ===================== 匹配规则 =====================
def derive_beizhu1(beizhu, leixing):
    """根据 '备注' 内容 + '类型' 列推导 '备注1' 分类值"""
    s = str(beizhu)
    t = str(leixing)
    # 按优先级顺序匹配关键词
    if "USD汇兑" in s:
        return "人民币对美元"
    if "CNY汇兑" in s:
        return "美元兑人民币"
    if "付款到银行账户" in s:
        return "提现"
    if "半托管发货物流费" in s:
        return "二程运费"
    if "平台佣金" in s:
        return "平台佣金"
    if "联盟佣金" in s:
        return "联盟佣金"
    if "营销智投服务费" in s:
        return "营销智投服务费"
    if "交易服务费" in s:
        return "交易服务费"
    if "退款使用垫资" in s:
        return "退款"
    if "垫资追缴" in s:
        return "退款"
    if "交易商品" in s or "交易物流费" in s:
        return "放款" if t == "放款" else "退款"
    return "未匹配"


# 对应关系表数据：每条规则 (备注1分类值, 备注关键词, 涉及类型, 匹配规则说明)
RELATION_RULES = [
    ("人民币对美元", "USD汇兑", "汇兑", "备注包含 'USD汇兑' → 人民币对美元"),
    ("美元兑人民币", "CNY汇兑", "汇兑", "备注包含 'CNY汇兑' → 美元兑人民币"),
    ("提现", "付款到银行账户", "换汇结算", "备注包含 '付款到银行账户' → 提现"),
    ("二程运费", "半托管发货物流费", "扣款", "备注包含 '半托管发货物流费' → 二程运费"),
    ("平台佣金", "平台佣金", "分账 / 分账退款", "备注包含 '平台佣金' → 平台佣金"),
    ("联盟佣金", "联盟佣金", "分账 / 分账退款", "备注包含 '联盟佣金' → 联盟佣金"),
    ("营销智投服务费", "营销智投服务费", "分账 / 分账退款", "备注包含 '营销智投服务费' → 营销智投服务费"),
    ("交易服务费", "交易服务费", "分账 / 分账退款 / 退款", "备注包含 '交易服务费' → 交易服务费"),
    ("退款", "退款使用垫资", "垫付", "备注包含 '退款使用垫资' → 退款"),
    ("退款", "垫资追缴", "垫资追缴", "备注包含 '垫资追缴'(非汇兑) → 退款"),
    ("放款", "交易商品 / 交易物流费", "放款", "备注含'交易商品'或'交易物流费' 且 类型=放款 → 放款"),
    ("退款", "交易商品 / 交易物流费", "退款 / 垫付追偿", "备注含'交易商品'或'交易物流费' 且 类型≠放款 → 退款"),
]


# ===================== 样式工具 =====================
HEADER_FILL = PatternFill("solid", fgColor="4472C4")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11, name="微软雅黑")
ZEBRA_FILL = PatternFill("solid", fgColor="F2F6FC")
NORMAL_FONT = Font(size=10, name="微软雅黑")
THIN_BORDER = Border(
    left=Side(style="thin", color="D9DEE7"),
    right=Side(style="thin", color="D9DEE7"),
    top=Side(style="thin", color="D9DEE7"),
    bottom=Side(style="thin", color="D9DEE7"),
)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)


def style_sheet(ws, max_row, max_col):
    """给工作表应用表头+斑马纹+边框样式"""
    # 表头
    for c in range(1, max_col + 1):
        cell = ws.cell(1, c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER
        cell.border = THIN_BORDER
    # 数据行
    for r in range(2, max_row + 1):
        for c in range(1, max_col + 1):
            cell = ws.cell(r, c)
            cell.font = NORMAL_FONT
            cell.alignment = LEFT
            cell.border = THIN_BORDER
            if r % 2 == 0:
                cell.fill = ZEBRA_FILL
    # 列宽自适应（简单估算）
    for c in range(1, max_col + 1):
        max_len = len(str(ws.cell(1, c).value or ""))
        for r in range(2, min(max_row + 1, 50)):
            val = str(ws.cell(r, c).value or "")
            max_len = max(max_len, min(len(val), 60))
        ws.column_dimensions[ws.cell(1, c).column_letter].width = max_len * 1.8 + 4
    ws.row_dimensions[1].height = 28


# ===================== 第1步：生成对应关系表 =====================
def build_relation_table():
    """从原数据统计实际对应关系，结合规则生成对应关系表"""
    all_records = []
    for sheet_name in ["CNY", "USD"]:
        df = pd.read_excel(SRC_FILE, sheet_name=sheet_name)
        beizhu1_col = "备注1" if sheet_name == "CNY" else "备注1"
        # 统一提取明细关键词
        df["明细"] = (
            df["备注"].astype(str).str.replace("明细：", "明细:").str.extract(r"明细:(.*?)[,，;；]")
        )
        grouped = df.groupby(["明细", "类型", beizhu1_col]).size().reset_index(name="记录数")
        grouped["sheet"] = sheet_name
        grouped.rename(columns={beizhu1_col: "备注1", "明细": "备注明细关键词"}, inplace=True)
        all_records.append(grouped)

    stat_df = pd.concat(all_records, ignore_index=True)

    # 汇总每个备注1分类的总记录数
    summary = stat_df.groupby("备注1")["记录数"].sum().reset_index(name="总记录数")

    # 构建对应关系表：规则 + 实际明细统计
    rows = []
    for idx, (bz1, keyword, leixing, rule_desc) in enumerate(RELATION_RULES, 1):
        # 找该备注1对应的所有明细
        sub = stat_df[stat_df["备注1"] == bz1]
        details = sub[["备注明细关键词", "类型", "记录数", "sheet"]].values.tolist()
        detail_str = "; ".join(
            f"{d[0]} | 类型={d[1]} | {d[3]}={d[2]}条" for d in details
        )
        total = int(summary[summary["备注1"] == bz1]["总记录数"].sum())
        rows.append([idx, bz1, keyword, leixing, rule_desc, detail_str, total])

    return rows


def save_relation_table(rows):
    """保存对应关系表到桌面"""
    headers = ["序号", "备注1(分类值)", "备注(关键词)", "涉及类型", "匹配规则说明", "实际明细统计", "总记录数"]
    wb = load_workbook(SRC_FILE)
    ws = wb.create_sheet("对应关系表", 0)
    ws.append(headers)
    for row in rows:
        ws.append(row)
    style_sheet(ws, len(rows) + 1, len(headers))
    wb.save(RELATION_FILE)
    print(f"[1/3] 对应关系表已保存: {RELATION_FILE}")


# ===================== 第2步：删除备注1并重新匹配 =====================
def process_and_match():
    """删除原文件备注1列，根据备注重新匹配，保存新文件"""
    wb = load_workbook(SRC_FILE)
    for sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        headers = [c.value for c in ws[1]]
        # 找到备注1列的位置（CNY sheet 中第二列备注也叫"备注"）
        # 精确查找列名 == '备注1'
        bz1_col_idx = None
        for i, h in enumerate(headers, 1):
            if h == "备注1":
                bz1_col_idx = i
                break
        # CNY sheet 中第二列"备注"实际是备注1
        if bz1_col_idx is None:
            bz_count = 0
            for i, h in enumerate(headers, 1):
                if h == "备注":
                    bz_count += 1
                    if bz_count == 2:
                        bz1_col_idx = i
                        break

        if bz1_col_idx is None:
            print(f"  [跳过] {sheet_name} 未找到备注1列")
            continue

        # 删除备注1列
        ws.delete_cols(bz1_col_idx, 1)
        print(f"  [{sheet_name}] 已删除备注1列(第{bz1_col_idx}列)")

        # 读取数据重新匹配
        df = pd.read_excel(SRC_FILE, sheet_name=sheet_name)
        beizhu1_col = "备注1" if sheet_name == "CNY" else "备注1"
        # 先验证匹配准确率
        df["验证"] = df.apply(lambda r: derive_beizhu1(r["备注"], r["类型"]), axis=1)
        mismatch = (df["验证"] != df[beizhu1_col]).sum()
        print(f"  [{sheet_name}] 匹配验证: {len(df)-mismatch}/{len(df)} 正确, {mismatch} 不匹配")

        # 在工作表末尾新增备注1列
        new_col = ws.max_column + 1
        ws.cell(1, new_col).value = "备注1"
        for row_idx in range(2, ws.max_row + 1):
            beizhu_val = ws.cell(row_idx, headers.index("备注") + 1).value
            leixing_val = ws.cell(row_idx, headers.index("类型") + 1).value
            ws.cell(row_idx, new_col).value = derive_beizhu1(beizhu_val, leixing_val)

        # 给新列加样式
        for r in range(1, ws.max_row + 1):
            cell = ws.cell(r, new_col)
            cell.font = NORMAL_FONT
            cell.alignment = CENTER
            cell.border = THIN_BORDER
            if r > 1 and r % 2 == 0:
                cell.fill = ZEBRA_FILL
        if r >= 1:
            hdr = ws.cell(1, new_col)
            hdr.fill = HEADER_FILL
            hdr.font = HEADER_FONT
        ws.column_dimensions[ws.cell(1, new_col).column_letter].width = 16

    wb.save(OUTPUT_FILE)
    print(f"[2/3] 已匹配文件已保存: {OUTPUT_FILE}")


# ===================== 主流程 =====================
if __name__ == "__main__":
    print("=" * 60)
    print("WF数据 备注与备注1 对应关系分析及匹配")
    print("=" * 60)

    rows = build_relation_table()
    save_relation_table(rows)

    process_and_match()

    print(f"[3/3] 本脚本即为可复用 py 文件，可放置桌面直接运行")
    print("=" * 60)
    print("完成！生成的文件：")
    print(f"  1. 对应关系表: {RELATION_FILE}")
    print(f"  2. 已匹配文件: {OUTPUT_FILE}")
    print("=" * 60)
