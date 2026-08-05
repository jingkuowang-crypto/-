from pathlib import Path
import zipfile

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter


SKU_COL = "SKU"
VOL_COL = "体积2"
TARGET_DIFF = 0.0005


def find_source_workbook():
    desktop = Path.home() / "Desktop"
    for path in desktop.glob("2026.6*.xlsx"):
        try:
            xls = pd.ExcelFile(path)
            for sheet in xls.sheet_names:
                headers = [str(c) for c in pd.read_excel(path, sheet_name=sheet, nrows=1).columns]
                if SKU_COL in headers and VOL_COL in headers:
                    return path, sheet
        except Exception:
            continue
    raise FileNotFoundError("Could not find workbook containing SKU and 体积2 columns on Desktop.")


def autosize(ws, max_width=42):
    for column_cells in ws.columns:
        width = 0
        col_letter = get_column_letter(column_cells[0].column)
        for cell in column_cells:
            value = "" if cell.value is None else str(cell.value)
            width = max(width, min(len(value) + 2, max_width))
        ws.column_dimensions[col_letter].width = max(width, 10)


def style_sheet(ws):
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    thin = Side(style="thin", color="D9E2F3")
    border = Border(bottom=thin)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.border = border
            if isinstance(cell.value, (int, float)):
                cell.alignment = Alignment(horizontal="right")
            else:
                cell.alignment = Alignment(horizontal="left")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    autosize(ws)


def main():
    source_path, sheet_name = find_source_workbook()
    df = pd.read_excel(source_path, sheet_name=sheet_name, dtype={SKU_COL: str})
    df.insert(0, "源表行号", df.index + 2)
    df["体积2_数值"] = pd.to_numeric(df[VOL_COL], errors="coerce")

    valid = df.dropna(subset=[SKU_COL, "体积2_数值"]).copy()
    stats = valid.groupby(SKU_COL).agg(
        记录数=(SKU_COL, "size"),
        最小体积2=("体积2_数值", "min"),
        最大体积2=("体积2_数值", "max"),
    )
    stats["差值"] = stats["最大体积2"] - stats["最小体积2"]
    matched_stats = stats[
        (stats["记录数"] >= 2) & ((stats["差值"] - TARGET_DIFF).abs() < 1e-12)
    ].sort_index()

    matched_skus = matched_stats.index.tolist()
    all_rows = valid[valid[SKU_COL].isin(matched_skus)].copy()
    all_rows["匹配SKU最小体积2"] = all_rows[SKU_COL].map(matched_stats["最小体积2"])
    all_rows["匹配SKU最大体积2"] = all_rows[SKU_COL].map(matched_stats["最大体积2"])
    all_rows["匹配SKU差值"] = all_rows[SKU_COL].map(matched_stats["差值"])

    extreme_rows = all_rows[
        (all_rows["体积2_数值"].sub(all_rows["匹配SKU最小体积2"]).abs() < 1e-12)
        | (all_rows["体积2_数值"].sub(all_rows["匹配SKU最大体积2"]).abs() < 1e-12)
    ].copy()
    extreme_rows["最小/最大"] = extreme_rows.apply(
        lambda r: "最小" if abs(r["体积2_数值"] - r["匹配SKU最小体积2"]) < 1e-12 else "最大",
        axis=1,
    )

    desktop = Path.home() / "Desktop"
    out_xlsx = desktop / "体积2差异0.0005_SKU数据.xlsx"
    out_zip = desktop / "体积2差异0.0005_SKU数据.zip"

    with pd.ExcelWriter(out_xlsx, engine="openpyxl") as writer:
        matched_stats.reset_index().to_excel(writer, sheet_name="匹配SKU汇总", index=False)
        extreme_rows.to_excel(writer, sheet_name="最小最大原始行", index=False)
        all_rows.to_excel(writer, sheet_name="全部匹配SKU行", index=False)

    wb = load_workbook(out_xlsx)
    for ws in wb.worksheets:
        style_sheet(ws)
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, float):
                    cell.number_format = "0.000000"
    wb.save(out_xlsx)

    if out_zip.exists():
        out_zip.unlink()
    with zipfile.ZipFile(out_zip, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.write(out_xlsx, arcname=out_xlsx.name)

    print(f"source={source_path}")
    print(f"sheet={sheet_name}")
    print(f"matched_sku_count={len(matched_skus)}")
    print(f"extreme_row_count={len(extreme_rows)}")
    print(f"all_row_count={len(all_rows)}")
    print(f"xlsx={out_xlsx}")
    print(f"zip={out_zip}")


if __name__ == "__main__":
    main()
