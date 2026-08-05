from __future__ import annotations

import argparse
import csv
import re
import shutil
import threading
from collections import OrderedDict, defaultdict
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile


# 默认处理文件夹。脚本会处理该文件夹下所有 .xlsx，并输出到“处理结果”子文件夹。
DEFAULT_SOURCE_DIR = Path(r"C:\Users\Admin\Desktop\1")
DEFAULT_OUTPUT_DIR_NAME = "处理结果"

# 注意：原来的“内部SKU 左连接汇总表，自动写入报关品名/材质”的步骤已删除。
# 运行脚本前，请人工在“装箱清单”sheet 中补好这三列：报关品名、材质、海关编码。
PACKING_SHEET = "装箱清单"
SPEC_SHEET = "装箱规格"
REQUIRED_PACKING_COLUMNS = ["报关品名", "材质", "海关编码"]

BOX_HEADER_RE = re.compile(r"^箱NO\.\d+$", re.IGNORECASE)
CELL_REF_RE = re.compile(r"^([A-Z]+)(\d+)$")

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_XML = "http://www.w3.org/XML/1998/namespace"

ET.register_namespace("", NS_MAIN)
ET.register_namespace("r", NS_REL)
ET.register_namespace("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006")
ET.register_namespace("x14ac", "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac")
ET.register_namespace("xr", "http://schemas.microsoft.com/office/spreadsheetml/2014/revision")
ET.register_namespace("xr6", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision6")
ET.register_namespace("xr10", "http://schemas.microsoft.com/office/spreadsheetml/2016/revision10")
ET.register_namespace("wps", "http://www.wps.cn/officeDocument/2017/etCustomData")


@dataclass
class ProcessResult:
    file_name: str
    status: str
    output_file: str = ""
    message: str = ""


def q(tag: str) -> str:
    return f"{{{NS_MAIN}}}{tag}"


def col_to_num(col: str) -> int:
    num = 0
    for ch in col:
        num = num * 26 + ord(ch) - 64
    return num


def num_to_col(num: int) -> str:
    letters = []
    while num:
        num, rem = divmod(num - 1, 26)
        letters.append(chr(65 + rem))
    return "".join(reversed(letters))


def split_ref(ref: str) -> tuple[int, int]:
    match = CELL_REF_RE.match(ref)
    if not match:
        raise ValueError(f"无法识别单元格地址：{ref}")
    return col_to_num(match.group(1)), int(match.group(2))


def make_ref(col: int, row: int) -> str:
    return f"{num_to_col(col)}{row}"


def normalize_header(value: Any) -> str:
    return "" if value is None else re.sub(r"\s+", "", str(value).strip())


def normalize_key(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def to_decimal(value: Any) -> Decimal:
    if value in (None, ""):
        return Decimal("0")
    if isinstance(value, Decimal):
        return value
    try:
        return Decimal(str(value).replace(",", "").strip())
    except (InvalidOperation, AttributeError):
        return Decimal("0")


def round_half_up(value: Any, digits: int = 4) -> Decimal:
    quant = Decimal("1").scaleb(-digits)
    return to_decimal(value).quantize(quant, rounding=ROUND_HALF_UP)


def fixed_decimal(value: Any, digits: int = 4) -> str:
    # 用文本写入，保证 Excel/WPS 显示固定 4 位小数，不自动省略末尾 0。
    return f"{round_half_up(value, digits):.{digits}f}"


MATERIAL_TRANSLATIONS = {
    "plastic": "塑料",
    "leather": "皮革",
    "aluminum": "铝",
    "aluminium": "铝",
    "iron": "铁",
    "polycarbonate": "聚碳酸酯",
    "pc": "聚碳酸酯",
    "aluminum alloy": "铝合金",
    "aluminium alloy": "铝合金",
}
MATERIAL_ORDER = ["皮革", "塑料", "铝", "铝合金", "铁", "聚碳酸酯"]


def translate_material(value: Any) -> str:
    text = normalize_key(value)
    if not text or text == "0":
        return "0"
    parts = re.split(r"[+/，,、；;]+", text)
    translated: list[str] = []
    for part in parts:
        key = re.sub(r"\s+", " ", part.strip().lower())
        if key:
            translated.append(MATERIAL_TRANSLATIONS.get(key, part.strip()))
    unique = sorted(set(translated), key=lambda item: MATERIAL_ORDER.index(item) if item in MATERIAL_ORDER else 999)
    return "+".join(unique) if unique else text


def add_joined_values(target: OrderedDict[str, None], value: Any) -> None:
    # 材质或海关编码可能已经是“塑料+皮革”这种形式，再次汇总时拆开去重。
    text = normalize_key(value) or "0"
    for part in text.split("+"):
        target[part.strip() or "0"] = None


def joined_values(values: OrderedDict[str, None], material: bool = False) -> str:
    items = list(values.keys())
    if any(item != "0" for item in items):
        items = [item for item in items if item != "0"]
    if material:
        items = sorted(set(items), key=lambda item: MATERIAL_ORDER.index(item) if item in MATERIAL_ORDER else 999)
    else:
        items = sorted(set(items))
    return "+".join(items) if items else "0"


def load_shared_strings(zip_file: ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in zip_file.namelist():
        return []
    root = ET.fromstring(zip_file.read("xl/sharedStrings.xml"))
    return ["".join(node.text or "" for node in si.iter(q("t"))) for si in root.findall(q("si"))]


def workbook_sheet_paths(zip_file: ZipFile) -> dict[str, str]:
    workbook = ET.fromstring(zip_file.read("xl/workbook.xml"))
    rels = ET.fromstring(zip_file.read("xl/_rels/workbook.xml.rels"))
    rel_map = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels.findall(f"{{{NS_PKG_REL}}}Relationship")}
    paths: dict[str, str] = {}
    for sheet in workbook.find(q("sheets")):
        target = rel_map[sheet.attrib[f"{{{NS_REL}}}id"]].lstrip("/")
        paths[sheet.attrib["name"]] = target if target.startswith("xl/") else f"xl/{target}"
    return paths


def cell_text(cell: ET.Element | None, shared_strings: list[str]) -> Any:
    if cell is None:
        return None
    cell_type = cell.attrib.get("t")
    if cell_type == "s":
        value = cell.find(q("v"))
        return shared_strings[int(value.text)] if value is not None and value.text is not None else None
    if cell_type == "inlineStr":
        inline = cell.find(q("is"))
        return "".join(node.text or "" for node in inline.iter(q("t"))) if inline is not None else None
    value = cell.find(q("v"))
    return value.text if value is not None else None


def clear_cell_children(cell: ET.Element) -> None:
    for child in list(cell):
        cell.remove(child)
    cell.attrib.pop("t", None)


def set_cell_value(cell: ET.Element, value: Any, force_text: bool = False) -> None:
    clear_cell_children(cell)
    if value in (None, ""):
        return
    if not force_text and isinstance(value, (int, float, Decimal)):
        ET.SubElement(cell, q("v")).text = str(int(value) if isinstance(value, Decimal) and value == value.to_integral_value() else value)
        return
    cell.set("t", "inlineStr")
    inline = ET.SubElement(cell, q("is"))
    text = ET.SubElement(inline, q("t"))
    text.text = str(value)
    if text.text != text.text.strip() or "\n" in text.text:
        text.set(f"{{{NS_XML}}}space", "preserve")


def set_cell_formula(cell: ET.Element, formula: str, cached_value: Decimal) -> None:
    clear_cell_children(cell)
    ET.SubElement(cell, q("f")).text = formula.lstrip("=")
    ET.SubElement(cell, q("v")).text = str(cached_value)


def get_sheet_data(root: ET.Element) -> ET.Element:
    return root.find(q("sheetData"))


def get_row(root: ET.Element, row_num: int) -> ET.Element | None:
    for row in get_sheet_data(root).findall(q("row")):
        if int(row.attrib["r"]) == row_num:
            return row
    return None


def ensure_row(root: ET.Element, row_num: int) -> ET.Element:
    row = get_row(root, row_num)
    if row is not None:
        return row
    row = ET.Element(q("row"), {"r": str(row_num)})
    sheet_data = get_sheet_data(root)
    for idx, current in enumerate(list(sheet_data)):
        if int(current.attrib["r"]) > row_num:
            sheet_data.insert(idx, row)
            return row
    sheet_data.append(row)
    return row


def cells_by_col(row: ET.Element | None) -> dict[int, ET.Element]:
    if row is None:
        return {}
    result = {}
    for cell in row.findall(q("c")):
        col, _ = split_ref(cell.attrib["r"])
        result[col] = cell
    return result


def get_cell(root: ET.Element, row_num: int, col_num: int) -> ET.Element | None:
    return cells_by_col(get_row(root, row_num)).get(col_num)


def ensure_cell(root: ET.Element, row_num: int, col_num: int, style_from: ET.Element | None = None) -> ET.Element:
    row = ensure_row(root, row_num)
    existing = cells_by_col(row).get(col_num)
    if existing is not None:
        return existing
    cell = ET.Element(q("c"), {"r": make_ref(col_num, row_num)})
    if style_from is not None and "s" in style_from.attrib:
        cell.set("s", style_from.attrib["s"])
    for idx, current in enumerate(list(row)):
        if current.tag == q("c") and split_ref(current.attrib["r"])[0] > col_num:
            row.insert(idx, cell)
            return cell
    row.append(cell)
    return cell


def header_map(root: ET.Element, shared_strings: list[str]) -> dict[str, int]:
    return {
        normalize_header(cell_text(cell, shared_strings)): col
        for col, cell in cells_by_col(get_row(root, 1)).items()
        if normalize_header(cell_text(cell, shared_strings))
    }


def require_col(headers: dict[str, int], name: str, sheet_name: str) -> int:
    key = normalize_header(name)
    if key not in headers:
        raise ValueError(f"{sheet_name} 缺少列：{name}")
    return headers[key]


def worksheet_max_row(root: ET.Element) -> int:
    return max((int(row.attrib["r"]) for row in get_sheet_data(root).findall(q("row"))), default=1)


def worksheet_bounds(root: ET.Element) -> tuple[int, int]:
    max_row, max_col = 1, 1
    for row in get_sheet_data(root).findall(q("row")):
        max_row = max(max_row, int(row.attrib["r"]))
        for cell in row.findall(q("c")):
            col, row_num = split_ref(cell.attrib["r"])
            max_col = max(max_col, col)
            max_row = max(max_row, row_num)
    return max_row, max_col


def update_dimension(root: ET.Element, max_row: int | None = None, max_col: int | None = None) -> None:
    current_max_row, current_max_col = worksheet_bounds(root)
    max_row = max_row or current_max_row
    max_col = max_col or current_max_col
    dim = root.find(q("dimension"))
    if dim is None:
        dim = ET.Element(q("dimension"))
        root.insert(0, dim)
    dim.set("ref", f"A1:{num_to_col(max_col)}{max_row}")
    for row in get_sheet_data(root).findall(q("row")):
        row.set("spans", f"1:{max_col}")


def delete_rows_after(root: ET.Element, last_row: int) -> None:
    sheet_data = get_sheet_data(root)
    for row in list(sheet_data.findall(q("row"))):
        if int(row.attrib["r"]) > last_row:
            sheet_data.remove(row)


def delete_cols_after(root: ET.Element, last_col: int) -> None:
    for row in get_sheet_data(root).findall(q("row")):
        for cell in list(row.findall(q("c"))):
            col, _ = split_ref(cell.attrib["r"])
            if col > last_col:
                row.remove(cell)


def find_data_end_row(root: ET.Element, shared_strings: list[str], box_col: int) -> int:
    data_end = 1
    for row_num in range(2, worksheet_max_row(root) + 1):
        value = normalize_key(cell_text(get_cell(root, row_num, box_col), shared_strings))
        if BOX_HEADER_RE.match(value):
            data_end = row_num
    return data_end


def update_shipping_quantity_formulas(root: ET.Element, shared_strings: list[str]) -> None:
    headers = header_map(root, shared_strings)
    qty_col = headers.get(normalize_header("发货数量"))
    box_cols = [col for title, col in headers.items() if BOX_HEADER_RE.match(title)]
    if not qty_col or not box_cols:
        return
    for row_num in range(2, worksheet_max_row(root) + 1):
        total = sum((to_decimal(cell_text(get_cell(root, row_num, col), shared_strings)) for col in box_cols), Decimal("0"))
        formula = f"SUM({num_to_col(min(box_cols))}{row_num}:{num_to_col(max(box_cols))}{row_num})"
        set_cell_formula(ensure_cell(root, row_num, qty_col, get_cell(root, row_num, qty_col)), formula, total)


def build_box_groups(root: ET.Element, shared_strings: list[str]) -> dict[str, OrderedDict[str, dict[str, Any]]]:
    headers = header_map(root, shared_strings)
    for required in REQUIRED_PACKING_COLUMNS:
        require_col(headers, required, PACKING_SHEET)
    declaration_col = require_col(headers, "报关品名", PACKING_SHEET)
    material_col = require_col(headers, "材质", PACKING_SHEET)
    customs_col = require_col(headers, "海关编码", PACKING_SHEET)
    box_cols = {title: col for title, col in headers.items() if BOX_HEADER_RE.match(title)}
    result: dict[str, OrderedDict[str, dict[str, Any]]] = {}
    for box_name, box_col in box_cols.items():
        groups: OrderedDict[str, dict[str, Any]] = OrderedDict()
        for row_num in range(2, worksheet_max_row(root) + 1):
            qty = to_decimal(cell_text(get_cell(root, row_num, box_col), shared_strings))
            if qty <= 0:
                continue
            name = cell_text(get_cell(root, row_num, declaration_col), shared_strings)
            name_key = normalize_key(name) or "0"
            if name_key not in groups:
                groups[name_key] = {
                    "name": name if name not in (None, "") else 0,
                    "qty": Decimal("0"),
                    "material": cell_text(get_cell(root, row_num, material_col), shared_strings) or 0,
                    "customs_code": cell_text(get_cell(root, row_num, customs_col), shared_strings) or 0,
                }
            groups[name_key]["qty"] += qty
        result[box_name] = groups
    return result


def spec_numeric_value(root: ET.Element, shared_strings: list[str], row_num: int, col: int) -> Decimal:
    return to_decimal(cell_text(get_cell(root, row_num, col), shared_strings))


def calculate_cube(root: ET.Element, shared_strings: list[str], row_num: int) -> Decimal:
    length = spec_numeric_value(root, shared_strings, row_num, 2)
    width = spec_numeric_value(root, shared_strings, row_num, 3)
    height = spec_numeric_value(root, shared_strings, row_num, 4)
    return length * width * height / Decimal("1000000") if length and width and height else Decimal("0")


def write_spec(root: ET.Element, shared_strings: list[str], box_groups: dict[str, OrderedDict[str, dict[str, Any]]]) -> None:
    headers = header_map(root, shared_strings)
    box_col = require_col(headers, "箱号", SPEC_SHEET)
    weight_col = require_col(headers, "重量（kg）", SPEC_SHEET)
    cube_col = require_col(headers, "立方（m3）", SPEC_SHEET)
    base_last_col = require_col(headers, "计费重", SPEC_SHEET)
    data_end = find_data_end_row(root, shared_strings, box_col)
    delete_rows_after(root, data_end)
    delete_cols_after(root, base_last_col)

    max_groups = max((len(groups) for groups in box_groups.values()), default=0)
    headers_to_add = ["重量1（kg）", "立方1（m3）", "箱数1", "箱数"] + [
        title for _ in range(max_groups) for title in ("报关品名", "发货数量")
    ]
    header_style = get_cell(root, 1, base_last_col)
    for offset, title in enumerate(headers_to_add, start=1):
        set_cell_value(ensure_cell(root, 1, base_last_col + offset, header_style), title, force_text=True)

    weight1_col, cube1_col, box1_col, count_col = base_last_col + 1, base_last_col + 2, base_last_col + 3, base_last_col + 4
    pair_start_col = base_last_col + 5
    pivot_acc: dict[str, dict[str, Any]] = defaultdict(
        lambda: {"materials": OrderedDict(), "customs_codes": OrderedDict(), "shipping_qty": Decimal("0"), "weight_kg": Decimal("0"), "cube_m3": Decimal("0"), "box_count": Decimal("0")}
    )

    for row_num in range(2, data_end + 1):
        box_name = normalize_key(cell_text(get_cell(root, row_num, box_col), shared_strings))
        groups = box_groups.get(box_name, OrderedDict())
        group_count = sum(1 for group in groups.values() if group["qty"] > 0)
        weight = spec_numeric_value(root, shared_strings, row_num, weight_col)
        cube = spec_numeric_value(root, shared_strings, row_num, cube_col) or calculate_cube(root, shared_strings, row_num)
        weight1 = round_half_up(weight / Decimal(group_count)) if group_count else Decimal("0")
        cube1 = round_half_up(cube / Decimal(group_count)) if group_count else Decimal("0")
        box1 = round_half_up(Decimal("1") / Decimal(group_count)) if group_count else Decimal("0")
        row_style = get_cell(root, row_num, base_last_col)
        set_cell_value(ensure_cell(root, row_num, weight1_col, row_style), fixed_decimal(weight1), force_text=True)
        set_cell_value(ensure_cell(root, row_num, cube1_col, row_style), fixed_decimal(cube1), force_text=True)
        set_cell_value(ensure_cell(root, row_num, box1_col, row_style), fixed_decimal(box1), force_text=True)
        set_cell_value(ensure_cell(root, row_num, count_col, row_style), group_count)

        for idx, group in enumerate(groups.values()):
            name_col = pair_start_col + idx * 2
            qty_col = name_col + 1
            set_cell_value(ensure_cell(root, row_num, name_col, row_style), group["name"])
            set_cell_value(ensure_cell(root, row_num, qty_col, row_style), group["qty"])
            name_key = normalize_key(group["name"]) or "0"
            add_joined_values(pivot_acc[name_key]["materials"], translate_material(group["material"]))
            add_joined_values(pivot_acc[name_key]["customs_codes"], normalize_key(group["customs_code"]) or "0")
            pivot_acc[name_key]["shipping_qty"] += group["qty"]
            pivot_acc[name_key]["weight_kg"] += weight1
            pivot_acc[name_key]["cube_m3"] += cube1
            pivot_acc[name_key]["box_count"] += box1

    write_pivot_summary(root, data_end, pivot_acc)
    remove_floating_objects(root)
    update_dimension(root)


def remove_floating_objects(root: ET.Element) -> None:
    for child in list(root):
        if child.tag in {q("drawing"), q("legacyDrawing"), q("legacyDrawingHF"), q("picture"), q("oleObjects"), q("controls")}:
            root.remove(child)


def write_pivot_summary(root: ET.Element, data_end: int, pivot_acc: dict[str, dict[str, Any]]) -> None:
    start_row = data_end + 3
    headers = ["材质", "报关品名", "海关编码", "求和项:发货数量", "重量kg", "方数m3", "箱数"]
    for col, title in enumerate(headers, start=1):
        set_cell_value(ensure_cell(root, start_row, col, get_cell(root, 1, min(col, 8))), title, force_text=True)
    for row_num, (name, values) in enumerate(sorted(pivot_acc.items(), key=lambda item: item[0]), start=start_row + 1):
        row_values = [
            joined_values(values["materials"], material=True),
            name,
            joined_values(values["customs_codes"]),
            values["shipping_qty"],
            fixed_decimal(values["weight_kg"], 2),
            fixed_decimal(values["cube_m3"], 3),
            fixed_decimal(values["box_count"], 1),
        ]
        for col, value in enumerate(row_values, start=1):
            set_cell_value(
                ensure_cell(root, row_num, col, get_cell(root, 2, min(col, 8))),
                value,
                force_text=(col in {1, 2, 3, 5, 6, 7}),
            )


def process_file(input_file: Path, output_dir: Path) -> ProcessResult:
    result = ProcessResult(file_name=input_file.name, status="失败")
    output_file = output_dir / input_file.name
    try:
        with ZipFile(input_file, "r") as zin:
            shared_strings = load_shared_strings(zin)
            sheet_paths = workbook_sheet_paths(zin)
            if PACKING_SHEET not in sheet_paths or SPEC_SHEET not in sheet_paths:
                raise ValueError("缺少 装箱清单 或 装箱规格 sheet")
            packing_path = sheet_paths[PACKING_SHEET]
            spec_path = sheet_paths[SPEC_SHEET]
            packing_root = ET.fromstring(zin.read(packing_path))
            spec_root = ET.fromstring(zin.read(spec_path))

        update_shipping_quantity_formulas(packing_root, shared_strings)
        box_groups = build_box_groups(packing_root, shared_strings)
        write_spec(spec_root, shared_strings, box_groups)

        output_dir.mkdir(parents=True, exist_ok=True)
        tmp_path = output_dir / f"~tmp_{input_file.name}"
        with ZipFile(input_file, "r") as zin, ZipFile(tmp_path, "w", ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename == packing_path:
                    data = ET.tostring(packing_root, encoding="utf-8", xml_declaration=True)
                elif item.filename == spec_path:
                    data = ET.tostring(spec_root, encoding="utf-8", xml_declaration=True)
                else:
                    data = zin.read(item.filename)
                zout.writestr(item, data)
        shutil.move(str(tmp_path), output_file)
        result.status = "成功"
        result.output_file = str(output_file)
    except Exception as exc:
        result.message = str(exc)
    return result


def iter_input_files(source_dir: Path, output_dir: Path) -> list[Path]:
    output_resolved = output_dir.resolve()
    files = []
    for path in sorted(source_dir.glob("*.xlsx")):
        if path.name.startswith("~$"):
            continue
        try:
            path.resolve().relative_to(output_resolved)
            continue
        except ValueError:
            files.append(path)
    return files


def write_log(output_dir: Path, results: list[ProcessResult]) -> Path:
    output_dir.mkdir(parents=True, exist_ok=True)
    log_file = output_dir / "处理日志.csv"
    with log_file.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(["文件名", "状态", "输出文件", "说明"])
        for item in results:
            writer.writerow([item.file_name, item.status, item.output_file, item.message])
    return log_file


def run_processing(input_path: Path, output_dir: Path | None = None) -> tuple[list[ProcessResult], Path]:
    input_path = Path(input_path)
    if not input_path.exists():
        raise FileNotFoundError(f"待处理路径不存在：{input_path}")

    if input_path.is_file():
        if input_path.suffix.lower() != ".xlsx":
            raise ValueError("请选择 .xlsx 文件，或选择包含 .xlsx 文件的文件夹")
        selected_output_dir = output_dir or (input_path.parent / DEFAULT_OUTPUT_DIR_NAME)
        results = [process_file(input_path, selected_output_dir)]
    elif input_path.is_dir():
        selected_output_dir = output_dir or (input_path / DEFAULT_OUTPUT_DIR_NAME)
        files = iter_input_files(input_path, selected_output_dir)
        results = [process_file(path, selected_output_dir) for path in files]
    else:
        raise ValueError(f"无法处理该路径：{input_path}")

    log_file = write_log(selected_output_dir, results)
    return results, log_file


class ProcessingApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("报关退税处理工具")
        self.geometry("760x520")
        self.minsize(680, 460)

        self.input_path_var = tk.StringVar()
        self.output_path_var = tk.StringVar()
        self.status_var = tk.StringVar(value="请选择单个 .xlsx 文件，或选择一个文件夹。")

        self._build_ui()

    def _build_ui(self) -> None:
        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)

        form = ttk.Frame(self, padding=12)
        form.grid(row=0, column=0, sticky="ew")
        form.columnconfigure(1, weight=1)

        ttk.Label(form, text="待处理路径").grid(row=0, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(form, textvariable=self.input_path_var).grid(row=0, column=1, sticky="ew", pady=4)
        ttk.Button(form, text="选择文件", command=self.choose_file).grid(row=0, column=2, padx=(8, 0), pady=4)
        ttk.Button(form, text="选择文件夹", command=self.choose_folder).grid(row=0, column=3, padx=(8, 0), pady=4)

        ttk.Label(form, text="输出目录").grid(row=1, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(form, textvariable=self.output_path_var).grid(row=1, column=1, sticky="ew", pady=4)
        ttk.Button(form, text="选择输出目录", command=self.choose_output_folder).grid(row=1, column=2, columnspan=2, sticky="ew", padx=(8, 0), pady=4)

        actions = ttk.Frame(self, padding=(12, 0, 12, 8))
        actions.grid(row=1, column=0, sticky="ew")
        actions.columnconfigure(0, weight=1)
        ttk.Label(actions, textvariable=self.status_var).grid(row=0, column=0, sticky="w")
        self.run_button = ttk.Button(actions, text="开始处理", command=self.start_processing)
        self.run_button.grid(row=0, column=1, sticky="e")

        log_frame = ttk.Frame(self, padding=(12, 0, 12, 12))
        log_frame.grid(row=2, column=0, sticky="nsew")
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(0, weight=1)

        self.log_text = tk.Text(log_frame, wrap="word", height=18)
        self.log_text.grid(row=0, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(log_frame, orient="vertical", command=self.log_text.yview)
        scrollbar.grid(row=0, column=1, sticky="ns")
        self.log_text.configure(yscrollcommand=scrollbar.set)

    def choose_file(self) -> None:
        path = filedialog.askopenfilename(title="选择要处理的 Excel 文件", filetypes=[("Excel 文件", "*.xlsx")])
        if path:
            self.input_path_var.set(path)
            self.output_path_var.set(str(Path(path).parent / DEFAULT_OUTPUT_DIR_NAME))

    def choose_folder(self) -> None:
        path = filedialog.askdirectory(title="选择要处理的文件夹")
        if path:
            self.input_path_var.set(path)
            self.output_path_var.set(str(Path(path) / DEFAULT_OUTPUT_DIR_NAME))

    def choose_output_folder(self) -> None:
        path = filedialog.askdirectory(title="选择输出目录")
        if path:
            self.output_path_var.set(path)

    def start_processing(self) -> None:
        input_text = self.input_path_var.get().strip()
        output_text = self.output_path_var.get().strip()
        if not input_text:
            messagebox.showwarning("缺少路径", "请先选择单个 .xlsx 文件，或选择一个文件夹。")
            return

        input_path = Path(input_text)
        output_dir = Path(output_text) if output_text else None
        self.run_button.configure(state="disabled")
        self.status_var.set("正在处理...")
        self.clear_log()

        worker = threading.Thread(target=self._process_in_background, args=(input_path, output_dir), daemon=True)
        worker.start()

    def _process_in_background(self, input_path: Path, output_dir: Path | None) -> None:
        try:
            results, log_file = run_processing(input_path, output_dir)
        except Exception as exc:
            self.after(0, self._show_error, str(exc))
            return
        self.after(0, self._show_results, results, log_file)

    def clear_log(self) -> None:
        self.log_text.configure(state="normal")
        self.log_text.delete("1.0", "end")
        self.log_text.configure(state="disabled")

    def append_log(self, text: str) -> None:
        self.log_text.configure(state="normal")
        self.log_text.insert("end", text + "\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")

    def _show_error(self, message: str) -> None:
        self.run_button.configure(state="normal")
        self.status_var.set("处理失败")
        self.append_log(f"失败：{message}")
        messagebox.showerror("处理失败", message)

    def _show_results(self, results: list[ProcessResult], log_file: Path) -> None:
        success_count = sum(1 for item in results if item.status == "成功")
        fail_count = len(results) - success_count
        for item in results:
            line = f"{item.status}: {item.file_name}"
            if item.message:
                line += f" | {item.message}"
            self.append_log(line)
        self.append_log(f"处理日志：{log_file}")
        self.status_var.set(f"处理完成：成功 {success_count} 个，失败 {fail_count} 个。")
        self.run_button.configure(state="normal")
        if fail_count:
            messagebox.showwarning("处理完成", f"成功 {success_count} 个，失败 {fail_count} 个。详情见日志。")
        else:
            messagebox.showinfo("处理完成", f"成功处理 {success_count} 个文件。")


def launch_gui() -> None:
    app = ProcessingApp()
    app.mainloop()


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="批量处理装箱规格。报关品名/材质/海关编码需人工先在装箱清单中补好。")
    parser.add_argument("--source-dir", type=Path, default=DEFAULT_SOURCE_DIR, help="待处理 .xlsx 文件夹")
    parser.add_argument("--output-dir", type=Path, default=None, help="输出文件夹，默认 source-dir/处理结果")
    parser.add_argument("--cli", action="store_true", help="使用命令行模式；不加该参数时打开图形界面")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    if not args.cli:
        launch_gui()
        return 0
    try:
        results, log_file = run_processing(args.source_dir, args.output_dir)
    except Exception as exc:
        print(exc)
        return 1
    for item in results:
        print(f"{item.status}: {item.file_name} | {item.message}")
    print(f"处理日志：{log_file}")
    return 0 if all(item.status == "成功" for item in results) else 2


if __name__ == "__main__":
    raise SystemExit(main())
