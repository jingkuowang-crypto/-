import openpyxl
from openpyxl.utils import get_column_letter

# 规则2: 币种1 -> 字段
FIELD_MAP = {
    'USD': 'US+CA+MX+AU+SG', 'CAD': 'US+CA+MX+AU+SG',
    'MXN': 'US+CA+MX+AU+SG', 'AUD': 'US+CA+MX+AU+SG',
    'BRL': 'UK', 'SEK': 'UK', 'GBP': 'UK', 'EUR': 'UK',
    'JPY': 'EU+JP',
}

NEW_COLS = ['主体', '币种', '币种1', '字段', '索引', '科目']


def _build_shop_map(table2_path):
    """表二 Sheet1: 店铺 -> (主体, 币种, 币种1), 同店铺取首条"""
    wb = openpyxl.load_workbook(table2_path, read_only=True, data_only=True)
    ws = wb['Sheet1']
    header = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
    ci = {h: i for i, h in enumerate(header)}
    s, z, b, b1 = ci['店铺'], ci['主体'], ci['币种'], ci['币种1']
    m = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        shop = row[s]
        if shop is None or shop in m:
            continue
        m[shop] = (row[z], row[b], row[b1])
    wb.close()
    return m


def _build_index_map(table2_path):
    """表二 Sheet2: 索引 -> 科目, 同索引取首条"""
    wb = openpyxl.load_workbook(table2_path, read_only=True, data_only=True)
    ws = wb['Sheet2']
    header = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
    ci = {h: i for i, h in enumerate(header)}
    ki, vi = ci['索引'], ci['科目']
    m = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        k = row[ki]
        if k is None or k in m:
            continue
        m[k] = row[vi]
    wb.close()
    return m


def _field_of(b1):
    if b1 is None:
        return ''
    return FIELD_MAP.get(str(b1).strip(), '')


def _index_of(tt, at, ad, field):
    parts = []
    for x in (tt, at, ad, field):
        if x is None:
            continue
        s = str(x).strip()
        if s:
            parts.append(s)
    return ''.join(parts)


def _norm(v):
    return '' if v is None else v


def process(src_table1, src_table2, output_file, verify_file=None):
    print('读取表二映射...')
    shop_map = _build_shop_map(src_table2)
    idx_map = _build_index_map(src_table2)
    print(f'  店铺映射 {len(shop_map)} 条, 索引映射 {len(idx_map)} 条')

    print('打开表一(保留原始数据与全部sheet)...')
    wb = openpyxl.load_workbook(src_table1)
    ws = wb['Sheet1']
    header = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
    c_shop = header.index('店铺') + 1
    c_tt = header.index('transaction-type') + 1
    c_at = header.index('amount-type') + 1
    c_ad = header.index('amount-description') + 1

    start_col = ws.max_column + 1
    col = {name: start_col + i for i, name in enumerate(NEW_COLS)}
    for name, c in col.items():
        ws.cell(1, c, name)

    max_row = ws.max_row
    total = max_row - 1
    print(f'开始处理: {total} 行, 新列起始 {get_column_letter(start_col)} 列(第{start_col}列)')

    # 读pass: 取出4个源列
    src = []
    for row in ws.iter_rows(min_row=2, max_row=max_row, values_only=True):
        src.append((row[c_shop - 1], row[c_tt - 1], row[c_at - 1], row[c_ad - 1]))

    # 写pass: 计算6列并写回
    empty_idx = empty_km = 0
    for i, (shop, tt, at, ad) in enumerate(src):
        r = i + 2
        zhuti = b = b1 = ''
        if shop is not None:
            rec = shop_map.get(shop)
            if rec is not None:
                zhuti, b, b1 = _norm(rec[0]), _norm(rec[1]), _norm(rec[2])
        field = _field_of(b1)
        index = _index_of(tt, at, ad, field)
        km = idx_map.get(index, '') if index else ''
        km = _norm(km)

        if not index:
            empty_idx += 1
        if not km:
            empty_km += 1

        ws.cell(r, col['主体'], zhuti)
        ws.cell(r, col['币种'], b)
        ws.cell(r, col['币种1'], b1)
        ws.cell(r, col['字段'], field)
        ws.cell(r, col['索引'], index)
        ws.cell(r, col['科目'], km)

        if (i + 1) % 20000 == 0:
            print(f'  已处理 {i + 1}/{total} 行')

    print(f'处理完成: {total} 行 | 索引为空 {empty_idx} 行 | 科目为空 {empty_km} 行')
    print(f'保存到: {output_file} ...')
    wb.save(output_file)
    wb.close()
    print('保存完成')

    if verify_file:
        verify(output_file, verify_file)
    return output_file


def verify(output_file, expected_file):
    print('校验: 与目标文件(副本)逐格比对6个新列...')
    wb_o = openpyxl.load_workbook(output_file, read_only=True, data_only=True)
    wb_e = openpyxl.load_workbook(expected_file, read_only=True, data_only=True)
    ws_o = wb_o['Sheet1']
    ws_e = wb_e['Sheet1']
    ho = next(ws_o.iter_rows(min_row=1, max_row=1, values_only=True))
    he = next(ws_e.iter_rows(min_row=1, max_row=1, values_only=True))
    io = {h: i for i, h in enumerate(ho)}
    ie = {h: i for i, h in enumerate(he)}
    cols = NEW_COLS
    diff = checked = 0
    rows_o = ws_o.iter_rows(min_row=2, values_only=True)
    rows_e = ws_e.iter_rows(min_row=2, values_only=True)
    for n, (ro, re) in enumerate(zip(rows_o, rows_e), start=2):
        for c in cols:
            vo = _norm(ro[io[c]])
            ve = _norm(re[ie[c]])
            checked += 1
            if vo != ve:
                diff += 1
                if diff <= 10:
                    print(f'  差异 行{n} 列{c}: 生成={vo!r} 目标={ve!r}')
    wb_o.close()
    wb_e.close()
    print(f'校验完成: 共比对 {checked} 格, 差异 {diff} 格' + ('  -> 完全一致!' if diff == 0 else '  -> 存在差异,请检查'))
    return diff


if __name__ == '__main__':
    DESKTOP = r'C:\Users\Admin\Desktop'
    SRC1 =r"C:\Users\Admin\Desktop\合并表格.xlsx"
    SRC2 = r"C:\Users\Admin\Desktop\亚马逊字段.xlsx"
    OUT = DESKTOP + r'\2026.7月AMZ结算数据_已链接.xlsx'
    VERIFY = DESKTOP + r'\2026.7月AMZ结算数据 - 副本.xlsx'
    process(SRC1, SRC2, OUT, verify_file=VERIFY)
