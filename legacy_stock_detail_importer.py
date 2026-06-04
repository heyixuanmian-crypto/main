import xlrd

from utils import (
    apply_basic_format,
    autofill_range,
    build_detail_sheet_name,
    clear_detail_range,
    ensure_headers,
    get_or_create_sheet,
    write_table,
)


DETAIL_HEADERS = ["编码", "产品", "产品/内部参考号", "单位", "数量", "单价", "金额"]
SUMMARY_HEADERS_IN = ["合計入荷", "单価", "金额", "ODOO 产品有无"]
SUMMARY_HEADERS_OUT = ["合計出庫", "单価", "金额", "ODOO 产品有无"]

END_MARKERS = {"小计", "合计", "总计"}
HEADER_FIRST_CELL_CANDIDATES = {"编码", "編码", "品番", "编码 "}
EXPECTED_HEADER_KEYWORDS = {"编码", "名称", "规格", "單位", "单位", "数量", "单价", "金额"}


def cell_str(sheet, row_idx, col_idx):
    value = sheet.cell_value(row_idx, col_idx)
    if value is None:
        return ""
    return str(value).strip()


def normalize_cell_value(value):
    if isinstance(value, float) and value.is_integer():
        return int(value)
    return value


def normalize_row_values(sheet, row_idx):
    values = []
    for col_idx in range(7):
        value = sheet.cell_value(row_idx, col_idx)
        values.append(normalize_cell_value(value))
    return values


def is_header_row(sheet, row_idx):
    """
    判断是否为表头行，例如：
    编码 名称 规格 单位 数量 单价 金额
    """
    row_values = [cell_str(sheet, row_idx, col_idx) for col_idx in range(min(sheet.ncols, 7))]
    row_text = "".join(row_values)

    if not row_text:
        return False

    # 第一列像“编码”时，基本可以认为是表头
    first_col = row_values[0] if row_values else ""
    if first_col in HEADER_FIRST_CELL_CANDIDATES:
        return True

    # 或者一整行包含多个典型表头关键词
    hit_count = sum(1 for kw in EXPECTED_HEADER_KEYWORDS if kw in row_text)
    return hit_count >= 4


def is_blank_row(sheet, row_idx):
    for col_idx in range(sheet.ncols):
        if cell_str(sheet, row_idx, col_idx):
            return False
    return True


def find_section_bounds(sheet, keyword, required=False):
    """
    返回:
        (title_row, data_start_row, end_row)

    规则:
    - 标题行: 前几列拼接后包含 keyword，例如“4月15日入库明细”
    - 数据开始行: 标题后，找到表头行，再从表头下一行开始
    - 结束行: 第一列为 小计/合计/总计
    """
    title_row = None
    end_row = None
    header_row = None

    # 1. 找标题行
    for row_idx in range(sheet.nrows):
        row_text = "".join(
            cell_str(sheet, row_idx, col_idx)
            for col_idx in range(min(sheet.ncols, 3))
        )
        if keyword in row_text:
            title_row = row_idx
            break

    # 2. 从标题下面开始找表头行
    if title_row is not None:
        for row_idx in range(title_row + 1, sheet.nrows):
            if is_header_row(sheet, row_idx):
                header_row = row_idx
                break

            # 如果先遇到结束标记，说明这个区块不完整
            first_col = cell_str(sheet, row_idx, 0)
            if first_col in END_MARKERS:
                break
    else:
        # 回退：没有显式标题时，尝试全表搜索表头（有些文件没有标题或使用不同文字）
        for row_idx in range(sheet.nrows):
            if is_header_row(sheet, row_idx):
                header_row = row_idx
                # 尝试把上方一行作为标题（如果有内容），否则留空
                title_row = row_idx - 1 if row_idx > 0 else None
                break

    if header_row is None:
        if required:
            raise ValueError(f"没有找到区块[{keyword}]对应的表头行")
        return None

    data_start_row = header_row + 1

    # 3. 找结束行
    for row_idx in range(data_start_row, sheet.nrows):
        first_col = cell_str(sheet, row_idx, 0)
        if first_col in END_MARKERS:
            end_row = row_idx
            break

    # 如果没有找到结束标记，回退为表尾（有些文件没有小计/合计标记）
    if end_row is None:
        if required:
            raise ValueError(f"没有找到区块[{keyword}]对应的结束行")
        end_row = sheet.nrows

    return title_row, data_start_row, end_row


def extract_section_rows(sheet, keyword, default_title):
    """
    找到区块则返回真实标题和数据；
    找不到则返回默认标题和空列表。
    """
    bounds = find_section_bounds(sheet, keyword, required=False)
    if not bounds:
        return {
            "title": default_title,
            "rows": [],
        }

    title_row, data_start_row, end_row = bounds
    rows = []

    for row_idx in range(data_start_row, end_row):
        if is_blank_row(sheet, row_idx):
            continue

        row_values = normalize_row_values(sheet, row_idx)

        # 如果整行前7列都空，也跳过
        if all(v in ("", None) for v in row_values):
            continue

        rows.append(row_values)

    return {
        "title": cell_str(sheet, title_row, 0) or default_title,
        "rows": rows,
    }


def load_detail_rows(source_file_path):
    workbook = xlrd.open_workbook(str(source_file_path))

    # sheet 名可能变化，但一般只有一个 sheet，所以直接取第一个
    sheet = workbook.sheet_by_index(0)

    in_section = extract_section_rows(sheet, "入库明细", "入库明细")
    out_section = extract_section_rows(sheet, "出库明细", "出库明细")

    return {
        "in_title": in_section["title"],
        "out_title": out_section["title"],
        "in_rows": in_section["rows"],
        "out_rows": out_section["rows"],
    }


def write_detail_block(sheet, title_cell, header_cell, data_cell, title, headers, rows):
    sheet.range(title_cell).value = title
    ensure_headers(sheet, header_cell, headers)

    start_col = data_cell[0]
    end_col = chr(ord(start_col) + len(headers) - 1)
    start_row = int(data_cell[1:])

    clear_detail_range(
        sheet,
        start_col,
        end_col,
        start_row=start_row,
    )

    if rows:
        write_table(sheet, data_cell, rows)


def write_old_detail_sheet(book, sheet_name, detail_rows, is_inbound=True):
    sheet = get_or_create_sheet(book, sheet_name)
    summary_headers = SUMMARY_HEADERS_IN if is_inbound else SUMMARY_HEADERS_OUT

    ensure_headers(sheet, "A1", DETAIL_HEADERS)
    ensure_headers(sheet, "K1", summary_headers)

    clear_detail_range(sheet, "A", "G", start_row=2)

    if detail_rows:
        write_table(sheet, "A2", detail_rows)

    last_row = len(detail_rows) + 1 if detail_rows else 2
    autofill_range(sheet, "K2:N2", last_row)
    apply_basic_format(sheet, "A:N")


def import_external_detail_to_workbook(source_file_path, book, date_from, date_to):
    detail_data = load_detail_rows(source_file_path)

    detail_sheet_name = build_detail_sheet_name(date_from, date_to)
    detail_sheet = get_or_create_sheet(book, detail_sheet_name)

    write_detail_block(
        detail_sheet,
        "A1",
        "A2",
        "A3",
        detail_data["in_title"],
        DETAIL_HEADERS,
        detail_data["in_rows"],
    )
    write_detail_block(
        detail_sheet,
        "I1",
        "I2",
        "I3",
        detail_data["out_title"],
        DETAIL_HEADERS,
        detail_data["out_rows"],
    )
    apply_basic_format(detail_sheet, "A:O")

    write_old_detail_sheet(book, "旧入库", detail_data["in_rows"], is_inbound=True)
    write_old_detail_sheet(book, "旧出庫", detail_data["out_rows"], is_inbound=False)

    print("-" * 30)
    print("旧明细导入 完成")
    print(f"旧入库 抽取 {len(detail_data['in_rows'])} 条")
    print(f"旧出庫 抽取 {len(detail_data['out_rows'])} 条")
    print("-" * 30)

    return {
        "detail_sheet": detail_sheet_name,
        "old_in_sheet": "旧入库",
        "old_out_sheet": "旧出庫",
    }