import shutil
from datetime import datetime, timedelta
from pathlib import Path


DATE_FORMAT = "%Y-%m-%d"
DATETIME_FORMAT = "%Y-%m-%d %H:%M:%S"
BUSINESS_TZ_OFFSET = 9
DISPLAY_TZ_OFFSET = 9
MAX_EXCEL_ROWS = 1048576


def parse_date(value):
    return datetime.strptime(value, DATE_FORMAT)


def get_utc_range(date_from, date_to, tz_offset=BUSINESS_TZ_OFFSET):
    try:
        dt_from = parse_date(date_from)
        dt_to = parse_date(date_to)
    except ValueError as exc:
        raise ValueError("日期格式必须是 YYYY-MM-DD") from exc

    if dt_from > dt_to:
        raise ValueError("date_from 不能大于 date_to")

    local_start = dt_from.replace(hour=0, minute=0, second=0)
    local_end = dt_to.replace(hour=23, minute=59, second=59)

    utc_start = local_start - timedelta(hours=tz_offset)
    utc_end = local_end - timedelta(hours=tz_offset)

    return (
        utc_start.strftime(DATETIME_FORMAT),
        utc_end.strftime(DATETIME_FORMAT),
    )


def convert_utc_to_local(datetime_str, tz_offset=DISPLAY_TZ_OFFSET):
    if not datetime_str:
        return ""

    try:
        dt = datetime.strptime(datetime_str, DATETIME_FORMAT)
    except ValueError:
        return datetime_str

    local_dt = dt + timedelta(hours=tz_offset)
    return local_dt.strftime(DATETIME_FORMAT)


def build_date_domain(field_name, date_from, date_to):
    utc_start, utc_end = get_utc_range(date_from, date_to)
    return [
        (field_name, ">=", utc_start),
        (field_name, "<=", utc_end),
    ]


def build_output_filename(date_from, date_to):
    dt_from = parse_date(date_from)
    dt_to = parse_date(date_to)

    if dt_from > dt_to:
        raise ValueError("date_from 不能大于 date_to")

    from_text = f"{dt_from.month}月{dt_from.day}日"
    to_text = f"{dt_to.month}月{dt_to.day}日"
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

    if dt_from == dt_to:
        return f"{from_text}入出库比较_{timestamp}.xlsx"

    return f"{from_text}-{to_text}入出库比较_{timestamp}.xlsx"


def build_detail_sheet_name(date_from, date_to):
    dt_from = parse_date(date_from)
    dt_to = parse_date(date_to)

    from_text = f"{dt_from.month}月{dt_from.day}日"
    to_text = f"{dt_to.month}月{dt_to.day}日"

    if dt_from == dt_to:
        return f"{from_text}出入库明细"

    return f"{from_text}-{to_text}出入库明细"


def copy_template(base_dir, template_name, output_name):
    base_path = Path(base_dir)
    src = base_path / template_name
    dst = base_path / output_name

    if not src.exists():
        raise FileNotFoundError(f"模板文件不存在: {src}")

    dst.parent.mkdir(parents=True, exist_ok=True)
    dst = _ensure_unique_path(dst)
    shutil.copy2(src, dst)
    return dst


def _ensure_unique_path(path):
    if not path.exists():
        return path

    stem = path.stem
    suffix = path.suffix
    counter = 1
    while True:
        candidate = path.with_name(f"{stem}_{counter:02d}{suffix}")
        if not candidate.exists():
            return candidate
        counter += 1


def get_or_create_sheet(book, sheet_name):
    try:
        return book.sheets[sheet_name]
    except Exception:
        return book.sheets.add(sheet_name)


def ensure_headers(sheet, start_cell, headers):
    header_range = sheet.range(start_cell).resize(1, len(headers))
    current = header_range.value
    if current is None:
        current = [None] * len(headers)
    elif not isinstance(current, list):
        current = [current]
    elif current and isinstance(current[0], list):
        current = current[0]

    if not any(value not in (None, "") for value in current):
        sheet.range(start_cell).value = headers


def clear_detail_range(sheet, start_col, end_col, start_row=2):
    last_row = sheet.cells.last_cell.row
    last_used_row = sheet.range(f"{start_col}{last_row}").end("up").row
    if last_used_row >= start_row:
        sheet.range(f"{start_col}{start_row}:{end_col}{last_used_row}").clear_contents()


def write_table(sheet, start_cell, rows):
    if rows:
        sheet.range(start_cell).value = rows


def autofill_range(sheet, template_range, last_row):
    source = sheet.range(template_range)
    if source.row >= last_row:
        return

    destination = source.resize(last_row - source.row + 1, source.columns.count)
    source.api.AutoFill(Destination=destination.api)


def apply_basic_format(sheet, columns):
    sheet.range(columns).autofit()
    sheet.api.Activate()
    active_window = sheet.book.app.api.ActiveWindow
    active_window.SplitRow = 1
    active_window.FreezePanes = True
