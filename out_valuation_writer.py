import xmlrpc.client

from config import api_key, date_from, date_to, db, url, username
from utils import (
    apply_basic_format,
    autofill_range,
    build_date_domain,
    clear_detail_range,
    convert_utc_to_local,
    ensure_headers,
    get_or_create_sheet,
    write_table,
)


TARGET_MODEL = "stock.valuation.layer"
SHEET_NAME = "OUT SVL"

DOMAIN = [
    *build_date_domain("create_date", date_from, date_to),
    ("product_id.categ_id", "in", [5, 6]),
    ("stock_move_id.location_dest_id", "in", [5, 15]),
    ("stock_move_id.location_id", "in", [42, 37, 29, 21]),
]

BASE_FIELDS = [
    "product_id",
    "quantity",
    "unit_cost",
    "value",
    "create_date",
    "reference",
    "stock_move_id",
]

HEADERS = [
    "产品",
    "产品/内部参考号",
    "产品/产品类型",
    "数量",
    "单位价值",
    "总价值",
    "创建日期",
    "参考号",
    "库存移动/源位置",
    "库存移动/中间位置",
]


def many2one_name(value):
    if isinstance(value, list) and len(value) >= 2:
        return value[1]
    return ""


def many2one_id(value):
    if isinstance(value, list) and len(value) >= 1:
        return value[0]
    return None


def odoo_call(models, uid, model, method, args=None, kwargs=None):
    if args is None:
        args = []
    if kwargs is None:
        kwargs = {}
    return models.execute_kw(db, uid, api_key, model, method, args, kwargs)


def build_product_map(models, uid, product_ids):
    if not product_ids:
        return {}

    products = odoo_call(
        models,
        uid,
        "product.product",
        "read",
        [list(product_ids), ["default_code", "categ_id"]],
    )

    return {
        product["id"]: {
            "default_code": product.get("default_code") or "",
            "categ_name": many2one_name(product.get("categ_id")),
        }
        for product in products
    }


def build_move_map(models, uid, move_ids):
    if not move_ids:
        return {}

    moves = odoo_call(
        models,
        uid,
        "stock.move",
        "read",
        [list(move_ids), ["location_id", "location_dest_id"]],
    )

    return {
        move["id"]: {
            "location_name": many2one_name(move.get("location_id")),
            "location_dest_name": many2one_name(move.get("location_dest_id")),
        }
        for move in moves
    }


def fetch_out_svl_rows():
    common = xmlrpc.client.ServerProxy(f"{url}/xmlrpc/2/common")
    uid = common.authenticate(db, username, api_key, {})
    if not uid:
        raise RuntimeError("认证失败")

    models = xmlrpc.client.ServerProxy(f"{url}/xmlrpc/2/object")
    print("正在获取 OUT SVL 数据...")

    record_ids = odoo_call(models, uid, TARGET_MODEL, "search", [DOMAIN])
    if not record_ids:
        return []

    records = odoo_call(models, uid, TARGET_MODEL, "read", [record_ids, BASE_FIELDS])

    product_ids = {
        many2one_id(record.get("product_id"))
        for record in records
        if many2one_id(record.get("product_id"))
    }
    move_ids = {
        many2one_id(record.get("stock_move_id"))
        for record in records
        if many2one_id(record.get("stock_move_id"))
    }

    product_map = build_product_map(models, uid, product_ids)
    move_map = build_move_map(models, uid, move_ids)

    rows = []
    for record in records:
        product_id = many2one_id(record.get("product_id"))
        move_id = many2one_id(record.get("stock_move_id"))
        product_info = product_map.get(product_id, {})
        move_info = move_map.get(move_id, {})

        rows.append([
            many2one_name(record.get("product_id")),
            product_info.get("default_code", ""),
            product_info.get("categ_name", ""),
            record.get("quantity", ""),
            record.get("unit_cost", ""),
            record.get("value", ""),
            convert_utc_to_local(record.get("create_date")),
            record.get("reference") or "",
            move_info.get("location_name", ""),
            move_info.get("location_dest_name", ""),
        ])
    return rows


def write_out_svl_to_workbook(book):
    try:
        rows = fetch_out_svl_rows()
        if not rows:
            print("没有数据")
            return None

        sheet = get_or_create_sheet(book, SHEET_NAME)
        ensure_headers(sheet, "A1", HEADERS)
        clear_detail_range(sheet, "A", "J")
        write_table(sheet, "A2", rows)

        last_row = len(rows) + 1
        autofill_range(sheet, "M2:O2", last_row)
        apply_basic_format(sheet, "A:O")

        print("-" * 30)
        print("OUT SVL 完成")
        print(f"OUT SVL 抽取 {len(rows)} 条")
        print("-" * 30)
        return SHEET_NAME

    except Exception as exc:
        print(f"错误: {exc}")
        return None
