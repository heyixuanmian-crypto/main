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


TARGET_MODEL = "stock.move.line"
SHEET_NAME = "Odoo出库"

DOMAIN = [
    ("state", "=", "done"),
    *build_date_domain("date", date_from, date_to),
    ("location_id", "in", [29, 37, 21, 42]),
    ("product_id.categ_id", "in", [5, 6]),
    ("location_dest_id", "!=", 37),
]

BASE_FIELDS = [
    "product_id",
    "reference",
    "lot_id",
    "quantity",
    "date",
    "location_id",
    "location_dest_id",
    "state",
]

HEADERS = [
    "产品/内部参考号",
    "产品",
    "产品/产品类别",
    "参考号",
    "批次/序列号码",
    "数量",
    "日期",
    "来自",
    "至",
    "状态",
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
        {"context": {"lang": "zh_CN"}},
    )

    return {
        product["id"]: {
            "default_code": product.get("default_code") or "",
            "categ_name": many2one_name(product.get("categ_id")),
        }
        for product in products
    }


def fetch_odoo_out_rows():
    common = xmlrpc.client.ServerProxy(f"{url}/xmlrpc/2/common")
    uid = common.authenticate(db, username, api_key, {})
    if not uid:
        raise RuntimeError("认证失败")

    models = xmlrpc.client.ServerProxy(f"{url}/xmlrpc/2/object")
    print("正在获取 Odoo 出库数据...")

    record_ids = odoo_call(models, uid, TARGET_MODEL, "search", [DOMAIN])
    if not record_ids:
        return []

    records = odoo_call(
        models,
        uid,
        TARGET_MODEL,
        "read",
        [record_ids, BASE_FIELDS],
        {"context": {"lang": "zh_CN"}},
    )

    product_ids = {
        many2one_id(record.get("product_id"))
        for record in records
        if many2one_id(record.get("product_id"))
    }
    product_map = build_product_map(models, uid, product_ids)

    rows = []
    for record in records:
        product_id = many2one_id(record.get("product_id"))
        product_info = product_map.get(product_id, {})
        rows.append([
            product_info.get("default_code", ""),
            many2one_name(record.get("product_id")),
            product_info.get("categ_name", ""),
            record.get("reference") or "",
            many2one_name(record.get("lot_id")),
            record.get("quantity", ""),
            convert_utc_to_local(record.get("date")),
            many2one_name(record.get("location_id")),
            many2one_name(record.get("location_dest_id")),
            record.get("state") or "",
        ])
    return rows


def write_odoo_out_to_workbook(book):
    try:
        rows = fetch_odoo_out_rows()
        if not rows:
            print("没有出库数据")
            return None

        sheet = get_or_create_sheet(book, SHEET_NAME)
        ensure_headers(sheet, "A1", HEADERS)
        clear_detail_range(sheet, "A", "J")
        write_table(sheet, "A2", rows)

        last_row = len(rows) + 1
        autofill_range(sheet, "M2:Q2", last_row)
        apply_basic_format(sheet, "A:Q")

        print("-" * 30)
        print("Odoo出库 完成")
        print(f"Odoo出库 抽取 {len(rows)} 条")
        print("-" * 30)
        return SHEET_NAME

    except Exception as exc:
        print(f"错误: {exc}")
        return None
