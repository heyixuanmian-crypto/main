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
SHEET_NAME = "IN SVL"

DOMAIN = [
    *build_date_domain("create_date", date_from, date_to),
    "|",
    ("reference", "ilike", "/SBC/"),
    ("reference", "ilike", "/IN/"),
    ("product_id.categ_id", "in", [5, 6]),
    ("quantity", ">", 0),
]

BASE_FIELDS = [
    "product_id",
    "reference",
    "description",
    "create_date",
    "quantity",
    "unit_cost",
    "value",
]

HEADERS = [
    "产品",
    "产品/内部参考号",
    "产品/产品类别",
    "参考号",
    "描述",
    "创建日期",
    "数量",
    "单位价值",
    "总价值",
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


def fetch_in_svl_rows():
    common = xmlrpc.client.ServerProxy(f"{url}/xmlrpc/2/common")
    uid = common.authenticate(db, username, api_key, {})
    if not uid:
        raise RuntimeError("认证失败，请检查 config.py 中的登录信息。")

    models = xmlrpc.client.ServerProxy(f"{url}/xmlrpc/2/object")
    print(f"正在从 {TARGET_MODEL} 获取 IN SVL 数据...")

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
            many2one_name(record.get("product_id")),
            product_info.get("default_code", ""),
            product_info.get("categ_name", ""),
            record.get("reference") or "",
            record.get("description") or "",
            convert_utc_to_local(record.get("create_date")),
            record.get("quantity", ""),
            record.get("unit_cost", ""),
            record.get("value", ""),
        ])
    return rows


def write_in_svl_to_workbook(book):
    try:
        rows = fetch_in_svl_rows()
        if not rows:
            print("没有找到符合条件的 IN SVL 数据。")
            return None

        sheet = get_or_create_sheet(book, SHEET_NAME)
        ensure_headers(sheet, "A1", HEADERS)
        clear_detail_range(sheet, "A", "I")
        write_table(sheet, "A2", rows)

        last_row = len(rows) + 1
        autofill_range(sheet, "M2:Q2", last_row)
        apply_basic_format(sheet, "A:Q")

        print("-" * 30)
        print("IN SVL 完成")
        print(f"IN SVL 抽取 {len(rows)} 条")
        print("-" * 30)
        return SHEET_NAME

    except Exception as exc:
        print(f"运行出错: {exc}")
        return None
