import xmlrpc.client

from config import api_key, db, url, username
from utils import apply_basic_format, clear_detail_range, ensure_headers, get_or_create_sheet, write_table


TARGET_MODEL = "product.product"
SHEET_NAME = "Odoo製品"
DOMAIN = [
    ("active", "=", True),
    ("type", "=", "consu"),
]

FIELDS_TO_EXPORT = [
    "name_cn",
    "name_en",
    "name_jp",
    "default_code",
]

HEADERS = [
    "产品名称(CN)",
    "产品名称(EN)",
    "产品名称(JP)",
    "内部参考号",
]


def odoo_call(models, uid, model, method, args=None, kwargs=None):
    if args is None:
        args = []
    if kwargs is None:
        kwargs = {}

    return models.execute_kw(db, uid, api_key, model, method, args, kwargs)


def normalize_cell_value(value):
    if value is False or value is None:
        return ""
    if isinstance(value, list):
        return value[1] if len(value) >= 2 else str(value)
    return value


def fetch_product_rows():
    common = xmlrpc.client.ServerProxy(f"{url}/xmlrpc/2/common")
    uid = common.authenticate(db, username, api_key, {})
    if not uid:
        raise RuntimeError("认证失败，请检查 config.py 里的连接信息。")

    models = xmlrpc.client.ServerProxy(f"{url}/xmlrpc/2/object")
    print(f"正在从模型 {TARGET_MODEL} 获取数据...")

    record_ids = odoo_call(models, uid, TARGET_MODEL, "search", [DOMAIN])
    if not record_ids:
        return []

    records = odoo_call(
        models,
        uid,
        TARGET_MODEL,
        "read",
        [record_ids, FIELDS_TO_EXPORT],
        {"context": {"lang": "zh_CN"}},
    )

    return [
        [normalize_cell_value(record.get(field, "")) for field in FIELDS_TO_EXPORT]
        for record in records
    ]


def write_odoo_products_to_workbook(book):
    try:
        rows = fetch_product_rows()
        if not rows:
            print("没有找到任何符合条件的数据。")
            return None

        sheet = get_or_create_sheet(book, SHEET_NAME)
        ensure_headers(sheet, "A1", HEADERS)
        clear_detail_range(sheet, "A", "D")
        write_table(sheet, "A2", rows)
        apply_basic_format(sheet, "A:D")

        print("-" * 30)
        print("Odoo製品 完成")
        print(f"Odoo製品 抽取 {len(rows)} 条")
        print("-" * 30)
        return SHEET_NAME

    except Exception as exc:
        print(f"运行出错: {exc}")
        return None
