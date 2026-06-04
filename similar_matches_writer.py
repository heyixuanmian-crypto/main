import json
from pathlib import Path

from utils import (
    apply_basic_format,
    clear_detail_range,
    ensure_headers,
    get_or_create_sheet,
    write_table,
)

SHEET_NAME = "相似匹配"
HEADERS = [
    "源编码",
    "候选内部参考号",
    "产品名称(CN)",
    "产品名称(EN)",
    "产品名称(JP)",
    "匹配类型",
]


def load_similar_matches():
    path = Path(__file__).resolve().parent / "similar_matches.json"
    if not path.exists():
        raise FileNotFoundError(f"未找到匹配结果文件: {path}")

    with path.open("r", encoding="utf-8") as handle:
        data = json.load(handle)

    rows = []
    for source_code in sorted(data.keys()):
        entry = data[source_code]
        match_type = entry.get("type", "")
        for match in entry.get("matches", []):
            rows.append(
                [
                    source_code,
                    match.get("ref", ""),
                    match.get("cn", ""),
                    match.get("en", ""),
                    match.get("jp", ""),
                    match_type,
                ]
            )

    return rows


def write_similar_matches_to_workbook(book):
    try:
        rows = load_similar_matches()
        if not rows:
            print("没有找到任何相似匹配结果。")
            return None

        sheet = get_or_create_sheet(book, SHEET_NAME)
        ensure_headers(sheet, "A1", HEADERS)
        clear_detail_range(sheet, "A", "F")
        write_table(sheet, "A2", rows)
        apply_basic_format(sheet, "A:F")

        print("-" * 30)
        print("相似匹配 完成")
        print(f"相似匹配 写入 {len(rows)} 行")
        print("-" * 30)
        return SHEET_NAME

    except Exception as exc:
        print(f"写入相似匹配 sheet 出错: {exc}")
        return None
