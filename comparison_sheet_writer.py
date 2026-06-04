from utils import apply_basic_format, autofill_range, get_or_create_sheet


SHEET_NAME = "比較結果"


def get_spilled_last_row(sheet, anchor_col="A", min_row=2):
    last_row = sheet.cells.last_cell.row
    used_row = sheet.range(f"{anchor_col}{last_row}").end("up").row
    return max(used_row, min_row)


def write_comparison_result_to_workbook(book):
    try:
        sheet = get_or_create_sheet(book, SHEET_NAME)

        # A2 是动态数组公式，先让 Excel 计算出实际展开结果，
        # 再按 A 列真实行数去下拉 B:AF 的模板公式。
        book.app.api.CalculateFull()
        last_row = get_spilled_last_row(sheet, anchor_col="A", min_row=2)

        autofill_range(sheet, "B2:AF2", last_row)
        apply_basic_format(sheet, "A:AF")

        print("-" * 30)
        print("比較結果 完成")
        print(f"比較結果 填充 {max(last_row - 1, 0)} 行")
        print("-" * 30)
        return SHEET_NAME

    except Exception as exc:
        print(f"写入比較結果 sheet 出错: {exc}")
        return None
