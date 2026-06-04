from pathlib import Path

import xlwings as xw

from comparison_sheet_writer import write_comparison_result_to_workbook
from config import date_from, date_to, source_detail_file
from in_valuation_writer import write_in_svl_to_workbook
from legacy_stock_detail_importer import import_external_detail_to_workbook
from odoo_deliveries_writer import write_odoo_out_to_workbook
from odoo_products_writer import write_odoo_products_to_workbook
from odoo_receipts_writer import write_odoo_in_to_workbook
from out_valuation_writer import write_out_svl_to_workbook
from utils import build_output_filename, copy_template


TEMPLATE_NAME = "Template.xlsx"


def build_workbook(base_dir=None):
    base_dir = Path(base_dir or Path(__file__).resolve().parent)
    output_name = build_output_filename(date_from, date_to)
    output_path = copy_template(base_dir, TEMPLATE_NAME, output_name)

    app = xw.App(visible=False, add_book=False)
    app.display_alerts = False
    app.screen_updating = False

    book = None
    try:
        book = app.books.open(str(output_path))

        import_external_detail_to_workbook(
            source_file_path=base_dir / source_detail_file,
            book=book,
            date_from=date_from,
            date_to=date_to,
        )
        write_odoo_products_to_workbook(book)
        write_odoo_in_to_workbook(book)
        write_odoo_out_to_workbook(book)
        write_in_svl_to_workbook(book)
        write_out_svl_to_workbook(book)
        write_comparison_result_to_workbook(book)

        book.app.api.CalculateFull()
        book.save()
        print(f"已生成文件: {output_path}")
        return output_path

    finally:
        if book is not None:
            try:
                book.close()
            except Exception:
                pass
        app.quit()


def main():
    build_workbook()


if __name__ == "__main__":
    main()
