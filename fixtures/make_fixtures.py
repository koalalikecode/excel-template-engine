"""Create the .xlsx templates used by src/office.test.ts.

They are written with XlsxWriter, not ExcelJS, so that the engine is tested on files it did not
produce itself. XlsxWriter output follows what Excel saves.

    uv run --no-project --with xlsxwriter python3 fixtures/make_fixtures.py
"""
import io
import re
import struct
import zipfile
import zlib
from pathlib import Path

import xlsxwriter

HERE = Path(__file__).parent


def png(width, height, rgb):
    chunk = lambda kind, data: struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))
    rows = b"".join(b"\0" + bytes(rgb) * width for _ in range(height))
    return io.BytesIO(
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0))
        + chunk(b"IDAT", zlib.compress(rows))
        + chunk(b"IEND", b"")
    )


def patch(path, member, edit):
    """Rewrite one XML part, for features XlsxWriter cannot write."""
    source = zipfile.ZipFile(path)
    parts = [(info, source.read(info)) for info in source.infolist()]
    source.close()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as target:
        for info, content in parts:
            if info.filename == member:
                content = edit(content.decode()).encode()
            target.writestr(info, content)


def quotation():
    """One table with line formulas, native and generated totals, and most sheet features around it."""
    path = HERE / "quotation.xlsx"
    book = xlsxwriter.Workbook(path)
    f = lambda **kw: book.add_format({"font_name": "Arial", "font_size": 10, "valign": "vcenter", **kw})
    title = f(bold=True, font_size=16, align="center")
    head = f(bold=True, bg_color="#1F4E78", font_color="white", border=1, align="center")
    text, num = f(border=1, text_wrap=True), f(border=1, num_format="#,##0")
    pct = f(border=1, num_format="0.0%")
    total, money = f(bold=True, border=1), f(bold=True, border=1, num_format="#,##0")

    ws = book.add_worksheet("Báo giá")
    ws.set_column("A:A", 34)
    ws.set_column("B:F", 14)
    ws.merge_range("A1:F1", "BÁO GIÁ {{quote.no}}", title)
    ws.set_row(0, 30)
    bold, red = book.add_format({"bold": True}), book.add_format({"font_color": "red"})
    ws.write_rich_string("A2", "Khách hàng: ", bold, "{{customer", red, ".name}}", " (", bold, "{{customer.phone}}", ")")
    ws.write("A3", "Ngày")
    ws.write("B3", "{{quote.date}}", f(num_format="dd/mm/yyyy", align="left"))
    ws.write("C3", "Tỷ giá")
    ws.write("D3", "{{rate}}", f(num_format="#,##0"))
    ws.write_url("E3", "https://example.com/q/{{quote.no}}", string="Xem online")

    ws.write_row("A5", ["Hạng mục", "SL", "Đơn giá", "Thành tiền", "Tỷ trọng", "Lũy kế"], head)
    ws.write("A6", "{{#table items}}")
    ws.write("A7", "{{name}}", text)
    ws.write("B7", "{{qty}}", num)
    ws.write("C7", "{{price}}", num)
    ws.write_formula("D7", "=B7*C7*$D$3", num)
    ws.write_formula("E7", "=D7/SUM($D$7:$D$7)", pct)
    ws.write_formula("F7", "=SUM(D$7:D7)", num)
    ws.set_row(6, 24)
    ws.write_comment("C7", "Chưa gồm VAT")

    for row, (label, formula) in enumerate(
        [("Cộng", "=SUM(D7:D7)"), ("VAT 8%", "=D8*8%"), ("Tổng cộng", "=D8+D9")], start=8
    ):
        ws.merge_range(f"A{row}:C{row}", label, total)
        ws.write_formula(f"D{row}", formula, money)
    ws.write("A11", "Tổng số lượng")
    ws.write("B11", "{{#formula SUM qty}}")
    ws.write("A12", "Đơn giá cao nhất")
    ws.write("B12", "{{#formula MAX items.price}}")

    ws.merge_range("A14:B16", "Người lập\n{{author}}", f(align="center", text_wrap=True, border=1))
    ws.write("C14", "Thanh toán")
    ws.data_validation("D14", {"validate": "list", "source": ["Tiền mặt", "Chuyển khoản"]})
    ws.write("D14", "Chuyển khoản")
    ws.insert_image("E14", "stamp.png", {"image_data": png(60, 60, (200, 30, 30))})
    ws.conditional_format("A7:F7", {"type": "formula", "criteria": "=$C7>=1000", "format": book.add_format({"bg_color": "#FFF2CC"})})
    ws.freeze_panes(5, 0)
    ws.print_area("A1:F16")
    ws.repeat_rows(4)
    ws.write("H8", "ghi chú nội bộ, không in")

    summary = book.add_worksheet("Tổng hợp")
    summary.write("A1", "Tổng cộng")
    summary.write_formula("B1", "='Báo giá'!D10")
    summary.write("A2", "Tổng theo tên vùng")
    summary.write_formula("B2", "=SUM(ThanhTien)")
    book.define_name("ThanhTien", "='Báo giá'!$D$7:$D$7")
    book.add_worksheet("Trống")
    book.close()


def report():
    """Stacked, side-by-side and empty tables, an Excel table, and drag-filled formulas below."""
    path = HERE / "report.xlsx"
    book = xlsxwriter.Workbook(path)
    bold = book.add_format({"bold": True, "bottom": 1})
    ws = book.add_worksheet("Report")
    ws.set_column("A:I", 13)

    ws.add_table("A1:C3", {"name": "Sales", "columns": [{"header": "Region"}, {"header": "Units"}, {"header": "Revenue"}]})
    ws.write("A2", "{{#table sales}}")
    ws.write_row("A3", ["{{region}}", "{{units}}", "{{revenue}}"])
    ws.write("A5", "Sales total", bold)
    ws.write("B5", "{{#formula SUM units}}", bold)
    ws.write("C5", "{{#formula SUM C}}", bold)
    ws.write_formula("D5", "=SUM(Sales[Revenue])")

    ws.write_row("A7", ["Costs", "Amount", "", "Staff", "Tax"], bold)
    ws.write("A8", "{{#table costs}}")
    ws.write_row("A9", ["{{name}}", "{{amount}}"])
    ws.write("D8", "{{#table staff}}")
    ws.write_row("D9", ["{{name}}", "{{tax}}"])
    ws.write("A10", "Costs total", bold)
    ws.write("B10", "{{#formula SUM B}}", bold)
    ws.write("E10", "{{#formula SUM tax}}", bold)

    ws.write("A12", "Refunds", bold)
    ws.write("A13", "{{#table refunds}}")
    ws.write_row("A14", ["{{name}}", "{{amount}}"])
    ws.write("A15", "Refunds total", bold)
    ws.write("B15", "{{#formula SUM refunds.amount}}", bold)
    ws.write_formula("C15", "=SUM(B14:B14)", bold)

    ws.write("A17", "Orders", bold)
    ws.write("A18", "{{#table orders}}")
    ws.write_row("A19", ["{{id}}", "{{#formula SUM lines.price}}", "{{#formula COUNT lines.price}}"])
    ws.write("A20", "Orders total", bold)
    ws.write("B20", "{{#formula SUM B}}", bold)

    # Drag-filled formulas: Excel saves the first one and marks the others as shared.
    ws.write("A22", "Net", bold)
    for row, sign in ((23, 1), (24, 2), (25, 3)):
        ws.write(f"A{row}", sign)
        ws.write_formula(f"B{row}", f"=($C$5-$B$10-$B$15)*A{row}")
    book.close()

    def share(xml):
        xml = re.sub(r'<c r="B23"><f>(.*?)</f>', r'<c r="B23"><f t="shared" ref="B23:B25" si="0">\1</f>', xml)
        for cell in ("B24", "B25"):
            xml = re.sub(rf'<c r="{cell}"><f>.*?</f>', rf'<c r="{cell}"><f t="shared" si="0"/>', xml)
        assert xml.count('t="shared"') == 3
        return xml

    patch(path, "xl/worksheets/sheet1.xml", share)


quotation()
report()
