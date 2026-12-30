"""Generate standalone synthetic Office fixtures for internal beta 1.0.0.36."""

import argparse
import json
from pathlib import Path
from xml.sax.saxutils import escape
from zipfile import ZIP_DEFLATED, ZipFile

from importlib.util import module_from_spec, spec_from_file_location

spec = spec_from_file_location("office_fixture", Path(__file__).with_name("Create-SmartTemplateFixture.py"))
office = module_from_spec(spec)
spec.loader.exec_module(office)


def worksheet(path, sheet_name, headers, rows, formatted=()):
    def cell(address, value, column):
        if value is None:
            return ""
        if isinstance(value, tuple):
            formula, error = value
            return f'<c r="{address}" t="e"><f>{escape(formula)}</f><v>{error}</v></c>'
        if isinstance(value, (int, float)):
            return f'<c r="{address}"><v>{value}</v></c>'
        style = ' s="1"' if column in formatted and address[1:] != '1' else ''
        return f'<c r="{address}" t="inlineStr"{style}><is><t xml:space="preserve">{escape(value)}</t></is></c>'

    content = []
    for index, row in enumerate((headers, *rows), 1):
        cells = "".join(cell(chr(65 + col) + str(index), value, col) for col, value in enumerate(row))
        content.append(f'<row r="{index}">{cells}</row>')
    last_cell = chr(64 + len(headers)) + str(len(rows) + 1)
    book_type = "application/vnd.openxmlformats-officedocument.spreadsheetml."
    with ZipFile(path, "w", ZIP_DEFLATED) as package:
        package.writestr("[Content_Types].xml", office.content_types({"xl/workbook.xml": book_type + "sheet.main+xml",
            "xl/worksheets/sheet1.xml": book_type + "worksheet+xml", "xl/styles.xml": book_type + "styles+xml"}))
        package.writestr("_rels/.rels", office.relations(("officeDocument", "xl/workbook.xml")))
        package.writestr("xl/_rels/workbook.xml.rels", office.relations(("worksheet", "worksheets/sheet1.xml"), ("styles", "styles.xml")))
        package.writestr("xl/workbook.xml", f'<workbook xmlns="{office.SHEET}" xmlns:r="{office.REL}"><sheets>'
                         f'<sheet name="{sheet_name}" sheetId="1" r:id="rId1"/></sheets></workbook>')
        package.writestr("xl/worksheets/sheet1.xml", f'<worksheet xmlns="{office.SHEET}"><cols>'
                         f'<col min="1" max="{len(headers)}" width="23" customWidth="1"/></cols><sheetData>{"".join(content)}</sheetData>'
                         f'<autoFilter ref="A1:{last_cell}"/></worksheet>')
        package.writestr("xl/styles.xml", f'<styleSheet xmlns="{office.SHEET}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
                         '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
                         '<borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
                         '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
                         '<xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>'
                         '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')


def paragraph(text):
    return f'<w:p><w:r><w:t xml:space="preserve">{escape(text)}</w:t></w:r></w:p>'


def docx(path, body, brand=False):
    prefix = "application/vnd.openxmlformats-officedocument.wordprocessingml."
    parts = {"word/document.xml": prefix + "document.main+xml"}
    section = ''
    if brand:
        parts.update({"word/header1.xml": prefix + "header+xml", "word/footer1.xml": prefix + "footer+xml"})
        section = '<w:headerReference w:type="default" r:id="rId1"/><w:footerReference w:type="default" r:id="rId2"/>'
    with ZipFile(path, "w", ZIP_DEFLATED) as package:
        package.writestr("[Content_Types].xml", office.content_types(parts))
        package.writestr("_rels/.rels", office.relations(("officeDocument", "word/document.xml")))
        if brand:
            package.writestr("word/_rels/document.xml.rels", office.relations(("header", "header1.xml"), ("footer", "footer1.xml")))
            package.writestr("word/_rels/header1.xml.rels", office.relations(("image", "media/logo.png")))
            package.writestr("word/media/logo.png", office.LOGO)
            logo = ('<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
                    '<wp:extent cx="228600" cy="228600"/><wp:docPr id="1" name="Logo thử nghiệm"/>'
                    '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData '
                    'uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
                    '<pic:nvPicPr><pic:cNvPr id="0" name="Logo"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/>'
                    '<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:prstGeom prst="rect"><a:avLst/>'
                    '</a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>')
            package.writestr("word/header1.xml", f'<w:hdr xmlns:w="{office.WORD}" xmlns:r="{office.REL}">{logo}'
                             f'{paragraph("ĐƠN VỊ GIẢ LẬP · HỢP ĐỒNG NỘI BỘ")}</w:hdr>')
            package.writestr("word/footer1.xml", f'<w:ftr xmlns:w="{office.WORD}">{paragraph("TÀI LIỆU KIỂM THỬ · Trang")}'
                             '<w:p><w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p></w:ftr>')
        package.writestr("word/document.xml", f'<w:document xmlns:w="{office.WORD}" xmlns:r="{office.REL}"><w:body>{body}'
                         f'<w:sectPr>{section}<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1701"/></w:sectPr>'
                         '</w:body></w:document>')


def table(rows):
    return '<w:tbl><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4"/><w:bottom w:val="single" w:sz="4"/>' \
           '<w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/></w:tblBorders></w:tblPr>' \
           '<w:tblGrid><w:gridCol w:w="3500"/><w:gridCol w:w="5200"/></w:tblGrid>' + ''.join(
               '<w:tr>' + ''.join('<w:tc>' + paragraph(value) + '</w:tc>' for value in row) + '</w:tr>' for row in rows) + '</w:tbl>'


CORPUS = [
    ("Hành chính", "Phòng tổng hợp đã gữi văn bản đến bộ phận phụ trách.", "gữi", "gửi"),
    ("Báo cáo", "Số liệu đã được đối chiếu và cập nhậc đến ngày 15/08/2026.", "cập nhậc", "cập nhật"),
    ("Hợp đồng", "Hai bên có trach nhiệm thực hiện các điều khoản và giữ nguyên mức phí 5.000.000 đồng.", "trach", "trách"),
    ("Thông báo", "Người tham gia cần có măt tại hội trường trước 08:30.", "măt", "mặt"),
    ("Quyết định", "Điều 2. Quyết đinh này có hiệu lực kể từ ngày ký.", "Quyết đinh", "Quyết định"),
    ("Biên bản", "Biên bản được lập thành hai bãn và đọc lại cho các bên cùng nghe.", "bãn", "bản"),
    ("Số liệu và bảng", "Chỉ tiêu đã được tổng hơp. Số lượng: 25 bộ. Mã: MA-2026-01.", "tổng hơp", "tổng hợp"),
    ("Hành chính đúng", "Đơn vị lưu hồ sơ tại bộ phận văn thư.", "", ""),
    ("Hợp đồng đúng", "Mức phí dịch vụ là 5.000.000 đồng và được giữ nguyên theo thỏa thuận.", "", ""),
    ("Ngày và mã đúng", "Hồ sơ MA-2026-01 được kiểm tra vào ngày 15/08/2026 lúc 08:30.", "", ""),
]


def main(output):
    output.mkdir(parents=True, exist_ok=True)
    worksheet(output / "Excel_KiemTraDuLieu.xlsx", "KiemTra", ("Mã", "Ngày", "SĐT", "Chỉ tiêu", "Kết quả"), [
        ("MA-001", "15/08/2026", "0900000001", 12, ("1/0", "#DIV/0!")),
        ("MA-001", "31/02/2026", None, "không phải số", ("NA()", "#N/A")),
        ("MA-003", None, "SĐT-LOI", 0, ("VALUE(\"abc\")", "#VALUE!")),
        ("MA-004", "2026-08-16", "0900000004", 25, None),
        (" MA-005 ", "16/08/2026", "0900000005", None, None)], (0, 2))
    worksheet(output / "Excel_DanhSachNhanVien.xlsx", "NhanVienGiaLap", ("HoTen", "NgaySinh", "CCCD", "ChucVu", "SoDienThoai", "MucLuong"), [
        (f"Nhân viên giả lập {i:03d}", f"{(i % 27) + 1:02d}/{(i % 12) + 1:02d}/{1980 + i % 22}",
         f"00000000{i:04d}", ("Nhân viên", "Điều phối", "Kỹ thuật")[i % 3], f"000000{i:04d}", 9_000_000 + i * 100_000)
        for i in range(1, 101)], (2, 4))
    page_break = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'
    contract = paragraph("HỢP ĐỒNG LAO ĐỘNG · MẪU GIẢ LẬP") + paragraph("Bên B: {{HoTen}}") + table([
        ("Ngày sinh", "{{NgaySinh}}"), ("CCCD giả lập", "{{CCCD}}"), ("Chức vụ", "{{ChucVu}}"),
        ("Điện thoại giả lập", "{{SoDienThoai}}"), ("Mức lương", "{{MucLuong}}")]) + paragraph("Điều 1. Công việc được giao theo vị trí trong bảng.")
    contract += page_break + paragraph("Điều 2. Điều khoản và ký xác nhận") + table([
        ("ĐẠI DIỆN ĐƠN VỊ", "NGƯỜI LAO ĐỘNG"), ("(Ký, ghi họ tên)", "(Ký, ghi họ tên)"), ("Đại diện giả lập", "{{HoTen}}")])
    docx(output / "Word_MauHopDong.docx", contract, brand=True)
    mixed = '<w:p><w:r><w:rPr><w:b/><w:color w:val="005A9C"/></w:rPr><w:t xml:space="preserve">KẾT QUẢ: </w:t></w:r>' \
            '<w:r><w:t>Văn bẳn  đã gửi ,đã nhận!!</w:t></w:r></w:p>'
    sample = mixed + paragraph("người soạn soạn đã hoàn thành (bản nháp.") + ''.join(paragraph(row[1]) for row in CORPUS)
    docx(output / "Word_KiemTraChinhTa.docx", sample)
    repeated = "Bộ phận thử nghiệm cần xác nhận đầy đủ nội dung trước khi ký văn bản giả lập."
    deep = ''.join(paragraph(line) for line in ["Điều 1. Phạm vi", "1. Xác nhận dữ liệu.", "Ngày bàn giao: 15/08/2026", "Số lượng: 25 bộ", repeated,
        "Kinh phí: 1.000 đồng (Bằng chữ: Hai nghìn đồng)", "Xem khoản 3 Điều 1."])
    deep += page_break + paragraph("Ngày bàn giao: ngày 16 tháng 08 năm 2026") + table([("Số lượng", "28 bộ")]) + paragraph(repeated)
    docx(output / "Word_KiemTraChuyenSau.docx", deep)
    (output / "Corpus_RaSoatAI.json").write_text(json.dumps([
        {"kind": kind, "text": text, "original": original, "replacement": replacement}
        for kind, text, original, replacement in CORPUS], ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    for path in output.glob("*.docx"):
        with ZipFile(path) as package:
            assert package.testzip() is None and "word/document.xml" in package.namelist()
    for path in output.glob("*.xlsx"):
        with ZipFile(path) as package:
            assert package.testzip() is None and "xl/worksheets/sheet1.xml" in package.namelist()


if __name__ == "__main__":
    cli = argparse.ArgumentParser()
    cli.add_argument("output", type=Path)
    main(cli.parse_args().output)
