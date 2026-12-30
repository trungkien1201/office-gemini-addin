"""Create and verify synthetic Excel/Word integration fixtures using only the stdlib."""
import argparse
import base64
from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZIP_DEFLATED, ZipFile

REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
WORD = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
SHEET = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
LOGO = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jPioAAAAASUVORK5CYII=")


def content_types(parts):
    content = "".join(f'<Override PartName="/{name}" ContentType="{mime}"/>' for name, mime in parts.items())
    return ('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>'
            + content + '</Types>')


def relations(*items):
    return f'<Relationships xmlns="{PKG}">' + "".join(
        f'<Relationship Id="rId{i}" Type="{REL}/{kind}" Target="{target}"/>'
        for i, (kind, target) in enumerate(items, 1)) + "</Relationships>"


def workbook(target, label):
    headers = ["Name", "Amount", "Date", "Phone"] + [f"LongColumn{i:02d}_FixtureVeryLongLabel" for i in range(1, 39)]
    cols = ["A", "B", "C", "D"] + [chr(65+i) for i in range(4, 26)] + ["A"+chr(65+i) for i in range(16)]
    def value(row, j, v, number=False):
        address = cols[j] + str(row)
        return f'<c r="{address}"><v>{v}</v></c>' if number else f'<c r="{address}" t="inlineStr"><is><t>{v}</t></is></c>'
    rows = [f'<row r="1">{"".join(value(1, j, v) for j, v in enumerate(headers))}</row>']
    for i in range(2, 502):
        cells = value(i, 0, f"{label} Synthetic {i:03d}") + value(i, 1, 1000+i, True) + value(i, 2, "18/12/2026") + value(i, 3, "0900000000")
        cells += "".join(value(i, j, f"value-{j}-{i}") for j in range(4, len(headers)))
        rows.append(f'<row r="{i}">{cells}</row>')
    parts = {"xl/workbook.xml": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
             "xl/worksheets/sheet1.xml": "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
             "xl/tables/table1.xml": "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"}
    table_columns = "".join(f'<tableColumn id="{i}" name="{name}"/>' for i, name in enumerate(headers, 1))
    with ZipFile(target, "w", ZIP_DEFLATED) as package:
        package.writestr("[Content_Types].xml", content_types(parts))
        package.writestr("_rels/.rels", relations(("officeDocument", "xl/workbook.xml")))
        package.writestr("xl/_rels/workbook.xml.rels", relations(("worksheet", "worksheets/sheet1.xml")))
        package.writestr("xl/worksheets/_rels/sheet1.xml.rels", relations(("table", "../tables/table1.xml")))
        package.writestr("xl/workbook.xml", f'<workbook xmlns="{SHEET}" xmlns:r="{REL}"><sheets><sheet name="SyntheticData" sheetId="1" r:id="rId1"/></sheets></workbook>')
        package.writestr("xl/worksheets/sheet1.xml", f'<worksheet xmlns="{SHEET}" xmlns:r="{REL}"><sheetData>{"".join(rows)}</sheetData>'
                         '<tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>')
        package.writestr("xl/tables/table1.xml", f'<table xmlns="{SHEET}" id="1" name="FixtureTable" displayName="FixtureTable" ref="A1:AP501" totalsRowShown="0">'
                         f'<autoFilter ref="A1:AP501"/><tableColumns count="{len(headers)}">{table_columns}</tableColumns></table>')


def word_template(target):
    types = {"word/document.xml": "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
             "word/header1.xml": "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
             "word/footer1.xml": "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"}
    para = lambda text: f'<w:p><w:r><w:t>{text}</w:t></w:r></w:p>'
    logo = ('<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">'
            '<wp:extent cx="270000" cy="270000"/><wp:docPr id="1" name="Logo fixture"/>'
            '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
            '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr>'
            '<pic:cNvPr id="0" name="Logo fixture"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId3"/>'
            '<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/>'
            '<a:ext cx="270000" cy="270000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
            '</pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>')
    body = (logo + '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val="005A9C"/>'
            '<w:sz w:val="28"/></w:rPr><w:t>{{Name}}</w:t></w:r></w:p>'
            '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="6800"/></w:tblGrid><w:tr><w:tc>' +
            para("TABLE-UNCHANGED · {{Amount}} · {{Date}} · {{Phone}}") + '</w:tc></w:tr></w:tbl>'
            '<w:p><w:r><w:br w:type="page"/></w:r></w:p>' + para("PAGE TWO {{RepeatName}}") +
            "".join(para(f"{{{{LongColumn{i:02d}_FixtureVeryLongLabel}}}}") for i in range(1, 39)) +
            '<w:sectPr><w:headerReference w:type="default" r:id="rId1"/><w:footerReference w:type="default" r:id="rId2"/></w:sectPr>')
    with ZipFile(target, "w", ZIP_DEFLATED) as package:
        package.writestr("[Content_Types].xml", content_types(types))
        package.writestr("_rels/.rels", relations(("officeDocument", "word/document.xml")))
        package.writestr("word/_rels/document.xml.rels", relations(("header", "header1.xml"), ("footer", "footer1.xml"), ("image", "media/logo.png")))
        package.writestr("word/media/logo.png", LOGO)
        package.writestr("word/document.xml", f'<w:document xmlns:w="{WORD}" xmlns:r="{REL}"><w:body>{body}</w:body></w:document>')
        package.writestr("word/header1.xml", f'<w:hdr xmlns:w="{WORD}">{para("HEADER {{Name}}")}</w:hdr>')
        package.writestr("word/footer1.xml", f'<w:ftr xmlns:w="{WORD}">{para("FOOTER {{Name}}")}<w:p><w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p></w:ftr>')


def verify(output):
    from pypdf import PdfReader
    outputs = sorted(output.glob("*.docx"))
    assert len(outputs) == 2, outputs
    for file in outputs:
        with ZipFile(file) as content:
            doc = content.read("word/document.xml").decode()
            h = content.read("word/header1.xml").decode()
            f = content.read("word/footer1.xml").decode()
            assert "TABLE-UNCHANGED" in doc and "005A9C" in doc and "center" in doc
            assert content.read("word/media/logo.png") == LOGO
            assert "Synthetic" in h and "Synthetic" in f and "{{Name}}" not in doc + h + f
            value = "".join(ElementTree.fromstring(h).itertext()).replace("HEADER ", "")
            assert value == f"ALPHA Synthetic {int(file.stem) + 1:03d}"
            assert value in doc and value in f and "0900000000" in doc
        pdf = PdfReader(file.with_suffix(".pdf"))
        assert len(pdf.pages) == 3 and pdf.pages[0].images
        for page in pdf.pages:
            text = page.extract_text()
            assert "HEADER " + value in text and "FOOTER " + value in text
        print(f"{file.name} verified; PDF pages={len(pdf.pages)}; matched logo/header/footer={value}")


def review_template(target, page_count):
    doc_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
    body = []
    for page in range(1, page_count + 1):
        page_break = '<w:pPr><w:pageBreakBefore/></w:pPr>' if page > 1 else ''
        body.append(f'<w:p>{page_break}<w:r><w:t>Trang thử nghiệm {page}</w:t></w:r></w:p>')
        body.append('<w:p><w:r><w:rPr><w:b/><w:color w:val="005A9C"/></w:rPr>'
                    '<w:t>Báo cáo  thử nghiệm! còn lỗi.</w:t></w:r></w:p>')
        body.append('<w:p><w:r><w:t>Đơn vị đã gữi văn bẳn tới người phụ trach.</w:t></w:r></w:p>')
        body.append('<w:p><w:r><w:t>Kinh phí: 1.000 đồng (Bằng chữ: Hai nghìn đồng)</w:t></w:r></w:p>')
        body.append('<w:p><w:r><w:t>Nội dung giả lập lặp lại để kiểm tra việc đối chiếu các đoạn nằm cách xa nhau.</w:t></w:r></w:p>')
    with ZipFile(target, "w", ZIP_DEFLATED) as package:
        package.writestr("[Content_Types].xml", content_types({"word/document.xml": doc_type}))
        package.writestr("_rels/.rels", relations(("officeDocument", "word/document.xml")))
        package.writestr("word/document.xml", f'<w:document xmlns:w="{WORD}"><w:body>{"".join(body)}</w:body></w:document>')


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("root", type=Path)
    parser.add_argument("--verify", action="store_true")
    parser.add_argument("--output", type=Path)
    parser.add_argument("--review", action="store_true")
    args = parser.parse_args()
    if args.verify:
        verify(args.output or args.root / "export")
    elif args.review:
        args.root.mkdir(parents=True, exist_ok=True)
        for count in (1, 10, 50, 100):
            review_template(args.root / f"WordReviewFixture-{count:03d}.docx", count)
    else:
        for folder in ("source-a", "source-b", "export"):
            (args.root / folder).mkdir(parents=True, exist_ok=True)
        workbook(args.root / "source-a" / "TwinFixture.xlsx", "ALPHA")
        workbook(args.root / "source-b" / "TwinFixture.xlsx", "BETA")
        word_template(args.root / "SmartWordFixture.docx")
        word_template(args.root / "AnotherWordFixture.docx")
