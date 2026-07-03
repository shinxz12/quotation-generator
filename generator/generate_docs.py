import argparse
import json
import re
from copy import deepcopy
from pathlib import Path

from docx import Document

ROOT = Path(__file__).resolve().parent
OUTPUT = ROOT / "output"
CONTRACT_TEMPLATE = next(ROOT.glob("2. Hợp đồng*.docx"), None) or next(ROOT.glob("2. Hợp*.docx"))
ACCEPTANCE_TEMPLATE = next(ROOT.glob("3. Biên bản*.docx"), None) or next(ROOT.glob("3. Biên*.docx"))

ADDRESSES = {
    "UBND Xã Bình Chánh": "Số 345 Đường Trịnh Như Khuê, Xã Bình Chánh, TP. Hồ Chí Minh",
    "UBND Phường Phú Thọ": "Số 233-235 Lê Đại Hành, Phường Phú Thọ, TP. Hồ Chí Minh",
    "UBND Phường Phú Hòa Đông": "Số 269 Tỉnh Lộ 8, Xã Phú Hòa Đông, TP. Hồ Chí Minh",
    "Trung Tâm Hành Chính Công": "Số 86 Lê Thánh Tôn, Phường Sài Gòn, TP. Hồ Chí Minh",
    "UBND Gia Định": "Số 58 Hoàng Hoa Thám, Phường Gia Định, TP. Hồ Chí Minh",
    "UBND Tân Thuận": "Số 342 Huỳnh Tấn Phát, Phường Tân Thuận, TP. Hồ Chí Minh",
    "UBND Bà Điểm": "Số 14/9 Phan Văn Hớn, Xã Bà Điểm, TP. Hồ Chí Minh",
    "UBND Xã Bình Giã": "Hàng 1, Ấp Vĩnh Bình, Xã Bình Giã, TP. Hồ Chí Minh",
    "UBND Phường Bình Dã": "Hàng 1, Ấp Vĩnh Bình, Xã Bình Giã, TP. Hồ Chí Minh",
    "UBND Bàn cờ": "Số 296-298 Nguyễn Thiện Thuật, Phường Bàn Cờ, TP. Hồ Chí Minh",
    "UBND Xuân Hòa": "Số 99-99A Trần Quốc Thảo, Phường Xuân Hòa, TP. Hồ Chí Minh",
    "UBND Phường Bình Hưng": "Số A10/26A Đường Số 10, Xã Bình Hưng, TP. Hồ Chí Minh",
    "UBND Phường Hưng Long": "Số 564 Đoàn Nguyễn Tuấn, Xã Hưng Long, TP. Hồ Chí Minh",
    "UBND Hạnh Thông": "Số 306 Nguyễn Văn Nghi, Phường Hạnh Thông, TP. Hồ Chí Minh",
    "UBND Phường Cầu Ông Lãnh": "Số 105 Trần Đình Xu, Phường Cầu Ông Lãnh, TP. Hồ Chí Minh",
    "UBND Minh Phụng": "Số 139B Thuận Kiều, Phường Minh Phụng, TP. Hồ Chí Minh",
    "UBND Tân Định": "Số 58B Nguyễn Đình Chiểu, Phường Tân Định, TP. Hồ Chí Minh",
    "UBND Phường Dĩ An": "Đường Số 10, Phường Dĩ An, TP. Hồ Chí Minh",
    "UBND Phường Lái Thiêu": "Khu Phố Chợ, Phường Lái Thiêu, TP. Hồ Chí Minh",
    "UBND Phường Xóm Chiếu": "Số 18 Đoàn Như Hài, Phường Xóm Chiếu, TP. Hồ Chí Minh",
    "UBND Phường Phú Nhuận": "Số 159 Nguyễn Văn Trỗi, Phường Phú Nhuận, TP. Hồ Chí Minh",
    "UBND Phường Sài Gòn": "Số 45-47 Lê Duẩn, Phường Sài Gòn, TP. Hồ Chí Minh",
}


def fmt(value):
    return f"{round(value):,}"


def replace_paragraph(paragraph, replacements):
    original = paragraph.text
    updated = original
    for old, new in replacements:
        updated = updated.replace(old, new)
    if updated == original:
        return
    if not paragraph.runs:
        paragraph.add_run(updated)
        return
    paragraph.runs[0].text = updated
    for run in paragraph.runs[1:]:
        run.text = ""


def replace_everywhere(doc, replacements):
    for paragraph in doc.paragraphs:
        replace_paragraph(paragraph, replacements)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    replace_paragraph(paragraph, replacements)
    for section in doc.sections:
        for container in (section.header, section.footer):
            for paragraph in container.paragraphs:
                replace_paragraph(paragraph, replacements)


def set_cell(cell, text):
    paragraphs = cell.paragraphs
    if not paragraphs:
        cell.add_paragraph(str(text))
        return
    paragraph = paragraphs[0]
    if paragraph.runs:
        paragraph.runs[0].text = str(text)
        for run in paragraph.runs[1:]:
            run.text = ""
    else:
        paragraph.add_run(str(text))
    for extra in paragraphs[1:]:
        for run in extra.runs:
            run.text = ""


def append_row(table, template_xml):
    table._tbl.append(deepcopy(template_xml))
    return table.rows[-1]


def rebuild_financial_table(table, unit):
    header = deepcopy(table.rows[0]._tr)
    section_tpl = deepcopy(table.rows[1]._tr)
    item_tpl = deepcopy(table.rows[2]._tr)
    summary_tpls = [deepcopy(table.rows[index]._tr) for index in range(len(table.rows) - 5, len(table.rows))]
    for row in list(table.rows):
        table._tbl.remove(row._tr)
    table._tbl.append(header)
    romans = ["I", "II", "III", "IV", "V"]
    for section_index, section in enumerate(unit["sections"]):
        row = append_row(table, section_tpl)
        set_cell(row.cells[0], romans[section_index])
        set_cell(row.cells[1], section["name"])
        set_cell(row.cells[5], fmt(section["subtotal"]))
        for item_index, item in enumerate(section["items"], 1):
            row = append_row(table, item_tpl)
            values = [item_index, item["description"], item["unit"], item["qty"], fmt(item["unitPrice"]), fmt(item["amount"])]
            for index, value in enumerate(values):
                set_cell(row.cells[index], value)
    summaries = [
        ("TỔNG TIỀN", unit["baseTotal"]),
        ("PHÍ DỊCH VỤ", unit["serviceFee"]),
        ("TỔNG TIỀN TRƯỚC THUẾ", unit["preTax"]),
        ("THUẾ VAT (8%)", unit["vat"]),
        ("THÀNH TIỀN SAU THUẾ", unit["afterTax"]),
    ]
    for template_xml, (label, value) in zip(summary_tpls, summaries):
        row = append_row(table, template_xml)
        set_cell(row.cells[0], label)
        set_cell(row.cells[5], fmt(value))


def make_document(template, destination, unit, table_index, address):
    doc = Document(template)
    day = unit["dateIso"][8:10]
    month = unit["dateIso"][5:7]
    replacements = [
        ("011006/2026/HDDV/ SUNEDU -TECHINO/FIX", unit["contractNo"]),
        ("010806/2026/HDDV/ SUNEDU -TECHINO/FIX", unit["contractNo"]),
        ("UBND Xóm Chiếu", unit["name"]),
        ("UBND Phường Sài Gòn", unit["name"]),
        ("18 Đoàn Như Hài, Phường Xóm Chiếu, TP. Hồ Chí Minh", address.replace("Số ", "", 1)),
        ("45-47 Lê Duẩn, Phường Sài Gòn, TP. Hồ Chí Minh", address.replace("Số ", "", 1)),
        ("7,136,640", fmt(unit["afterTax"])),
        ("3,628,800", fmt(unit["afterTax"])),
        ("Bảy triệu một trăm ba mươi sáu nghìn sáu trăm bốn mươi đồng", unit["amountWords"]),
        ("Ba triệu sáu trăm hai mươi tám nghìn tám trăm đồng", unit["amountWords"]),
        ("ngày      tháng      năm 2026", f"ngày {day} tháng {month} năm 2026"),
        ("ngày     tháng      năm 2026", f"ngày {day} tháng {month} năm 2026"),
        ("ngày      tháng     năm 2026", f"ngày {day} tháng {month} năm 2026"),
    ]
    replace_everywhere(doc, replacements)
    rebuild_financial_table(doc.tables[table_index], unit)
    doc.save(destination)


def generate_documents(
    manifest_path,
    output,
    addresses_path=None,
    contract_template=CONTRACT_TEMPLATE,
    acceptance_template=ACCEPTANCE_TEMPLATE,
):
    output = Path(output)
    manifest_path = Path(manifest_path)
    units = json.loads(manifest_path.read_text())
    addresses = dict(ADDRESSES)
    if addresses_path:
        addresses.update(json.loads(Path(addresses_path).read_text()))
    for unit in units:
        folder = output / unit["folderName"]
        folder.mkdir(parents=True, exist_ok=True)
        contract = folder / f"{unit['folderName']}_HDDV.docx"
        acceptance = folder / f"{unit['folderName']}_BBNT.docx"
        if unit["name"] not in addresses:
            raise ValueError(f"Thiếu địa chỉ: {unit['name']}")
        make_document(
            Path(contract_template), contract, unit, 3, addresses[unit["name"]]
        )
        make_document(
            Path(acceptance_template), acceptance, unit, 1, addresses[unit["name"]]
        )
        unit["contractFile"] = str(contract)
        unit["acceptanceFile"] = str(acceptance)
    manifest_path.write_text(json.dumps(units, ensure_ascii=False, indent=2))
    print(
        f"Generated {len(units)} contracts and "
        f"{len(units)} acceptance records."
    )


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--manifest", default=str(OUTPUT / "manifest.json"))
    parser.add_argument("--output", default=str(OUTPUT))
    parser.add_argument("--contract-template", default=str(CONTRACT_TEMPLATE))
    parser.add_argument("--acceptance-template", default=str(ACCEPTANCE_TEMPLATE))
    parser.add_argument("--addresses")
    args = parser.parse_args()
    generate_documents(
        manifest_path=Path(args.manifest),
        output=Path(args.output),
        addresses_path=Path(args.addresses) if args.addresses else None,
        contract_template=Path(args.contract_template),
        acceptance_template=Path(args.acceptance_template),
    )


if __name__ == "__main__":
    main()
