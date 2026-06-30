import json
import re
import shutil
import subprocess
import sys
from collections import defaultdict
from copy import copy
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook
from docx import Document

PROJECT_ROOT = Path(__file__).resolve().parents[2]
FORMAT_ROOT = PROJECT_ROOT / "generator"


def formula_rows(formula):
    text = str(formula or "")
    rows = set()
    for start, end in re.findall(r"[A-Za-z]+(\d+):[A-Za-z]+(\d+)", text):
        rows.update(range(int(start), int(end) + 1))
    stripped = re.sub(r"[A-Za-z]+\d+:[A-Za-z]+\d+", "", text)
    rows.update(int(value) for value in re.findall(r"[A-Za-z]+(\d+)", stripped))
    return sorted(rows)


def clean_name(value):
    return re.sub(r"^\d+\.\s*", "", str(value or "").strip())


def parse_source(path):
    formula_book = load_workbook(path, data_only=False)
    value_book = load_workbook(path, data_only=True)
    formula_sheet = formula_book[formula_book.sheetnames[0]]
    value_sheet = value_book[value_book.sheetnames[0]]
    unit_rows = formula_rows(formula_sheet["G2"].value)
    active_date = None
    dates = {}
    for row in range(2, value_sheet.max_row + 1):
        raw = value_sheet.cell(row, 1).value
        if isinstance(raw, datetime):
            active_date = raw
        if active_date:
            dates[row] = active_date

    units = []
    for source_row in unit_rows:
        section_rows = formula_rows(formula_sheet.cell(source_row, 7).value)
        sections = []
        service_fee = 0
        for section_row in section_rows:
            section_name = str(value_sheet.cell(section_row, 3).value or "").strip()
            subtotal = int(round(value_sheet.cell(section_row, 7).value or 0))
            if re.search(r"PHÍ (DỊCH VỤ|QUẢN LÝ)", section_name, re.I):
                service_fee += subtotal
                continue
            items = []
            for item_row in formula_rows(formula_sheet.cell(section_row, 7).value):
                if item_row == section_row:
                    continue
                description = str(value_sheet.cell(item_row, 3).value or "").strip()
                unit = str(value_sheet.cell(item_row, 4).value or "").strip()
                if not description or not unit:
                    continue
                qty = float(value_sheet.cell(item_row, 5).value or 0)
                unit_price = float(value_sheet.cell(item_row, 6).value or 0)
                amount = int(round(value_sheet.cell(item_row, 7).value or 0))
                if round(qty * unit_price) != amount:
                    raise ValueError(f"Dòng {item_row}: thành tiền không khớp SL × đơn giá")
                items.append({
                    "sourceRow": item_row, "description": description, "unit": unit,
                    "qty": qty, "unitPrice": unit_price, "amount": amount,
                })
            if sum(item["amount"] for item in items) != subtotal:
                raise ValueError(f"Dòng {section_row}: subtotal không khớp chi tiết")
            sections.append({
                "sourceRow": section_row, "name": section_name,
                "subtotal": subtotal, "items": items,
            })
        pre_tax = int(round(value_sheet.cell(source_row, 7).value or 0))
        vat = int(round(value_sheet.cell(source_row, 8).value or 0))
        after_tax = int(round(value_sheet.cell(source_row, 9).value or 0))
        if pre_tax + vat != after_tax:
            raise ValueError(f"Dòng {source_row}: tổng sau VAT không khớp")
        units.append({
            "sourceRow": source_row,
            "name": clean_name(value_sheet.cell(source_row, 2).value),
            "dateIso": dates[source_row].strftime("%Y-%m-%d"),
            "sections": sections,
            "baseTotal": pre_tax - service_fee,
            "serviceFee": service_fee,
            "preTax": pre_tax,
            "vat": vat,
            "afterTax": after_tax,
        })
    assign_contract_numbers(units)
    formula_book.close()
    value_book.close()
    return units


def assign_contract_numbers(units):
    counts = defaultdict(int)
    for unit in units:
        counts[unit["dateIso"]] += 1
        date = datetime.fromisoformat(unit["dateIso"])
        unit["contractNo"] = (
            f"{counts[unit['dateIso']]:02d}{date:%d%m}/2026/"
            "HDDV/ SUNEDU -TECHINO/FIX"
        )
        unit["folderName"] = f"{date:%d%m}_{safe_name(unit['name'])}"
        unit["amountWords"] = number_to_vietnamese(unit["afterTax"])


def safe_name(value):
    return re.sub(r'[<>:"/\\|?*]', "_", value)


ONES = ["không", "một", "hai", "ba", "bốn", "năm", "sáu", "bảy", "tám", "chín"]


def say_three(value, full=False):
    hundred, rest = divmod(value, 100)
    tens, one = divmod(rest, 10)
    words = []
    if hundred or full:
        words += [ONES[hundred], "trăm"]
    if tens > 1:
        words += [ONES[tens], "mươi"]
        words += ["mốt" if one == 1 else "tư" if one == 4 else "lăm" if one == 5 else ONES[one]] if one else []
    elif tens == 1:
        words.append("mười")
        if one:
            words.append("lăm" if one == 5 else ONES[one])
    elif one:
        if hundred or full:
            words.append("lẻ")
        words.append(ONES[one])
    return " ".join(words)


def number_to_vietnamese(value):
    value = int(round(value))
    if value == 0:
        return "Không đồng"
    scales = ["", "nghìn", "triệu", "tỷ"]
    groups = []
    while value:
        groups.append(value % 1000)
        value //= 1000
    words = []
    for index in range(len(groups) - 1, -1, -1):
        if not groups[index]:
            continue
        words.append(say_three(groups[index], index < len(groups) - 1 and groups[index] < 100))
        if scales[index]:
            words.append(scales[index])
    text = " ".join(words) + " đồng"
    return text[0].upper() + text[1:]


def copy_row_style(sheet, source_row, target_row):
    for column in range(2, 9):
        source = sheet.cell(source_row, column)
        target = sheet.cell(target_row, column)
        target._style = copy(source._style)
        target.number_format = source.number_format
        target.alignment = copy(source.alignment)
        target.border = copy(source.border)
        target.fill = copy(source.fill)
        target.font = copy(source.font)
        target.protection = copy(source.protection)
    sheet.row_dimensions[target_row].height = sheet.row_dimensions[source_row].height


def build_quote(unit, template, destination):
    book = load_workbook(template)
    sheet = book[book.sheetnames[0]]
    for row in range(25, 30):
        merged = f"B{row}:F{row}"
        if merged in sheet.merged_cells:
            sheet.unmerge_cells(merged)
    sheet.insert_rows(25, 1)
    for row in range(26, 31):
        sheet.merge_cells(f"B{row}:F{row}")
    for row in range(21, 26):
        merged = f"C{row}:F{row}"
        if merged in sheet.merged_cells:
            sheet.unmerge_cells(merged)

    details = []
    romans = ["I", "II", "III", "IV", "V"]
    for section_index, section in enumerate(unit["sections"]):
        details.append(("section", romans[section_index], section))
        for item_index, item in enumerate(section["items"], 1):
            details.append(("item", item_index, item))
    if len(details) > 5:
        raise ValueError(f"{unit['name']}: mẫu báo giá chỉ chứa tối đa 5 dòng chi tiết")

    for offset in range(5):
        row = 21 + offset
        entry = details[offset] if offset < len(details) else None
        copy_row_style(sheet, 21 if entry and entry[0] == "section" else 22, row)
        for column in range(2, 9):
            sheet.cell(row, column).value = None
        if not entry:
            continue
        kind, index, payload = entry
        if kind == "section":
            sheet.merge_cells(f"C{row}:F{row}")
            sheet.cell(row, 2).value = index
            sheet.cell(row, 3).value = payload["name"]
            sheet.cell(row, 7).value = payload["subtotal"]
        else:
            values = [index, payload["description"], payload["unit"], payload["qty"],
                      payload["unitPrice"], f"=E{row}*F{row}"]
            for column, value in enumerate(values, 2):
                sheet.cell(row, column).value = value

    labels = ["TỔNG TIỀN", "PHÍ DỊCH VỤ", "TỔNG TIỀN TRƯỚC THUẾ",
              "THUẾ VAT (8%)", "THÀNH TIỀN SAU THUẾ"]
    item_rows = [str(21 + i) for i, value in enumerate(details) if value[0] == "item"]
    formulas = [
        f"=SUM({','.join('G' + row for row in item_rows)})",
        "=ROUND(G26*12%,0)", "=G26+G27", "=ROUND(G28*8%,0)", "=G28+G29",
    ]
    for row, label, formula in zip(range(26, 31), labels, formulas):
        sheet.cell(row, 2).value = label
        sheet.cell(row, 7).value = formula
    destination.parent.mkdir(parents=True, exist_ok=True)
    book.save(destination)
    book.close()


def generate_job(input_xlsx, output_root, addresses, template_root=FORMAT_ROOT):
    output_root = Path(output_root)
    output_root.mkdir(parents=True, exist_ok=True)
    units = parse_source(input_xlsx)
    for unit in units:
        if unit["name"] not in addresses:
            raise ValueError(f"Thiếu địa chỉ: {unit['name']}")
        folder = output_root / unit["folderName"]
        folder.mkdir(parents=True, exist_ok=True)
        quote = folder / f"{unit['folderName']}_BG.xlsx"
        quote_template = next(template_root.glob("BG_*.xlsx"), template_root / "BG_Xóm Chiếu.xlsx")
        build_quote(unit, quote_template, quote)
        unit["quoteFile"] = str(quote)
    manifest = output_root / "manifest.json"
    manifest.write_text(json.dumps(units, ensure_ascii=False, indent=2))
    addresses_path = output_root / "addresses.json"
    addresses_path.write_text(json.dumps(addresses, ensure_ascii=False, indent=2))
    subprocess.run([
        sys.executable, str(FORMAT_ROOT / "generate_docs.py"),
        "--manifest", str(manifest), "--output", str(output_root),
        "--addresses", str(addresses_path),
    ], check=True)
    validate_generated(units, output_root)
    expected = len(units) * 3
    zip_path = output_root.parent / "output.zip"
    subprocess.run([
        sys.executable, str(FORMAT_ROOT / "package_for_windows.py"),
        "--source", str(output_root), "--destination", str(zip_path),
        "--expected-count", str(expected),
    ], check=True)
    return units, zip_path


def document_text(path):
    document = Document(path)
    chunks = [paragraph.text for paragraph in document.paragraphs]
    for table in document.tables:
        for row in table.rows:
            chunks.extend(cell.text for cell in row.cells)
    return "\n".join(chunks)


def validate_generated(units, output_root):
    errors = []
    for unit in units:
        folder = Path(output_root) / unit["folderName"]
        quote = folder / f"{unit['folderName']}_BG.xlsx"
        contract = folder / f"{unit['folderName']}_HDDV.docx"
        acceptance = folder / f"{unit['folderName']}_BBNT.docx"
        for path in (quote, contract, acceptance):
            if not path.is_file():
                errors.append(f"Thiếu file: {path.name}")
        book = load_workbook(quote, data_only=False)
        sheet = book[book.sheetnames[0]]
        expected_formulas = ["=ROUND(G26*12%,0)", "=G26+G27", "=ROUND(G28*8%,0)", "=G28+G29"]
        if [sheet[f"G{row}"].value for row in range(27, 31)] != expected_formulas:
            errors.append(f"{unit['name']}: công thức tổng không đúng")
        book.close()
        expected_money = f"{unit['afterTax']:,}"
        for path in (contract, acceptance):
            text = document_text(path)
            for expected in (unit["name"], unit["contractNo"], expected_money, unit["amountWords"]):
                if expected not in text:
                    errors.append(f"{path.name}: thiếu {expected}")
            if unit["name"] != "UBND Phường Xóm Chiếu" and "UBND Xóm Chiếu" in text:
                errors.append(f"{path.name}: còn dữ liệu Xóm Chiếu")
    if errors:
        raise ValueError("; ".join(errors))
