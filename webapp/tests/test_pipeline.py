import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import json
from docx import Document

from generator.generate_docs import ADDRESSES, make_document
from webapp.app.pipeline import document_text, generate_job, parse_source


class PipelineTests(unittest.TestCase):
    def test_parses_authoritative_source(self):
        units = parse_source(Path("generator/fix.xlsx"))
        self.assertEqual(len(units), 21)
        xom_chieu = next(unit for unit in units if "Xóm Chiếu" in unit["name"])
        self.assertEqual(xom_chieu["sourceRow"], 109)
        self.assertEqual(xom_chieu["afterTax"], 3_628_800)

    def test_generate_job_forwards_explicit_template_paths(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            output = root / "output"
            templates = root / "templates"
            templates.mkdir()
            units = [{
                "name": "UBND Test",
                "folderName": "0101_UBND Test",
                "sections": [],
                "afterTax": 0,
            }]
            with (
                patch("webapp.app.pipeline.parse_source", return_value=units),
                patch("webapp.app.pipeline.build_quote") as build_quote,
                patch("webapp.app.pipeline.generate_documents") as generate_documents,
                patch("webapp.app.pipeline.validate_generated"),
                patch("webapp.app.pipeline.subprocess.run"),
            ):
                generate_job(
                    root / "input.xlsx",
                    output,
                    {"UBND Test": "Số 1 Đường A"},
                    template_root=templates,
                )
            build_quote.assert_called_once_with(
                units[0], templates / "quote.xlsx",
                output / "0101_UBND Test" / "0101_UBND Test_BG.xlsx",
            )
            generate_documents.assert_called_once_with(
                manifest_path=output / "manifest.json",
                output=output,
                addresses_path=output / "addresses.json",
                contract_template=templates / "contract.docx",
                acceptance_template=templates / "acceptance.docx",
            )

    def test_make_document_replaces_saigon_template_values(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            template = root / "template.docx"
            output = root / "output.docx"
            document = Document()
            document.add_paragraph("Số: 010806/2026/HDDV/ SUNEDU -TECHINO/FIX")
            document.add_paragraph("Địa điểm: UBND Phường Sài Gòn")
            document.add_paragraph("Địa chỉ: 45-47 Lê Duẩn, Phường Sài Gòn, TP. Hồ Chí Minh")
            document.add_paragraph("Giá trị nghiệm thu: 3,628,800 đồng")
            document.add_paragraph(
                "(Bằng chữ: Ba triệu sáu trăm hai mươi tám nghìn tám trăm đồng./)"
            )
            for _ in range(4):
                table = document.add_table(rows=8, cols=6)
                for index, row in enumerate(table.rows):
                    row.cells[0].text = "STT" if index == 0 else str(index)
            document.save(template)

            unit = {
                "name": "UBND Phường Đức Nhuận",
                "contractNo": "013006/2026/HDDV/ SUNEDU -TECHINO/FIX",
                "dateIso": "2026-06-30",
                "sections": [],
                "baseTotal": 560000,
                "serviceFee": 67200,
                "preTax": 627200,
                "vat": 50176,
                "afterTax": 677376,
                "amountWords": "Sáu trăm bảy mươi bảy nghìn ba trăm bảy mươi sáu đồng",
            }

            make_document(template, output, unit, 3, "Số 1 Đường A, Phường Đức Nhuận")

            text = document_text(output)
            self.assertIn("013006/2026/HDDV/ SUNEDU -TECHINO/FIX", text)
            self.assertIn("UBND Phường Đức Nhuận", text)
            self.assertIn("1 Đường A, Phường Đức Nhuận", text)
            self.assertIn("677,376", text)
            self.assertIn(
                "Sáu trăm bảy mươi bảy nghìn ba trăm bảy mươi sáu đồng", text
            )

    def test_default_address_data_includes_binh_gia_name_from_source(self):
        self.assertIn("UBND Xã Bình Giã", ADDRESSES)
        seed = json.loads(Path("webapp/data/seed_addresses.json").read_text())
        names = {row["name"] for row in seed}
        aliases = {
            alias
            for row in seed
            for alias in row.get("aliases", [])
        }
        self.assertIn("UBND Xã Bình Giã", names | aliases)


if __name__ == "__main__":
    unittest.main()
