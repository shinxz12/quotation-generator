import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from webapp.app.pipeline import generate_job, parse_source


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


if __name__ == "__main__":
    unittest.main()
