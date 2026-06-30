import unittest
from pathlib import Path

from webapp.app.pipeline import parse_source


class PipelineTests(unittest.TestCase):
    def test_parses_authoritative_source(self):
        units = parse_source(Path("new_format/fix.xlsx"))
        self.assertEqual(len(units), 21)
        xom_chieu = next(unit for unit in units if "Xóm Chiếu" in unit["name"])
        self.assertEqual(xom_chieu["sourceRow"], 109)
        self.assertEqual(xom_chieu["afterTax"], 3_628_800)


if __name__ == "__main__":
    unittest.main()
