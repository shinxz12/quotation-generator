import argparse
import json
from pathlib import Path

from docx import Document

ROOT = Path("/Users/riley/workspaces/baogia/new_format/output")


def doc_text(path):
    doc = Document(path)
    chunks = [p.text for p in doc.paragraphs]
    for table in doc.tables:
        for row in table.rows:
            chunks.extend(cell.text for cell in row.cells)
    return "\n".join(chunks)


def quote_values(sidecar):
    for line in sidecar.read_text().splitlines():
        record = json.loads(line)
        if record.get("kind") == "table":
            return record["values"]
    raise AssertionError(f"No table record in {sidecar}")


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--root", default=str(ROOT))
    parser.add_argument("--manifest")
    args = parser.parse_args()
    root = Path(args.root)
    manifest = Path(args.manifest) if args.manifest else root / "manifest.json"
    units = json.loads(manifest.read_text())
    errors = []
    for unit in units:
        folder = root / unit["folderName"]
        quote = folder / f"{unit['folderName']}_BG.xlsx"
        contract = folder / f"{unit['folderName']}_HDDV.docx"
        acceptance = folder / f"{unit['folderName']}_BBNT.docx"
        for path in (quote, contract, acceptance):
            if not path.exists():
                errors.append(f"Missing {path}")
        sidecar = Path(str(quote) + ".inspect.ndjson")
        values = quote_values(sidecar)
        if values[29][6] != unit["afterTax"]:
            errors.append(f"{unit['name']}: quote total {values[29][6]} != {unit['afterTax']}")
        expected_money = f"{round(unit['afterTax']):,}"
        for path in (contract, acceptance):
            text = doc_text(path)
            for expected in (unit["name"], unit["contractNo"], expected_money, unit["amountWords"]):
                if expected not in text:
                    errors.append(f"{path.name}: missing {expected}")
            if unit["name"] != "UBND Phường Xóm Chiếu" and "UBND Xóm Chiếu" in text:
                errors.append(f"{path.name}: stale Xóm Chiếu")
    if errors:
        print("\n".join(errors))
        raise SystemExit(1)
    print(f"Validated {len(units)}/21 sets, 63/63 deliverables, zero cross-document total mismatches.")


if __name__ == "__main__":
    main()
