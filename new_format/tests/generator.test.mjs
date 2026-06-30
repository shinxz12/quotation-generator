import test from "node:test";
import assert from "node:assert/strict";
import { parseSource, assignContractNumbers } from "../lib/source.mjs";
import { numberToVietnamese, outputFolderName } from "../lib/naming.mjs";

const source = "/Users/riley/workspaces/baogia/new_format/fix.xlsx";

test("parses 21 units and reconciles source totals", async () => {
  const units = await parseSource(source);
  assert.equal(units.length, 21);
  for (const unit of units) {
    assert.equal(unit.preTax + unit.vat, unit.afterTax, unit.name);
    assert.equal(unit.sections.reduce((sum, section) => sum + section.subtotal, 0), unit.baseTotal, unit.name);
    for (const section of unit.sections) {
      assert.equal(section.items.reduce((sum, item) => sum + item.amount, 0), section.subtotal, `${unit.name}: ${section.name}`);
      for (const item of section.items) assert.equal(item.qty * item.unitPrice, item.amount, item.description);
    }
  }
});

test("uses the authoritative Xom Chieu source row and total", async () => {
  const units = await parseSource(source);
  const unit = units.find((entry) => entry.name.includes("Xóm Chiếu"));
  assert.equal(unit.sourceRow, 109);
  assert.equal(unit.afterTax, 3628800);
  assert.equal(unit.preTax, 3360000);
  assert.equal(unit.vat, 268800);
});

test("assigns contract numbers in source order within each date", async () => {
  const units = assignContractNumbers(await parseSource(source));
  const byDate = Map.groupBy(units, (unit) => unit.dateIso);
  for (const group of byDate.values()) {
    group.forEach((unit, index) => assert.match(unit.contractNo, new RegExp(`^${String(index + 1).padStart(2, "0")}\\d{4}/2026/`)));
  }
});

test("formats Vietnamese money and safe output folder names", () => {
  assert.equal(numberToVietnamese(3628800), "Ba triệu sáu trăm hai mươi tám nghìn tám trăm đồng");
  assert.equal(outputFolderName({ dateIso: "2026-06-11", name: "UBND Phường Xóm Chiếu" }), "1106_UBND Phường Xóm Chiếu");
});
