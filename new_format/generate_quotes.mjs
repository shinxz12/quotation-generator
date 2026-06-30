import fs from "node:fs/promises";
import path from "node:path";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";
import { assignContractNumbers, parseSource } from "./lib/source.mjs";
import { numberToVietnamese, outputFolderName } from "./lib/naming.mjs";

function arg(name, fallback) {
  const index = process.argv.indexOf(name);
  return index >= 0 ? process.argv[index + 1] : fallback;
}

const root = path.resolve(arg("--root", "/Users/riley/workspaces/baogia/new_format"));
const outputRoot = path.resolve(arg("--output", path.join(root, "output")));
const source = path.resolve(arg("--input", path.join(root, "fix.xlsx")));
const template = path.resolve(arg("--template", path.join(root, "BG_Xóm Chiếu.xlsx")));
const manifestPath = path.resolve(arg("--manifest", path.join(outputRoot, "manifest.json")));

function rowMatrix(values) {
  return [values];
}

async function buildQuote(unit, destination) {
  const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(template));
  const sheet = workbook.worksheets.getItemAt(0);

  for (let row = 42; row >= 30; row -= 1) {
    sheet.getRange(`B${row + 1}:H${row + 1}`).copyFrom(sheet.getRange(`B${row}:H${row}`), "all");
  }
  for (let row = 29; row >= 25; row -= 1) {
    sheet.getRange(`B${row + 1}:H${row + 1}`).copyFrom(sheet.getRange(`B${row}:H${row}`), "all");
  }

  const detailRows = [];
  for (const [sectionIndex, section] of unit.sections.entries()) {
    detailRows.push({ type: "section", label: ["I", "II", "III", "IV", "V"][sectionIndex], ...section });
    section.items.forEach((item, itemIndex) => detailRows.push({ type: "item", index: itemIndex + 1, ...item }));
  }
  if (detailRows.length > 5) throw new Error(`${unit.name} exceeds quote capacity`);
  const itemSheetRows = [];

  for (let index = 0; index < 5; index += 1) {
    const row = 21 + index;
    const entry = detailRows[index];
    if (!entry) {
      sheet.getRange(`B${row}:H${row}`).values = rowMatrix([null, null, null, null, null, null, null]);
      continue;
    }
    const styleSource = entry.type === "section" ? "B21:H21" : "B22:H22";
    if (row !== (entry.type === "section" ? 21 : 22)) sheet.getRange(`B${row}:H${row}`).copyFrom(sheet.getRange(styleSource), "all");
    if (entry.type === "section") {
      sheet.getRange(`B${row}:H${row}`).values = rowMatrix([entry.label, entry.name, null, null, null, entry.subtotal, null]);
    } else {
      sheet.getRange(`B${row}:H${row}`).values = rowMatrix([entry.index, entry.description, entry.unit, entry.qty, entry.unitPrice, entry.amount, null]);
      sheet.getRange(`G${row}`).formulas = [[`=E${row}*F${row}`]];
      itemSheetRows.push(row);
    }
  }

  sheet.getRange("B26:H30").values = [
    ["TỔNG TIỀN", null, null, null, null, unit.baseTotal, null],
    ["PHÍ DỊCH VỤ", null, null, null, null, unit.serviceFee, null],
    ["TỔNG TIỀN TRƯỚC THUẾ", null, null, null, null, unit.preTax, null],
    ["THUẾ VAT (8%)", null, null, null, null, unit.vat, null],
    ["THÀNH TIỀN SAU THUẾ", null, null, null, null, unit.afterTax, null],
  ];
  sheet.getRange("G26:G30").formulas = [
    [`=SUM(${itemSheetRows.map((row) => `G${row}`).join(",")})`],
    ["=ROUND(G26*12%,0)"],
    ["=G26+G27"],
    ["=ROUND(G28*8%,0)"],
    ["=G28+G29"],
  ];
  sheet.mergeCells("B30:F30");
  sheet.getRange("B30:G30").format.fill = "#DDEBF7";
  sheet.getRange("B30:G30").format.font = { bold: true, name: "Times New Roman", size: 14 };
  sheet.getRange("B30:G30").format.borders = { preset: "all", style: "thin", color: "#000000" };
  sheet.getRange("B30:G30").format.verticalAlignment = "center";
  sheet.getRange("B30:G30").format.horizontalAlignment = "center";
  sheet.getRange("G30").setNumberFormat("#,##0");
  const output = await SpreadsheetFile.exportXlsx(workbook);
  await output.save(destination);
}

await fs.mkdir(outputRoot, { recursive: true });
const units = assignContractNumbers(await parseSource(source)).map((unit) => ({
  ...unit,
  amountWords: numberToVietnamese(unit.afterTax),
  folderName: outputFolderName(unit),
}));

for (const unit of units) {
  const folder = path.join(outputRoot, unit.folderName);
  await fs.mkdir(folder, { recursive: true });
  const quote = path.join(folder, `${unit.folderName}_BG.xlsx`);
  await buildQuote(unit, quote);
  unit.quoteFile = quote;
}
await fs.writeFile(manifestPath, JSON.stringify(units, null, 2));
console.log(`Generated ${units.length} quotations and manifest.`);
