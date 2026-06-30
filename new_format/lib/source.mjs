import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

export function formulaRows(formula) {
  const text = String(formula ?? "");
  const rows = new Set();
  for (const match of text.matchAll(/[A-Z]+(\d+):[A-Z]+(\d+)/gi)) {
    for (let row = Number(match[1]); row <= Number(match[2]); row += 1) rows.add(row);
  }
  const stripped = text.replace(/[A-Z]+\d+:[A-Z]+\d+/gi, "");
  for (const match of stripped.matchAll(/[A-Z]+(\d+)/gi)) rows.add(Number(match[1]));
  return [...rows].sort((a, b) => a - b);
}

function excelDate(value) {
  if (value instanceof Date) return value;
  if (typeof value === "number") return new Date(Date.UTC(1899, 11, 30 + value));
  const parsed = new Date(value);
  if (!Number.isNaN(parsed.valueOf())) return parsed;
  throw new Error(`Unsupported source date: ${value}`);
}

function isoDate(date) {
  return date.toISOString().slice(0, 10);
}

function cleanName(value) {
  return String(value ?? "").trim().replace(/^\d+\.\s*/, "");
}

export async function parseSource(file) {
  const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(file));
  const sheet = workbook.worksheets.getItemAt(0);
  const used = sheet.getUsedRange();
  const values = used.values;
  const formulas = used.formulas;
  const unitRows = formulaRows(formulas[1][6]);
  const dates = new Map();
  let activeDate = null;
  for (let row = 2; row <= values.length; row += 1) {
    const raw = values[row - 1]?.[0];
    if (raw !== null && raw !== undefined && raw !== "") activeDate = excelDate(raw);
    if (activeDate) dates.set(row, activeDate);
  }

  return unitRows.map((sourceRow) => {
    const row = values[sourceRow - 1];
    const sectionRows = formulaRows(formulas[sourceRow - 1]?.[6]);
    const sections = [];
    let serviceFee = 0;
    for (const sectionRow of sectionRows) {
      const sectionValues = values[sectionRow - 1];
      const sectionName = String(sectionValues?.[2] ?? "").trim();
      const subtotal = Number(sectionValues?.[6] ?? 0);
      if (/PHÍ (DỊCH VỤ|QUẢN LÝ)/i.test(sectionName)) {
        serviceFee += subtotal;
        continue;
      }
      const itemRows = formulaRows(formulas[sectionRow - 1]?.[6]);
      const items = itemRows
        .filter((itemRow) => itemRow !== sectionRow)
        .map((itemRow) => {
          const item = values[itemRow - 1];
          return {
            sourceRow: itemRow,
            description: String(item?.[2] ?? "").trim(),
            unit: String(item?.[3] ?? "").trim(),
            qty: Number(item?.[4] ?? 0),
            unitPrice: Number(item?.[5] ?? 0),
            amount: Number(item?.[6] ?? 0),
          };
        })
        .filter((item) => item.description && item.unit);
      sections.push({ sourceRow: sectionRow, name: sectionName, subtotal, items });
    }
    const date = dates.get(sourceRow);
    const preTax = Number(row?.[6] ?? 0);
    const vat = Number(row?.[7] ?? 0);
    const afterTax = Number(row?.[8] ?? 0);
    return {
      sourceRow,
      name: cleanName(row?.[1]),
      dateIso: isoDate(date),
      sections,
      baseTotal: preTax - serviceFee,
      serviceFee,
      preTax,
      vat,
      afterTax,
    };
  });
}

export function assignContractNumbers(units) {
  const counts = new Map();
  return units.map((unit) => {
    const index = (counts.get(unit.dateIso) ?? 0) + 1;
    counts.set(unit.dateIso, index);
    const [, month, day] = unit.dateIso.split("-");
    return {
      ...unit,
      contractNo: `${String(index).padStart(2, "0")}${day}${month}/2026/HDDV/ SUNEDU -TECHINO/FIX`,
    };
  });
}
