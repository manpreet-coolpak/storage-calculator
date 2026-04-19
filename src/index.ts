import fs from "node:fs";
import path from "node:path";
import readline from "node:readline/promises";
import { stdin as input, stdout as output } from "node:process";
import * as XLSX from "xlsx";

type CustomerTotals = {
  ins: number;
  outs: number;
  closing: number;
};

const DEFAULT_INS_RANGE = "1-7";
const DEFAULT_OUTS_RANGE = "8-9";
const DEFAULT_CLOSING_SHEET_INDEX = "10";
const DEFAULT_OUTPUT_FILE = "storage-summary.xlsx";

function normalizeHeader(value: string): string {
  return value.trim().toLowerCase();
}

function parseRangeInput(
  inputValue: string,
  workbookSheetCount: number,
): [number, number] {
  const cleaned = inputValue.trim();

  const match = cleaned.match(/^(\d+)\s*-\s*(\d+)$/);
  if (!match) {
    throw new Error(
      `Invalid range format: "${inputValue}". Use format like 1-7.`,
    );
  }

  const start = Number(match[1]);
  const end = Number(match[2]);

  if (
    !Number.isInteger(start) ||
    !Number.isInteger(end) ||
    start < 1 ||
    end < 1 ||
    start > end
  ) {
    throw new Error(
      `Invalid range values: "${inputValue}". Start and end must be positive integers and start <= end.`,
    );
  }

  if (start > workbookSheetCount || end > workbookSheetCount) {
    throw new Error(
      `Range "${inputValue}" is out of bounds. Workbook has ${workbookSheetCount} sheet(s).`,
    );
  }

  return [start, end];
}

function getRowValueCaseInsensitive(
  row: Record<string, unknown>,
  targetHeader: string,
): unknown {
  const desired = normalizeHeader(targetHeader);

  for (const key of Object.keys(row)) {
    if (normalizeHeader(key) === desired) {
      return row[key];
    }
  }

  return undefined;
}

function toNumber(value: unknown): number {
  if (typeof value === "number") {
    return Number.isFinite(value) ? value : 0;
  }

  if (typeof value === "string") {
    const normalized = value.replace(/,/g, "").trim();
    if (!normalized) {
      return 0;
    }

    const numeric = Number(normalized);
    return Number.isFinite(numeric) ? numeric : 0;
  }

  return 0;
}

function parseSheetIndexInput(
  inputValue: string,
  workbookSheetCount: number,
): number {
  const cleaned = inputValue.trim();
  const index = Number(cleaned);

  if (!Number.isInteger(index) || index < 1) {
    throw new Error(
      `Invalid closing worksheet index: "${inputValue}". Use a positive integer.`,
    );
  }

  if (index > workbookSheetCount) {
    throw new Error(
      `Closing worksheet index "${inputValue}" is out of bounds. Workbook has ${workbookSheetCount} sheet(s).`,
    );
  }

  return index;
}

function sheetIndicesFromRange(start: number, end: number): number[] {
  const indices: number[] = [];
  for (let i = start; i <= end; i += 1) {
    indices.push(i - 1);
  }
  return indices;
}

function ensureTotalsEntry(
  map: Map<string, CustomerTotals>,
  customerCode: string,
): CustomerTotals {
  const existing = map.get(customerCode);
  if (existing) {
    return existing;
  }

  const created: CustomerTotals = { ins: 0, outs: 0, closing: 0 };
  map.set(customerCode, created);
  return created;
}

function accumulateSheet(
  worksheet: XLSX.WorkSheet,
  totals: Map<string, CustomerTotals>,
  target: "ins" | "outs" | "closing",
  sheetName: string,
): void {
  const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(worksheet, {
    defval: null,
    raw: true,
  });

  for (let i = 0; i < rows.length; i += 1) {
    const row = rows[i];
    const customerCodeRaw = getRowValueCaseInsensitive(row, "CustomerCode");
    const customerCode = String(customerCodeRaw ?? "").trim();
    if (!customerCode) {
      throw new Error(
        `Blank CustomerCode found in sheet "${sheetName}" at data row ${i + 2}.`,
      );
    }

    const palletCount = toNumber(
      getRowValueCaseInsensitive(row, "NumberOfPallets"),
    );

    const entry = ensureTotalsEntry(totals, customerCode);
    entry[target] += palletCount;
  }
}

function createOutputRows(
  totals: Map<string, CustomerTotals>,
): Record<string, string | number>[] {
  return [...totals.entries()]
    .sort(([customerA], [customerB]) => customerA.localeCompare(customerB))
    .map(([customerCode, values]) => {
      const inMinusOut = values.ins - values.outs;
      const diff = inMinusOut - values.closing;

      return {
        CustomerCode: customerCode,
        "INs total": values.ins,
        "OUTs total": values.outs,
        "INs total - OUTs total": inMinusOut,
        Closing: values.closing,
        Diff: diff,
      };
    });
}

async function promptWithDefault(
  rl: readline.Interface,
  question: string,
  defaultValue: string,
): Promise<string> {
  const answer = await rl.question(`${question} [${defaultValue}]: `);
  return answer.trim() || defaultValue;
}

function getRangeSheetNames(
  sheetNames: string[],
  start: number,
  end: number,
): string[] {
  return sheetNames.slice(start - 1, end);
}

async function main(): Promise<void> {
  const rl = readline.createInterface({ input, output });

  try {
    const inputPathAnswer = await rl.question("Input Excel file path: ");
    const inputFilePath = inputPathAnswer.trim();

    if (!inputFilePath) {
      throw new Error("Input Excel file path is required.");
    }

    const resolvedInputPath = path.resolve(inputFilePath);
    if (!fs.existsSync(resolvedInputPath)) {
      throw new Error(`File not found: ${resolvedInputPath}`);
    }

    const workbook = XLSX.readFile(resolvedInputPath);
    const sheetNames = workbook.SheetNames;

    if (sheetNames.length === 0) {
      throw new Error("Workbook has no worksheets.");
    }

    const inRangeInput = await promptWithDefault(
      rl,
      "IN worksheets range (inclusive)",
      DEFAULT_INS_RANGE,
    );
    const outRangeInput = await promptWithDefault(
      rl,
      "OUT worksheets range (inclusive)",
      DEFAULT_OUTS_RANGE,
    );
    const closingSheetIndexInput = await promptWithDefault(
      rl,
      "Closing worksheet index",
      DEFAULT_CLOSING_SHEET_INDEX,
    );
    const outputPathInput = await promptWithDefault(
      rl,
      "Output Excel file path",
      DEFAULT_OUTPUT_FILE,
    );

    const [inStart, inEnd] = parseRangeInput(inRangeInput, sheetNames.length);
    const [outStart, outEnd] = parseRangeInput(
      outRangeInput,
      sheetNames.length,
    );
    const closingSheetIndex = parseSheetIndexInput(
      closingSheetIndexInput,
      sheetNames.length,
    );
    const closingSheetName = sheetNames[closingSheetIndex - 1];

    const totalsByCustomer = new Map<string, CustomerTotals>();

    for (const idx of sheetIndicesFromRange(inStart, inEnd)) {
      const sheetName = sheetNames[idx];
      const sheet = workbook.Sheets[sheetName];
      if (sheet) {
        accumulateSheet(sheet, totalsByCustomer, "ins", sheetName);
      }
    }

    for (const idx of sheetIndicesFromRange(outStart, outEnd)) {
      const sheetName = sheetNames[idx];
      const sheet = workbook.Sheets[sheetName];
      if (sheet) {
        accumulateSheet(sheet, totalsByCustomer, "outs", sheetName);
      }
    }

    const closingSheet = workbook.Sheets[closingSheetName];
    accumulateSheet(
      closingSheet,
      totalsByCustomer,
      "closing",
      closingSheetName,
    );

    const rows = createOutputRows(totalsByCustomer);

    const resultWorkbook = XLSX.utils.book_new();
    const resultSheet = XLSX.utils.json_to_sheet(rows);
    XLSX.utils.book_append_sheet(resultWorkbook, resultSheet, "Summary");

    const resolvedOutputPath = path.resolve(outputPathInput);
    XLSX.writeFile(resultWorkbook, resolvedOutputPath);

    console.log("\nCalculation complete.");
    console.log(`Input workbook: ${resolvedInputPath}`);
    console.log(
      `IN range sheets: ${getRangeSheetNames(sheetNames, inStart, inEnd).join(", ")}`,
    );
    console.log(
      `OUT range sheets: ${getRangeSheetNames(sheetNames, outStart, outEnd).join(", ")}`,
    );
    console.log(`Closing sheet: ${closingSheetName}`);
    console.log(`Output workbook: ${resolvedOutputPath}`);
    console.log(`Customers processed: ${rows.length}`);
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    console.error(`\nError: ${message}`);
    process.exitCode = 1;
  } finally {
    rl.close();
  }
}

void main();
