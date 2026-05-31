import ExcelJS from "exceljs";

export type DetectedFormat =
  | "format-1-template-master"
  | "format-2-master-vat-non-day-columns"
  | "format-3-master-day-columns";

export interface WorkbookDetection {
  format: DetectedFormat;
  formatLabel: string;
  dataSheets: string[];
  masterSheet?: string;
  month?: number;
  buddhistYear?: number;
}

export interface VoucherLine {
  date: string;
  itemCode?: string;
  description: string;
  quantity: number;
  unit: string;
  unitPrice: number;
  vendor: string;
  vatType?: string;
  sourceSheet: string;
  sourceRow: number;
  sourceOrder: number;
}

export interface WorkbookPreview {
  detection: WorkbookDetection;
  recordCount: number;
  dateRange?: {
    from: string;
    to: string;
  };
  totalAmount: number;
  missingVendorCount: number;
  warnings: string[];
}

export interface ParsedWorkbook {
  detection: WorkbookDetection;
  records: VoucherLine[];
  warnings: string[];
}

export interface ProcessedWorkbook extends ParsedWorkbook {
  preview: WorkbookPreview;
  outputBuffer: ArrayBuffer;
}

export interface ProcessOptions {
  fileName?: string;
}

export interface FileInput {
  buffer: WorkbookInput;
  fileName?: string;
}

export interface FileSummary {
  fileName: string;
  formatLabel: string;
  recordCount: number;
}

export interface MergedPreview {
  files: FileSummary[];
  recordCount: number;
  dateRange?: {
    from: string;
    to: string;
  };
  totalAmount: number;
  missingVendorCount: number;
}

export interface MergedResult {
  preview: MergedPreview;
  records: VoucherLine[];
  outputBuffer: ArrayBuffer;
}

type WorkbookInput = ArrayBuffer | Uint8Array;

type HeaderMap = Record<string, number>;

interface HeaderInfo {
  row: number;
  columns: HeaderMap;
}

interface MasterItem {
  code?: string;
  description: string;
  vendor: string;
  unit?: string;
  price?: number;
  type?: string;
}

interface LookupMaps {
  byCode: Map<string, MasterItem>;
  byDescription: Map<string, MasterItem>;
  byLooseDescription: Map<string, MasterItem>;
  byTypeDescription: Map<string, MasterItem>;
  byTypeLooseDescription: Map<string, MasterItem>;
}

const FORMAT_LABELS: Record<DetectedFormat, string> = {
  "format-1-template-master": "Template + Master data",
  "format-2-master-vat-non-day-columns": "Master + VAT/Non day columns",
  "format-3-master-day-columns": "Master + day columns"
};

export const OUTPUT_SHEET_NAMES = {
  vouchers: "Vouchers",
  summary: "Summary"
} as const;

const COMPANY = "Company Name";
const ADDRESS = "Company Address";
const REQUESTER =
  "ข้าพเจ้า................................................ตำแหน่ง................................................ได้ทำการซื้อสินค้าวันที่";
const DISCLAIMER =
  "          รายการข้างต้นนี้ไม่อาจเรียกเก็บใบเสร็จรับเงินเต็มรูปแบบจากผู้รับเงินได้ และข้าพเจ้าได้จ่ายไปในงานของทางบริษัทฯ โดยแท้จริง";
const SIGNATURE = "ลงชื่อ...................................................ผู้เบิกจ่าย";
const APPROVER = "ลงชื่อ...................................................ผู้อนุมัติ";
const ITEMS_PER_VOUCHER = 25;
const VOUCHER_BLOCK_HEIGHT = 36;

export async function parseWorkbook(
  input: WorkbookInput,
  options: ProcessOptions = {}
): Promise<ParsedWorkbook> {
  const workbook = await loadWorkbook(input);
  const warnings: string[] = [];
  const detection = detectWorkbook(workbook, options.fileName);
  const records =
    detection.format === "format-1-template-master"
      ? parseFormat1(workbook, detection, warnings)
      : parseDayColumnFormat(workbook, detection, warnings);

  return {
    detection,
    records: records
      .filter((record) => record.quantity > 0 && record.unitPrice > 0)
      .sort(compareVoucherLines),
    warnings
  };
}

export async function previewWorkbook(
  input: WorkbookInput,
  options: ProcessOptions = {}
): Promise<WorkbookPreview> {
  const parsed = await parseWorkbook(input, options);
  return buildPreview(parsed);
}

export async function processWorkbook(
  input: WorkbookInput,
  options: ProcessOptions = {}
): Promise<ProcessedWorkbook> {
  const parsed = await parseWorkbook(input, options);
  const outputWorkbook = buildVoucherWorkbook(parsed.records);
  const outputBuffer = toArrayBuffer(await outputWorkbook.xlsx.writeBuffer());

  return {
    ...parsed,
    preview: buildPreview(parsed),
    outputBuffer
  };
}

// Each file is detected and priced against its own Master, then the resolved
// records are merged. A shared product name can therefore carry a different
// price per file — the price baked into each record is kept.
async function parseWorkbooks(
  inputs: FileInput[]
): Promise<{ records: VoucherLine[]; files: FileSummary[] }> {
  const records: VoucherLine[] = [];
  const files: FileSummary[] = [];

  let fileIndex = 0;
  for (const input of inputs) {
    const fileName = input.fileName ?? `File ${fileIndex + 1}`;
    let parsed: ParsedWorkbook;
    try {
      parsed = await parseWorkbook(input.buffer, { fileName: input.fileName });
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      throw new Error(`${fileName}: ${message}`);
    }

    // Offset each file's order so records keep their per-file sequence within a
    // shared day after the global sort.
    for (const record of parsed.records) {
      records.push({ ...record, sourceOrder: fileIndex * 1_000_000 + record.sourceOrder });
    }
    files.push({
      fileName,
      formatLabel: parsed.detection.formatLabel,
      recordCount: parsed.records.length
    });
    fileIndex += 1;
  }

  return { records, files };
}

export async function previewWorkbooks(inputs: FileInput[]): Promise<MergedPreview> {
  const { records, files } = await parseWorkbooks(inputs);
  return buildMergedPreview(records, files);
}

export async function processWorkbooks(inputs: FileInput[]): Promise<MergedResult> {
  const { records, files } = await parseWorkbooks(inputs);
  const outputWorkbook = buildVoucherWorkbook(records);
  const outputBuffer = toArrayBuffer(await outputWorkbook.xlsx.writeBuffer());

  return {
    preview: buildMergedPreview(records, files),
    records,
    outputBuffer
  };
}

function buildMergedPreview(records: VoucherLine[], files: FileSummary[]): MergedPreview {
  const dates = records.map((record) => record.date).sort();
  const totalAmount = records.reduce(
    (sum, record) => sum + record.quantity * record.unitPrice,
    0
  );
  return {
    files,
    recordCount: records.length,
    dateRange:
      dates.length > 0
        ? {
            from: dates[0]!,
            to: dates[dates.length - 1]!
          }
        : undefined,
    totalAmount,
    missingVendorCount: records.filter((record) => !record.vendor).length
  };
}

export function buildVoucherWorkbook(records: VoucherLine[]): ExcelJS.Workbook {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = "voucher-generator";
  workbook.created = new Date();

  const vouchers = workbook.addWorksheet(OUTPUT_SHEET_NAMES.vouchers, {
    pageSetup: {
      paperSize: 9,
      orientation: "portrait",
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      horizontalCentered: true
    },
    properties: {
      defaultRowHeight: 18
    }
  });

  configureVoucherColumns(vouchers);
  writeVoucherBlocks(vouchers, records);

  const summary = workbook.addWorksheet(OUTPUT_SHEET_NAMES.summary);
  writeSummarySheet(summary, collectDayGroups(records));

  return workbook;
}

export function formatThaiVoucherDate(isoDate: string): string {
  const { day, month, buddhistYear } = dateParts(isoDate);
  return `${day}/${month}/${buddhistYear}`;
}

// Voucher number is the Buddhist date code [shortYear][month][day], e.g. 2025-11-01 -> "681101".
export function voucherNumber(isoDate: string): string {
  const { day, month, buddhistYear } = dateParts(isoDate);
  const shortYear = String(buddhistYear).slice(-2);
  return `${shortYear}${pad2(month)}${pad2(day)}`;
}

function pad2(value: number): string {
  return String(value).padStart(2, "0");
}

export function bahtText(amount: number): string {
  if (!Number.isFinite(amount)) {
    return "ศูนย์บาทถ้วน";
  }

  const sign = amount < 0 ? "ลบ" : "";
  const rounded = Math.round(Math.abs(amount) * 100);
  const baht = Math.floor(rounded / 100);
  const satang = rounded % 100;
  const bahtPart = `${readThaiNumber(baht)}บาท`;
  const satangPart = satang === 0 ? "ถ้วน" : `${readThaiNumber(satang)}สตางค์`;
  return `${sign}${bahtPart}${satangPart}`;
}

async function loadWorkbook(input: WorkbookInput): Promise<ExcelJS.Workbook> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(input as never);
  return workbook;
}

function detectWorkbook(
  workbook: ExcelJS.Workbook,
  fileName?: string
): WorkbookDetection {
  const format1Data = findFormat1DataSheet(workbook);
  const format1Master = findFormat1MasterSheet(workbook);
  if (format1Data && format1Master) {
    return {
      format: "format-1-template-master",
      formatLabel: FORMAT_LABELS["format-1-template-master"],
      dataSheets: [format1Data.sheet.name],
      masterSheet: format1Master.sheet.name
    };
  }

  const master = findNamedWorksheet(workbook, "Master");
  if (!master) {
    throw new Error("Cannot detect format: no Template/Master sheet pattern found.");
  }

  const masterHeader = findHeader(master, {
    description: ["รายการสินค้า"],
    vendor: ["ร้านค้าที่ซื้อ"],
    price: ["ราคาซื้อ"]
  });

  if (!masterHeader) {
    throw new Error("Cannot detect format: Master sheet headers are not recognized.");
  }

  const hasType = Boolean(
    findHeader(master, {
      type: ["Type"],
      description: ["รายการสินค้า"],
      vendor: ["ร้านค้าที่ซื้อ"],
      price: ["ราคาซื้อ"]
    })
  );
  const daySheets = workbook.worksheets
    .filter((sheet) => sheet.name !== master.name)
    .filter((sheet) => Boolean(findDayHeader(sheet)));

  if (daySheets.length === 0) {
    throw new Error("Cannot detect format: no sheet with day columns was found.");
  }

  const monthYear = parseMonthYearFromName(fileName);
  if (!monthYear) {
    throw new Error(
      "Cannot detect month/year. Include month and year in the file name, e.g. orders-Nov68.xlsx or orders-1168.xlsx."
    );
  }

  const format: DetectedFormat = hasType
    ? "format-2-master-vat-non-day-columns"
    : "format-3-master-day-columns";

  return {
    format,
    formatLabel: FORMAT_LABELS[format],
    dataSheets: daySheets.map((sheet) => sheet.name),
    masterSheet: master.name,
    month: monthYear.month,
    buddhistYear: monthYear.buddhistYear
  };
}

function parseFormat1(
  workbook: ExcelJS.Workbook,
  detection: WorkbookDetection,
  warnings: string[]
): VoucherLine[] {
  const data = findFormat1DataSheet(workbook);
  const master = findFormat1MasterSheet(workbook);
  if (!data || !master) {
    throw new Error("Format 1 detected but required sheets are missing.");
  }

  const lookup = buildMasterLookup(master.sheet, master.header, {
    format: "format1"
  });
  const records: VoucherLine[] = [];
  let sourceOrder = 0;

  for (let rowNumber = data.header.row + 1; rowNumber <= data.sheet.rowCount; rowNumber += 1) {
    const row = data.sheet.getRow(rowNumber);
    const date = readDate(row.getCell(data.header.columns.date).value);
    const description = cleanText(row.getCell(data.header.columns.description).value);
    const quantity = readNumber(row.getCell(data.header.columns.quantity).value);

    if (!date || !description || !quantity) {
      continue;
    }

    const itemCode = cleanCode(row.getCell(data.header.columns.itemCode).value);
    const unit = cleanText(row.getCell(data.header.columns.unit).value);
    const matched =
      lookup.byCode.get(itemCode) ??
      lookup.byDescription.get(keyOf(description)) ??
      lookup.byLooseDescription.get(looseKeyOf(description));
    const vendor = matched?.vendor ?? "";
    const unitPrice = matched?.price ?? 0;

    records.push({
      date,
      itemCode,
      description,
      quantity,
      unit: unit || matched?.unit || "",
      unitPrice,
      vendor,
      sourceSheet: data.sheet.name,
      sourceRow: rowNumber,
      sourceOrder: sourceOrder++
    });
  }

  return records;
}

function parseDayColumnFormat(
  workbook: ExcelJS.Workbook,
  detection: WorkbookDetection,
  warnings: string[]
): VoucherLine[] {
  const master = detection.masterSheet
    ? workbook.getWorksheet(detection.masterSheet)
    : undefined;
  const month = detection.month;
  const buddhistYear = detection.buddhistYear;
  if (!master || !month || !buddhistYear) {
    throw new Error("Day-column format detected but month/year or Master sheet is missing.");
  }

  const masterHeader = findHeader(master, {
    type: ["Type"],
    description: ["รายการสินค้า"],
    vendor: ["ร้านค้าที่ซื้อ"],
    price: ["ราคาซื้อ"]
  });
  const fallbackMasterHeader =
    masterHeader ??
    findHeader(master, {
      description: ["รายการสินค้า"],
      vendor: ["ร้านค้าที่ซื้อ"],
      price: ["ราคาซื้อ"]
    });

  if (!fallbackMasterHeader) {
    throw new Error("Master sheet headers are not recognized.");
  }

  const lookup = buildMasterLookup(master, fallbackMasterHeader, {
    format: detection.format === "format-2-master-vat-non-day-columns" ? "format2" : "format3"
  });
  const records: VoucherLine[] = [];
  let sourceOrder = 0;

  for (const sheetName of detection.dataSheets) {
    const sheet = workbook.getWorksheet(sheetName);
    if (!sheet) {
      continue;
    }
    const header = findDayHeader(sheet);
    if (!header) {
      continue;
    }

    const vatType = inferVatType(sheet.name);
    for (let rowNumber = header.row + 1; rowNumber <= sheet.rowCount; rowNumber += 1) {
      const row = sheet.getRow(rowNumber);
      const description = cleanText(row.getCell(header.columns.description).value);
      if (!description) {
        continue;
      }

      const itemCode = cleanCode(row.getCell(header.columns.itemCode).value);
      const unit = cleanText(row.getCell(header.columns.unit).value);
      const typedKey = `${normaliseType(vatType)}:${keyOf(description)}`;
      const typedLooseKey = `${normaliseType(vatType)}:${looseKeyOf(description)}`;
      const matched =
        lookup.byTypeDescription.get(typedKey) ??
        lookup.byDescription.get(keyOf(description)) ??
        lookup.byTypeLooseDescription.get(typedLooseKey) ??
        lookup.byLooseDescription.get(looseKeyOf(description));
      const vendor = matched?.vendor ?? "";
      const unitPrice = matched?.price ?? 0;

      for (const [column, day] of header.dayColumns) {
        const quantity = readNumber(row.getCell(column).value);
        if (!quantity || quantity <= 0) {
          continue;
        }

        records.push({
          date: isoFromBuddhistDate(day, month, buddhistYear),
          itemCode,
          description,
          quantity,
          unit: unit || matched?.unit || "",
          unitPrice,
          vendor,
          vatType,
          sourceSheet: sheet.name,
          sourceRow: rowNumber,
          sourceOrder: sourceOrder++
        });
      }
    }
  }

  return records;
}

function findFormat1DataSheet(workbook: ExcelJS.Workbook) {
  for (const sheet of workbook.worksheets) {
    const header = findHeader(sheet, {
      date: ["Date"],
      itemCode: ["Item"],
      description: ["Des"],
      quantity: ["Qun", "Qty", "Quantity"],
      unit: ["Unit"]
    });
    if (header) {
      return { sheet, header };
    }
  }
  return undefined;
}

function findFormat1MasterSheet(workbook: ExcelJS.Workbook) {
  for (const sheet of workbook.worksheets) {
    const header = findHeader(sheet, {
      vendor: ["ร้านค้า"],
      itemCode: ["รหัส"],
      description: ["รายการ"],
      unit: ["หน่วย"],
      price: ["ราคาซื้อ"]
    });
    if (header) {
      return { sheet, header };
    }
  }
  return undefined;
}

function findNamedWorksheet(workbook: ExcelJS.Workbook, name: string) {
  const lowered = name.toLowerCase();
  return workbook.worksheets.find((sheet) => sheet.name.toLowerCase() === lowered);
}

function findHeader(
  sheet: ExcelJS.Worksheet,
  required: Record<string, string[]>,
  maxRows = 12
): HeaderInfo | undefined {
  const rowLimit = Math.min(maxRows, Math.max(sheet.rowCount, maxRows));
  for (let rowNumber = 1; rowNumber <= rowLimit; rowNumber += 1) {
    const row = sheet.getRow(rowNumber);
    const columns: HeaderMap = {};
    for (const [key, labels] of Object.entries(required)) {
      const found = findHeaderColumn(row, labels);
      if (found) {
        columns[key] = found;
      }
    }
    if (Object.keys(required).every((key) => columns[key])) {
      return { row: rowNumber, columns };
    }
  }
  return undefined;
}

function findHeaderColumn(row: ExcelJS.Row, labels: string[]): number | undefined {
  let fallback: number | undefined;
  row.eachCell({ includeEmpty: false }, (cell, column) => {
    const value = normaliseHeader(cleanText(cell.value));
    if (!value) {
      return;
    }
    for (const label of labels) {
      const normalised = normaliseHeader(label);
      if (value === normalised) {
        fallback = column;
        return;
      }
      if (!fallback && value.includes(normalised)) {
        fallback = column;
      }
    }
  });
  return fallback;
}

function findDayHeader(sheet: ExcelJS.Worksheet) {
  for (let rowNumber = 1; rowNumber <= Math.min(12, Math.max(sheet.rowCount, 12)); rowNumber += 1) {
    const row = sheet.getRow(rowNumber);
    const itemCode = findHeaderColumn(row, ["รหัสสินค้า"]);
    const description =
      findHeaderColumn(row, ["รายการสินค้า"]) ?? findHeaderColumn(row, ["รายการวัตถุดิบ"]);
    const unit = findHeaderColumn(row, ["หน่วยนับ"]);
    const price =
      findHeaderColumn(row, ["ราคา/หน่วย"]) ?? findHeaderColumn(row, ["ราคาต่อหน่วย"]);
    const quantity = findHeaderColumn(row, ["จำนวน"]);

    if (!itemCode || !description || !unit || !price || !quantity) {
      continue;
    }

    // Day columns form one contiguous block to the right of the price column.
    // Stop at the first gap so trailing summary/helper columns (e.g. รวมเงิน/วัน,
    // รายการฝาก) whose headers also resolve to day numbers are not double-counted.
    const dayColumns: Array<[number, number]> = [];
    row.eachCell({ includeEmpty: false }, (cell, column) => {
      if (column <= price) {
        return;
      }
      const day = readInteger(cell.value);
      if (!day || day < 1 || day > 31) {
        return;
      }
      const previousColumn = dayColumns[dayColumns.length - 1]?.[0];
      if (previousColumn !== undefined && column !== previousColumn + 1) {
        return;
      }
      dayColumns.push([column, day]);
    });

    if (dayColumns.length > 0) {
      return {
        row: rowNumber,
        columns: {
          itemCode,
          description,
          unit,
          price,
          quantity
        },
        dayColumns
      };
    }
  }
  return undefined;
}

function buildMasterLookup(
  sheet: ExcelJS.Worksheet,
  header: HeaderInfo,
  options: { format: "format1" | "format2" | "format3" }
): LookupMaps {
  const byCode = new Map<string, MasterItem>();
  const byDescription = new Map<string, MasterItem>();
  const byLooseDescription = new Map<string, MasterItem>();
  const byTypeDescription = new Map<string, MasterItem>();
  const byTypeLooseDescription = new Map<string, MasterItem>();
  const vendorColumns = collectHeaderColumns(sheet.getRow(header.row), ["ร้านค้า", "ร้านค้าที่ซื้อ"]);
  const preferredVendorColumn =
    options.format === "format1"
      ? vendorColumns[vendorColumns.length - 1] ?? header.columns.vendor
      : header.columns.vendor;

  for (let rowNumber = header.row + 1; rowNumber <= sheet.rowCount; rowNumber += 1) {
    const row = sheet.getRow(rowNumber);
    const description = cleanText(row.getCell(header.columns.description).value);
    if (!description) {
      continue;
    }

    const codeColumn = header.columns.itemCode;
    const code = codeColumn ? cleanCode(row.getCell(codeColumn).value) : "";
    const vendor = cleanText(row.getCell(preferredVendorColumn).value);
    const unitColumn = header.columns.unit;
    const typeColumn = header.columns.type;
    const item: MasterItem = {
      code,
      description,
      vendor,
      unit: unitColumn ? cleanText(row.getCell(unitColumn).value) : undefined,
      price: readNumber(row.getCell(header.columns.price).value) ?? undefined,
      type: typeColumn ? normaliseType(cleanText(row.getCell(typeColumn).value)) : undefined
    };

    if (code && !byCode.has(code)) {
      byCode.set(code, item);
    }
    const descriptionKey = keyOf(description);
    if (!byDescription.has(descriptionKey)) {
      byDescription.set(descriptionKey, item);
    }
    const looseDescriptionKey = looseKeyOf(description);
    if (looseDescriptionKey && !byLooseDescription.has(looseDescriptionKey)) {
      byLooseDescription.set(looseDescriptionKey, item);
    }
    if (item.type) {
      const typedKey = `${item.type}:${descriptionKey}`;
      if (!byTypeDescription.has(typedKey)) {
        byTypeDescription.set(typedKey, item);
      }
      const typedLooseKey = `${item.type}:${looseDescriptionKey}`;
      if (looseDescriptionKey && !byTypeLooseDescription.has(typedLooseKey)) {
        byTypeLooseDescription.set(typedLooseKey, item);
      }
    }
  }

  return { byCode, byDescription, byLooseDescription, byTypeDescription, byTypeLooseDescription };
}

function collectHeaderColumns(row: ExcelJS.Row, labels: string[]): number[] {
  const columns: number[] = [];
  row.eachCell({ includeEmpty: false }, (cell, column) => {
    const value = normaliseHeader(cleanText(cell.value));
    if (labels.some((label) => value.includes(normaliseHeader(label)))) {
      columns.push(column);
    }
  });
  return columns;
}

function buildPreview(parsed: ParsedWorkbook): WorkbookPreview {
  const dates = parsed.records.map((record) => record.date).sort();
  const totalAmount = parsed.records.reduce(
    (sum, record) => sum + record.quantity * record.unitPrice,
    0
  );
  return {
    detection: parsed.detection,
    recordCount: parsed.records.length,
    dateRange:
      dates.length > 0
        ? {
            from: dates[0]!,
            to: dates[dates.length - 1]!
          }
        : undefined,
    totalAmount,
    missingVendorCount: parsed.records.filter((record) => !record.vendor).length,
    warnings: parsed.warnings
  };
}

interface DayGroup {
  sequence: number;
  date: string;
  mkNumber: string;
  lines: VoucherLine[];
  total: number;
}

interface VoucherPage {
  base: number;
  day: DayGroup;
  lines: VoucherLine[];
  startSerial: number;
  isFirstPage: boolean;
  isLastPage: boolean;
}

function collectDayGroups(records: VoucherLine[]): DayGroup[] {
  const sorted = [...records].sort(compareVoucherLines);
  const groups: DayGroup[] = [];

  for (const record of sorted) {
    const current = groups[groups.length - 1];
    if (!current || current.date !== record.date) {
      groups.push({
        sequence: groups.length + 1,
        date: record.date,
        mkNumber: voucherNumber(record.date),
        lines: [record],
        total: 0
      });
    } else {
      current.lines.push(record);
    }
  }

  for (const group of groups) {
    group.total = sumLines(group.lines);
  }

  return groups;
}

function writeVoucherBlocks(sheet: ExcelJS.Worksheet, records: VoucherLine[]): void {
  const days = collectDayGroups(records);
  if (days.length === 0) {
    writeEmptyVoucher(sheet);
    return;
  }

  let pageIndex = 0;
  for (const day of days) {
    const pageCount = Math.max(1, Math.ceil(day.lines.length / ITEMS_PER_VOUCHER));
    for (let page = 0; page < pageCount; page += 1) {
      const start = page * ITEMS_PER_VOUCHER;
      writeVoucherPage(sheet, {
        base: pageIndex * VOUCHER_BLOCK_HEIGHT,
        day,
        lines: day.lines.slice(start, start + ITEMS_PER_VOUCHER),
        startSerial: start + 1,
        isFirstPage: page === 0,
        isLastPage: page === pageCount - 1
      });
      pageIndex += 1;
    }
  }
}

function writeVoucherPage(sheet: ExcelJS.Worksheet, page: VoucherPage): void {
  const { base, day, lines, startSerial, isFirstPage, isLastPage } = page;
  const { day: dayOfMonth, month, buddhistYear } = dateParts(day.date);

  // Header — only on the first page of the day.
  if (isFirstPage) {
    mergeSafe(sheet, base + 1, 2, base + 1, 4);
    mergeSafe(sheet, base + 2, 2, base + 2, 7);
    mergeSafe(sheet, base + 3, 1, base + 3, 6);
    mergeSafe(sheet, base + 4, 1, base + 4, 3);
    mergeSafe(sheet, base + 4, 7, base + 4, 8);

    setCell(sheet, base + 1, 2, COMPANY, { bold: true, size: 12 });
    setCell(sheet, base + 1, 5, "ใบเบิกเงินสด", { bold: true, size: 14 });
    setCell(sheet, base + 1, 7, `เลขที่ MK ${day.mkNumber}`, { bold: true });
    setCell(sheet, base + 1, 8, Number(day.mkNumber));
    setCell(sheet, base + 2, 2, ADDRESS);
    setCell(sheet, base + 2, 12, "Date");
    setCell(sheet, base + 2, 13, "Moth");
    setCell(sheet, base + 2, 14, "Year");
    setCell(sheet, base + 3, 1, REQUESTER);
    setCell(sheet, base + 3, 7, formatThaiVoucherDate(day.date));
    setCell(sheet, base + 3, 12, dayOfMonth);
    setCell(sheet, base + 3, 13, month);
    setCell(sheet, base + 3, 14, buddhistYear);
    setCell(sheet, base + 4, 1, "จาก................");
    setCell(sheet, base + 4, 7, "ดังรายการดังต่อไปนี้.....");
  }

  // Table header — on every page.
  const visibleHeaders = [
    "ลำดับ",
    "ร้านค้า",
    "รายการ",
    "จำนวน",
    "หน่วย",
    "ราคา/หน่วย",
    "รวมทั้งสิ้น",
    "หมายเหตุ"
  ];
  const helperHeaders = [
    "ลำดับ",
    "ร้านค้า",
    "รายการ",
    "หน่วย",
    "ราคา/หน่วย",
    "จำนวน",
    "รวมทั้งสิ้น",
    "หมายเหตุ"
  ];
  visibleHeaders.forEach((label, index) => setCell(sheet, base + 5, index + 1, label, { bold: true }));
  helperHeaders.forEach((label, index) => setCell(sheet, base + 5, index + 9, label, { bold: true }));
  setCell(sheet, base + 6, 6, "(บาท)");
  setCell(sheet, base + 6, 7, "(บาท)");
  setCell(sheet, base + 6, 13, "(บาท)");
  setCell(sheet, base + 6, 15, "(บาท)");

  // Item rows — on every page.
  let previousVendor = "";
  for (let offset = 0; offset < ITEMS_PER_VOUCHER; offset += 1) {
    const rowNumber = base + 7 + offset;
    const line = lines[offset];
    const serial = startSerial + offset;
    const helperIndex = ITEMS_PER_VOUCHER - offset;
    setCell(sheet, rowNumber, 1, line ? serial : "");
    setCell(sheet, rowNumber, 9, line ? helperIndex : "");

    if (!line) {
      continue;
    }

    const amount = line.quantity * line.unitPrice;
    const visibleVendor = line.vendor && line.vendor !== previousVendor ? line.vendor : "";
    setCell(sheet, rowNumber, 2, visibleVendor);
    setCell(sheet, rowNumber, 3, line.description);
    setCell(sheet, rowNumber, 4, line.quantity);
    setCell(sheet, rowNumber, 5, line.unit);
    setCell(sheet, rowNumber, 6, line.unitPrice);
    setCell(sheet, rowNumber, 7, amount);

    setCell(sheet, rowNumber, 10, line.vendor);
    setCell(sheet, rowNumber, 11, line.description);
    setCell(sheet, rowNumber, 12, line.unit);
    setCell(sheet, rowNumber, 13, line.unitPrice);
    setCell(sheet, rowNumber, 14, line.quantity);
    setCell(sheet, rowNumber, 15, amount);
    previousVendor = line.vendor;
  }

  // Sum row + footer — only on the last page of the day; total spans all pages.
  if (isLastPage) {
    mergeSafe(sheet, base + 32, 2, base + 32, 5);
    mergeSafe(sheet, base + 33, 1, base + 33, 8);
    mergeSafe(sheet, base + 35, 2, base + 35, 4);
    mergeSafe(sheet, base + 35, 5, base + 35, 7);

    setCell(sheet, base + 32, 1, "ตัวอักษร", { bold: true });
    setCell(sheet, base + 32, 2, bahtText(day.total));
    setCell(sheet, base + 32, 6, "รวมทั้งสิ้น", { bold: true });
    setCell(sheet, base + 32, 7, day.total, { bold: true });
    setCell(sheet, base + 32, 18, day.sequence);
    setCell(sheet, base + 32, 19, formatThaiVoucherDate(day.date));
    setCell(sheet, base + 32, 20, day.total);
    setCell(sheet, base + 33, 1, DISCLAIMER);
    setCell(sheet, base + 35, 2, SIGNATURE);
    setCell(sheet, base + 35, 5, APPROVER);
  }

  styleVoucherBlock(sheet, base, isLastPage);
}

function writeEmptyVoucher(sheet: ExcelJS.Worksheet): void {
  const date = isoFromBuddhistDate(1, 1, 2568);
  writeVoucherPage(sheet, {
    base: 0,
    day: { sequence: 1, date, mkNumber: voucherNumber(date), lines: [], total: 0 },
    lines: [],
    startSerial: 1,
    isFirstPage: true,
    isLastPage: true
  });
}

function writeSummarySheet(sheet: ExcelJS.Worksheet, days: DayGroup[]): void {
  sheet.columns = [
    { header: "เลขที่ MK", key: "mkNumber", width: 12 },
    { header: "วันที่", key: "date", width: 16 },
    { header: "รวมเงิน", key: "total", width: 16 }
  ];
  sheet.getRow(1).font = { bold: true };
  for (const day of days) {
    sheet.addRow({
      mkNumber: day.mkNumber,
      date: formatThaiVoucherDate(day.date),
      total: day.total
    });
  }
  sheet.getColumn(3).numFmt = '#,##0.00';
}

function configureVoucherColumns(sheet: ExcelJS.Worksheet): void {
  const widths = [8, 24, 35, 10, 12, 12, 14, 12, 8, 24, 35, 12, 12, 10, 14, 12, 3, 8, 16, 14];
  widths.forEach((width, index) => {
    const column = sheet.getColumn(index + 1);
    column.width = width;
    if (index + 1 >= 9) {
      column.hidden = true;
    }
  });
}

function styleVoucherBlock(sheet: ExcelJS.Worksheet, base: number, isLastPage: boolean): void {
  // The sum row (base + 32) only belongs to the table on the day's last page.
  const tableBottom = isLastPage ? base + 32 : base + 31;

  for (let rowNumber = base + 1; rowNumber <= base + VOUCHER_BLOCK_HEIGHT; rowNumber += 1) {
    const row = sheet.getRow(rowNumber);
    row.height = rowNumber === base + 33 ? 22 : 18;
    for (let col = 1; col <= 8; col += 1) {
      const cell = row.getCell(col);
      cell.alignment = {
        vertical: "middle",
        horizontal: col >= 4 && col <= 7 ? "center" : "left",
        wrapText: true
      };
      cell.font = { name: "TH Sarabun New", size: 12 };
    }
  }

  for (let row = base + 5; row <= tableBottom; row += 1) {
    for (let col = 1; col <= 8; col += 1) {
      sheet.getCell(row, col).border = thinBorder();
    }
  }

  const fillRows = isLastPage ? [base + 5, base + 6, base + 32] : [base + 5, base + 6];
  for (const row of fillRows) {
    for (let col = 1; col <= 8; col += 1) {
      sheet.getCell(row, col).fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FFEFEFEF" }
      };
    }
  }

  for (let row = base + 7; row <= tableBottom; row += 1) {
    sheet.getCell(row, 4).numFmt = '#,##0.###';
    sheet.getCell(row, 6).numFmt = '#,##0.00';
    sheet.getCell(row, 7).numFmt = '#,##0.00';
  }

  sheet.pageSetup.printArea = `A1:H${base + VOUCHER_BLOCK_HEIGHT}`;
}

function setCell(
  sheet: ExcelJS.Worksheet,
  row: number,
  column: number,
  value: ExcelJS.CellValue,
  font?: Partial<ExcelJS.Font>
): void {
  const cell = sheet.getCell(row, column);
  cell.value = value;
  cell.font = { name: "TH Sarabun New", size: 12, ...font };
  cell.alignment = { vertical: "middle", wrapText: true };
}

function mergeSafe(
  sheet: ExcelJS.Worksheet,
  startRow: number,
  startColumn: number,
  endRow: number,
  endColumn: number
): void {
  try {
    sheet.mergeCells(startRow, startColumn, endRow, endColumn);
  } catch {
    // Rebuilding from scratch should not collide; keep this tolerant for tests.
  }
}

function thinBorder(): Partial<ExcelJS.Borders> {
  return {
    top: { style: "thin", color: { argb: "FF999999" } },
    left: { style: "thin", color: { argb: "FF999999" } },
    bottom: { style: "thin", color: { argb: "FF999999" } },
    right: { style: "thin", color: { argb: "FF999999" } }
  };
}

function sumLines(lines: VoucherLine[]): number {
  return lines.reduce((sum, line) => sum + line.quantity * line.unitPrice, 0);
}

function compareVoucherLines(left: VoucherLine, right: VoucherLine): number {
  return (
    left.date.localeCompare(right.date) ||
    left.sourceOrder - right.sourceOrder ||
    left.sourceSheet.localeCompare(right.sourceSheet) ||
    left.sourceRow - right.sourceRow
  );
}

function readDate(value: unknown): string | undefined {
  const scalar = unwrapCellValue(value);
  if (scalar instanceof Date) {
    return toIsoDate(scalar.getFullYear(), scalar.getMonth() + 1, scalar.getDate());
  }
  if (typeof scalar === "number" && scalar > 20000) {
    const excelDate = excelSerialToDate(scalar);
    return toIsoDate(excelDate.getUTCFullYear(), excelDate.getUTCMonth() + 1, excelDate.getUTCDate());
  }
  if (typeof scalar === "string") {
    const trimmed = scalar.trim();
    const iso = trimmed.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
    if (iso) {
      return toIsoDate(Number(iso[1]), Number(iso[2]), Number(iso[3]));
    }
    const isoDateTime = trimmed.match(/^(\d{4})-(\d{1,2})-(\d{1,2})[tT\s]/);
    if (isoDateTime) {
      return toIsoDate(Number(isoDateTime[1]), Number(isoDateTime[2]), Number(isoDateTime[3]));
    }
    const slash = trimmed.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})$/);
    if (slash) {
      let year = Number(slash[3]);
      if (year < 100) year += 2500;
      if (year > 2400) year -= 543;
      return toIsoDate(year, Number(slash[2]), Number(slash[1]));
    }
  }
  return undefined;
}

function readNumber(value: unknown): number | undefined {
  const scalar = unwrapCellValue(value);
  if (typeof scalar === "number" && Number.isFinite(scalar)) {
    return scalar;
  }
  if (typeof scalar === "string") {
    const normalised = scalar.replace(/,/g, "").trim();
    if (!normalised) {
      return undefined;
    }
    const parsed = Number(normalised);
    return Number.isFinite(parsed) ? parsed : undefined;
  }
  return undefined;
}

function readInteger(value: unknown): number | undefined {
  const number = readNumber(value);
  return number && Number.isInteger(number) ? number : undefined;
}

function cleanText(value: unknown): string {
  const scalar = unwrapCellValue(value);
  if (scalar === null || scalar === undefined) {
    return "";
  }
  if (scalar instanceof Date) {
    return toIsoDate(scalar.getFullYear(), scalar.getMonth() + 1, scalar.getDate());
  }
  return String(scalar).replace(/\u00a0/g, " ").replace(/\s+/g, " ").trim();
}

function cleanCode(value: unknown): string {
  const text = cleanText(value);
  if (!text) {
    return "";
  }
  return text.replace(/\.0$/, "");
}

function unwrapCellValue(value: unknown): unknown {
  if (value && typeof value === "object") {
    if ("result" in value) {
      return (value as { result?: unknown }).result;
    }
    if ("text" in value) {
      return (value as { text?: unknown }).text;
    }
    if ("richText" in value) {
      return ((value as { richText?: Array<{ text?: string }> }).richText ?? [])
        .map((part) => part.text ?? "")
        .join("");
    }
  }
  return value;
}

function keyOf(value: string): string {
  return value.replace(/\u00a0/g, " ").replace(/\s+/g, " ").trim().toLowerCase();
}

function looseKeyOf(value: string): string {
  return keyOf(value)
    .replace(/\([^)]*\)/g, "")
    .replace(/（[^）]*）/g, "")
    .replace(/\[[^\]]*]/g, "")
    .replace(/[\\/\-–—_,.()]/g, "")
    .replace(/\s+/g, "");
}

function normaliseHeader(value: string): string {
  return keyOf(value).replace(/[()\s/.-]/g, "");
}

function normaliseType(value?: string): string {
  const key = keyOf(value ?? "");
  if (key.includes("vat") && !key.includes("non")) {
    return "vat";
  }
  if (key.includes("non") || key === "n") {
    return "non";
  }
  return key;
}

function inferVatType(sheetName: string): string | undefined {
  const key = normaliseType(sheetName);
  if (key === "vat") return "Vat";
  if (key === "non") return "Non";
  return undefined;
}

function parseMonthYearFromName(fileName?: string): { month: number; buddhistYear: number } | undefined {
  if (!fileName) {
    return undefined;
  }

  const lower = fileName.toLowerCase();
  const monthMap: Array<[number, RegExp]> = [
    [1, /(jan|ม\.?ค\.?|มกราคม)/i],
    [2, /(feb|ก\.?พ\.?|กุมภาพันธ์)/i],
    [3, /(mar|มี\.?ค\.?|มีนาคม)/i],
    [4, /(apr|เม\.?ย\.?|เมษายน)/i],
    [5, /(may|พ\.?ค\.?|พฤษภาคม)/i],
    [6, /(jun|มิ\.?ย\.?|มิถุนายน)/i],
    [7, /(jul|ก\.?ค\.?|กรกฎาคม)/i],
    [8, /(aug|ส\.?ค\.?|สิงหาคม)/i],
    [9, /(sep|sept|ก\.?ย\.?|กันยายน)/i],
    [10, /(oct|ต\.?ค\.?|ตุลาคม)/i],
    [11, /(nov|พ\.?ย\.?|พฤศจิกายน)/i],
    [12, /(dec|ธ\.?ค\.?|ธันวาคม)/i]
  ];
  let month: number | undefined;
  let likelyYear: number | undefined;

  for (const [candidateMonth, pattern] of monthMap) {
    const match = pattern.exec(lower);
    if (!match) {
      continue;
    }
    month = candidateMonth;
    const nearbyYear = lower.slice(match.index + match[0].length).match(/\D*(\d{2,4})/);
    if (nearbyYear) {
      likelyYear = Number(nearbyYear[1]);
    }
    break;
  }

  if (!month) {
    const numeric = lower.match(/(?:^|\D)(0?[1-9]|1[0-2])\s*(\d{2})(?:\D|$)/);
    if (numeric) {
      month = Number(numeric[1]);
      likelyYear = Number(numeric[2]);
    }
  }

  if (!month) {
    return undefined;
  }

  const yearMatches = [...lower.matchAll(/(\d{2,4})/g)].map((match) => Number(match[1]));
  likelyYear =
    likelyYear ??
    yearMatches.find((year) => year >= 2400 || year >= 2000) ??
    yearMatches.find((year) => year >= 60 && year <= 99) ??
    yearMatches.at(-1);
  if (!likelyYear) {
    return undefined;
  }
  const buddhistYear =
    likelyYear < 100 ? 2500 + likelyYear : likelyYear < 2400 ? likelyYear + 543 : likelyYear;
  return { month, buddhistYear };
}

function isoFromBuddhistDate(day: number, month: number, buddhistYear: number): string {
  return toIsoDate(buddhistYear - 543, month, day);
}

function toIsoDate(year: number, month: number, day: number): string {
  return `${year.toString().padStart(4, "0")}-${month.toString().padStart(2, "0")}-${day
    .toString()
    .padStart(2, "0")}`;
}

function dateParts(isoDate: string): { day: number; month: number; year: number; buddhistYear: number } {
  const [year, month, day] = isoDate.split("-").map(Number);
  return {
    day: day ?? 1,
    month: month ?? 1,
    year: year ?? 1970,
    buddhistYear: (year ?? 1970) + 543
  };
}

function excelSerialToDate(serial: number): Date {
  const utcDays = Math.floor(serial - 25569);
  const utcValue = utcDays * 86400;
  return new Date(utcValue * 1000);
}

function toArrayBuffer(value: ArrayBuffer | Uint8Array): ArrayBuffer {
  if (value instanceof ArrayBuffer) {
    return value;
  }
  const copy = new Uint8Array(value.byteLength);
  copy.set(value);
  return copy.buffer;
}

const THAI_DIGITS = ["ศูนย์", "หนึ่ง", "สอง", "สาม", "สี่", "ห้า", "หก", "เจ็ด", "แปด", "เก้า"];
const THAI_UNITS = ["", "สิบ", "ร้อย", "พัน", "หมื่น", "แสน"];

function readThaiNumber(value: number): string {
  if (value === 0) {
    return THAI_DIGITS[0]!;
  }
  if (value >= 1_000_000) {
    const high = Math.floor(value / 1_000_000);
    const low = value % 1_000_000;
    return `${readThaiNumber(high)}ล้าน${low ? readThaiNumberBelowMillion(low) : ""}`;
  }
  return readThaiNumberBelowMillion(value);
}

function readThaiNumberBelowMillion(value: number): string {
  let result = "";
  const digits = String(value).split("").map(Number);
  for (let index = 0; index < digits.length; index += 1) {
    const digit = digits[index]!;
    if (digit === 0) {
      continue;
    }
    const position = digits.length - index - 1;
    if (position === 0 && digit === 1 && digits.length > 1) {
      result += "เอ็ด";
    } else if (position === 1 && digit === 1) {
      result += "สิบ";
    } else if (position === 1 && digit === 2) {
      result += "ยี่สิบ";
    } else {
      result += `${THAI_DIGITS[digit]}${THAI_UNITS[position]}`;
    }
  }
  return result;
}
