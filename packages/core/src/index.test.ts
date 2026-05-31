import ExcelJS from "exceljs";
import { describe, expect, it } from "vitest";
import {
  OUTPUT_SHEET_NAMES,
  bahtText,
  buildVoucherWorkbook,
  parseWorkbook,
  processWorkbook,
  processWorkbooks,
  voucherNumber,
  type VoucherLine
} from "./index";

describe("voucher processor", () => {
  it("parses format 1 Template + Master data and exports practical output sheets", async () => {
    const workbook = new ExcelJS.Workbook();
    const template = workbook.addWorksheet("Template");
    template.addRow(["Date", "Item", "Des", "Qun", "Unit"]);
    template.addRow([new Date(2025, 10, 1), 1001, "สินค้า A", 2, "กก."]);
    template.addRow([new Date(2025, 10, 1), 1002, "สินค้า B", 3, "ชิ้น"]);

    const master = workbook.addWorksheet("Master data");
    master.getRow(3).values = [
      undefined,
      "ร้านค้า",
      "รหัส",
      "รายการ",
      "หน่วย",
      "ร้านค้า",
      "ราคาซื้อ"
    ];
    master.getRow(4).values = [undefined, "", 1001, "สินค้า A", "กก.", "ร้าน A", 10];
    master.getRow(5).values = [undefined, "", 1002, "สินค้า B", "ชิ้น", "ร้าน A", 5];

    const input = await toBytes(workbook);
    const parsed = await parseWorkbook(input);
    expect(parsed.detection.format).toBe("format-1-template-master");
    expect(parsed.records).toHaveLength(2);
    expect(parsed.records[0]).toMatchObject({
      date: "2025-11-01",
      vendor: "ร้าน A",
      unitPrice: 10
    });

    const processed = await processWorkbook(input);
    const output = await loadOutput(processed.outputBuffer);
    expect(output.getWorksheet(OUTPUT_SHEET_NAMES.vouchers)?.getCell("G32").value).toBe(35);
    expect(output.getWorksheet(OUTPUT_SHEET_NAMES.summary)?.getCell("C2").value).toBe(35);
  });

  it("parses format 2 VAT/Non day-column sheets", async () => {
    const workbook = new ExcelJS.Workbook();
    const master = workbook.addWorksheet("Master");
    master.addRow(["Type", "รายการสินค้า", "ร้านค้าที่ซื้อ", "ราคาซื้อ"]);
    master.addRow(["Vat", "สินค้า A", "ร้าน VAT", 12]);
    master.addRow(["Non", "สินค้า B", "ร้าน Non", 7]);

    const vat = workbook.addWorksheet("VAT");
    vat.getRow(4).values = [
      undefined,
      "รหัสสินค้า",
      "ลำดับที่",
      "รายการสินค้า",
      "จำนวน",
      "หน่วยนับ",
      "ราคา/หน่วย",
      "จำนวนเงิน(บาท)",
      1,
      3
    ];
    vat.getRow(5).values = [undefined, "A1", 1, "สินค้า A", 5, "กก.", 12, 60, 2, 3];

    const non = workbook.addWorksheet("Non");
    non.getRow(4).values = vat.getRow(4).values;
    non.getRow(5).values = [undefined, "B1", 1, "สินค้า B", 4, "ชิ้น", 7, 28, 4];

    const parsed = await parseWorkbook(await toBytes(workbook), {
      fileName: "sample-Nov68.xlsx"
    });

    expect(parsed.detection.format).toBe("format-2-master-vat-non-day-columns");
    expect(parsed.records.map(pickCore)).toEqual([
      {
        date: "2025-11-01",
        description: "สินค้า A",
        quantity: 2,
        unitPrice: 12,
        vendor: "ร้าน VAT"
      },
      {
        date: "2025-11-01",
        description: "สินค้า B",
        quantity: 4,
        unitPrice: 7,
        vendor: "ร้าน Non"
      },
      {
        date: "2025-11-03",
        description: "สินค้า A",
        quantity: 3,
        unitPrice: 12,
        vendor: "ร้าน VAT"
      }
    ]);
  });

  it("parses format 3 Master + day-column sheet", async () => {
    const workbook = new ExcelJS.Workbook();
    const master = workbook.addWorksheet("Master");
    master.addRow(["รายการสินค้า", "ร้านค้าที่ซื้อ", "ราคาซื้อ"]);
    master.addRow(["วัตถุดิบ A", "ร้าน A", 20]);

    const data = workbook.addWorksheet("รวมยอด01");
    data.getRow(3).values = [
      undefined,
      "รหัสสินค้า",
      "V/N",
      "ลำดับที่",
      "รายการวัตถุดิบ",
      "หน่วยนับ",
      "จำนวน",
      "ราคาต่อหน่วย(บาท)",
      "รวมเงิน (บาท)",
      3,
      4
    ];
    data.getRow(4).values = [undefined, "001", "N", 1, "วัตถุดิบ A", "กก.", 5, 20, 100, 2, 3];

    const parsed = await parseWorkbook(await toBytes(workbook), {
      fileName: "sample-Nov68.xlsx"
    });

    expect(parsed.detection.format).toBe("format-3-master-day-columns");
    expect(parsed.records.map(pickCore)).toEqual([
      {
        date: "2025-11-03",
        description: "วัตถุดิบ A",
        quantity: 2,
        unitPrice: 20,
        vendor: "ร้าน A"
      },
      {
        date: "2025-11-04",
        description: "วัตถุดิบ A",
        quantity: 3,
        unitPrice: 20,
        vendor: "ร้าน A"
      }
    ]);
  });

  it("numbers vouchers by Buddhist date code", () => {
    expect(voucherNumber("2025-11-01")).toBe("681101");
    expect(voucherNumber("2025-01-09")).toBe("680109");
  });

  it("shows header once and footer/sum once for a multi-page day", () => {
    const lines: VoucherLine[] = Array.from({ length: 30 }, (_, index) => ({
      date: "2025-11-01",
      description: `item ${index + 1}`,
      quantity: 1,
      unit: "ชิ้น",
      unitPrice: 10,
      vendor: "ร้าน A",
      sourceSheet: "Template",
      sourceRow: index + 2,
      sourceOrder: index
    }));

    const sheet = buildVoucherWorkbook(lines).getWorksheet(OUTPUT_SHEET_NAMES.vouchers)!;
    const text = (row: number, col: number) => String(sheet.getCell(row, col).value ?? "");

    // Page 1 (rows 1-36): header present, no sum, no footer.
    expect(text(1, 2)).toBe("Company Name");
    expect(text(1, 7)).toBe("เลขที่ MK 681101");
    expect(sheet.getCell(32, 7).value).toBeNull();
    expect(text(33, 1)).toBe("");

    // Page 2 (base 36): no header, sum of both pages, footer present.
    expect(text(37, 2)).toBe("");
    expect(sheet.getCell(68, 7).value).toBe(300);
    expect(text(69, 1)).toContain("รายการข้างต้นนี้");
  });

  it("ignores trailing summary columns that repeat day numbers", async () => {
    const workbook = new ExcelJS.Workbook();
    const master = workbook.addWorksheet("Master");
    master.addRow(["รายการสินค้า", "ร้านค้าที่ซื้อ", "ราคาซื้อ"]);
    master.addRow(["วัตถุดิบ A", "ร้าน A", 20]);

    const data = workbook.addWorksheet("รวมยอด01");
    const header: unknown[] = [
      undefined,
      "รหัสสินค้า",
      "V/N",
      "ลำดับที่",
      "รายการวัตถุดิบ",
      "หน่วยนับ",
      "จำนวน",
      "ราคาต่อหน่วย(บาท)",
      "รวมเงิน (บาท)",
      3,
      4
    ];
    header[14] = 3; // summary column after a gap repeats day 3
    data.getRow(3).values = header as ExcelJS.CellValue[];

    const row: unknown[] = [undefined, "001", "N", 1, "วัตถุดิบ A", "กก.", 5, 20, 100, 2, 7];
    row[14] = 99; // would be double-counted as day 3 by a greedy collector
    data.getRow(4).values = row as ExcelJS.CellValue[];

    const parsed = await parseWorkbook(await toBytes(workbook), {
      fileName: "sample-Nov68.xlsx"
    });

    expect(parsed.records.map(pickCore)).toEqual([
      {
        date: "2025-11-03",
        description: "วัตถุดิบ A",
        quantity: 2,
        unitPrice: 20,
        vendor: "ร้าน A"
      },
      {
        date: "2025-11-04",
        description: "วัตถุดิบ A",
        quantity: 7,
        unitPrice: 20,
        vendor: "ร้าน A"
      }
    ]);
  });

  it("merges multiple files, keeping each file's own price for shared names", async () => {
    const a = await toBytes(
      format1Workbook({
        date: new Date(2025, 10, 1),
        code: 1001,
        name: "สินค้า X",
        qty: 2,
        unit: "กก.",
        vendor: "ร้าน A",
        price: 10
      })
    );
    const b = await toBytes(
      format1Workbook({
        date: new Date(2025, 10, 5),
        code: 2001,
        name: "สินค้า X",
        qty: 3,
        unit: "ชิ้น",
        vendor: "ร้าน B",
        price: 100
      })
    );

    const result = await processWorkbooks([
      { buffer: a, fileName: "shop-a-Nov68.xlsx" },
      { buffer: b, fileName: "shop-b-Nov68.xlsx" }
    ]);

    expect(result.preview.files).toHaveLength(2);
    expect(result.preview.recordCount).toBe(2);
    expect(result.preview.totalAmount).toBe(320);
    expect(result.preview.dateRange).toEqual({ from: "2025-11-01", to: "2025-11-05" });
    expect(result.records.map((record) => ({ date: record.date, unitPrice: record.unitPrice }))).toEqual(
      [
        { date: "2025-11-01", unitPrice: 10 },
        { date: "2025-11-05", unitPrice: 100 }
      ]
    );
  });

  it("renders Thai baht text", () => {
    expect(bahtText(0)).toBe("ศูนย์บาทถ้วน");
    expect(bahtText(34131.5)).toBe("สามหมื่นสี่พันหนึ่งร้อยสามสิบเอ็ดบาทห้าสิบสตางค์");
  });
});

async function toBytes(workbook: ExcelJS.Workbook): Promise<Uint8Array> {
  const buffer = await workbook.xlsx.writeBuffer();
  return buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
}

async function loadOutput(buffer: ArrayBuffer): Promise<ExcelJS.Workbook> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer as never);
  return workbook;
}

function format1Workbook(opts: {
  date: Date;
  code: number;
  name: string;
  qty: number;
  unit: string;
  vendor: string;
  price: number;
}): ExcelJS.Workbook {
  const workbook = new ExcelJS.Workbook();
  const template = workbook.addWorksheet("Template");
  template.addRow(["Date", "Item", "Des", "Qun", "Unit"]);
  template.addRow([opts.date, opts.code, opts.name, opts.qty, opts.unit]);

  const master = workbook.addWorksheet("Master data");
  master.getRow(3).values = [
    undefined,
    "ร้านค้า",
    "รหัส",
    "รายการ",
    "หน่วย",
    "ร้านค้า",
    "ราคาซื้อ"
  ];
  master.getRow(4).values = [
    undefined,
    "",
    opts.code,
    opts.name,
    opts.unit,
    opts.vendor,
    opts.price
  ];
  return workbook;
}

function pickCore(record: VoucherLine) {
  return {
    date: record.date,
    description: record.description,
    quantity: record.quantity,
    unitPrice: record.unitPrice,
    vendor: record.vendor
  };
}
