import ExcelJS from "exceljs";
import { describe, expect, it } from "vitest";
import { Excel } from "../../src/index.js";

describe("Phase 4 Production Features", () => {
  it("generates a themed report with title, autoWidth, freezeHeader, autoFilter, and totals", async () => {
    const buffer = await Excel.report()
      .title("Monthly Sales Report")
      .subtitle("December 2026")
      .sheet("Sales")
      .columns([
        { key: "product", header: "Product" },
        { key: "quantity", header: "Quantity" },
        { key: "revenue", header: "Revenue" },
      ])
      .data([
        { product: "Laptop", quantity: 50, revenue: 100000 },
        { product: "Monitor", quantity: 100, revenue: 75000 },
      ])
      .theme("professional")
      .autoWidth()
      .freezeHeader()
      .autoFilter()
      .totals({ quantity: "sum", revenue: "sum" })
      .toBuffer();

    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buffer as unknown as ExcelJS.Buffer);
    const ws = wb.getWorksheet("Sales")!;

    expect(ws.getCell("A1").value).toBe("Monthly Sales Report");
    expect(ws.getCell("A2").value).toBe("December 2026");
    expect(ws.getCell("A3").value).toBe("Product");
    expect(ws.getCell("A6").value).toBe("Total");
    expect(ws.getCell("B6").value).toEqual({ formula: "SUM(B4:B5)" });
    expect(ws.getCell("C6").value).toEqual({ formula: "SUM(C4:C5)" });
    expect(ws.views[0]?.state).toBe("frozen");
    expect(ws.autoFilter).toBeDefined();
  });

  it("edits an existing workbook via Excel.open()", async () => {
    const initial = await Excel.writeBuffer({
      sheet: "Sales",
      data: [
        { item: "A", amount: 10 },
        { item: "B", amount: 20 },
      ],
    });

    const edited = await Excel.open(initial)
      .sheet("Sales")
      .setCell("A1", "Product")
      .setFormula("B4", "SUM(B2:B3)")
      .toBuffer();

    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(edited as unknown as ExcelJS.Buffer);
    const ws = wb.getWorksheet("Sales")!;
    expect(ws.getCell("A1").value).toBe("Product");
    expect(ws.getCell("B4").value).toEqual({ formula: "SUM(B2:B3)" });
  });

  it("renders scalar and array placeholders via Excel.template()", async () => {
    const tplWb = new ExcelJS.Workbook();
    const ws = tplWb.addWorksheet("Invoice");
    ws.addRow(["Invoice:", "{{invoiceNumber}}"]);
    ws.addRow(["Customer:", "{{customerName}}"]);
    ws.addRow(["Product", "Price"]);
    ws.addRow(["{{items[].product}}", "{{items[].price}}"]);
    ws.addRow(["Total", "{{total}}"]);
    const tplBuf = Buffer.from(await tplWb.xlsx.writeBuffer());

    const rendered = await Excel.template(tplBuf)
      .render({
        invoiceNumber: "INV-1001",
        customerName: "ABC Technologies",
        items: [
          { product: "Laptop", price: 50000 },
          { product: "Mouse", price: 1500 },
        ],
        total: 51500,
      })
      .toBuffer();

    const outWb = new ExcelJS.Workbook();
    await outWb.xlsx.load(rendered as unknown as ExcelJS.Buffer);
    const outWs = outWb.getWorksheet("Invoice")!;

    expect(outWs.getCell("B1").value).toBe("INV-1001");
    expect(outWs.getCell("B2").value).toBe("ABC Technologies");
    expect(outWs.getCell("A4").value).toBe("Laptop");
    expect(outWs.getCell("B4").value).toBe(50000);
    expect(outWs.getCell("A5").value).toBe("Mouse");
    expect(outWs.getCell("B5").value).toBe(1500);
    expect(outWs.getCell("B6").value).toBe(51500);
  });
});
