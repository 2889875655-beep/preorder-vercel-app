import type { LoaderFunctionArgs } from "react-router";
import ExcelJS from "exceljs";
import { authenticate } from "../shopify.server";
import { buildSizeMatrices, fetchProductionReport, filterReportByProductType } from "../lib/production-planning.server";

export async function loader({ request }: LoaderFunctionArgs) {
  const { admin, session } = await authenticate.admin(request);
  const url = new URL(request.url);
  const report = await fetchProductionReport(admin, {
    from: url.searchParams.get("from") || undefined,
    to: url.searchParams.get("to") || undefined,
    orderTag: url.searchParams.get("orderTag") || undefined,
  }, {
    shop: session.shop,
    accessToken: session.accessToken,
  });
  const selectedType = url.searchParams.get("productType") || undefined;
  const data = filterReportByProductType(report, selectedType);
  const productId = url.searchParams.get("productId") || undefined;
  const orderIds = url.searchParams.getAll("orderId").filter(Boolean);
  const colors = url.searchParams.getAll("color").filter(Boolean);
  const sizes = url.searchParams.getAll("size").filter(Boolean);
  const scopedLines = data.lines.filter((line) =>
    (!productId || line.productId === productId) &&
    (orderIds.length === 0 || orderIds.includes(line.orderId)) &&
    (colors.length === 0 || colors.includes(line.color || "未标注颜色")) &&
    (sizes.length === 0 || sizes.includes(line.size || "未标注尺码")),
  );
  const matrices = productId || orderIds.length ? buildSizeMatrices(scopedLines) : data.sizeMatrices;
  const singleProductMode = Boolean(productId) || orderIds.length > 0;
  const sheets = new Set(url.searchParams.getAll("sheets"));
  const exportAllSheets = sheets.size === 0;
  // 指定产品或勾选订单时只导出合并生产表，避免混入整张报表的其他工作表。
  const exportSheet = (name: string) => (singleProductMode ? name === "matrix" : exportAllSheets || sheets.has(name));
  const limit = url.searchParams.get("range") === "30" ? 30 : undefined;

  const workbook = new ExcelJS.Workbook();
  workbook.creator = "Shopify Preorder Production Planner";
  workbook.created = new Date();
  workbook.subject = "预售订单生产排单汇总";
  workbook.title = "Shopify 预售生产排单";

  if (exportSheet("summary")) {
    const summary = workbook.addWorksheet("分类汇总");
    summary.columns = [
      { header: "Product Type", key: "productType", width: 28 },
      { header: "商品数", key: "productCount", width: 12 },
      { header: "SKU数", key: "skuCount", width: 12 },
      { header: "客户数", key: "customerCount", width: 12 },
      { header: "订单数", key: "orderCount", width: 12 },
      { header: "生产数量", key: "quantity", width: 16 },
    ];
    (limit ? data.productTypes.slice(0, limit) : data.productTypes).forEach((row) => summary.addRow(row));
  }

  if (exportSheet("products")) {
    const products = workbook.addWorksheet("产品SKU明细");
    products.columns = [
      { header: "Product Type", key: "productType", width: 28 },
      { header: "商品名称", key: "productTitle", width: 34 },
      { header: "规格", key: "variantTitle", width: 22 },
      { header: "SKU", key: "sku", width: 20 },
      { header: "客户数", key: "customerCount", width: 12 },
      { header: "订单数", key: "orderCount", width: 12 },
      { header: "生产数量", key: "quantity", width: 16 },
    ];
    (limit ? data.products.slice(0, limit) : data.products).forEach((row) => products.addRow(row));
  }

  const matrixSheetIds = new Set<number>();
  if (exportSheet("matrix")) {
    if (matrices.length === 0) {
      const empty = workbook.addWorksheet("尺码矩阵");
      empty.addRow(["当前筛选条件下没有可统计的颜色与尺码数据。"]);
      matrixSheetIds.add(empty.id);
    }
    for (const table of matrices) {
      const base = table.productTitle.replace(/[[\]:*?/\\]/g, " ").trim().slice(0, 26) || "商品";
      let sheetName = base;
      let suffix = 2;
      while (workbook.getWorksheet(sheetName)) sheetName = `${base}-${suffix++}`;
      const sheet = workbook.addWorksheet(sheetName);
      matrixSheetIds.add(sheet.id);
      sheet.getColumn(1).width = 26;
      for (let index = 2; index <= table.sizeColumns.length + 2; index += 1) sheet.getColumn(index).width = 11;

      sheet.addRow([`${table.productTitle}（${table.productType}）`]).font = { bold: true, size: 14 };
      sheet.addRow([`${table.orderCount} 单合并 · Production order: ${table.grandTotal} units`]).font = { size: 10, color: { argb: "FF6D7175" } };
      sheet.addRow([]);

      const summaryHeader = sheet.addRow(["Color", ...table.sizeColumns, "Qty"]);
      summaryHeader.font = { bold: true, color: { argb: "FFFFFFFF" } };
      summaryHeader.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF263653" } };
      for (const row of table.rows) {
        sheet.addRow([row.color, ...table.sizeColumns.map((size) => row.cells[size] || ""), row.total]);
      }
      sheet.addRow(["Total", ...table.sizeColumns.map((size) => table.columnTotals[size]), table.grandTotal]).font = { bold: true };
      sheet.addRow([`Production order: ${table.grandTotal} units`]).font = { bold: true, size: 11 };
    }
  }

  if (exportSheet("customers")) {
    const customers = workbook.addWorksheet("客户分类汇总");
    customers.columns = [
      { header: "客户", key: "customerName", width: 30 },
      { header: "Product Type", key: "productType", width: 28 },
      { header: "订单数", key: "orderCount", width: 12 },
      { header: "订购数量", key: "quantity", width: 16 },
    ];
    (limit ? data.customerTypes.slice(0, limit) : data.customerTypes).forEach((row) => customers.addRow(row));
  }

  if (exportSheet("raw")) {
    const raw = workbook.addWorksheet("订单原始明细");
    raw.columns = [
      { header: "订单编号", key: "orderName", width: 16 },
      { header: "下单时间", key: "createdAt", width: 22 },
      { header: "客户", key: "customerName", width: 30 },
      { header: "Product Type", key: "productType", width: 28 },
      { header: "商品名称", key: "productTitle", width: 34 },
      { header: "规格", key: "variantTitle", width: 22 },
      { header: "SKU", key: "sku", width: 20 },
      { header: "原始订购数量", key: "orderedQuantity", width: 16 },
      { header: "有效生产数量", key: "productionQuantity", width: 16 },
    ];
    (limit ? data.lines.slice(0, limit) : data.lines).forEach((row) => raw.addRow({ ...row, createdAt: new Date(row.createdAt) }));
    raw.getColumn("createdAt").numFmt = "yyyy-mm-dd hh:mm";
  }

  if (workbook.worksheets.length === 0) {
    workbook.addWorksheet("未选择数据");
  }

  for (const sheet of workbook.worksheets) {
    if (matrixSheetIds.has(sheet.id)) continue;
    sheet.views = [{ state: "frozen", ySplit: 1 }];
    sheet.autoFilter = { from: "A1", to: `${sheet.getColumn(sheet.columnCount).letter}${Math.max(1, sheet.rowCount)}` };
    const header = sheet.getRow(1);
    header.font = { bold: true, color: { argb: "FFFFFFFF" } };
    header.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF263653" } };
    header.alignment = { vertical: "middle" };
    header.height = 24;
    sheet.eachRow((row, rowNumber) => {
      if (rowNumber > 1) row.alignment = { vertical: "middle" };
    });
  }

  const buffer = await workbook.xlsx.writeBuffer();
  const productSlug = productId
    ? (matrices[0]?.productTitle || "product").replace(/[^\p{L}\p{N}_-]+/gu, "_").slice(0, 40)
    : "";
  const filename = orderIds.length
    ? `production-order-merged-${data.filters.from}-to-${data.filters.to}.xlsx`
    : productId
      ? `production-order-${productSlug}-${data.filters.from}-to-${data.filters.to}.xlsx`
      : `shopify-production-plan-${data.filters.from}-to-${data.filters.to}.xlsx`;
  return new Response(buffer, {
    headers: {
      "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      // 商品名可能含中文，HTTP 头需 ASCII 兜底 + RFC 5987 编码。
      "Content-Disposition": `attachment; filename="${filename.replace(/[^\x20-\x7E]+/g, "_")}"; filename*=UTF-8''${encodeURIComponent(filename)}`,
      "Cache-Control": "no-store",
    },
  });
}