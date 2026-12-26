import type { LoaderFunctionArgs } from "react-router";
import ExcelJS from "exceljs";
import { authenticate } from "../shopify.server";
import { fetchProductionReport, filterReportByProductType } from "../lib/production-planning.server";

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

  const workbook = new ExcelJS.Workbook();
  workbook.creator = "Shopify Preorder Production Planner";
  workbook.created = new Date();
  workbook.subject = "预售订单生产排单汇总";
  workbook.title = "Shopify 预售生产排单";

  const summary = workbook.addWorksheet("分类汇总");
  summary.columns = [
    { header: "Product Type", key: "productType", width: 28 },
    { header: "商品数", key: "productCount", width: 12 },
    { header: "SKU数", key: "skuCount", width: 12 },
    { header: "客户数", key: "customerCount", width: 12 },
    { header: "订单数", key: "orderCount", width: 12 },
    { header: "生产数量", key: "quantity", width: 16 },
  ];
  data.productTypes.forEach((row) => summary.addRow(row));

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
  data.products.forEach((row) => products.addRow(row));

  const customers = workbook.addWorksheet("客户分类汇总");
  customers.columns = [
    { header: "客户", key: "customerName", width: 30 },
    { header: "Product Type", key: "productType", width: 28 },
    { header: "订单数", key: "orderCount", width: 12 },
    { header: "订购数量", key: "quantity", width: 16 },
  ];
  data.customerTypes.forEach((row) => customers.addRow(row));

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
  data.lines.forEach((row) => raw.addRow({ ...row, createdAt: new Date(row.createdAt) }));
  raw.getColumn("createdAt").numFmt = "yyyy-mm-dd hh:mm";

  for (const sheet of workbook.worksheets) {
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
  const filename = `shopify-production-plan-${data.filters.from}-to-${data.filters.to}.xlsx`;
  return new Response(buffer, {
    headers: {
      "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      "Content-Disposition": `attachment; filename="${filename}"`,
      "Cache-Control": "no-store",
    },
  });
}