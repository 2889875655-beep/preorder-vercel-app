import type { LoaderFunctionArgs } from "react-router";
import ExcelJS from "exceljs";
import { authenticate } from "../shopify.server";
import { buildSizeMatrices, fetchOrderSheet, selectLinesByOrders } from "../lib/order-sheet.server";

const HEADER_FILL: ExcelJS.Fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF202A44" } };

function styleTableHeader(sheet: ExcelJS.Worksheet, columnCount: number, lastDataRow: number) {
  const header = sheet.getRow(1);
  header.font = { bold: true, color: { argb: "FFFFFFFF" } };
  header.fill = HEADER_FILL;
  header.height = 22;
  sheet.views = [{ state: "frozen", ySplit: 1 }];
  sheet.autoFilter = { from: "A1", to: `${sheet.getColumn(columnCount).letter}${Math.max(1, lastDataRow)}` };
}

// 读取变体/商品图片用于生产单插图；取不到或不支持的格式直接跳过，不影响导出。
async function loadImage(url: string): Promise<{ buffer: Buffer; extension: "jpeg" | "png" | "gif" } | null> {
  try {
    // Shopify CDN 支持 width 参数，缩略图下载更快。
    const target = /cdn\.shopify\.com|shopifycdn\.com/.test(url)
      ? `${url}${url.includes("?") ? "&" : "?"}width=120`
      : url;
    const response = await fetch(target, { signal: AbortSignal.timeout(8000) });
    if (!response.ok) return null;
    const buffer = Buffer.from(await response.arrayBuffer());
    if (buffer[0] === 0xff && buffer[1] === 0xd8) return { buffer, extension: "jpeg" };
    if (buffer[0] === 0x89 && buffer[1] === 0x50) return { buffer, extension: "png" };
    if (buffer[0] === 0x47 && buffer[1] === 0x49) return { buffer, extension: "gif" };
    return null;
  } catch {
    return null;
  }
}

export async function loader({ request }: LoaderFunctionArgs) {
  const { admin } = await authenticate.admin(request);
  const url = new URL(request.url);
  const report = await fetchOrderSheet(admin, {
    from: url.searchParams.get("from") || undefined,
    to: url.searchParams.get("to") || undefined,
  });
  const orderIds = url.searchParams.getAll("orderId").filter(Boolean);
  const selectedOrders = orderIds.length
    ? report.orders.filter((order) => orderIds.includes(order.id))
    : report.orders;
  // 未勾选任何订单时按当前日期区间的全部订单导出，避免生成空文件。
  const lines = orderIds.length ? selectLinesByOrders(report, orderIds) : report.lines;
  const matrices = buildSizeMatrices(lines);

  const workbook = new ExcelJS.Workbook();
  workbook.creator = "Shopify Order Sheet";
  workbook.created = new Date();
  workbook.subject = `${report.filters.from} 至 ${report.filters.to} 订单生产汇总`;
  workbook.title = "订单生产汇总";

  const list = workbook.addWorksheet("订单清单");
  list.columns = [
    { header: "Order", key: "name", width: 16 },
    { header: "Date", key: "createdAt", width: 14 },
    { header: "Customer", key: "customerName", width: 28 },
    { header: "Total", key: "total", width: 20 },
    { header: "Payment", key: "financialStatus", width: 24 },
    { header: "件数", key: "quantity", width: 12 },
  ];
  for (const order of selectedOrders) {
    list.addRow({
      name: order.name,
      createdAt: order.createdAt.slice(0, 10),
      customerName: order.customerName,
      total: order.currencyCode ? `${order.totalAmount.toFixed(2)} ${order.currencyCode}` : order.totalAmount.toFixed(2),
      financialStatus: order.financialStatus,
      quantity: order.quantity,
    });
  }
  list.addRow([]);
  list.addRow([`统计区间 ${report.filters.from} 至 ${report.filters.to}`, "", "", "", "合计件数", lines.reduce((sum, line) => sum + line.quantity, 0)]).font = { bold: true };
  styleTableHeader(list, 6, selectedOrders.length + 1);

  // 每张订单里客户实际购买的商品、颜色、尺码与数量，用于核对生产内容。
  const orderIndex = new Map(report.orders.map((order) => [order.id, order]));
  const detailLines = [...lines].sort((a, b) => {
    const left = orderIndex.get(a.orderId);
    const right = orderIndex.get(b.orderId);
    return (right?.createdAt || "").localeCompare(left?.createdAt || "")
      || a.orderName.localeCompare(b.orderName)
      || a.productTitle.localeCompare(b.productTitle)
      || a.color.localeCompare(b.color)
      || a.size.localeCompare(b.size);
  });
  const detail = workbook.addWorksheet("订单明细");
  detail.columns = [
    { header: "Order", key: "orderName", width: 14 },
    { header: "Date", key: "date", width: 13 },
    { header: "Customer", key: "customerName", width: 28 },
    { header: "商品", key: "productTitle", width: 36 },
    { header: "颜色", key: "color", width: 16 },
    { header: "尺码", key: "size", width: 10 },
    { header: "数量", key: "quantity", width: 10 },
    { header: "SKU", key: "sku", width: 20 },
    { header: "规格", key: "variantTitle", width: 24 },
  ];
  for (const line of detailLines) {
    const order = orderIndex.get(line.orderId);
    detail.addRow({
      orderName: line.orderName,
      date: order?.createdAt?.slice(0, 10) || "",
      customerName: order?.customerName || "—",
      productTitle: line.productTitle,
      color: line.color || "未标注颜色",
      size: line.size || "未标注尺码",
      quantity: line.quantity,
      sku: line.sku || "",
      variantTitle: line.variantTitle,
    });
  }
  detail.addRow([]);
  detail.addRow(["合计", "", "", `${detailLines.length} 行`, "", "", detailLines.reduce((sum, line) => sum + line.quantity, 0)]).font = { bold: true };
  styleTableHeader(detail, 9, detailLines.length + 1);

  if (matrices.length === 0) {
    const empty = workbook.addWorksheet("生产汇总");
    empty.addRow(["所选订单中没有可统计的商品数量。"]);
  }

  // 预取颜色行插图，供生产单里的「图片」列使用。
  const imageCache = new Map<string, { buffer: Buffer; extension: "jpeg" | "png" | "gif" } | null>();
  const imageUrls = [...new Set(matrices.flatMap((table) => table.rows.map((row) => row.imageUrl)).filter(Boolean))].slice(0, 200);
  await Promise.all(imageUrls.map(async (url) => {
    imageCache.set(url, await loadImage(url));
  }));

  for (const table of matrices) {
    const base = table.productTitle.replace(/[[\]:*?/\\]/g, " ").trim().slice(0, 26) || "商品";
    let sheetName = base;
    let suffix = 2;
    while (workbook.getWorksheet(sheetName)) sheetName = `${base}-${suffix++}`;
    const sheet = workbook.addWorksheet(sheetName);
    sheet.getColumn(1).width = 7;
    sheet.getColumn(2).width = 24;
    for (let index = 3; index <= table.sizeColumns.length + 3; index += 1) sheet.getColumn(index).width = 11;

    const bar = sheet.addRow(["PRODUCTION ORDER", "", "", "", "MADE TO ORDER · SHIPS WHEN THE BATCH IS READY"]);
    bar.font = { bold: true, size: 10, color: { argb: "FFFFFFFF" } };
    bar.fill = HEADER_FILL;
    bar.height = 20;

    sheet.addRow([`${table.productTitle} production`]).font = { bold: true, size: 15 };
    sheet.addRow([`${table.orderCount} 单合并 · 统计区间 ${report.filters.from} 至 ${report.filters.to}`])
      .font = { size: 9, color: { argb: "FF6D7175" } };
    sheet.addRow([]);

    const header = sheet.addRow(["图片", "Color", ...table.sizeColumns, "Qty"]);
    header.font = { bold: true, color: { argb: "FFFFFFFF" } };
    header.fill = HEADER_FILL;
    header.height = 20;
    for (const row of table.rows) {
      const added = sheet.addRow(["", row.color, ...table.sizeColumns.map((size) => row.cells[size] || ""), row.total]);
      added.height = 42;
      const image = row.imageUrl ? imageCache.get(row.imageUrl) : null;
      if (image) {
        // exceljs 自带一份 `interface Buffer extends ArrayBuffer` 声明，与 Node Buffer 类型不兼容，运行时仍是 Node Buffer。
        const imageId = workbook.addImage({ buffer: image.buffer as unknown as ArrayBuffer, extension: image.extension });
        sheet.addImage(imageId, {
          tl: { col: 0.12, row: added.number - 1 + 0.12 },
          ext: { width: 36, height: 36 },
        });
      }
    }
    const totalRow = sheet.addRow(["", "Total", ...table.sizeColumns.map((size) => table.columnTotals[size]), table.grandTotal]);
    totalRow.font = { bold: true };
    totalRow.eachCell((cell) => { cell.border = { top: { style: "thin" } }; });
    sheet.addRow([`Production order: ${table.grandTotal} units`]).font = { bold: true, size: 11 };

    sheet.eachRow((row, rowNumber) => {
      if (rowNumber <= 3) return;
      row.getCell(2).alignment = { vertical: "middle" };
      for (let index = 3; index <= table.sizeColumns.length + 3; index += 1) {
        row.getCell(index).alignment = { horizontal: "center", vertical: "middle" };
      }
    });
  }

  const buffer = await workbook.xlsx.writeBuffer();
  const filename = `production-order-${report.filters.from}-to-${report.filters.to}.xlsx`;
  return new Response(buffer, {
    headers: {
      "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      // 文件名可能含中文，HTTP 头需 ASCII 兜底 + RFC 5987 编码。
      "Content-Disposition": `attachment; filename="${filename.replace(/[^\x20-\x7E]+/g, "_")}"; filename*=UTF-8''${encodeURIComponent(filename)}`,
      "Cache-Control": "no-store",
    },
  });
}
