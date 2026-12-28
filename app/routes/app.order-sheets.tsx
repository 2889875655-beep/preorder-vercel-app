import { useMemo, useState } from "react";
import { Form, useLoaderData } from "react-router";
import type { LoaderFunctionArgs } from "react-router";
import { authenticate } from "../shopify.server";
import { buildSizeMatrices } from "../lib/order-sheet";
import { fetchOrderSheet, normalizeFilters } from "../lib/order-sheet.server";
import type { SheetReport } from "../lib/order-sheet.server";

export async function loader({ request }: LoaderFunctionArgs) {
  const { admin } = await authenticate.admin(request);
  const url = new URL(request.url);
  let loadError: string | null = null;
  let filters = normalizeFilters({ from: "2000-01-01", to: "2000-01-01" });
  try {
    filters = normalizeFilters({
      from: url.searchParams.get("from") || undefined,
      to: url.searchParams.get("to") || undefined,
    });
  } catch (error) {
    loadError = error instanceof Error ? error.message : "日期筛选无效。";
    filters = normalizeFilters({});
  }

  let report: SheetReport = { filters, orders: [], lines: [], customerCount: 0, productCount: 0, totalQuantity: 0 };
  try {
    report = await fetchOrderSheet(admin, filters);
  } catch (error) {
    loadError = error instanceof Error ? error.message : "读取订单失败。";
  }

  return {
    report: {
      ...report,
      orders: report.orders.map((order) => ({ ...order, createdAt: order.createdAt.slice(0, 10) })),
    },
    loadError,
  };
}

function money(amount: number, currency: string) {
  const value = amount.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  return currency ? `${value} ${currency}` : value;
}

const PAYMENT_LABELS: Record<string, string> = {
  PENDING: "待付款 PENDING",
  AUTHORIZED: "已授权 AUTHORIZED",
  PAID: "已付款 PAID",
  PARTIALLY_PAID: "部分付款 PARTIALLY_PAID",
  REFUNDED: "已退款 REFUNDED",
  PARTIALLY_REFUNDED: "部分退款 PARTIALLY_REFUNDED",
  VOIDED: "已作废 VOIDED",
  EXPIRED: "已过期 EXPIRED",
};

function paymentLabel(status: string) {
  return PAYMENT_LABELS[status] || status;
}

function isUnpaid(status: string) {
  return status === "PENDING" || status === "AUTHORIZED" || status === "PARTIALLY_PAID";
}

// Shopify CDN 支持 width 参数，用于生产单里的小缩略图。
function thumbnail(url: string) {
  if (!url) return "";
  if (!/cdn\.shopify\.com|shopifycdn\.com/.test(url)) return url;
  return `${url}${url.includes("?") ? "&" : "?"}width=120`;
}

export default function OrderSheetsPage() {
  const { report, loadError } = useLoaderData<typeof loader>();
  const [selected, setSelected] = useState<string[]>([]);

  const allIds = useMemo(() => report.orders.map((order) => order.id), [report.orders]);
  const allChecked = allIds.length > 0 && selected.length === allIds.length;

  const selectedLines = useMemo(() => {
    if (selected.length === 0) return [];
    const wanted = new Set(selected);
    const orders = new Map(report.orders.map((order) => [order.id, order]));
    return report.lines
      .filter((line) => wanted.has(line.orderId))
      .map((line) => ({
        ...line,
        createdAt: orders.get(line.orderId)?.createdAt || "",
        customerName: orders.get(line.orderId)?.customerName || "—",
      }));
  }, [report.lines, report.orders, selected]);

  const matrices = useMemo(() => buildSizeMatrices(selectedLines), [selectedLines]);
  const selectedQuantity = selectedLines.reduce((sum, line) => sum + line.quantity, 0);
  const selectedOrderCount = new Set(selectedLines.map((line) => line.orderId)).size;

  const toggle = (id: string, checked: boolean) => {
    setSelected((current) => checked ? [...new Set([...current, id])] : current.filter((value) => value !== id));
  };

  const downloadExcel = () => {
    if (selected.length === 0) {
      alert("请至少勾选一个订单");
      return;
    }
    const params = new URLSearchParams();
    params.set("from", report.filters.from);
    params.set("to", report.filters.to);
    selected.forEach((id) => params.append("orderId", id));
    fetch(`/app/order-sheets-export?${params.toString()}`)
      .then(async (response) => {
        if (!response.ok) throw new Error(`导出失败（HTTP ${response.status}）`);
        const blob = await response.blob();
        const downloadUrl = URL.createObjectURL(blob);
        const link = document.createElement("a");
        link.href = downloadUrl;
        link.download = `production-order-${report.filters.from}-to-${report.filters.to}.xlsx`;
        document.body.appendChild(link);
        link.click();
        link.remove();
        URL.revokeObjectURL(downloadUrl);
      })
      .catch((error) => alert(error instanceof Error ? error.message : "导出失败"));
  };

  return (
    <main className="os-page">
      <style>{styles}</style>
      <header className="os-header">
        <div>
          <p className="os-eyebrow">ORDER SHEET</p>
          <h1>订单生产汇总</h1>
          <p className="os-muted">按日期区间筛选订单，勾选后自动汇总各产品「颜色 × 尺码」数量，可打印或导出 Excel 发给工厂。</p>
        </div>
        <div className="os-header-actions">
          <button type="button" className="os-button" onClick={() => window.print()} disabled={matrices.length === 0}>打印 / 存 PDF</button>
          <button type="button" className="os-button os-button-primary" onClick={downloadExcel} disabled={selected.length === 0}>导出 Excel</button>
        </div>
      </header>

      <Form method="get" className="os-filter">
        <label>开始日期<input type="date" name="from" defaultValue={report.filters.from} required /></label>
        <label>结束日期<input type="date" name="to" defaultValue={report.filters.to} required /></label>
        <button type="submit" className="os-button">应用筛选</button>
        <span className="os-filter-hint">仅统计该区间内未取消的订单；修改日期后已勾选订单会清空。</span>
      </Form>

      {loadError && <div className="os-warning">读取订单数据出错：{loadError}</div>}

      <section className="os-metrics">
        <Metric label="订单数" value={report.orders.length.toLocaleString("zh-CN")} />
        <Metric label="客户数" value={report.customerCount.toLocaleString("zh-CN")} />
        <Metric label="商品数" value={report.productCount.toLocaleString("zh-CN")} />
        <Metric label="总件数" value={report.totalQuantity.toLocaleString("zh-CN")} />
      </section>

      <section className="os-panel">
        <div className="os-panel-heading">
          <div>
            <h2>订单列表</h2>
            <p>与 tauroc-order-sheet 相同的订单信息；勾选订单后下方即时生成生产汇总，导出含「订单清单 + 订单明细 + 每商品生产单」。</p>
          </div>
          <span className="os-count">已选 {selected.length} 单</span>
        </div>

        <div className="os-table-wrap">
          <table>
            <thead>
              <tr>
                <th className="os-check">
                  <input
                    type="checkbox"
                    aria-label="全选"
                    checked={allChecked}
                    onChange={(event) => setSelected(event.currentTarget.checked ? allIds : [])}
                  />
                </th>
                <th>Order</th>
                <th>Date</th>
                <th>Customer</th>
                <th className="os-number">Total</th>
                <th>Payment</th>
                <th>商品</th>
                <th className="os-number">件数</th>
              </tr>
            </thead>
            <tbody>
              {report.orders.length ? report.orders.map((order) => (
                <tr key={order.id} className={selected.includes(order.id) ? "os-row-selected" : undefined}>
                  <td className="os-check">
                    <input
                      type="checkbox"
                      aria-label={`选择订单 ${order.name}`}
                      checked={selected.includes(order.id)}
                      onChange={(event) => toggle(order.id, event.currentTarget.checked)}
                    />
                  </td>
                  <td><strong>{order.name}</strong></td>
                  <td>{order.createdAt}</td>
                  <td>{order.customerName}</td>
                  <td className="os-number">{money(order.totalAmount, order.currencyCode)}</td>
                  <td><span className={isUnpaid(order.financialStatus) ? "os-badge os-badge-pending" : "os-badge"}>{paymentLabel(order.financialStatus)}</span></td>
                  <td className="os-products" title={order.products.join("、")}>
                    {order.products.slice(0, 2).join("、")}{order.products.length > 2 ? ` 等 ${order.products.length} 款` : ""}
                  </td>
                  <td className="os-number os-quantity">{order.quantity}</td>
                </tr>
              )) : <tr><td colSpan={8} className="os-empty">该日期区间内没有订单。</td></tr>}
            </tbody>
          </table>
        </div>
        <div className="os-order-actions">
          <button type="button" className="os-button os-button-primary" onClick={downloadExcel} disabled={selected.length === 0}>导出 Excel</button>
          <button type="button" className="os-button" onClick={() => window.print()} disabled={matrices.length === 0}>打印 / 存 PDF</button>
          <button type="button" className="os-button" onClick={() => setSelected([])} disabled={selected.length === 0}>清空勾选</button>
          <span className="os-order-state">已勾选 {selected.length} 单 · {selectedQuantity.toLocaleString("zh-CN")} 件 · {matrices.length} 个商品</span>
        </div>
      </section>

      {selectedLines.length > 0 && (
        <section className="os-panel">
          <div className="os-panel-heading">
            <div>
              <h2>已选订单商品明细</h2>
              <p>客户实际购买的商品、颜色、尺码与数量；导出 Excel 时会同时生成这张「订单明细」表。</p>
            </div>
            <span className="os-count">{selectedLines.length} 行 · {selectedQuantity.toLocaleString("zh-CN")} 件</span>
          </div>
          <div className="os-table-wrap">
            <table>
              <thead>
                <tr><th>Order</th><th>Date</th><th>Customer</th><th>商品</th><th>颜色</th><th>尺码</th><th className="os-number">数量</th><th>SKU</th></tr>
              </thead>
              <tbody>
                {selectedLines.map((line) => (
                  <tr key={`${line.orderId}-${line.productId}-${line.variantTitle}-${line.sku}`}>
                    <td><strong>{line.orderName}</strong></td>
                    <td>{line.createdAt}</td>
                    <td>{line.customerName}</td>
                    <td>{line.productTitle}</td>
                    <td>{line.color || "未标注颜色"}</td>
                    <td>{line.size || "未标注尺码"}</td>
                    <td className="os-number os-quantity">{line.quantity}</td>
                    <td>{line.sku || "—"}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </section>
      )}

      {matrices.length > 0 && (
        <section className="os-sheet">
          <div className="os-sheet-toolbar">
            <div>
              <strong>生产单预览</strong>
              <span>{selectedOrderCount} 单合并 · {selectedQuantity.toLocaleString("zh-CN")} 件 · {matrices.length} 个商品 · 每商品一页</span>
            </div>
            <button type="button" className="os-button" onClick={() => window.print()}>打印 / 存 PDF</button>
          </div>
          {matrices.map((matrix) => (
            <article className="os-sheet-page" key={matrix.productId}>
              <div className="os-sheet-bar">
                <span className="os-sheet-badge">PRODUCTION ORDER</span>
                <span className="os-sheet-note">MADE TO ORDER · SHIPS WHEN THE BATCH IS READY</span>
                <span className="os-sheet-no">{matrix.orderCount} 单合并 · {report.filters.to}</span>
              </div>
              <h3 className="os-sheet-title">{matrix.productTitle} production</h3>
              <table>
                <thead>
                  <tr><th>Color</th>{matrix.sizeColumns.map((size) => <th key={size}>{size}</th>)}<th>Qty</th></tr>
                </thead>
                <tbody>
                  {matrix.rows.map((row) => (
                    <tr key={row.color}>
                      <td>
                        <div className="os-sheet-color">
                          {row.imageUrl && <img src={thumbnail(row.imageUrl)} alt={row.color} loading="lazy" />}
                          <strong>{row.color}</strong>
                        </div>
                      </td>
                      {matrix.sizeColumns.map((size) => <td key={size}>{row.cells[size] || ""}</td>)}
                      <td className="os-sheet-total">{row.total}</td>
                    </tr>
                  ))}
                </tbody>
                <tfoot>
                  <tr><td>Total</td>{matrix.sizeColumns.map((size) => <td key={size}>{matrix.columnTotals[size]}</td>)}<td className="os-sheet-total">{matrix.grandTotal}</td></tr>
                </tfoot>
              </table>
              <div className="os-sheet-foot">Production order: {matrix.grandTotal} units</div>
            </article>
          ))}
        </section>
      )}

      <footer className="os-footer">
        统计区间：{report.filters.from} 至 {report.filters.to} · 已排除已取消订单 · 数量按订单商品有效数量计算
      </footer>
    </main>
  );
}

function Metric({ label, value }: { label: string; value: string }) {
  return <div className="os-metric"><span>{label}</span><strong>{value}</strong></div>;
}

const styles = `
.os-page{max-width:1440px;margin:0 auto;padding:28px;color:#202223;font-family:inherit}
.os-header{display:flex;align-items:center;justify-content:space-between;gap:20px;margin-bottom:22px}
.os-header h1{font-size:28px;line-height:1.2;margin:4px 0 8px;font-weight:700}
.os-eyebrow{font-size:11px;letter-spacing:.12em;color:#697077;font-weight:700;margin:0}
.os-muted,.os-panel-heading p{color:#6d7175;font-size:13px;margin:0}
.os-header-actions{display:flex;flex-wrap:wrap;gap:10px}
.os-button{display:inline-flex;align-items:center;justify-content:center;border:1px solid #c9cccf;border-radius:9px;padding:10px 16px;background:#fff;color:#202223;text-decoration:none;font-weight:650;cursor:pointer;white-space:nowrap}
.os-button:disabled{opacity:.5;cursor:not-allowed}
.os-button-primary{background:#202a44;border-color:#202a44;color:#fff}
.os-filter{display:flex;flex-wrap:wrap;align-items:end;gap:12px;padding:16px;background:#f6f7f8;border:1px solid #e3e5e7;border-radius:12px;margin-bottom:18px}
.os-filter label{display:flex;flex-direction:column;gap:6px;font-size:12px;font-weight:650;color:#50565b;min-width:170px}
.os-filter input{border:1px solid #c9cccf;border-radius:8px;padding:9px 10px;background:#fff;color:#202223;min-height:38px}
.os-filter-hint{font-size:12px;color:#6d7175;padding-bottom:10px}
.os-warning{border:1px solid #ffd5a5;background:#fff7ed;color:#8a4b00;border-radius:10px;padding:12px 14px;font-size:13px;margin-bottom:16px}
.os-metrics{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:12px;margin-bottom:18px}
.os-metric{border:1px solid #e3e5e7;border-radius:12px;background:#fff;padding:16px}
.os-metric span{display:block;color:#6d7175;font-size:12px;margin-bottom:7px}
.os-metric strong{font-size:26px;font-weight:720;font-variant-numeric:tabular-nums}
.os-panel{border:1px solid #e3e5e7;border-radius:12px;background:#fff;margin:0 0 16px;overflow:hidden}
.os-panel-heading{display:flex;justify-content:space-between;align-items:center;gap:16px;padding:16px 18px;border-bottom:1px solid #eceeef;flex-wrap:wrap}
.os-panel-heading h2{font-size:16px;margin:0 0 4px}
.os-count{font-size:12px;font-weight:700;color:#202a44;background:#f1f3f6;border-radius:999px;padding:6px 12px;white-space:nowrap}
.os-table-wrap{overflow:auto;max-height:620px}
.os-table-wrap table{width:100%;border-collapse:collapse;font-size:13px;min-width:940px}
.os-table-wrap th{position:sticky;top:0;background:#f6f7f8;text-align:left;padding:11px 14px;font-size:12px;color:#50565b;border-bottom:1px solid #e3e5e7;white-space:nowrap}
.os-table-wrap td{padding:11px 14px;border-bottom:1px solid #f0f1f2;vertical-align:middle}
.os-row-selected td{background:#f4f7ff}
.os-check{width:40px;text-align:center}
.os-number{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}
.os-quantity{font-weight:700}
.os-products{color:#50565b;max-width:280px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.os-badge{display:inline-block;font-size:11px;font-weight:700;letter-spacing:.02em;border-radius:999px;padding:4px 9px;background:#f1f3f6;color:#50565b;white-space:nowrap}
.os-badge-pending{background:#fff1e0;color:#8a4b00}
.os-empty{text-align:center;color:#6d7175;padding:26px 14px}
.os-order-actions{display:flex;flex-wrap:wrap;align-items:center;gap:10px;padding:14px 18px;border-top:1px solid #eceeef;background:#fafbfb}
.os-order-state{font-size:12px;color:#6d7175}
.os-sheet{margin:18px 0 16px}
.os-sheet-toolbar{display:flex;justify-content:space-between;align-items:center;gap:16px;padding:12px 16px;border:1px solid #e3e5e7;border-radius:12px;background:#f6f7f8;margin-bottom:14px;flex-wrap:wrap}
.os-sheet-toolbar strong{display:block;font-size:14px}
.os-sheet-toolbar span{font-size:12px;color:#6d7175}
.os-sheet-page{border:1px solid #dfe2e5;border-radius:12px;background:#fff;padding:22px 24px 26px;margin-bottom:16px;break-after:page}
.os-sheet-bar{display:flex;align-items:center;gap:12px;flex-wrap:wrap;margin-bottom:14px}
.os-sheet-badge{background:#202a44;color:#fff;font-size:11px;font-weight:800;letter-spacing:.14em;padding:6px 10px;border-radius:4px}
.os-sheet-note{font-size:10px;letter-spacing:.1em;color:#6d7175;font-weight:700}
.os-sheet-no{margin-left:auto;font-size:11px;color:#6d7175}
.os-sheet-title{font-size:20px;margin:0 0 14px;text-transform:capitalize}
.os-sheet-page table{width:100%;border-collapse:collapse;font-size:13px}
.os-sheet-page th{background:#202a44;color:#fff;text-align:right;padding:9px 10px;font-size:12px;letter-spacing:.04em}
.os-sheet-page th:first-child{text-align:left}
.os-sheet-page td{border-bottom:1px solid #eceeef;padding:9px 10px;text-align:right;font-variant-numeric:tabular-nums}
.os-sheet-page td:first-child{text-align:left}
.os-sheet-color{display:flex;align-items:center;gap:10px}
.os-sheet-color img{width:34px;height:34px;object-fit:cover;border:1px solid #e3e5e7;border-radius:4px;background:#f6f7f8}
.os-sheet-page tfoot td{border-top:2px solid #202a44;border-bottom:0;font-weight:700}
.os-sheet-total{font-weight:700}
.os-sheet-foot{margin-top:14px;font-size:12px;font-weight:700;text-align:right;color:#202a44}
.os-footer{font-size:12px;color:#6d7175;text-align:center;padding:12px 0 4px}
@media print{
  @page{size:A4;margin:12mm}
  .os-page>*:not(.os-sheet){display:none!important}
  .os-page{padding:0;max-width:none}
  .os-sheet{margin:0}
  .os-sheet-toolbar{display:none!important}
  .os-sheet-page{border:0;border-radius:0;padding:0;margin:0 0 10mm}
  .os-sheet-page:last-child{break-after:auto}
}
`;
