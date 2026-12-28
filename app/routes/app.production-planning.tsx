import { useMemo, useState } from "react";
import { useLoaderData } from "react-router";
import type { LoaderFunctionArgs } from "react-router";
import { authenticate } from "../shopify.server";
import { buildOrderSummaries, buildSizeMatrices, fetchProductionReport, filterReportByProductType, normalizeFilters } from "../lib/production-planning.server";

export async function loader({ request }: LoaderFunctionArgs) {
  const { admin, session } = await authenticate.admin(request);
  const url = new URL(request.url);
  const filters = normalizeFilters({
    from: url.searchParams.get("from") || undefined,
    to: url.searchParams.get("to") || undefined,
    orderTag: url.searchParams.get("orderTag") || undefined,
  });
  const fullReport = await fetchProductionReport(admin, filters, {
    shop: session.shop,
    accessToken: session.accessToken,
  });
  const selectedType = url.searchParams.get("productType") || "";
  const report = filterReportByProductType(fullReport, selectedType || undefined);
  const selectedOrderIds = url.searchParams.getAll("orderId").filter(Boolean);
  const selectedLines = selectedOrderIds.length
    ? report.lines.filter((line) => selectedOrderIds.includes(line.orderId))
    : [];
  return {
    report,
    availableProductTypes: fullReport.productTypes.map((row) => row.productType),
    selectedType,
    orders: buildOrderSummaries(report.lines),
    selectedOrderIds,
    mergedMatrices: buildSizeMatrices(selectedLines),
  };
}

function dateText(value: string) {
  const [year, month, day] = value.split("-");
  return `${year}年${month}月${day}日`;
}

const SIZE_SORT = ["3XS", "2XS", "XS", "S", "M", "L", "XL", "2XL", "3XL", "4XL"];

function sortSizes(sizes: string[]) {
  const rank = (size: string) => {
    const index = SIZE_SORT.indexOf(size.split("/")[0].trim().toUpperCase());
    return index === -1 ? SIZE_SORT.length : index;
  };
  return [...sizes].sort((a, b) => rank(a) - rank(b) || a.localeCompare(b));
}

export default function ProductionPlanningPage() {
  const { report, availableProductTypes, selectedType, orders, selectedOrderIds, mergedMatrices } = useLoaderData<typeof loader>();
  const [exportProductId, setExportProductId] = useState("");

  const productOptions = useMemo(() => {
    const configured = new Map(report.productFilters.map((row) => [row.productId, row]));
    const map = new Map<string, { productId: string; productTitle: string; productType: string; colors: string[]; sizes: string[]; orderIds: Set<string> }>();
    for (const line of report.lines) {
      const entry = map.get(line.productId) || {
        productId: line.productId,
        productTitle: line.productTitle,
        productType: line.productType,
        colors: [],
        sizes: [],
        orderIds: new Set<string>(),
      };
      const color = line.color || "未标注颜色";
      const size = line.size || "未标注尺码";
      if (!entry.colors.includes(color)) entry.colors.push(color);
      if (!entry.sizes.includes(size)) entry.sizes.push(size);
      entry.orderIds.add(line.orderId);
      map.set(line.productId, entry);
    }
    return [...map.values()]
      .map((entry) => {
        // 优先用商品后台已设置的颜色/尺码选项，取不到时退回订单里出现过的值。
        const options = configured.get(entry.productId);
        return {
          ...entry,
          colors: options?.colors.length ? options.colors : entry.colors,
          sizes: options?.sizes.length ? options.sizes : sortSizes(entry.sizes),
        };
      })
      .sort((a, b) => a.productTitle.localeCompare(b.productTitle));
  }, [report.lines, report.productFilters]);

  const exportProduct = productOptions.find((option) => option.productId === exportProductId);
  const unresolvedLines = useMemo(
    () => report.lines.filter((line) => !line.color || !line.size),
    [report.lines],
  );
  const unresolvedOptionNames = useMemo(() => {
    const first = unresolvedLines[0];
    if (!first) return [];
    return report.productFilters.find((row) => row.productId === first.productId)?.optionNames || [];
  }, [unresolvedLines, report.productFilters]);

  const downloadMergedExcel = () => {
    const params = new URLSearchParams();
    params.set("from", report.filters.from);
    params.set("to", report.filters.to);
    if (report.filters.orderTag) params.set("orderTag", report.filters.orderTag);
    if (selectedType) params.set("productType", selectedType);
    selectedOrderIds.forEach((orderId) => params.append("orderId", orderId));
    params.set("sheets", "matrix");
    fetch(`/app/production-planning-export?${params.toString()}`)
      .then(async (response) => {
        if (!response.ok) throw new Error(`导出失败（HTTP ${response.status}）`);
        const blob = await response.blob();
        const downloadUrl = URL.createObjectURL(blob);
        const link = document.createElement("a");
        link.href = downloadUrl;
        link.download = `production-order-merged-${report.filters.from}-to-${report.filters.to}.xlsx`;
        document.body.appendChild(link);
        link.click();
        link.remove();
        URL.revokeObjectURL(downloadUrl);
      })
      .catch((error) => alert(error instanceof Error ? error.message : "导出失败"));
  };
  return (
    <main className="pp-page">
      <style>{styles}</style>
      <header className="pp-header">
        <div>
          <p className="pp-eyebrow">SHOPIFY OPERATIONS</p>
          <h1>预售生产排单</h1>
          <p className="pp-muted">按 Product Type 自动归类订单，并汇总产品、SKU 与客户订购数量。</p>
        </div>
        <div className="pp-header-actions">
          <button
            className="pp-button pp-button-primary"
            type="button"
            onClick={() => {
              const dialog = document.getElementById("product-export-dialog") as HTMLDialogElement | null;
              dialog?.showModal();
            }}
          >按产品导出</button>
          <button
            className="pp-button"
            type="button"
            onClick={() => {
              const dialog = document.getElementById("export-dialog") as HTMLDialogElement | null;
              dialog?.showModal();
            }}
          >导出 Excel</button>
        </div>
      </header>

      <dialog id="product-export-dialog" className="pp-export-dialog">
        <form
          method="dialog"
          onSubmit={(event) => {
            event.preventDefault();
            const formData = new FormData(event.currentTarget);
            const productId = String(formData.get("productId") || "");
            if (!productId) {
              alert("请先选择产品");
              return;
            }
            const colors = formData.getAll("color").map(String);
            const sizes = formData.getAll("size").map(String);
            if (colors.length === 0) {
              alert("请至少勾选一个颜色");
              return;
            }
            if (sizes.length === 0) {
              alert("请至少勾选一个尺码");
              return;
            }

            const params = new URLSearchParams();
            params.set("from", report.filters.from);
            params.set("to", report.filters.to);
            if (report.filters.orderTag) params.set("orderTag", report.filters.orderTag);
            if (selectedType) params.set("productType", selectedType);
            params.set("productId", productId);
            params.set("sheets", "matrix");
            colors.forEach((color) => params.append("color", color));
            sizes.forEach((size) => params.append("size", size));

            const productTitle = (exportProduct?.productTitle || "product").replace(/\s+/g, "_");
            fetch(`/app/production-planning-export?${params.toString()}`)
              .then(async (response) => {
                if (!response.ok) throw new Error(`导出失败（HTTP ${response.status}）`);
                const blob = await response.blob();
                const downloadUrl = URL.createObjectURL(blob);
                const link = document.createElement("a");
                link.href = downloadUrl;
                link.download = `production-order-${productTitle}-${report.filters.from}-to-${report.filters.to}.xlsx`;
                document.body.appendChild(link);
                link.click();
                link.remove();
                URL.revokeObjectURL(downloadUrl);
              })
              .catch((error) => alert(error instanceof Error ? error.message : "导出失败"));

            event.currentTarget.closest("dialog")?.close();
          }}
        >
          <div className="pp-export-heading">
            <div><h2>按产品导出生产单</h2><p>选定产品与颜色、尺码后导出，一张表只包含该产品的合并数量。</p></div>
            <button type="button" className="pp-export-close" onClick={(event) => event.currentTarget.closest("dialog")?.close()} aria-label="关闭">×</button>
          </div>
          <label className="pp-export-select">产品 / 款式
            <select name="productId" value={exportProductId} onChange={(event) => setExportProductId(event.target.value)}>
              <option value="">请选择产品</option>
              {productOptions.map((option) => <option key={option.productId} value={option.productId}>{option.productTitle}（{option.productType}）</option>)}
            </select>
          </label>
          {exportProduct ? (
            <div key={exportProduct.productId}>
              <fieldset>
                <legend>颜色（默认全选）</legend>
                <div className="pp-export-checks">
                  {exportProduct.colors.map((color) => <label key={color}><input type="checkbox" name="color" value={color} defaultChecked />{color}</label>)}
                </div>
              </fieldset>
              <fieldset>
                <legend>尺寸（默认全选）</legend>
                <div className="pp-export-checks">
                  {exportProduct.sizes.map((size) => <label key={size}><input type="checkbox" name="size" value={size} defaultChecked />{size}</label>)}
                </div>
              </fieldset>
              <p className="pp-export-hint">当前筛选区间内该产品共 {exportProduct.orderIds.size} 单</p>
            </div>
          ) : <p className="pp-export-hint">先选择产品，再按颜色与尺码筛选要导出的数量。</p>}
          <div className="pp-export-actions">
            <button type="button" className="pp-button" onClick={(event) => event.currentTarget.closest("dialog")?.close()}>取消</button>
            <button type="submit" className="pp-button pp-button-primary">导出该产品</button>
          </div>
        </form>
      </dialog>

      <dialog id="export-dialog" className="pp-export-dialog">
        <form
          method="dialog"
          onSubmit={(event) => {
            event.preventDefault();
            const form = event.currentTarget;
            const formData = new FormData(form);
            const selectedSheets = formData.getAll("sheets");
            if (selectedSheets.length === 0) {
              alert("请至少选择一个导出工作表");
              return;
            }
            const params = new URLSearchParams();
            params.set("from", report.filters.from);
            params.set("to", report.filters.to);
            if (report.filters.orderTag) params.set("orderTag", report.filters.orderTag);
            if (selectedType) params.set("productType", selectedType);
            for (const sheet of selectedSheets) params.append("sheets", String(sheet));
            params.set("range", String(formData.get("range") || "all"));

            fetch(`/app/production-planning-export?${params.toString()}`)
              .then(async (response) => {
                if (!response.ok) throw new Error(`导出失败（HTTP ${response.status}）`);
                const blob = await response.blob();
                const downloadUrl = URL.createObjectURL(blob);
                const link = document.createElement("a");
                link.href = downloadUrl;
                link.download = `shopify-production-plan-${report.filters.from}-to-${report.filters.to}.xlsx`;
                document.body.appendChild(link);
                link.click();
                link.remove();
                URL.revokeObjectURL(downloadUrl);
              })
              .catch((error) => alert(error instanceof Error ? error.message : "导出失败"));

            form.closest("dialog")?.close();
          }}
        >
          <div className="pp-export-heading">
            <div><h2>选择导出数据</h2><p>只导出勾选的工作表；筛选条件沿用当前报表。</p></div>
            <button type="button" className="pp-export-close" onClick={(event) => event.currentTarget.closest("dialog")?.close()} aria-label="关闭">×</button>
          </div>
          <fieldset>
            <legend>导出工作表</legend>
            <label><input type="checkbox" name="sheets" value="summary" defaultChecked /> 产品分类汇总</label>
            <label><input type="checkbox" name="sheets" value="products" defaultChecked /> 产品 / SKU 明细</label>
            <label><input type="checkbox" name="sheets" value="matrix" defaultChecked /> 颜色 × 尺码矩阵（每商品一表）</label>
            <label><input type="checkbox" name="sheets" value="customers" defaultChecked /> 客户订购分类明细</label>
            <label><input type="checkbox" name="sheets" value="raw" defaultChecked /> 订单原始明细</label>
          </fieldset>
          <fieldset>
            <legend>数据范围</legend>
            <label><input type="radio" name="range" value="all" defaultChecked /> 导出全部数据</label>
            <label><input type="radio" name="range" value="30" /> 仅导出前 30 条明细</label>
          </fieldset>
          <div className="pp-export-actions">
            <button type="button" className="pp-button" onClick={(event) => event.currentTarget.closest("dialog")?.close()}>取消</button>
            <button type="submit" className="pp-button pp-button-primary">下载 Excel</button>
          </div>
        </form>
      </dialog>

      <form method="get" className="pp-filter">
        <label>开始日期<input type="date" name="from" defaultValue={report.filters.from} required /></label>
        <label>结束日期<input type="date" name="to" defaultValue={report.filters.to} required /></label>
        <label>预售订单标签（可选）<input name="orderTag" placeholder="例如 PREORDER" defaultValue={report.filters.orderTag || ""} maxLength={64} /></label>
        <label>产品分类筛选<select name="productType" defaultValue={selectedType}><option value="">全部 Product Type</option>{availableProductTypes.map((type) => <option key={type} value={type}>{type}</option>)}</select></label>
        <button className="pp-button" type="submit">应用筛选</button>
      </form>

      <section className="pp-metrics">
        <Metric label="有效订单" value={report.orderCount.toLocaleString("zh-CN")} />
        <Metric label="客户数" value={report.customerCount.toLocaleString("zh-CN")} />
        <Metric label="待生产总数量" value={report.totalQuantity.toLocaleString("zh-CN")} />
        <Metric label="商品品类" value={report.productTypes.length.toLocaleString("zh-CN")} />
      </section>

      {report.unclassifiedQuantity > 0 && (
        <div className="pp-warning">有 {report.unclassifiedQuantity.toLocaleString("zh-CN")} 件商品没有设置 Product Type，已归入“未设置 Product Type”。建议在 Shopify 商品后台补齐分类。</div>
      )}

      {unresolvedLines.length > 0 && (
        <div className="pp-warning">
          有 {unresolvedLines.length} 行没有解析到颜色或尺码，已归入“未标注颜色 / 未标注尺码”。样例：{unresolvedLines.slice(0, 3).map((line) => `${line.productTitle}｜规格「${line.variantTitle}」｜SKU「${line.sku}」`).join("；")}。{unresolvedOptionNames.length ? `该商品后台的选项名为「${unresolvedOptionNames.join(" / ")}」。` : "读取不到该商品的变体选项。"}把实际选项名告诉我即可补齐解析规则。
        </div>
      )}

      <section className="pp-panel">
        <div className="pp-panel-heading"><div><h2>选择订单合并生产单</h2><p>勾选要合并的订单，生成与客户生产单同样版式的表格，可打印或导出 Excel</p></div><span className="pp-count">{orders.length} 单</span></div>
        <form method="get" className="pp-order-form">
          <input type="hidden" name="from" value={report.filters.from} />
          <input type="hidden" name="to" value={report.filters.to} />
          {report.filters.orderTag && <input type="hidden" name="orderTag" value={report.filters.orderTag} />}
          {selectedType && <input type="hidden" name="productType" value={selectedType} />}
          <div className="pp-table-wrap pp-order-list">
            <table>
              <thead><tr>
                <th className="pp-check"><input type="checkbox" aria-label="全选" onChange={(event) => {
                  const checked = event.currentTarget.checked;
                  event.currentTarget.closest("form")?.querySelectorAll<HTMLInputElement>('input[name="orderId"]').forEach((input) => { input.checked = checked; });
                }} /></th>
                <th>订单号</th><th>下单时间</th><th>客户</th><th>商品</th><th className="pp-number">件数</th>
              </tr></thead>
              <tbody>{orders.length ? orders.map((order) => (
                <tr key={order.orderId}>
                  <td className="pp-check"><input type="checkbox" name="orderId" value={order.orderId} defaultChecked={selectedOrderIds.includes(order.orderId)} /></td>
                  <td><strong>{order.orderName}</strong></td>
                  <td>{order.createdAt.slice(0, 10)}</td>
                  <td>{order.customerName}</td>
                  <td>{order.products.join("、")}</td>
                  <td className="pp-number pp-quantity">{order.quantity}</td>
                </tr>
              )) : <tr><td colSpan={6} className="pp-empty">当前筛选条件下没有订单。</td></tr>}</tbody>
            </table>
          </div>
          <div className="pp-order-actions">
            <button type="submit" className="pp-button pp-button-primary">生成合并生产单</button>
            <button type="button" className="pp-button" onClick={() => window.print()} disabled={mergedMatrices.length === 0}>打印 / 存 PDF</button>
            <button type="button" className="pp-button" onClick={downloadMergedExcel} disabled={mergedMatrices.length === 0}>导出 Excel</button>
            <span className="pp-order-state">已选 {selectedOrderIds.length} 单 · 合并后 {mergedMatrices.length} 个商品</span>
          </div>
        </form>
      </section>

      <section className="pp-panel">
        <div className="pp-panel-heading"><div><h2>产品分类汇总</h2><p>相同 Product Type 下的所有客户订单自动合并</p></div><span className="pp-count">{report.productTypes.length} 个品类</span></div>
        <div className="pp-table-wrap"><table><thead><tr><th>Product Type</th><th>商品数</th><th>SKU 数</th><th>客户数</th><th>订单数</th><th className="pp-number">生产数量</th></tr></thead>
          <tbody>{report.productTypes.length ? report.productTypes.slice(0, 30).map((row) => <tr key={row.productType}><td><strong>{row.productType}</strong></td><td>{row.productCount}</td><td>{row.skuCount}</td><td>{row.customerCount}</td><td>{row.orderCount}</td><td className="pp-number pp-quantity">{row.quantity.toLocaleString("zh-CN")}</td></tr>) : <EmptyRow />}</tbody>
        </table></div>
        {report.productTypes.length > 30 && <CollapsedTable title="产品分类" rows={report.productTypes.slice(30)} type="productTypes" />}
      </section>

      <section className="pp-panel">
        <div className="pp-panel-heading"><div><h2>产品 / SKU 明细</h2><p>同一商品的不同规格分开统计，避免混合生产数量</p></div></div>
        <div className="pp-table-wrap"><table><thead><tr><th>Product Type</th><th>商品名称</th><th>规格</th><th>SKU</th><th>客户数</th><th>订单数</th><th className="pp-number">数量</th></tr></thead>
          <tbody>{report.products.length ? report.products.slice(0, 30).map((row) => <tr key={`${row.productId}-${row.variantTitle}-${row.sku}`}><td>{row.productType}</td><td><strong>{row.productTitle}</strong></td><td>{row.variantTitle}</td><td>{row.sku}</td><td>{row.customerCount}</td><td>{row.orderCount}</td><td className="pp-number pp-quantity">{row.quantity.toLocaleString("zh-CN")}</td></tr>) : <EmptyRow />}</tbody>
        </table></div>
        {report.products.length > 30 && <CollapsedTable title="产品 / SKU 明细" rows={report.products.slice(30)} type="products" />}
      </section>

      <section className="pp-panel">
        <div className="pp-panel-heading"><div><h2>颜色 × 尺码生产汇总</h2><p>同一商品下所有订单的同色同尺码数量合并为一张表，再交给工厂排产</p></div><span className="pp-count">{report.sizeMatrices.length} 个商品</span></div>
        {report.sizeMatrices.length ? report.sizeMatrices.map((matrix) => (
          <div className="pp-matrix" key={matrix.productId}>
            <div className="pp-matrix-heading">
              <div><strong>{matrix.productTitle}</strong><span>{matrix.productType}</span></div>
              <span className="pp-matrix-total">{matrix.orderCount} 单 · Production order: {matrix.grandTotal.toLocaleString("zh-CN")} units</span>
            </div>
            <div className="pp-table-wrap">
              <table>
                <thead><tr><th>Color</th>{matrix.sizeColumns.map((size) => <th key={size} className="pp-number">{size}</th>)}<th className="pp-number">Qty</th></tr></thead>
                <tbody>
                  {matrix.rows.map((row) => (
                    <tr key={row.color}>
                      <td><strong>{row.color}</strong></td>
                      {matrix.sizeColumns.map((size) => <td key={size} className="pp-number">{row.cells[size] || ""}</td>)}
                      <td className="pp-number pp-quantity">{row.total}</td>
                    </tr>
                  ))}
                </tbody>
                <tfoot><tr><td>Total</td>{matrix.sizeColumns.map((size) => <td key={size} className="pp-number">{matrix.columnTotals[size]}</td>)}<td className="pp-number pp-quantity">{matrix.grandTotal}</td></tr></tfoot>
              </table>
            </div>
          </div>
        )) : <p className="pp-empty">当前筛选条件下没有可统计的颜色与尺码数据。</p>}
      </section>

      {mergedMatrices.length > 0 && (
        <section className="pp-sheet">
          <div className="pp-sheet-toolbar">
            <div><strong>合并生产单预览</strong><span>{selectedOrderIds.length} 单合并 · {mergedMatrices.length} 个商品 · 点「打印 / 存 PDF」可直接交工厂</span></div>
            <button type="button" className="pp-button" onClick={() => window.print()}>打印 / 存 PDF</button>
          </div>
          {mergedMatrices.map((matrix) => (
            <article className="pp-sheet-page" key={matrix.productId}>
              <div className="pp-sheet-bar">
                <span className="pp-sheet-badge">PRODUCTION ORDER</span>
                <span className="pp-sheet-note">MADE TO ORDER · SHIPS WHEN THE BATCH IS READY</span>
                <span className="pp-sheet-no">{selectedOrderIds.length} 单合并 · {report.filters.to}</span>
              </div>
              <h3 className="pp-sheet-title">{matrix.productTitle} production</h3>
              <table>
                <thead><tr><th>Color</th>{matrix.sizeColumns.map((size) => <th key={size}>{size}</th>)}<th>Qty</th></tr></thead>
                <tbody>
                  {matrix.rows.map((row) => (
                    <tr key={row.color}>
                      <td><strong>{row.color}</strong></td>
                      {matrix.sizeColumns.map((size) => <td key={size}>{row.cells[size] || ""}</td>)}
                      <td className="pp-sheet-total">{row.total}</td>
                    </tr>
                  ))}
                </tbody>
                <tfoot><tr><td>Total</td>{matrix.sizeColumns.map((size) => <td key={size}>{matrix.columnTotals[size]}</td>)}<td className="pp-sheet-total">{matrix.grandTotal}</td></tr></tfoot>
              </table>
              <div className="pp-sheet-foot">Production order: {matrix.grandTotal} units</div>
            </article>
          ))}
        </section>
      )}

      <section className="pp-panel">
        <div className="pp-panel-heading"><div><h2>客户订购分类明细</h2><p>保留客户与品类的对应关系，方便核对每位客户的 A / B / C 产品需求</p></div></div>
        <div className="pp-table-wrap"><table><thead><tr><th>客户</th><th>Product Type</th><th>订单数</th><th className="pp-number">订购数量</th></tr></thead>
          <tbody>{report.customerTypes.length ? report.customerTypes.slice(0, 30).map((row) => <tr key={`${row.customerId}-${row.productType}`}><td><strong>{row.customerName}</strong></td><td>{row.productType}</td><td>{row.orderCount}</td><td className="pp-number pp-quantity">{row.quantity.toLocaleString("zh-CN")}</td></tr>) : <EmptyRow />}</tbody>
        </table></div>
        {report.customerTypes.length > 30 && <CollapsedTable title="客户订购分类明细" rows={report.customerTypes.slice(30)} type="customerTypes" />}
      </section>
      <footer className="pp-footer">统计区间：{dateText(report.filters.from)} 至 {dateText(report.filters.to)} · 已排除已取消订单 · 数量按 currentQuantity 计算</footer>
    </main>
  );
}

function Metric({ label, value }: { label: string; value: string }) {
  return <div className="pp-metric"><span>{label}</span><strong>{value}</strong></div>;
}
function EmptyRow() {
  return <tr><td colSpan={7} className="pp-empty">当前筛选条件下没有可统计的订单。</td></tr>;
}

type CollapsedRow =
  | { productType: string; productCount: number; skuCount: number; customerCount: number; orderCount: number; quantity: number }
  | { productType: string; productId: string; productTitle: string; variantTitle: string; sku: string; customerCount: number; orderCount: number; quantity: number }
  | { customerId: string; customerName: string; productType: string; orderCount: number; quantity: number };

function CollapsedTable({ title, rows, type }: { title: string; rows: CollapsedRow[]; type: "productTypes" | "products" | "customerTypes" }) {
  return (
    <details className="pp-collapsed">
      <summary>展开其余 {rows.length} 条{title}</summary>
      <div className="pp-table-wrap">
        <table>
          {type === "productTypes" && <thead><tr><th>Product Type</th><th>商品数</th><th>SKU 数</th><th>客户数</th><th>订单数</th><th className="pp-number">生产数量</th></tr></thead>}
          {type === "products" && <thead><tr><th>Product Type</th><th>商品名称</th><th>规格</th><th>SKU</th><th>客户数</th><th>订单数</th><th className="pp-number">数量</th></tr></thead>}
          {type === "customerTypes" && <thead><tr><th>客户</th><th>Product Type</th><th>订单数</th><th className="pp-number">订购数量</th></tr></thead>}
          <tbody>
            {type === "productTypes" && rows.map((row) => "productCount" in row && (
              <tr key={row.productType}><td><strong>{row.productType}</strong></td><td>{row.productCount}</td><td>{row.skuCount}</td><td>{row.customerCount}</td><td>{row.orderCount}</td><td className="pp-number pp-quantity">{row.quantity.toLocaleString("zh-CN")}</td></tr>
            ))}
            {type === "products" && rows.map((row) => "productId" in row && (
              <tr key={`${row.productId}-${row.variantTitle}-${row.sku}`}><td>{row.productType}</td><td><strong>{row.productTitle}</strong></td><td>{row.variantTitle}</td><td>{row.sku}</td><td>{row.customerCount}</td><td>{row.orderCount}</td><td className="pp-number pp-quantity">{row.quantity.toLocaleString("zh-CN")}</td></tr>
            ))}
            {type === "customerTypes" && rows.map((row) => "customerId" in row && (
              <tr key={`${row.customerId}-${row.productType}`}><td><strong>{row.customerName}</strong></td><td>{row.productType}</td><td>{row.orderCount}</td><td className="pp-number pp-quantity">{row.quantity.toLocaleString("zh-CN")}</td></tr>
            ))}
          </tbody>
        </table>
      </div>
    </details>
  );
}

const styles = `
.pp-export-dialog{width:min(520px,calc(100vw - 32px));border:1px solid #dfe2e5;border-radius:14px;padding:0;box-shadow:0 20px 50px rgba(32,34,35,.18)}.pp-export-dialog::backdrop{background:rgba(32,34,35,.38)}.pp-export-dialog form{padding:20px}.pp-export-heading{display:flex;justify-content:space-between;align-items:flex-start;gap:16px;margin-bottom:16px}.pp-export-heading h2{font-size:18px;margin:0 0 5px}.pp-export-heading p{font-size:13px;color:#6d7175;margin:0}.pp-export-close{border:0;background:none;font-size:24px;line-height:1;color:#6d7175;cursor:pointer}.pp-export-dialog fieldset{border:1px solid #e3e5e7;border-radius:10px;margin:0 0 14px;padding:12px 14px}.pp-export-dialog legend{font-size:13px;font-weight:700;padding:0 6px}.pp-export-dialog fieldset label{display:flex;align-items:center;gap:8px;padding:7px 0;font-size:13px}.pp-export-actions{display:flex;justify-content:flex-end;gap:10px}.pp-header-actions{display:flex;flex-wrap:wrap;gap:10px}.pp-export-select{display:flex;flex-direction:column;gap:6px;font-size:12px;font-weight:700;color:#50565b;margin-bottom:14px}.pp-export-select select{border:1px solid #c9cccf;border-radius:8px;padding:9px 10px;min-height:38px;background:#fff;color:#202223;font-size:13px}.pp-export-checks{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:2px 10px;max-height:160px;overflow:auto}.pp-export-hint{font-size:12px;color:#6d7175;margin:0 0 14px}
.pp-collapsed{border-top:1px solid #eceeef}.pp-collapsed summary{padding:12px 16px;color:#2c6ecb;font-size:13px;font-weight:650;cursor:pointer;list-style-position:inside}.pp-collapsed[open] summary{border-bottom:1px solid #eceeef}.pp-collapsed .pp-table-wrap{max-height:420px;overflow:auto}.pp-collapsed table{min-width:700px}.pp-page{max-width:1440px;margin:0 auto;padding:28px;color:#202223;font-family:inherit}.pp-header{display:flex;align-items:center;justify-content:space-between;gap:20px;margin-bottom:22px}.pp-header h1{font-size:28px;line-height:1.2;margin:4px 0 8px;font-weight:700}.pp-eyebrow{font-size:11px;letter-spacing:.12em;color:#697077;font-weight:700;margin:0}.pp-muted,.pp-panel-heading p{color:#6d7175;font-size:13px;margin:0}.pp-button{display:inline-flex;align-items:center;justify-content:center;border:1px solid #c9cccf;border-radius:9px;padding:10px 16px;background:white;color:#202223;text-decoration:none;font-weight:650;cursor:pointer;white-space:nowrap}.pp-button-primary{background:#202a44;border-color:#202a44;color:white}.pp-filter{display:flex;flex-wrap:wrap;align-items:end;gap:12px;padding:16px;background:#f6f7f8;border:1px solid #e3e5e7;border-radius:12px;margin-bottom:18px}.pp-filter label{display:flex;flex-direction:column;gap:6px;font-size:12px;font-weight:650;color:#50565b;min-width:170px}.pp-filter input,.pp-filter select{border:1px solid #c9cccf;border-radius:8px;padding:9px 10px;background:#fff;color:#202223;min-height:38px}.pp-metrics{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:12px;margin-bottom:18px}.pp-metric{border:1px solid #e3e5e7;border-radius:12px;background:white;padding:16px}.pp-metric span{display:block;color:#6d7175;font-size:12px;margin-bottom:7px}.pp-metric strong{font-size:26px;font-weight:720;font-variant-numeric:tabular-nums}.pp-panel{border:1px solid #e3e5e7;border-radius:12px;background:white;margin:0 0 16px;overflow:hidden}.pp-panel-heading{display:flex;justify-content:space-between;align-items:center;padding:16px 18px;border-bottom:1px solid #eceeef;gap:12px}.pp-panel-heading h2{font-size:17px;margin:0 0 5px}.pp-count{font-size:12px;color:#5d646a;background:#f1f2f3;padding:5px 9px;border-radius:999px}.pp-table-wrap{overflow-x:auto} .pp-page table{width:100%;border-collapse:collapse;min-width:700px}.pp-page th,.pp-page td{padding:12px 16px;text-align:left;border-bottom:1px solid #f0f1f2;font-size:13px;white-space:nowrap}.pp-page th{font-size:11px;color:#686f75;background:#fafbfb;font-weight:700}.pp-page tr:last-child td{border-bottom:0}.pp-number{text-align:right!important;font-variant-numeric:tabular-nums}.pp-quantity{font-weight:750;color:#1d5f46}.pp-empty{text-align:center!important;color:#8a9095;padding:26px!important}.pp-warning{border:1px solid #e7c46b;background:#fff8e6;color:#654b12;border-radius:9px;padding:12px 14px;margin-bottom:16px;font-size:13px}.pp-footer{font-size:12px;color:#7b8186;padding:4px 2px 16px}.pp-matrix{border-bottom:1px solid #eceeef}.pp-matrix:last-of-type{border-bottom:0}.pp-matrix-heading{display:flex;flex-wrap:wrap;justify-content:space-between;align-items:baseline;gap:8px 16px;padding:14px 18px;background:#fbfbfc}.pp-matrix-heading strong{font-size:15px}.pp-matrix-heading div span{margin-left:10px;font-size:12px;color:#6d7175}.pp-matrix-total{font-size:12px;font-weight:700;color:#202a44;letter-spacing:.02em}.pp-matrix table th,.pp-matrix table td{text-align:center;border-right:1px solid #f0f1f2}.pp-matrix table th:first-child,.pp-matrix table td:first-child{text-align:left}.pp-matrix tfoot td{background:#f6f7f8;font-weight:700;border-top:2px solid #d7dbdf;border-bottom:0}.pp-check{width:44px;text-align:center!important}.pp-order-list{max-height:340px;overflow:auto}.pp-order-actions{display:flex;flex-wrap:wrap;align-items:center;gap:10px;padding:14px 18px;border-top:1px solid #eceeef;background:#fafbfb}.pp-order-state{font-size:12px;color:#6d7175}.pp-sheet{margin:0 0 18px}.pp-sheet-toolbar{display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:10px;padding:12px 16px;border:1px solid #e3e5e7;border-radius:12px;background:#f6f7f8;margin-bottom:12px}.pp-sheet-toolbar strong{font-size:14px;margin-right:10px}.pp-sheet-toolbar span{font-size:12px;color:#6d7175}.pp-sheet-page{background:#fdf9e7;border:1px solid #d8d2b8;border-radius:10px;padding:18px 20px;margin-bottom:14px}.pp-sheet-bar{display:flex;flex-wrap:wrap;align-items:center;gap:10px;padding:8px 10px;background:#111;color:#fff}.pp-sheet-badge{background:#f2c230;color:#111;font-size:11px;font-weight:800;letter-spacing:.08em;padding:4px 8px}.pp-sheet-note{font-size:11px;font-weight:700;letter-spacing:.06em}.pp-sheet-no{margin-left:auto;font-size:11px;color:#d9d4bd}.pp-sheet-title{font-size:16px;font-weight:800;margin:14px 0 10px}.pp-sheet table{width:100%;border-collapse:collapse;background:#fff}.pp-sheet table th,.pp-sheet table td{border:1px solid #e2ddc6;padding:8px 10px;font-size:12px;text-align:center;white-space:nowrap}.pp-sheet table th{background:#111;color:#fff;font-size:11px;font-weight:700}.pp-sheet table td:first-child,.pp-sheet table th:first-child{text-align:left}.pp-sheet table tbody tr:nth-child(odd) td{background:#fdf9e7}.pp-sheet table tfoot td{background:#f4efd8;font-weight:800}.pp-sheet-total{font-weight:800;color:#1d5f46}.pp-sheet-foot{text-align:right;font-size:12px;font-weight:800;margin-top:10px}@media print{.pp-page{padding:0;max-width:none}.pp-page>*:not(.pp-sheet){display:none!important}.pp-sheet{margin:0}.pp-sheet-toolbar{display:none!important}.pp-sheet-page{border:0;border-radius:0;padding:0 0 12px;margin:0 0 12px;page-break-after:always;page-break-inside:avoid}.pp-sheet-page:last-child{page-break-after:auto}}@media(max-width:760px){.pp-page{padding:16px}.pp-header{align-items:flex-start;flex-direction:column}.pp-metrics{grid-template-columns:repeat(2,minmax(0,1fr))}.pp-metric strong{font-size:22px}}
`;