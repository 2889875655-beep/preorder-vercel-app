/**
 * Order sheet service: reads Shopify orders in a date range and aggregates
 * quantities per product colour x size for factory production.
 */

import { buildSizeMatrices } from "./order-sheet";
import type { SizeMatrix } from "./order-sheet";

export { buildSizeMatrices };
export type { SizeMatrix };

type GraphqlClient = {
  graphql: (query: string, options?: { variables?: Record<string, unknown> }) => Promise<Response>;
};

export type SheetFilters = {
  from: string; // inclusive, YYYY-MM-DD
  to: string;   // inclusive, YYYY-MM-DD
};

type GraphqlLineItem = {
  id: string;
  quantity: number;
  currentQuantity: number | null;
  sku: string | null;
  variantTitle: string | null;
  variant: {
    id: string;
    title: string;
    sku: string | null;
    selectedOptions?: Array<{ name: string; value: string }>;
    image?: { url: string } | null;
  } | null;
  product: { id: string; title: string; featuredImage?: { url: string } | null } | null;
};

type GraphqlOrder = {
  id: string;
  name: string;
  createdAt: string;
  displayFinancialStatus: string | null;
  totalPriceSet: { shopMoney: { amount: string; currencyCode: string } } | null;
  customer: { displayName: string } | null;
  lineItems: {
    edges: Array<{ node: GraphqlLineItem }>;
    pageInfo: { hasNextPage: boolean; endCursor: string | null };
  };
};

export type SheetLine = {
  orderId: string;
  orderName: string;
  productId: string;
  productTitle: string;
  variantTitle: string;
  sku: string;
  color: string;
  size: string;
  quantity: number;
  imageUrl: string;
};

export type SheetOrder = {
  id: string;
  name: string;
  createdAt: string;
  customerName: string;
  totalAmount: number;
  currencyCode: string;
  financialStatus: string;
  quantity: number;
  products: string[];
};

export type SheetReport = {
  filters: SheetFilters;
  orders: SheetOrder[];
  lines: SheetLine[];
  customerCount: number;
  productCount: number;
  totalQuantity: number;
};

const ORDERS_QUERY = `#graphql
  query OrderSheetOrders($first: Int!, $after: String, $query: String!) {
    orders(first: $first, after: $after, query: $query, sortKey: CREATED_AT, reverse: true) {
      edges {
        node {
          id
          name
          createdAt
          displayFinancialStatus
          totalPriceSet { shopMoney { amount currencyCode } }
          customer { displayName }
          lineItems(first: 50) {
            edges {
              node {
                id
                quantity
                currentQuantity
                sku
                variantTitle
                variant { id title sku selectedOptions { name value } image { url } }
                product { id title featuredImage { url } }
              }
            }
            pageInfo { hasNextPage endCursor }
          }
        }
      }
      pageInfo { hasNextPage endCursor }
    }
  }
`;

const MORE_LINE_ITEMS_QUERY = `#graphql
  query OrderSheetMoreLineItems($id: ID!, $first: Int!, $after: String) {
    order(id: $id) {
      lineItems(first: $first, after: $after) {
        edges {
          node {
            id
            quantity
            currentQuantity
            sku
            variantTitle
            variant { id title sku selectedOptions { name value } image { url } }
            product { id title featuredImage { url } }
          }
        }
        pageInfo { hasNextPage endCursor }
      }
    }
  }
`;

const COLOR_OPTION = /colou?r|颜色|顏色|色彩/i;
const SIZE_OPTION = /size|尺寸|尺码|尺碼|码数|碼數|尺数|尺數/i;
const SIZE_TOKEN = /^(?:[2-6]X?[SLM]|XS|S|M|L|XL|XXL|XXXL|均码|均碼|ONESIZE|ONLYSIZE|FREESIZE)$/i;

function isValidDate(value: string): boolean {
  return /^\d{4}-\d{2}-\d{2}$/.test(value) && !Number.isNaN(Date.parse(`${value}T00:00:00Z`));
}

function nextDate(date: string): string {
  const value = new Date(`${date}T00:00:00Z`);
  value.setUTCDate(value.getUTCDate() + 1);
  return value.toISOString().slice(0, 10);
}

function looksLikeSize(value: string): boolean {
  const token = value.split("/")[0].replace(/[（）()\s]/g, "").trim().toUpperCase();
  if (SIZE_TOKEN.test(token)) return true;
  // 兼容「L码」「XL码」这类写法，但别把「均码」误削成「均」。
  const stripped = token.replace(/[码碼号號]$/u, "");
  return stripped !== token && SIZE_TOKEN.test(stripped);
}

function readVariantOptions(options?: Array<{ name: string; value: string }>) {
  let color = "";
  let size = "";
  for (const option of options || []) {
    if (!color && COLOR_OPTION.test(option.name)) color = option.value.trim();
    if (!size && SIZE_OPTION.test(option.name)) size = option.value.trim();
  }
  return { color, size };
}

// 从分段里找尺码段（取最后一个像尺码的段），其余段拼成颜色/款式。
function splitBySize(segments: string[]) {
  for (let index = segments.length - 1; index >= 0; index -= 1) {
    if (looksLikeSize(segments[index])) {
      return {
        color: segments.filter((_, position) => position !== index).join("/"),
        size: segments[index],
      };
    }
  }
  return { color: "", size: "" };
}

// 选项名不规范时退回变体标题解析：`Bikini/70110 / XS`、`红色/L` 都能拆。
function parseVariantTitle(variantTitle: string) {
  const parsed = splitBySize(variantTitle.split(/\s*[/|;,，]\s*/).map((part) => part.trim()).filter(Boolean));
  if (parsed.size) return parsed;
  return splitBySize(variantTitle.split(/\s*[-_]\s*/).map((part) => part.trim()).filter(Boolean));
}

// 标题也拆不出来时，按 SKU 尾段的尺码编码兜底，例如 70110-BLK-XS。
function parseSku(sku: string) {
  return splitBySize(sku.split(/[-_/]/).map((part) => part.trim()).filter(Boolean));
}

function readVariantDetail(detail: {
  options?: Array<{ name: string; value: string }>;
  variantTitle: string;
  sku: string;
}) {
  let { color, size } = readVariantOptions(detail.options);
  if (!color || !size) {
    const parsed = parseVariantTitle(detail.variantTitle);
    color = color || parsed.color;
    size = size || parsed.size;
  }
  if (!color || !size) {
    const parsed = parseSku(detail.sku);
    color = color || parsed.color;
    size = size || parsed.size;
  }
  return { color, size };
}

async function readJson<T>(response: Response): Promise<T> {
  const body = await response.json() as T & { errors?: Array<{ message?: string }> };
  if (!response.ok) throw new Error(`Shopify API 请求失败（HTTP ${response.status}）。`);
  if (body.errors?.length) throw new Error(body.errors.map((error) => error.message || "GraphQL error").join("；"));
  return body;
}

async function fetchAllLineItems(admin: GraphqlClient, order: GraphqlOrder): Promise<GraphqlLineItem[]> {
  const items = order.lineItems.edges.map((edge) => edge.node);
  let hasNext = order.lineItems.pageInfo.hasNextPage;
  let cursor = order.lineItems.pageInfo.endCursor;
  while (hasNext) {
    const response = await admin.graphql(MORE_LINE_ITEMS_QUERY, {
      variables: { id: order.id, first: 50, after: cursor },
    });
    const json = await readJson<{ data?: { order?: { lineItems: GraphqlOrder["lineItems"] } } }>(response);
    const connection = json.data?.order?.lineItems;
    if (!connection) throw new Error(`无法读取订单 ${order.name} 的完整商品明细。`);
    items.push(...connection.edges.map((edge) => edge.node));
    hasNext = connection.pageInfo.hasNextPage;
    cursor = connection.pageInfo.endCursor;
  }
  return items;
}

export function normalizeFilters(input: Partial<SheetFilters>): SheetFilters {
  const today = new Date().toISOString().slice(0, 10);
  const fallbackFrom = new Date(Date.now() - 29 * 86400000).toISOString().slice(0, 10);
  const from = input.from || fallbackFrom;
  const to = input.to || today;
  if (!isValidDate(from) || !isValidDate(to)) throw new Error("请选择有效的开始日期和结束日期。");
  if (from > to) throw new Error("开始日期不能晚于结束日期。");
  return { from, to };
}

function searchQuery(filters: SheetFilters): string {
  return [
    "status:any",
    `created_at:>=${filters.from}`,
    `created_at:<${nextDate(filters.to)}`,
  ].join(" ");
}

export async function fetchOrderSheet(
  admin: GraphqlClient,
  rawFilters: Partial<SheetFilters>,
): Promise<SheetReport> {
  const filters = normalizeFilters(rawFilters);
  const query = searchQuery(filters);
  const orders: GraphqlOrder[] = [];
  let hasNext = true;
  let cursor: string | null = null;

  // 保守分页，避免嵌套 lineItems 查询超出 Shopify 查询成本限制。
  while (hasNext) {
    const response = await admin.graphql(ORDERS_QUERY, {
      variables: { first: 10, after: cursor, query },
    });
    const json = await readJson<{ data?: { orders: { edges: Array<{ node: GraphqlOrder }>; pageInfo: { hasNextPage: boolean; endCursor: string | null } } } }>(response);
    const connection = json.data?.orders;
    if (!connection) throw new Error("Shopify 未返回订单数据，请检查应用权限和 API 配置。");
    orders.push(...connection.edges.map((edge) => edge.node));
    hasNext = connection.pageInfo.hasNextPage;
    cursor = connection.pageInfo.endCursor;
  }

  const lineGroups = await Promise.all(orders.map(async (order) => ({
    order,
    items: await fetchAllLineItems(admin, order),
  })));

  const lines: SheetLine[] = [];
  const orderRows: SheetOrder[] = [];

  for (const { order, items } of lineGroups) {
    let orderQuantity = 0;
    const products: string[] = [];
    for (const item of items) {
      const quantity = Math.max(0, Number(item.currentQuantity ?? item.quantity ?? 0));
      if (quantity <= 0) continue;
      const variantTitle = item.variant?.title || item.variantTitle || "默认规格";
      const sku = item.variant?.sku || item.sku || "";
      const { color, size } = readVariantDetail({
        options: item.variant?.selectedOptions,
        variantTitle,
        sku,
      });
      const productId = item.product?.id || `deleted:${variantTitle}`;
      const productTitle = item.product?.title || variantTitle;
      // 颜色行插图优先用变体图，没有变体图时退回商品主图。
      const imageUrl = item.variant?.image?.url || item.product?.featuredImage?.url || "";
      orderQuantity += quantity;
      if (!products.includes(productTitle)) products.push(productTitle);
      lines.push({
        orderId: order.id,
        orderName: order.name,
        productId,
        productTitle,
        variantTitle,
        sku,
        color,
        size,
        quantity,
        imageUrl,
      });
    }

    orderRows.push({
      id: order.id,
      name: order.name,
      createdAt: order.createdAt,
      customerName: order.customer?.displayName || "—",
      totalAmount: Number(order.totalPriceSet?.shopMoney.amount || 0),
      currencyCode: order.totalPriceSet?.shopMoney.currencyCode || "",
      financialStatus: order.displayFinancialStatus || "UNKNOWN",
      quantity: orderQuantity,
      products,
    });
  }

  const customerCount = new Set(orderRows.map((order) => order.customerName)).size;
  const productCount = new Set(lines.map((line) => line.productId)).size;

  return {
    filters,
    orders: orderRows.filter((order) => order.quantity > 0),
    lines,
    customerCount,
    productCount,
    totalQuantity: lines.reduce((sum, line) => sum + line.quantity, 0),
  };
}

export function selectLinesByOrders(report: SheetReport, orderIds: string[]): SheetLine[] {
  if (orderIds.length === 0) return [];
  const wanted = new Set(orderIds);
  return report.lines.filter((line) => wanted.has(line.orderId));
}
