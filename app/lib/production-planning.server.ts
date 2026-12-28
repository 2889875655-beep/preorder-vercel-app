/**
 * Shopify preorder production planning service.
 * Designed for Shopify's official React Router app template.
 * Classification source: Product.productType only.
 */

type GraphqlClient = {
  graphql: (query: string, options?: { variables?: Record<string, unknown> }) => Promise<Response>;
};

export type RestSession = {
  shop: string;
  accessToken?: string;
};

export type ReportFilters = {
  from: string; // inclusive, YYYY-MM-DD
  to: string;   // inclusive, YYYY-MM-DD
  orderTag?: string;
};

type ShopifyLineItem = {
  id: string;
  title: string;
  name: string;
  quantity: number;
  currentQuantity: number;
  sku: string | null;
  variantTitle: string | null;
  variant: {
    id: string;
    title: string;
    sku: string | null;
    selectedOptions?: Array<{ name: string; value: string }>;
  } | null;
  product: { id: string; title: string; productType: string | null } | null;
};

type ShopifyOrder = {
  id: string;
  name: string;
  createdAt: string;
  cancelledAt: string | null;
  displayFinancialStatus: string | null;
  customer: { id: string; displayName: string } | null;
  lineItems: {
    edges: Array<{ node: ShopifyLineItem }>;
    pageInfo: { hasNextPage: boolean; endCursor: string | null };
  };
};

type OrderEdge = { cursor: string; node: ShopifyOrder };

type OrderLine = {
  orderId: string;
  orderName: string;
  createdAt: string;
  customerId: string;
  customerName: string;
  productType: string;
  productId: string;
  productTitle: string;
  variantTitle: string;
  sku: string;
  color: string;
  size: string;
  orderedQuantity: number;
  productionQuantity: number;
};

export type ProductTypeSummary = {
  productType: string;
  productCount: number;
  skuCount: number;
  customerCount: number;
  orderCount: number;
  quantity: number;
};

export type ProductSummary = {
  productType: string;
  productId: string;
  productTitle: string;
  variantTitle: string;
  sku: string;
  customerCount: number;
  orderCount: number;
  quantity: number;
};

export type CustomerTypeSummary = {
  customerId: string;
  customerName: string;
  productType: string;
  orderCount: number;
  quantity: number;
};

export type SizeMatrix = {
  productId: string;
  productTitle: string;
  productType: string;
  sizeColumns: string[];
  rows: Array<{ color: string; cells: Record<string, number>; total: number }>;
  orderCount: number;
  columnTotals: Record<string, number>;
  grandTotal: number;
};

export type ProductFilter = {
  productId: string;
  colors: string[];
  sizes: string[];
  optionNames: string[];
};

export type ProductionReport = {
  filters: ReportFilters;
  orderCount: number;
  customerCount: number;
  totalQuantity: number;
  unclassifiedQuantity: number;
  productTypes: ProductTypeSummary[];
  products: ProductSummary[];
  customerTypes: CustomerTypeSummary[];
  sizeMatrices: SizeMatrix[];
  productFilters: ProductFilter[];
  lines: OrderLine[];
};

const ORDERS_QUERY = `#graphql
  query ProductionPlannerOrders($first: Int!, $after: String, $query: String!) {
    orders(first: $first, after: $after, query: $query) {
      edges {
        cursor
        node {
          id
          name
          createdAt
          lineItems(first: 25) {
            edges {
              node {
                id
                title
                name
                quantity
                currentQuantity
                variant { id title sku selectedOptions { name value } }
                product { id title productType }
              }
            }
            pageInfo { hasNextPage endCursor }
          }
        }
      }
      pageInfo { hasNextPage endCursor }
    }
  }
}`;

const MORE_LINE_ITEMS_QUERY = `#graphql
  query ProductionPlannerMoreLineItems($id: ID!, $first: Int!, $after: String) {
    order(id: $id) {
      lineItems(first: $first, after: $after) {
        edges {
          node {
            id
            title
            name
            quantity
            currentQuantity
            sku
            variantTitle
            variant { id title sku selectedOptions { name value } }
            product { id title productType }
          }
        }
        pageInfo { hasNextPage endCursor }
      }
    }
  }
`;

function isValidDate(value: string): boolean {
  return /^\d{4}-\d{2}-\d{2}$/.test(value) && !Number.isNaN(Date.parse(`${value}T00:00:00Z`));
}

function nextDate(date: string): string {
  const value = new Date(`${date}T00:00:00Z`);
  value.setUTCDate(value.getUTCDate() + 1);
  return value.toISOString().slice(0, 10);
}

function escapeSearchTerm(value: string): string {
  // Shopify search syntax is not a SQL query; restrict tag input to a safe token.
  if (!/^[\p{L}\p{N}_-]{1,64}$/u.test(value)) {
    throw new Error("订单标签只能包含字母、数字、下划线或短横线，长度不超过 64 个字符。");
  }
  return value;
}

const COLOR_OPTION = /colou?r|颜色|顏色|色彩/i;
const SIZE_OPTION = /size|尺寸|尺码|尺碼|码数|碼數|尺数|尺數/i;
const SIZE_ORDER = ["3XS", "2XS", "XS", "S", "M", "L", "XL", "2XL", "3XL", "4XL"];
const SIZE_TOKEN = /^(?:[2-6]X?[SLM]|XS|S|M|L|XL|XXL|XXXL|均码|均碼|ONESIZE|ONLYSIZE|FREESIZE)$/i;

function normalizeSize(value: string): string {
  return value.split("/")[0].trim().toUpperCase();
}

function sizeRank(value: string): number {
  const index = SIZE_ORDER.indexOf(normalizeSize(value));
  return index === -1 ? SIZE_ORDER.length : index;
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

// REST 兜底或选项名不标准时，退回变体标题解析：`Bikini/70110 / XS`、`红色/L` 都能拆。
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

export type OrderSummary = {
  orderId: string;
  orderName: string;
  createdAt: string;
  customerName: string;
  quantity: number;
  products: string[];
};

export function buildOrderSummaries(lines: OrderLine[]): OrderSummary[] {
  const orders = new Map<string, OrderSummary & { products: string[] }>();
  for (const line of lines) {
    const order = orders.get(line.orderId) || {
      orderId: line.orderId,
      orderName: line.orderName,
      createdAt: line.createdAt,
      customerName: line.customerName,
      quantity: 0,
      products: [],
    };
    order.quantity += line.productionQuantity;
    if (!order.products.includes(line.productTitle)) order.products.push(line.productTitle);
    orders.set(line.orderId, order);
  }
  return [...orders.values()].sort((a, b) => b.createdAt.localeCompare(a.createdAt) || a.orderName.localeCompare(b.orderName));
}

export function buildSizeMatrices(lines: OrderLine[]): SizeMatrix[] {
  const products = new Map<string, {
    productTitle: string;
    productType: string;
    colors: Map<string, Map<string, number>>;
    sizes: Set<string>;
    orders: Set<string>;
  }>();

  for (const line of lines) {
    const product = products.get(line.productId) || {
      productTitle: line.productTitle,
      productType: line.productType,
      colors: new Map<string, Map<string, number>>(),
      sizes: new Set<string>(),
      orders: new Set<string>(),
    };
    const color = line.color || "未标注颜色";
    const size = line.size || "未标注尺码";
    const cells = product.colors.get(color) || new Map<string, number>();
    cells.set(size, (cells.get(size) || 0) + line.productionQuantity);
    product.colors.set(color, cells);
    product.sizes.add(size);
    product.orders.add(line.orderId);
    products.set(line.productId, product);
  }

  return [...products.entries()].map(([productId, product]) => {
    const sizeColumns = [...product.sizes].sort((a, b) => sizeRank(a) - sizeRank(b) || a.localeCompare(b));
    const rows = [...product.colors.entries()].map(([color, cells]) => {
      const values: Record<string, number> = {};
      let total = 0;
      for (const size of sizeColumns) {
        values[size] = cells.get(size) || 0;
        total += values[size];
      }
      return { color, cells: values, total };
    });
    const columnTotals: Record<string, number> = {};
    for (const size of sizeColumns) {
      columnTotals[size] = rows.reduce((sum, row) => sum + row.cells[size], 0);
    }
    return {
      productId,
      productTitle: product.productTitle,
      productType: product.productType,
      sizeColumns,
      rows,
      orderCount: product.orders.size,
      columnTotals,
      grandTotal: rows.reduce((sum, row) => sum + row.total, 0),
    };
  }).sort((a, b) => b.grandTotal - a.grandTotal || a.productTitle.localeCompare(b.productTitle));
}

export function normalizeFilters(input: Partial<ReportFilters>): ReportFilters {
  const today = new Date().toISOString().slice(0, 10);
  const fallbackFrom = new Date(Date.now() - 29 * 86400000).toISOString().slice(0, 10);
  const from = input.from || fallbackFrom;
  const to = input.to || today;
  if (!isValidDate(from) || !isValidDate(to)) throw new Error("请选择有效的开始日期和结束日期。");
  if (from > to) throw new Error("开始日期不能晚于结束日期。");
  const orderTag = (input.orderTag || "").trim();
  if (orderTag) escapeSearchTerm(orderTag);
  return { from, to, ...(orderTag ? { orderTag } : {}) };
}

function searchQuery(filters: ReportFilters): string {
  const parts = [
    "status:any",
    `created_at:>=${filters.from}`,
    `created_at:<${nextDate(filters.to)}`,
  ];
  if (filters.orderTag) parts.push(`tag:${escapeSearchTerm(filters.orderTag)}`);
  return parts.join(" ");
}

async function readJson<T>(response: Response): Promise<T> {
  const body = await response.json() as T & { errors?: Array<{ message?: string }> };
  if (!response.ok) throw new Error(`Shopify API 请求失败（HTTP ${response.status}）。`);
  if (body.errors?.length) throw new Error(body.errors.map((e) => e.message || "GraphQL error").join("；"));
  return body;
}

async function fetchAllLineItems(admin: GraphqlClient, order: ShopifyOrder): Promise<ShopifyLineItem[]> {
  const items = order.lineItems.edges.map((edge) => edge.node);
  let hasNext = order.lineItems.pageInfo.hasNextPage;
  let cursor = order.lineItems.pageInfo.endCursor;
  while (hasNext) {
    const response = await admin.graphql(MORE_LINE_ITEMS_QUERY, {
      variables: { id: order.id, first: 50, after: cursor },
    });
    const json = await readJson<{ data?: { order?: { lineItems: ShopifyOrder["lineItems"] } } }>(response);
    const connection = json.data?.order?.lineItems;
    if (!connection) throw new Error(`无法读取订单 ${order.name} 的完整商品明细。`);
    items.push(...connection.edges.map((edge) => edge.node));
    hasNext = connection.pageInfo.hasNextPage;
    cursor = connection.pageInfo.endCursor;
  }
  return items;
}

const PRODUCT_OPTIONS_QUERY = `#graphql
  query ProductionPlannerProductOptions($ids: [ID!]!) {
    nodes(ids: $ids) {
      ... on Product {
        id
        options { name optionValues { name } }
      }
    }
  }
}`;

const PRODUCT_OPTIONS_LEGACY_QUERY = `#graphql
  query ProductionPlannerProductOptionsLegacy($ids: [ID!]!) {
    nodes(ids: $ids) {
      ... on Product {
        id
        options { name values }
      }
    }
  }
}`;

type ProductOptionNode = {
  id?: string;
  options?: Array<{ name: string; optionValues?: Array<{ name: string }>; values?: string[] }>;
};

// 读取商品自身配置的颜色/尺码选项，保证筛选下拉能列出该商品已设置的全部选项。
async function fetchConfiguredOptions(admin: GraphqlClient, productIds: string[]) {
  const configured = new Map<string, { colors: string[]; sizes: string[]; optionNames: string[] }>();
  const ids = productIds.filter((id) => id.startsWith("gid://shopify/Product/"));
  for (let index = 0; index < ids.length; index += 50) {
    const chunk = ids.slice(index, index + 50);
    let nodes: ProductOptionNode[] = [];
    try {
      const response = await admin.graphql(PRODUCT_OPTIONS_QUERY, { variables: { ids: chunk } });
      nodes = (await readJson<{ data?: { nodes?: ProductOptionNode[] } }>(response)).data?.nodes || [];
    } catch (error) {
      console.error("读取商品选项（optionValues）失败，改用旧字段 values：", error);
      try {
        const response = await admin.graphql(PRODUCT_OPTIONS_LEGACY_QUERY, { variables: { ids: chunk } });
        nodes = (await readJson<{ data?: { nodes?: ProductOptionNode[] } }>(response)).data?.nodes || [];
      } catch (legacyError) {
        console.error("读取商品选项失败：", legacyError);
        break;
      }
    }
    for (const node of nodes) {
      if (!node?.id || !node.options) continue;
      let colors: string[] = [];
      let sizes: string[] = [];
      const optionNames = node.options.map((option) => option.name).filter(Boolean);
      for (const option of node.options) {
        const values = (option.optionValues?.map((value) => value.name) || option.values || []).filter(Boolean);
        if (colors.length === 0 && COLOR_OPTION.test(option.name)) colors = values;
        if (sizes.length === 0 && SIZE_OPTION.test(option.name)) sizes = [...values].sort((a, b) => sizeRank(a) - sizeRank(b) || a.localeCompare(b));
      }
      configured.set(node.id, { colors, sizes, optionNames });
    }
  }
  return configured;
}

type RestLineItem = {
  id: number;
  title: string;
  name: string;
  quantity: number;
  fulfillable_quantity?: number;
  sku: string | null;
  variant_title: string | null;
  variant_id: number | null;
  product_id: number | null;
};

type RestOrder = {
  id: number;
  name: string;
  created_at: string;
  cancelled_at: string | null;
  customer: { id: number; first_name?: string; last_name?: string } | null;
  line_items: RestLineItem[];
};

async function fetchRestOrders(
  session: RestSession,
  filters: ReportFilters,
): Promise<ShopifyOrder[]> {
  if (!session.accessToken) throw new Error("Shopify 会话缺少访问令牌。");
  const baseUrl = `https://${session.shop}/admin/api/2026-10`;
  const headers = { "X-Shopify-Access-Token": session.accessToken };
  const url = new URL(`${baseUrl}/orders.json`);
  url.searchParams.set("status", "any");
  url.searchParams.set("created_at_min", `${filters.from}T00:00:00Z`);
  url.searchParams.set("created_at_max", `${nextDate(filters.to)}T00:00:00Z`);
  url.searchParams.set("limit", "250");
  if (filters.orderTag) url.searchParams.set("tag", filters.orderTag);

  const response = await fetch(url, { headers });
  if (!response.ok) throw new Error(`Shopify REST 请求失败（HTTP ${response.status}）。`);
  const body = await response.json() as { orders?: RestOrder[] };

  const productIds = [...new Set((body.orders || []).flatMap((order) =>
    order.line_items.map((item) => item.product_id).filter((id): id is number => id !== null),
  ))];
  const products = new Map<string, { id: string; title: string; productType: string | null }>();
  for (let index = 0; index < productIds.length; index += 50) {
    const productUrl = new URL(`${baseUrl}/products.json`);
    productUrl.searchParams.set("ids", productIds.slice(index, index + 50).join(","));
    productUrl.searchParams.set("fields", "id,title,product_type");
    const productResponse = await fetch(productUrl, { headers });
    if (!productResponse.ok) throw new Error(`Shopify 商品读取失败（HTTP ${productResponse.status}）。`);
    const productBody = await productResponse.json() as {
      products?: Array<{ id: number; title: string; product_type: string | null }>;
    };
    for (const product of productBody.products || []) {
      products.set(String(product.id), {
        id: `gid://shopify/Product/${product.id}`,
        title: product.title,
        productType: product.product_type,
      });
    }
  }

  return (body.orders || [])
    .filter((order) => !order.cancelled_at)
    .map((order) => {
      const customerName = [order.customer?.first_name, order.customer?.last_name]
        .filter(Boolean)
        .join(" ");
      return {
        id: `gid://shopify/Order/${order.id}`,
        name: order.name,
        createdAt: order.created_at,
        cancelledAt: order.cancelled_at,
        displayFinancialStatus: null,
        customer: order.customer ? {
          id: `gid://shopify/Customer/${order.customer.id}`,
          displayName: customerName || `客户 ${order.customer.id}`,
        } : null,
        lineItems: {
          edges: order.line_items.map((item) => {
            const product = item.product_id ? products.get(String(item.product_id)) : undefined;
            return {
              node: {
                id: `gid://shopify/LineItem/${item.id}`,
                title: item.title,
                name: item.name,
                quantity: item.quantity,
                currentQuantity: item.fulfillable_quantity ?? item.quantity,
                sku: item.sku,
                variantTitle: item.variant_title,
                variant: item.variant_id ? {
                  id: `gid://shopify/ProductVariant/${item.variant_id}`,
                  title: item.variant_title || "默认规格",
                  sku: item.sku,
                } : null,
                product: product || (item.product_id ? {
                  id: `gid://shopify/Product/${item.product_id}`,
                  title: item.title,
                  productType: null,
                } : null),
              },
            };
          }),
          pageInfo: { hasNextPage: false, endCursor: null },
        },
      };
    });
}

export async function fetchProductionReport(
  admin: GraphqlClient,
  rawFilters: Partial<ReportFilters>,
  restSession?: RestSession,
): Promise<ProductionReport> {
  const filters = normalizeFilters(rawFilters);
  const query = searchQuery(filters);
  const orders: ShopifyOrder[] = [];
  let hasNext = true;
  let cursor: string | null = null;

  // Conservative page sizes keep nested order/line-item queries within Shopify cost limits.
  try {
    while (hasNext) {
      const response = await admin.graphql(ORDERS_QUERY, {
        variables: { first: 10, after: cursor, query },
      });
      const json = await readJson<{ data?: { orders: { edges: OrderEdge[]; pageInfo: { hasNextPage: boolean; endCursor: string | null } } } }>(response);
      const connection = json.data?.orders;
      if (!connection) throw new Error("Shopify 未返回订单数据，请检查应用权限和 API 配置。");
      orders.push(...connection.edges.map((edge) => edge.node));
      hasNext = connection.pageInfo.hasNextPage;
      cursor = connection.pageInfo.endCursor;
    }
  } catch (error) {
    if (!restSession) throw error;
    console.error("Admin GraphQL unavailable, falling back to REST:", error);
    orders.push(...await fetchRestOrders(restSession, filters));
  }

  const includedOrders = orders.filter((order) => !order.cancelledAt);
  const lineGroups = await Promise.all(includedOrders.map(async (order) => ({
    order,
    items: await fetchAllLineItems(admin, order),
  })));

  const lines: OrderLine[] = [];
  for (const { order, items } of lineGroups) {
    for (const item of items) {
      const productionQuantity = Math.max(0, Number(item.currentQuantity ?? 0));
      if (productionQuantity <= 0) continue;
      const variantTitle = item.variant?.title || item.variantTitle || "默认规格";
      const sku = item.variant?.sku || item.sku || "未设置 SKU";
      const { color, size } = readVariantDetail({
        options: item.variant?.selectedOptions,
        variantTitle,
        sku,
      });
      lines.push({
        orderId: order.id,
        orderName: order.name,
        createdAt: order.createdAt,
        customerId: order.customer?.id || `guest:${order.id}`,
        customerName: order.customer?.displayName || `未关联客户（${order.name}）`,
        productType: item.product?.productType?.trim() || "未设置 Product Type",
        productId: item.product?.id || `deleted:${item.title}`,
        productTitle: item.product?.title || item.title || item.name,
        variantTitle,
        sku,
        color,
        size,
        orderedQuantity: Number(item.quantity || 0),
        productionQuantity,
      });
    }
  }

  const typeMap = new Map<string, { products: Set<string>; skus: Set<string>; customers: Set<string>; orders: Set<string>; quantity: number }>();
  const productMap = new Map<string, { productType: string; productId: string; productTitle: string; variantTitle: string; sku: string; customers: Set<string>; orders: Set<string>; quantity: number }>();
  const customerTypeMap = new Map<string, { customerId: string; customerName: string; productType: string; orders: Set<string>; quantity: number }>();
  const activeOrders = new Set<string>();
  const activeCustomers = new Set<string>();

  for (const line of lines) {
    activeOrders.add(line.orderId);
    activeCustomers.add(line.customerId);
    const type = typeMap.get(line.productType) || { products: new Set<string>(), skus: new Set<string>(), customers: new Set<string>(), orders: new Set<string>(), quantity: 0 };
    type.products.add(line.productId);
    type.skus.add(line.sku);
    type.customers.add(line.customerId);
    type.orders.add(line.orderId);
    type.quantity += line.productionQuantity;
    typeMap.set(line.productType, type);

    const productKey = [line.productId, line.variantTitle, line.sku].join("::");
    const product = productMap.get(productKey) || {
      productType: line.productType,
      productId: line.productId,
      productTitle: line.productTitle,
      variantTitle: line.variantTitle,
      sku: line.sku,
      customers: new Set<string>(),
      orders: new Set<string>(),
      quantity: 0,
    };
    product.customers.add(line.customerId);
    product.orders.add(line.orderId);
    product.quantity += line.productionQuantity;
    productMap.set(productKey, product);

    const customerTypeKey = `${line.customerId}::${line.productType}`;
    const customerType = customerTypeMap.get(customerTypeKey) || {
      customerId: line.customerId,
      customerName: line.customerName,
      productType: line.productType,
      orders: new Set<string>(),
      quantity: 0,
    };
    customerType.orders.add(line.orderId);
    customerType.quantity += line.productionQuantity;
    customerTypeMap.set(customerTypeKey, customerType);
  }

  const productTypes: ProductTypeSummary[] = [...typeMap.entries()].map(([productType, value]) => ({
    productType,
    productCount: value.products.size,
    skuCount: value.skus.size,
    customerCount: value.customers.size,
    orderCount: value.orders.size,
    quantity: value.quantity,
  })).sort((a, b) => b.quantity - a.quantity);

  const products: ProductSummary[] = [...productMap.values()].map((value) => ({
    productType: value.productType,
    productId: value.productId,
    productTitle: value.productTitle,
    variantTitle: value.variantTitle,
    sku: value.sku,
    customerCount: value.customers.size,
    orderCount: value.orders.size,
    quantity: value.quantity,
  })).sort((a, b) => b.quantity - a.quantity);

  const customerTypes: CustomerTypeSummary[] = [...customerTypeMap.values()].map((value) => ({
    customerId: value.customerId,
    customerName: value.customerName,
    productType: value.productType,
    orderCount: value.orders.size,
    quantity: value.quantity,
  })).sort((a, b) => a.customerName.localeCompare(b.customerName) || a.productType.localeCompare(b.productType));

  const productIds = [...new Set(lines.map((line) => line.productId))];
  const configuredOptions = await fetchConfiguredOptions(admin, productIds);
  const productFilters: ProductFilter[] = productIds.map((productId) => {
    const productLines = lines.filter((line) => line.productId === productId);
    const configured = configuredOptions.get(productId);
    const derivedColors = [...new Set(productLines.map((line) => line.color || "未标注颜色"))];
    const derivedSizes = [...new Set(productLines.map((line) => line.size || "未标注尺码"))]
      .sort((a, b) => sizeRank(a) - sizeRank(b) || a.localeCompare(b));
    return {
      productId,
      colors: configured?.colors.length ? configured.colors : derivedColors,
      sizes: configured?.sizes.length ? configured.sizes : derivedSizes,
      optionNames: configured?.optionNames || [],
    };
  });

  return {
    filters,
    orderCount: activeOrders.size,
    customerCount: activeCustomers.size,
    totalQuantity: lines.reduce((sum, line) => sum + line.productionQuantity, 0),
    unclassifiedQuantity: lines.filter((line) => line.productType === "未设置 Product Type").reduce((sum, line) => sum + line.productionQuantity, 0),
    productTypes,
    products,
    customerTypes,
    sizeMatrices: buildSizeMatrices(lines),
    productFilters,
    lines: lines.sort((a, b) => a.productType.localeCompare(b.productType) || a.productTitle.localeCompare(b.productTitle) || a.customerName.localeCompare(b.customerName)),
  };
}

export function filterReportByProductType(report: ProductionReport, productType?: string): ProductionReport {
  if (!productType) return report;
  const lines = report.lines.filter((line) => line.productType === productType);
  const lineOrderIds = new Set(lines.map((line) => line.orderId));
  const lineCustomerIds = new Set(lines.map((line) => line.customerId));
  const lineProductIds = new Set(lines.map((line) => line.productId));
  return {
    ...report,
    orderCount: lineOrderIds.size,
    customerCount: lineCustomerIds.size,
    totalQuantity: lines.reduce((sum, line) => sum + line.productionQuantity, 0),
    unclassifiedQuantity: productType === "未设置 Product Type" ? lines.reduce((sum, line) => sum + line.productionQuantity, 0) : 0,
    productTypes: report.productTypes.filter((row) => row.productType === productType),
    products: report.products.filter((row) => row.productType === productType),
    customerTypes: report.customerTypes.filter((row) => row.productType === productType),
    sizeMatrices: buildSizeMatrices(lines),
    productFilters: report.productFilters.filter((row) => lineProductIds.has(row.productId)),
    lines,
  };
}