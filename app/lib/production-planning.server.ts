/**
 * Shopify preorder production planning service.
 * Designed for Shopify's official React Router app template.
 * Classification source: Product.productType only.
 */

type GraphqlClient = {
  graphql: (query: string, options?: { variables?: Record<string, unknown> }) => Promise<Response>;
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
  variant: { id: string; title: string; sku: string | null } | null;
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

export type ProductionReport = {
  filters: ReportFilters;
  orderCount: number;
  customerCount: number;
  totalQuantity: number;
  unclassifiedQuantity: number;
  productTypes: ProductTypeSummary[];
  products: ProductSummary[];
  customerTypes: CustomerTypeSummary[];
  lines: OrderLine[];
};

const ORDERS_QUERY = `#graphql
  query ProductionPlannerOrders($first: Int!, $after: String, $query: String!) {
    orders(first: $first, after: $after, query: $query, sortKey: CREATED_AT) {
      edges {
        cursor
        node {
          id
          name
          createdAt
          cancelledAt
          displayFinancialStatus
          customer { id displayName }
          lineItems(first: 25) {
            edges {
              node {
                id
                title
                name
                quantity
                currentQuantity
                sku
                variantTitle
                variant { id title sku }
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
`;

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
            variant { id title sku }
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

export async function fetchProductionReport(
  admin: GraphqlClient,
  rawFilters: Partial<ReportFilters>,
): Promise<ProductionReport> {
  const filters = normalizeFilters(rawFilters);
  const query = searchQuery(filters);
  const orders: ShopifyOrder[] = [];
  let hasNext = true;
  let cursor: string | null = null;

  // Conservative page sizes keep nested order/line-item queries within Shopify cost limits.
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
      lines.push({
        orderId: order.id,
        orderName: order.name,
        createdAt: order.createdAt,
        customerId: order.customer?.id || `guest:${order.id}`,
        customerName: order.customer?.displayName || `未关联客户（${order.name}）`,
        productType: item.product?.productType?.trim() || "未设置 Product Type",
        productId: item.product?.id || `deleted:${item.title}`,
        productTitle: item.product?.title || item.title || item.name,
        variantTitle: item.variant?.title || item.variantTitle || "默认规格",
        sku: item.variant?.sku || item.sku || "未设置 SKU",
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

  return {
    filters,
    orderCount: activeOrders.size,
    customerCount: activeCustomers.size,
    totalQuantity: lines.reduce((sum, line) => sum + line.productionQuantity, 0),
    unclassifiedQuantity: lines.filter((line) => line.productType === "未设置 Product Type").reduce((sum, line) => sum + line.productionQuantity, 0),
    productTypes,
    products,
    customerTypes,
    lines: lines.sort((a, b) => a.productType.localeCompare(b.productType) || a.productTitle.localeCompare(b.productTitle) || a.customerName.localeCompare(b.customerName)),
  };
}

export function filterReportByProductType(report: ProductionReport, productType?: string): ProductionReport {
  if (!productType) return report;
  const lines = report.lines.filter((line) => line.productType === productType);
  const lineOrderIds = new Set(lines.map((line) => line.orderId));
  const lineCustomerIds = new Set(lines.map((line) => line.customerId));
  return {
    ...report,
    orderCount: lineOrderIds.size,
    customerCount: lineCustomerIds.size,
    totalQuantity: lines.reduce((sum, line) => sum + line.productionQuantity, 0),
    unclassifiedQuantity: productType === "未设置 Product Type" ? lines.reduce((sum, line) => sum + line.productionQuantity, 0) : 0,
    productTypes: report.productTypes.filter((row) => row.productType === productType),
    products: report.products.filter((row) => row.productType === productType),
    customerTypes: report.customerTypes.filter((row) => row.productType === productType),
    lines,
  };
}