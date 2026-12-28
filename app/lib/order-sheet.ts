/**
 * Shared (client + server) helpers for the order sheet page and Excel export.
 */

export type MatrixLine = {
  orderId: string;
  productId: string;
  productTitle: string;
  color: string;
  size: string;
  quantity: number;
};

export type SizeMatrix = {
  productId: string;
  productTitle: string;
  sizeColumns: string[];
  rows: Array<{ color: string; cells: Record<string, number>; total: number }>;
  orderCount: number;
  columnTotals: Record<string, number>;
  grandTotal: number;
};

const SIZE_ORDER = ["3XS", "2XS", "XS", "S", "M", "L", "XL", "2XL", "3XL", "4XL"];

function normalizeSize(value: string): string {
  return value.split("/")[0].trim().toUpperCase();
}

export function sizeRank(value: string): number {
  const index = SIZE_ORDER.indexOf(normalizeSize(value));
  return index === -1 ? SIZE_ORDER.length : index;
}

export function buildSizeMatrices(lines: MatrixLine[]): SizeMatrix[] {
  const products = new Map<string, {
    productTitle: string;
    colors: Map<string, Map<string, number>>;
    sizes: Set<string>;
    orders: Set<string>;
  }>();

  for (const line of lines) {
    const product = products.get(line.productId) || {
      productTitle: line.productTitle,
      colors: new Map<string, Map<string, number>>(),
      sizes: new Set<string>(),
      orders: new Set<string>(),
    };
    const color = line.color || "未标注颜色";
    const size = line.size || "未标注尺码";
    const cells = product.colors.get(color) || new Map<string, number>();
    cells.set(size, (cells.get(size) || 0) + line.quantity);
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
      sizeColumns,
      rows,
      orderCount: product.orders.size,
      columnTotals,
      grandTotal: rows.reduce((sum, row) => sum + row.total, 0),
    };
  }).sort((a, b) => b.grandTotal - a.grandTotal || a.productTitle.localeCompare(b.productTitle));
}
