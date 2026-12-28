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
  imageUrl?: string;
};

export type SizeMatrix = {
  productId: string;
  productTitle: string;
  sizeColumns: string[];
  rows: Array<{ color: string; cells: Record<string, number>; total: number; imageUrl: string }>;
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
    colors: Map<string, { cells: Map<string, number>; imageUrl: string }>;
    sizes: Set<string>;
    orders: Set<string>;
  }>();

  for (const line of lines) {
    const product = products.get(line.productId) || {
      productTitle: line.productTitle,
      colors: new Map<string, { cells: Map<string, number>; imageUrl: string }>(),
      sizes: new Set<string>(),
      orders: new Set<string>(),
    };
    const color = line.color || "未标注颜色";
    const size = line.size || "未标注尺码";
    const colorRow = product.colors.get(color) || { cells: new Map<string, number>(), imageUrl: "" };
    colorRow.cells.set(size, (colorRow.cells.get(size) || 0) + line.quantity);
    if (!colorRow.imageUrl && line.imageUrl) colorRow.imageUrl = line.imageUrl;
    product.colors.set(color, colorRow);
    product.sizes.add(size);
    product.orders.add(line.orderId);
    products.set(line.productId, product);
  }

  return [...products.entries()].map(([productId, product]) => {
    const sizeColumns = [...product.sizes].sort((a, b) => sizeRank(a) - sizeRank(b) || a.localeCompare(b));
    const rows = [...product.colors.entries()].map(([color, entry]) => {
      const values: Record<string, number> = {};
      let total = 0;
      for (const size of sizeColumns) {
        values[size] = entry.cells.get(size) || 0;
        total += values[size];
      }
      return { color, cells: values, total, imageUrl: entry.imageUrl };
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
