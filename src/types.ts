export interface DbItem {
  nama: string;
  satuan: string;
  harga?: number | string;
  kategori?: string;
}

export interface OrderItem {
  id: string;
  originalText: string;
  matchedItem: DbItem | null;
  quantity: string;
  unit: string;
  isAiMatch?: boolean;
}

export interface SpItemSnapshot {
  name: string;
  originalText: string;
  quantity: string;
  numericQty: number;
  unit: string;
  matched: boolean;
  kategori?: string;
  harga?: number;
  subtotal?: number;
}

export interface SpStatRecord {
  id: string;
  spNumber: number;
  formattedSp: string;
  apotekName: string;
  generatedAt: string;
  matchingMode: "ai" | "offline";
  totalItems: number;
  matchedCount: number;
  unmatchedCount: number;
  matchRate: number;
  totalQty: number;
  unitBreakdown: Record<string, number>;
  categoryBreakdown: Record<string, number>;
  estimatedTotal: number;
  pricedItemsCount: number;
  outputText: string;
  items: SpItemSnapshot[];
}

