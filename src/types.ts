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
