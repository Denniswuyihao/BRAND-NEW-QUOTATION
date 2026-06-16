export interface Product {
  id: string;
  sku: string;
  name: string;
  category: string;
  material: string;
  spec: string;
  basePriceUSD: number;
  basePriceRMB: number;
  pcsPerBox: number;
  boxLengthM: number;
  boxWidthM: number;
  boxHeightM: number;
  boxVolumeCBM: number; // calculated as L * W * H
}

export interface QuotationItem {
  id: string; // Unique ID for this entry in the quote
  product: Product;
  quantity: number; // Number of pieces
  profitMargin: number; // Percentage, e.g., 15 for 15%
  currency: 'USD' | 'RMB';
}

export interface ParseResult {
  matchedProducts: {
    product: Product;
    suggestedQuantity: number;
    confidence: string;
    reason: string;
  }[];
  newCatalogProducts?: {
    sku: string;
    name: string;
    spec: string;
    suggestedQuantity: number;
    category: string;
    basePriceUSD: number;
    basePriceRMB: number;
  }[];
}
