
export enum ItemType {
  SALES = 'SALES',
  INVENTORY = 'INVENTORY',
  PURCHASE = 'PURCHASE'
}

export enum MovementType {
  IN = 'IN',
  OUT = 'OUT',
  TRANSFER = 'TRANSFER'
}

// OITM: Items
export interface Item {
  id: string;
  itemCode: string;
  itemName: string;
  barcode?: string;
  manBatchNum: boolean;
  uom: string;
  isFrozen?: boolean;
}

// OWHS: Warehouses
export interface Warehouse {
  whsCode: string;
  whsName: string;
  location: string;
}

// OITW: Item Warehouse Data
export interface ItemWarehouse {
  itemCode: string;
  whsCode: string;
  onHand: number;
  isCommited: number;
  onOrder: number;
  minStock: number; 
  avgCost: number; 
}

// OINC: Inventory Counting
export interface InventoryCounting {
  docEntry: number;
  docDate: string;
  fiscalYear: number;
  whsCode: string;
  status: 'Draft' | 'Posted';
  lines: CountingLine[];
  remarks?: string;
}

export interface CountingLine {
  itemCode: string;
  expectedQty: number;
  countedQty: number;
  variance: number;
}

// OIBT: Batches
export interface Batch {
  batchNum: string;
  itemCode: string;
  whsCode: string;
  quantity: number;
  expDate: string;
  inDate: string;
}

// OINM: Inventory Ledger
export interface LedgerEntry {
  transNum: number;
  docType: string; // OIGN (Settlement In), OIGE (Settlement Out), etc.
  docEntry: number;
  baseEntry?: number; // Added: Reference to the original Counting Doc ID
  itemCode: string;
  whsCode: string;
  quantity: number;
  direction: MovementType;
  batchNum?: string;
  createDate: string;
  balanceAfter: number;
  remarks?: string;
}

// OWTR/WTR1: Stock Transfer
export interface StockTransfer {
  docEntry: number;
  docDate: string;
  fromWhs: string;
  toWhs: string;
  comments: string;
  lines: StockTransferLine[];
}

export interface StockTransferLine {
  lineNum: number;
  itemCode: string;
  quantity: number;
  batchDetails?: { batchNum: string; quantity: number }[];
}

export interface WMSState {
  items: Item[];
  warehouses: Warehouse[];
  inventory: ItemWarehouse[];
  batches: Batch[];
  ledger: LedgerEntry[];
  transfers: StockTransfer[];
  inventoryCounts: InventoryCounting[];
}
