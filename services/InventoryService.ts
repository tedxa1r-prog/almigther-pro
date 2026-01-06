
import { 
  WMSState, 
  MovementType, 
  ItemWarehouse, 
  Batch, 
  LedgerEntry, 
  StockTransferLine,
  InventoryCounting
} from '../types';

export class InventoryService {
  private state: WMSState;
  private setState: (state: WMSState) => void;

  constructor(state: WMSState, setState: (state: WMSState) => void) {
    this.state = state;
    this.setState = setState;
  }

  public saveCountingDraft(countingDoc: InventoryCounting): { success: boolean } {
    const currentState = { ...this.state };
    const countIdx = currentState.inventoryCounts.findIndex(c => c.docEntry === countingDoc.docEntry);
    
    if (countIdx > -1) {
      currentState.inventoryCounts[countIdx] = { ...countingDoc, status: 'Draft' };
    } else {
      currentState.inventoryCounts.push({ ...countingDoc, status: 'Draft' });
    }
    
    this.setState(currentState);
    return { success: true };
  }

  public validateQuantity(itemCode: string, whsCode: string, qty: number, batches?: { batchNum: string; quantity: number }[]): boolean {
    const inv = this.state.inventory.find(i => i.itemCode === itemCode && i.whsCode === whsCode);
    if (!inv || inv.onHand < qty) return false;

    if (batches && batches.length > 0) {
      for (const b of batches) {
        const batchRec = this.state.batches.find(br => br.itemCode === itemCode && br.whsCode === whsCode && br.batchNum === b.batchNum);
        if (!batchRec || batchRec.quantity < b.quantity) return false;
      }
    }
    return true;
  }

  /**
   * Post Inventory Settlement (Adjustments based on physical count)
   */
  public postInventorySettlement(countingDoc: InventoryCounting): { success: boolean; error?: string } {
    let currentState = { ...this.state };
    
    for (const line of countingDoc.lines) {
      if (line.variance === 0) continue;

      const service = new InventoryService(currentState, (updated) => { currentState = updated; });
      
      if (line.variance > 0) {
        service.goodsReceipt(countingDoc.whsCode, {
          lineNum: 1,
          itemCode: line.itemCode,
          quantity: line.variance
        }, countingDoc.docEntry);
      } else {
        const result = service.goodsIssue(countingDoc.whsCode, {
          lineNum: 1,
          itemCode: line.itemCode,
          quantity: Math.abs(line.variance)
        }, countingDoc.docEntry);
        if (!result.success) return result;
      }
    }

    const countIdx = currentState.inventoryCounts.findIndex(c => c.docEntry === countingDoc.docEntry);
    if (countIdx > -1) {
      currentState.inventoryCounts[countIdx] = { ...countingDoc, status: 'Posted' };
    } else {
      currentState.inventoryCounts.push({ ...countingDoc, status: 'Posted' });
    }

    this.setState(currentState);
    return { success: true };
  }

  /**
   * Goods Receipt (OIGN)
   */
  public goodsReceipt(whsCode: string, line: StockTransferLine, baseEntry?: number): { success: boolean; error?: string } {
    const newInventory = [...this.state.inventory];
    const newBatches = [...this.state.batches];
    const newLedger = [...this.state.ledger];
    const timestamp = new Date().toISOString();

    let invIdx = newInventory.findIndex(i => i.itemCode === line.itemCode && i.whsCode === whsCode);
    if (invIdx === -1) {
      newInventory.push({ 
        itemCode: line.itemCode, whsCode, onHand: line.quantity, isCommited: 0, onOrder: 0, minStock: 0, avgCost: 0
      });
      invIdx = newInventory.length - 1;
    } else {
      newInventory[invIdx] = { ...newInventory[invIdx], onHand: newInventory[invIdx].onHand + line.quantity };
    }

    newLedger.push({
      transNum: newLedger.length + 1,
      docType: baseEntry ? 'OIGN-SETTLE' : 'OIGN',
      docEntry: Math.floor(Math.random() * 1000),
      baseEntry: baseEntry,
      itemCode: line.itemCode,
      whsCode: whsCode,
      quantity: line.quantity,
      direction: MovementType.IN,
      createDate: timestamp,
      balanceAfter: newInventory[invIdx].onHand,
      remarks: baseEntry ? `Adjustment from Count #${baseEntry}` : undefined
    });

    this.setState({ ...this.state, inventory: newInventory, batches: newBatches, ledger: newLedger });
    return { success: true };
  }

  /**
   * Goods Issue (OIGE)
   */
  public goodsIssue(whsCode: string, line: StockTransferLine, baseEntry?: number): { success: boolean; error?: string } {
    if (!this.validateQuantity(line.itemCode, whsCode, line.quantity, line.batchDetails)) {
      return { success: false, error: 'Insufficient stock.' };
    }

    const newInventory = [...this.state.inventory];
    const newBatches = [...this.state.batches];
    const newLedger = [...this.state.ledger];
    const timestamp = new Date().toISOString();

    const invIdx = newInventory.findIndex(i => i.itemCode === line.itemCode && i.whsCode === whsCode);
    newInventory[invIdx] = { ...newInventory[invIdx], onHand: newInventory[invIdx].onHand - line.quantity };

    newLedger.push({
      transNum: newLedger.length + 1,
      docType: baseEntry ? 'OIGE-SETTLE' : 'OIGE',
      docEntry: Math.floor(Math.random() * 1000),
      baseEntry: baseEntry,
      itemCode: line.itemCode,
      whsCode: whsCode,
      quantity: -line.quantity,
      direction: MovementType.OUT,
      createDate: timestamp,
      balanceAfter: newInventory[invIdx].onHand,
      remarks: baseEntry ? `Adjustment from Count #${baseEntry}` : undefined
    });

    this.setState({ ...this.state, inventory: newInventory, batches: newBatches, ledger: newLedger });
    return { success: true };
  }

  public transferStock(fromWhs: string, toWhs: string, lines: StockTransferLine[]): { success: boolean; error?: string } {
    if (fromWhs === toWhs) {
      return { success: false, error: 'Source and destination warehouses cannot be the same.' };
    }

    for (const line of lines) {
      if (!this.validateQuantity(line.itemCode, fromWhs, line.quantity, line.batchDetails)) {
        return { success: false, error: `Insufficient stock for item ${line.itemCode}` };
      }
    }

    const newInventory = [...this.state.inventory];
    const newBatches = [...this.state.batches];
    const newLedger = [...this.state.ledger];
    const timestamp = new Date().toISOString();

    for (const line of lines) {
      const fromInvIdx = newInventory.findIndex(i => i.itemCode === line.itemCode && i.whsCode === fromWhs);
      newInventory[fromInvIdx] = { ...newInventory[fromInvIdx], onHand: newInventory[fromInvIdx].onHand - line.quantity };

      let toInvIdx = newInventory.findIndex(i => i.itemCode === line.itemCode && i.whsCode === toWhs);
      if (toInvIdx === -1) {
        newInventory.push({ 
          itemCode: line.itemCode, whsCode: toWhs, onHand: line.quantity, isCommited: 0, onOrder: 0, minStock: 0, avgCost: 0
        });
        toInvIdx = newInventory.length - 1;
      } else {
        newInventory[toInvIdx] = { ...newInventory[toInvIdx], onHand: newInventory[toInvIdx].onHand + line.quantity };
      }

      newLedger.push({
        transNum: newLedger.length + 1,
        docType: 'OWTR',
        docEntry: 1,
        itemCode: line.itemCode,
        whsCode: fromWhs,
        quantity: -line.quantity,
        direction: MovementType.OUT,
        createDate: timestamp,
        balanceAfter: newInventory[fromInvIdx].onHand
      });

      newLedger.push({
        transNum: newLedger.length + 1,
        docType: 'OWTR',
        docEntry: 1,
        itemCode: line.itemCode,
        whsCode: toWhs,
        quantity: line.quantity,
        direction: MovementType.IN,
        createDate: timestamp,
        balanceAfter: newInventory[toInvIdx].onHand
      });
    }

    this.setState({ ...this.state, inventory: newInventory, batches: newBatches, ledger: newLedger });
    return { success: true };
  }
}
