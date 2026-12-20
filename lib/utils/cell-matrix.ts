import _ = require('./under-dash');
import colCache = require('./col-cache');

class CellMatrix {
  private template: CellMatrix.Template | undefined;
  private sheets: Record<string, CellMatrix.Sheet>;
  constructor(template?: CellMatrix.Template) {
    this.template = template;
    this.sheets = {};
  }

  addCell(addressStr: string): void {
    this.addDecodedCells(colCache.decodeSheetReference(addressStr));
  }

  getCell(addressStr: string): CellMatrix.Cell {
    return this.findDecodedCell(colCache.decodeSheetReference(addressStr), true);
  }

  findCell(addressStr: string): CellMatrix.Cell | undefined {
    return this.findDecodedCell(colCache.decodeSheetReference(addressStr), false);
  }

  findCellAt(sheetName: string, rowNumber: number, colNumber: number): CellMatrix.Cell | null | undefined {
    const sheet = this.sheets[sheetName];
    const row = sheet && sheet[rowNumber];
    return row && row[colNumber];
  }

  addDecodedCells(address: CellMatrix.DecodedAddress): void {
    if (address.top) {
      // a range address (top set) always carries all four bounds and a sheet name
      for (let row = address.top; row <= (address.bottom as number); row++) {
        for (let col = address.left as number; col <= (address.right as number); col++) {
          this.getCellAt(address.sheetName as string, row, col);
        }
      }
    } else {
      this.findDecodedCell(address, true);
    }
  }

  getDecodedCell(address: CellMatrix.DecodedAddress): CellMatrix.Cell {
    return this.findDecodedCell(address, true);
  }

  findDecodedCell(address: CellMatrix.DecodedAddress, create: true): CellMatrix.Cell;
  findDecodedCell(address: CellMatrix.DecodedAddress, create?: boolean): CellMatrix.Cell | undefined;
  findDecodedCell(address: CellMatrix.DecodedAddress, create?: boolean): CellMatrix.Cell | undefined {
    const sheet = this.findSheet(address, create);
    const row = this.findSheetRow(sheet, address, create);
    return this.findRowCell(row, address, create);
  }

  private getCellAt(sheetName: string, rowNumber: number, colNumber: number): CellMatrix.Cell {
    const sheet = this.sheets[sheetName] || (this.sheets[sheetName] = []);
    const row = sheet[rowNumber] || (sheet[rowNumber] = []);
    const cell =
      row[colNumber] ||
      (row[colNumber] = {
        sheetName,
        address: colCache.columnNumberToLetters(colNumber) + rowNumber,
        row: rowNumber,
        col: colNumber,
      });
    return cell;
  }

  removeDecodedCell(address: CellMatrix.DecodedAddress): void {
    const sheet = this.findSheet(address);
    if (!sheet) {
      return;
    }
    const row = this.findSheetRow(sheet, address);
    if (!row) {
      return;
    }
    delete row[address.col as number];
  }

  forEachInSheet(sheetName: string, callback: CellMatrix.Callback): void {
    const sheet = this.sheets[sheetName];
    if (sheet) {
      sheet.forEach((row, rowNumber) => {
        if (row) {
          row.forEach((cell, colNumber) => {
            if (cell) {
              callback(cell, rowNumber, colNumber);
            }
          });
        }
      });
    }
  }

  forEach(callback: CellMatrix.Callback): void {
    _.each(this.sheets, (sheet, sheetName) => {
      this.forEachInSheet(sheetName, callback);
    });
  }

  map<T>(callback: (cell: CellMatrix.Cell) => T): T[] {
    const results: T[] = [];
    this.forEach((cell) => {
      results.push(callback(cell));
    });
    return results;
  }

  private findSheet(address: CellMatrix.DecodedAddress, create?: boolean): CellMatrix.Sheet | undefined {
    const name = address.sheetName as string; // undefined for an error reference; it would index "undefined", as before
    if (this.sheets[name]) {
      return this.sheets[name];
    }
    if (create) {
      return (this.sheets[name] = []);
    }
    return undefined;
  }

  private findSheetRow(
    sheet: CellMatrix.Sheet | undefined,
    address: CellMatrix.DecodedAddress,
    create?: boolean,
  ): CellMatrix.Row | undefined {
    const row = address.row as number; // cell addresses always carry a row; range addresses never reach here
    if (sheet && sheet[row]) {
      return sheet[row];
    }
    if (create) {
      // findSheet always creates the sheet when `create` is set
      return ((sheet as CellMatrix.Sheet)[row] = []);
    }
    return undefined;
  }

  private findRowCell(
    row: CellMatrix.Row | undefined,
    address: CellMatrix.DecodedAddress,
    create?: boolean,
  ): CellMatrix.Cell | undefined {
    const col = address.col as number; // cell addresses always carry a col; range addresses never reach here
    if (row && row[col]) {
      return row[col];
    }
    if (create) {
      // findSheetRow always creates the row when `create` is set
      return ((row as CellMatrix.Row)[col] = this.template
        ? Object.assign(address, JSON.parse(JSON.stringify(this.template)))
        : address);
    }
    return undefined;
  }

  spliceRows(sheetName: string, start: number, numDelete: number, numInsert: number): void {
    const sheet = this.sheets[sheetName];
    if (sheet) {
      const inserts: CellMatrix.Row[] = [];
      for (let i = 0; i < numInsert; i++) {
        inserts.push([]);
      }
      sheet.splice(start, numDelete, ...inserts);
    }
  }

  spliceColumns(sheetName: string, start: number, numDelete: number, numInsert: number): void {
    const sheet = this.sheets[sheetName];
    if (sheet) {
      const inserts: null[] = [];
      for (let i = 0; i < numInsert; i++) {
        inserts.push(null);
      }
      _.each(sheet, (row) => {
        row.splice(start, numDelete, ...inserts);
      });
    }
  }
}

declare namespace CellMatrix {
  // The shape `colCache.decodeSheetReference` returns, seen as the optional fields this class reads.
  // A cell address has row/col; a range address has top/left/bottom/right instead.
  interface DecodedAddress {
    sheetName?: string;
    address?: string;
    row?: number;
    col?: number;
    top?: number;
    left?: number;
    bottom?: number;
    right?: number;
  }

  // Template keys are merged into every cell created by findDecodedCell.
  type Template = Record<string, unknown>;

  interface Cell extends DecodedAddress {
    [key: string]: unknown;
  }

  // spliceColumns leaves null holes in a row
  type Row = (Cell | null)[];
  type Sheet = Row[];
  type Callback = (cell: Cell, rowNumber: number, colNumber: number) => void;
}

export = CellMatrix;
