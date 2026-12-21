const addressRegex = /^[A-Z]+\d+$/;
// =========================================================================
// Column Letter to Number conversion
class ColCache {
  private alphabet: string[] = [
    'A',
    'B',
    'C',
    'D',
    'E',
    'F',
    'G',
    'H',
    'I',
    'J',
    'K',
    'L',
    'M',
    'N',
    'O',
    'P',
    'Q',
    'R',
    'S',
    'T',
    'U',
    'V',
    'W',
    'X',
    'Y',
    'Z',
  ];
  private filledLetterCount = 0;
  private numberByLetters: Record<string, number> = {};
  private lettersByNumber: string[] = [];
  private letterCountFor(columnNumber: number): number {
    if (columnNumber <= 26) {
      return 1;
    }
    if (columnNumber <= 26 * 26) {
      return 2;
    }
    return 3;
  }
  private fillLookupTables(letterCount: number): void {
    let c;
    let v;
    let l1;
    let l2;
    let l3;
    let n = 1;
    if (letterCount >= 4) {
      throw new Error('Out of bounds. Excel supports columns from 1 to 16384');
    }
    if (this.filledLetterCount < 1 && letterCount >= 1) {
      while (n <= 26) {
        c = this.alphabet[n - 1];
        this.lettersByNumber[n] = c;
        this.numberByLetters[c] = n;
        n++;
      }
      this.filledLetterCount = 1;
    }
    if (this.filledLetterCount < 2 && letterCount >= 2) {
      n = 27;
      while (n <= 26 + 26 * 26) {
        v = n - (26 + 1);
        l1 = v % 26;
        l2 = Math.floor(v / 26);
        c = this.alphabet[l2] + this.alphabet[l1];
        this.lettersByNumber[n] = c;
        this.numberByLetters[c] = n;
        n++;
      }
      this.filledLetterCount = 2;
    }
    if (this.filledLetterCount < 3 && letterCount >= 3) {
      n = 26 + 26 * 26 + 1;
      while (n <= 16384) {
        v = n - (26 * 26 + 26 + 1);
        l1 = v % 26;
        l2 = Math.floor(v / 26) % 26;
        l3 = Math.floor(v / (26 * 26));
        c = this.alphabet[l3] + this.alphabet[l2] + this.alphabet[l1];
        this.lettersByNumber[n] = c;
        this.numberByLetters[c] = n;
        n++;
      }
      this.filledLetterCount = 3;
    }
  }
  /** @internal */
  columnLettersToNumber(letters: string): number {
    if (!this.numberByLetters[letters]) {
      this.fillLookupTables(letters.length);
    }
    if (!this.numberByLetters[letters]) {
      throw new Error(`Out of bounds. Invalid column letter: ${letters}`);
    }
    return this.numberByLetters[letters];
  }
  /** @internal */
  columnNumberToLetters(columnNumber: number): string {
    if (columnNumber < 1 || columnNumber > 16384) {
      throw new Error(`${columnNumber} is out of bounds. Excel supports columns from 1 to 16384`);
    }
    if (!this.lettersByNumber[columnNumber]) {
      this.fillLookupTables(this.letterCountFor(columnNumber));
    }
    return this.lettersByNumber[columnNumber];
  }

  // =========================================================================
  // Address processing
  private addressCache: Record<string, colCache.Address> = {};

  // check if value looks like an address
  /** @internal */
  validateAddress(value: string): boolean {
    if (!addressRegex.test(value)) {
      throw new Error(`Invalid Address: ${value}`);
    }
    return true;
  }

  // convert address string into structure
  /** @internal */
  decodeAddress(value: string): colCache.Address {
    const addr = value.length < 5 && this.addressCache[value];
    if (addr) {
      return addr;
    }
    let hasCol = false;
    let col = '';
    let colNumber: number | undefined = 0;
    let hasRow = false;
    let row = '';
    let rowNumber: number | undefined = 0;
    for (let i = 0, char; i < value.length; i++) {
      char = value.charCodeAt(i);
      // col should before row
      if (!hasRow && char >= 65 && char <= 90) {
        // 65 = 'A'.charCodeAt(0)
        // 90 = 'Z'.charCodeAt(0)
        hasCol = true;
        col += value[i];
        // colNumber starts from 1
        colNumber = colNumber * 26 + char - 64;
      } else if (char >= 48 && char <= 57) {
        // 48 = '0'.charCodeAt(0)
        // 57 = '9'.charCodeAt(0)
        hasRow = true;
        row += value[i];
        // rowNumber starts from 0
        rowNumber = rowNumber * 10 + char - 48;
      } else if (hasRow && hasCol && char !== 36) {
        // 36 = '$'.charCodeAt(0)
        break;
      }
    }
    if (!hasCol) {
      colNumber = undefined;
    } else if (colNumber > 16384) {
      throw new Error(`Out of bounds. Invalid column letter: ${col}`);
    }
    if (!hasRow) {
      rowNumber = undefined;
    }

    // in case $row$col
    value = col + row;

    const address: colCache.Address = {
      address: value,
      col: colNumber,
      row: rowNumber,
      $col$row: `$${col}$${row}`,
    };

    // as number: a whole-row/column ref leaves one of these undefined, and undefined <= 100 is false, as before
    // mem fix - cache only the tl 100x100 square
    if ((colNumber as number) <= 100 && (rowNumber as number) <= 100) {
      this.addressCache[value] = address;
      this.addressCache[address.$col$row] = address;
    }

    return address;
  }

  // convert r,c into structure (if only 1 arg, assume r is address string)
  /** @internal */
  getAddress(row: string | number, column?: number): colCache.Address {
    if (column) {
      const address = this.columnNumberToLetters(column) + row;
      return this.decodeAddress(address);
    }
    return this.decodeAddress(row as string);
  }

  // convert [address], [tl:br] into address structures
  /** @internal */
  decode(value: string): colCache.Address | colCache.Range {
    const parts = value.split(':');
    if (parts.length === 2) {
      const tl = this.decodeAddress(parts[0]);
      const br = this.decodeAddress(parts[1]);
      // as number: a whole-row/column ref leaves row/col undefined; Math.min/max give NaN for it, as before
      const result = {
        top: Math.min(tl.row as number, br.row as number),
        left: Math.min(tl.col as number, br.col as number),
        bottom: Math.max(tl.row as number, br.row as number),
        right: Math.max(tl.col as number, br.col as number),
      } as colCache.Range;
      // reconstruct tl, br and dimensions
      result.tl = this.columnNumberToLetters(result.left) + result.top;
      result.br = this.columnNumberToLetters(result.right) + result.bottom;
      result.dimensions = `${result.tl}:${result.br}`;
      return result;
    }
    return this.decodeAddress(value);
  }

  // convert [sheetName!][$]col[$]row[[$]col[$]row] into address or range structures
  /** @internal */
  decodeSheetReference(value: string): colCache.SheetReference {
    // the pattern matches every string
    const groups = value.match(/(?:(?:(?:'((?:[^']|'')*)')|([^'^ !]*))!)?(.*)/) as RegExpMatchArray;

    const sheetName = groups[1] || groups[2]; // Qouted and unqouted groups
    const reference = groups[3]; // Remaining address

    const parts = reference.split(':');
    if (parts.length > 1) {
      const first = this.decodeAddress(parts[0]);
      const second = this.decodeAddress(parts[1]);
      // as number: a whole-row/column ref leaves row/col undefined; Math.min/max give NaN for it, as before
      const top = Math.min(first.row as number, second.row as number);
      const left = Math.min(first.col as number, second.col as number);
      const bottom = Math.max(first.row as number, second.row as number);
      const right = Math.max(first.col as number, second.col as number);

      const tl = this.columnNumberToLetters(left) + top;
      const br = this.columnNumberToLetters(right) + bottom;

      return {
        top,
        left,
        bottom,
        right,
        sheetName,
        tl: { address: tl, col: left, row: top, $col$row: `$${this.columnNumberToLetters(left)}$${top}`, sheetName },
        br: {
          address: br,
          col: right,
          row: bottom,
          $col$row: `$${this.columnNumberToLetters(right)}$${bottom}`,
          sheetName,
        },
        dimensions: `${tl}:${br}`,
      };
    }
    if (reference.startsWith('#')) {
      return sheetName ? { sheetName, error: reference } : { error: reference };
    }

    const address = this.decodeAddress(reference);
    return sheetName ? { sheetName, ...address } : address;
  }

  // convert row,col into address string
  /** @internal */
  encodeAddress(row: number, column: number): string {
    return this.columnNumberToLetters(column) + row;
  }

  // convert row,col into string address or t,l,b,r into range
  /** @internal */
  encode(...args: number[]): string {
    switch (args.length) {
      case 2:
        return this.encodeAddress(args[0], args[1]);
      case 4:
        return `${this.encodeAddress(args[0], args[1])}:${this.encodeAddress(args[2], args[3])}`;
      default:
        throw new Error('Can only encode with 2 or 4 arguments');
    }
  }

  // return true if address is contained within range
  /** @internal */
  inRange(range: number[], address: number[]): boolean {
    const [left, top, , right, bottom] = range;
    const [col, row] = address;
    return col >= left && col <= right && row >= top && row <= bottom;
  }
}

const colCache: ColCache = new ColCache();

declare namespace colCache {
  interface Address {
    address: string;
    // undefined when the address has no column / no row part
    col: number | undefined;
    row: number | undefined;
    $col$row: string;
    sheetName?: string;
  }

  interface Range {
    top: number;
    left: number;
    bottom: number;
    right: number;
    tl: string;
    br: string;
    dimensions: string;
  }

  interface SheetRange {
    top: number;
    left: number;
    bottom: number;
    right: number;
    sheetName: string | undefined;
    tl: Address;
    br: Address;
    dimensions: string;
  }

  type SheetReference = SheetRange | Address | { sheetName?: string; error: string };
}

export = colCache;
