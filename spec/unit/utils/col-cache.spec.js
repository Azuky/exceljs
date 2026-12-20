const colCache = verquire('utils/col-cache');

describe('colCache', () => {
  it('caches values', () => {
    expect(colCache.columnLettersToNumber('A')).to.equal(1);
    expect(colCache.numberByLetters.A).to.equal(1);
    expect(colCache.lettersByNumber[1]).to.equal('A');

    // also, because of the fill heuristic A-Z will be there too
    const dic = [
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
    dic.forEach((letter, index) => {
      expect(colCache.numberByLetters[letter]).to.equal(index + 1);
      expect(colCache.lettersByNumber[index + 1]).to.equal(letter);
    });

    // next level
    expect(colCache.columnNumberToLetters(27)).to.equal('AA');
    expect(colCache.numberByLetters.AB).to.equal(28);
    expect(colCache.lettersByNumber[28]).to.equal('AB');
  });

  it('converts numbers to letters', () => {
    expect(colCache.columnNumberToLetters(1)).to.equal('A');
    expect(colCache.columnNumberToLetters(26)).to.equal('Z');
    expect(colCache.columnNumberToLetters(27)).to.equal('AA');
    expect(colCache.columnNumberToLetters(702)).to.equal('ZZ');
    expect(colCache.columnNumberToLetters(703)).to.equal('AAA');
  });
  it('converts letters to numbers', () => {
    expect(colCache.columnLettersToNumber('A')).to.equal(1);
    expect(colCache.columnLettersToNumber('Z')).to.equal(26);
    expect(colCache.columnLettersToNumber('AA')).to.equal(27);
    expect(colCache.columnLettersToNumber('ZZ')).to.equal(702);
    expect(colCache.columnLettersToNumber('AAA')).to.equal(703);
  });

  it('throws when out of bounds', () => {
    expect(() => {
      colCache.columnNumberToLetters(0);
    }).to.throw('0 is out of bounds. Excel supports columns from 1 to 16384');
    expect(() => {
      colCache.columnNumberToLetters(-1);
    }).to.throw('-1 is out of bounds. Excel supports columns from 1 to 16384');
    expect(() => {
      colCache.columnNumberToLetters(16385);
    }).to.throw('16385 is out of bounds. Excel supports columns from 1 to 16384');

    expect(() => {
      colCache.columnLettersToNumber('');
    }).to.throw('Out of bounds. Invalid column letter: ');
    expect(() => {
      colCache.columnLettersToNumber('AAAA');
    }).to.throw('Out of bounds. Excel supports columns from 1 to 16384');
    expect(() => {
      colCache.columnLettersToNumber(16385);
    }).to.throw('Out of bounds. Invalid column letter: 16385');
  });

  it('validates addresses properly', () => {
    expect(colCache.validateAddress('A1')).to.equal(true);
    expect(colCache.validateAddress('AA10')).to.equal(true);
    expect(colCache.validateAddress('ABC100000')).to.equal(true);

    expect(() => {
      colCache.validateAddress('A');
    }).to.throw('Invalid Address: A');
    expect(() => {
      colCache.validateAddress('1');
    }).to.throw('Invalid Address: 1');
    expect(() => {
      colCache.validateAddress('1A');
    }).to.throw('Invalid Address: 1A');
    expect(() => {
      colCache.validateAddress('A 1');
    }).to.throw('Invalid Address: A 1');
    expect(() => {
      colCache.validateAddress('A1A');
    }).to.throw('Invalid Address: A1A');
    expect(() => {
      colCache.validateAddress('1A1');
    }).to.throw('Invalid Address: 1A1');
    expect(() => {
      colCache.validateAddress('a1');
    }).to.throw('Invalid Address: a1');
    expect(() => {
      colCache.validateAddress('a');
    }).to.throw('Invalid Address: a');
  });

  it('decodes addresses', () => {
    expect(colCache.decodeAddress('A1')).to.deep.equal({
      address: 'A1',
      col: 1,
      row: 1,
      $col$row: '$A$1',
    });
    expect(colCache.decodeAddress('AA11')).to.deep.equal({
      address: 'AA11',
      col: 27,
      row: 11,
      $col$row: '$AA$11',
    });
  });

  describe('with a malformed address', () => {
    it('tolerates a missing row number', () => {
      expect(colCache.decodeAddress('$B')).to.deep.equal({
        address: 'B',
        col: 2,
        row: undefined,
        $col$row: '$B$',
      });
    });

    it('tolerates a missing column number', () => {
      expect(colCache.decodeAddress('$2')).to.deep.equal({
        address: '2',
        col: undefined,
        row: 2,
        $col$row: '$$2',
      });
    });
  });

  it('convert [sheetName!][$]col[$]row[[$]col[$]row] into address or range structures', () => {
    expect(colCache.decodeSheetReference('Sheet1!$H$1')).to.deep.equal({
      $col$row: '$H$1',
      address: 'H1',
      col: 8,
      row: 1,
      sheetName: 'Sheet1',
    });
    expect(colCache.decodeSheetReference("'Sheet 1'!$H$1")).to.deep.equal({
      $col$row: '$H$1',
      address: 'H1',
      col: 8,
      row: 1,
      sheetName: 'Sheet 1',
    });
    expect(colCache.decodeSheetReference("'Sheet !$:1'!$H$1")).to.deep.equal({
      $col$row: '$H$1',
      address: 'H1',
      col: 8,
      row: 1,
      sheetName: 'Sheet !$:1',
    });
    expect(colCache.decodeSheetReference("'Sheet !$:1'!#REF!")).to.deep.equal({
      sheetName: 'Sheet !$:1',
      error: '#REF!',
    });
  });

  it('gets address structures (and caches them)', () => {
    let addr = colCache.getAddress('D5');
    expect(addr.address).to.equal('D5');
    expect(addr.row).to.equal(5);
    expect(addr.col).to.equal(4);
    expect(colCache.getAddress('D5')).to.equal(addr);
    expect(colCache.getAddress(5, 4)).to.equal(addr);

    addr = colCache.getAddress('E4');
    expect(addr.address).to.equal('E4');
    expect(addr.row).to.equal(4);
    expect(addr.col).to.equal(5);
    expect(colCache.getAddress('E4')).to.equal(addr);
    expect(colCache.getAddress(4, 5)).to.equal(addr);
  });

  it('decodes addresses and ranges', () => {
    // address
    expect(colCache.decode('A1')).to.deep.equal({
      address: 'A1',
      col: 1,
      row: 1,
      $col$row: '$A$1',
    });
    expect(colCache.decode('AA11')).to.deep.equal({
      address: 'AA11',
      col: 27,
      row: 11,
      $col$row: '$AA$11',
    });

    // range
    expect(colCache.decode('A1:B2')).to.deep.equal({
      dimensions: 'A1:B2',
      tl: 'A1',
      br: 'B2',
      top: 1,
      left: 1,
      bottom: 2,
      right: 2,
    });

    // wonky ranges
    expect(colCache.decode('A2:B1')).to.deep.equal({
      dimensions: 'A1:B2',
      tl: 'A1',
      br: 'B2',
      top: 1,
      left: 1,
      bottom: 2,
      right: 2,
    });
    expect(colCache.decode('B2:A1')).to.deep.equal({
      dimensions: 'A1:B2',
      tl: 'A1',
      br: 'B2',
      top: 1,
      left: 1,
      bottom: 2,
      right: 2,
    });
  });

  describe('encode', () => {
    it('encodes row and column into an address', () => {
      expect(colCache.encode(3, 2)).to.equal('B3');
    });

    it('encodes top, left, bottom, right into a range', () => {
      expect(colCache.encode(1, 1, 2, 2)).to.equal('A1:B2');
    });

    it('throws for any other number of arguments', () => {
      expect(() => colCache.encode(1)).to.throw('Can only encode with 2 or 4 arguments');
      expect(() => colCache.encode(1, 2, 3)).to.throw('Can only encode with 2 or 4 arguments');
    });
  });
});
