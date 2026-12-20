import colCache = require('./col-cache');

// const cellRefRegex = /(([a-z_\-0-9]*)!)?[$]?([a-z]+)[$]?([1-9][0-9]*)/i;
const replacementCandidateRx = /(([a-z_\-0-9]*)!)?([a-z0-9_$]{2,})([(])?/gi;
const cellReferenceRegex = /^([$])?([a-z]+)([$])?([1-9][0-9]*)$/i;

function slideFormula(formula: string, fromCell: string, toCell: string): string {
  // both are single-cell addresses; a range would make col/row undefined and the offsets NaN, as before
  const offset = colCache.decode(fromCell) as colCache.Address;
  const to = colCache.decode(toCell) as colCache.Address;
  return formula.replace(
    replacementCandidateRx,
    (refMatch: string, sheet: string | undefined, sheetMaybe: string, addrPart: string, trailingParen?: string) => {
      if (trailingParen) {
        return refMatch;
      }
      const match = cellReferenceRegex.exec(addrPart);
      if (match) {
        const colDollar = match[1];
        const colStr = match[2].toUpperCase();
        const rowDollar = match[3];
        const rowStr = match[4];
        if (colStr.length > 3 || (colStr.length === 3 && colStr > 'XFD')) {
          // > XFD is the highest col number in excel 2007 and beyond, so this is a named range
          return refMatch;
        }
        let col = colCache.columnLettersToNumber(colStr);
        let row = parseInt(rowStr, 10);
        if (!colDollar) {
          col += (to.col as number) - (offset.col as number);
        }
        if (!rowDollar) {
          row += (to.row as number) - (offset.row as number);
        }
        const res = (sheet || '') + (colDollar || '') + colCache.columnNumberToLetters(col) + (rowDollar || '') + row;
        return res;
      }
      return refMatch;
    },
  );
}

const sharedFormula: { slideFormula: typeof slideFormula } = { slideFormula };

export = sharedFormula;
