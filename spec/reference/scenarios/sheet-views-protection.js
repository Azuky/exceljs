// Fixed so that ws.protect() output is deterministic (salt is random by default, options override it).
const PROTECTION = {
  salt: 'RXhjZWxKUy1yZWYtc2FsdA==',
  hash: 'DUNYRacqLKSVT6XZ4Edz0f79P5a5X599obm+W2C8liPzFFyUmdL+DHECog0kO3gT+F3+YoxM0//AHw3MiWy8HQ==',
};

module.exports = {
  name: 'sheet-views-protection',
  writers: ['memory', 'stream', 'stream-inline'],
  PROTECTION,
  async build(wb) {
    const frozen = wb.addWorksheet('Frozen', {
      views: [{ state: 'frozen', xSplit: 2, ySplit: 1, topLeftCell: 'C2', activeCell: 'C2', showGridLines: false }],
      properties: {
        tabColor: { argb: 'FFFF0000' },
        outlineLevelRow: 2,
        outlineLevelCol: 1,
        outlineProperties: { summaryBelow: false, summaryRight: false },
      },
    });
    frozen.getCell('A1').value = 'Frozen';
    frozen.getRow(2).outlineLevel = 1;
    frozen.getRow(3).outlineLevel = 2;
    frozen.getColumn(3).outlineLevel = 1;

    const split = wb.addWorksheet('Split', {
      views: [{ state: 'split', xSplit: 2000, ySplit: 3000, topLeftCell: 'B2', activeCell: 'B2', zoomScale: 150 }],
    });
    split.getCell('A1').value = 'Split';

    wb.addWorksheet('Hidden', { state: 'hidden' }).getCell('A1').value = 'hidden';
    wb.addWorksheet('VeryHidden', { state: 'veryHidden' }).getCell('A1').value = 'veryHidden';

    const protectedWs = wb.addWorksheet('Protected');
    protectedWs.getCell('A1').value = 'Protected';
    await protectedWs.protect('pass', {
      spinCount: 1,
      saltValue: PROTECTION.salt,
      hashValue: PROTECTION.hash,
      selectLockedCells: false,
      selectUnlockedCells: true,
      formatCells: false,
      insertRows: true,
    });
  },
};
