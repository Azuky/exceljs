const HEADER = ['h1', 'h2', 'h3'];

module.exports = {
  name: 'auto-filter',
  writers: ['memory', 'stream', 'stream-inline'],
  build(wb) {
    const sheets = [
      ['Range', 'A1:C1'],
      ['Addresses', { from: 'A1', to: 'C1' }],
      ['Cells', { from: { row: 1, column: 1 }, to: { row: 3, column: 3 } }],
    ];
    sheets.forEach(([name, filter]) => {
      const ws = wb.addWorksheet(name);
      ws.addRow(HEADER);
      ws.addRow([1, 2, 3]);
      ws.addRow([4, 5, 6]);
      ws.autoFilter = filter;
    });
  },
};
