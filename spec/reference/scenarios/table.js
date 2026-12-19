module.exports = {
  name: 'table',
  writers: ['memory'],
  build(wb) {
    const ws = wb.addWorksheet('Table');
    ws.addTable({
      name: 'MyTable',
      ref: 'A1',
      headerRow: true,
      totalsRow: true,
      style: { theme: 'TableStyleDark3', showRowStripes: true },
      columns: [
        { name: 'Date', totalsRowLabel: 'Totals:', filterButton: true, style: { numFmt: 'yyyy-mm-dd' } },
        {
          name: 'Amount',
          totalsRowFunction: 'sum',
          filterButton: false,
          style: { font: { bold: true }, numFmt: '0.00' },
        },
      ],
      rows: [
        [new Date(Date.UTC(2019, 6, 20)), 70.1],
        [new Date(Date.UTC(2019, 6, 21)), 70.6],
        [new Date(Date.UTC(2019, 6, 22)), 70.1],
      ],
    });
  },
};
