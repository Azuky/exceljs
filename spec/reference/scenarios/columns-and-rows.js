module.exports = {
  name: 'columns-and-rows',
  writers: ['memory'],
  build(wb) {
    const ws = wb.addWorksheet('Columns');
    ws.columns = [
      { header: 'Name', key: 'name', width: 20 },
      { header: 'Amount', key: 'amount', width: 12, style: { numFmt: '#,##0.00' } },
      { header: 'When', key: 'when', width: 14, style: { numFmt: 'yyyy-mm-dd' } },
      {
        header: 'Flag',
        key: 'flag',
        width: 8,
        style: { font: { italic: true }, alignment: { horizontal: 'center' } },
      },
    ];
    for (let i = 1; i <= 5; i++) {
      ws.addRow({ name: `Item ${i}`, amount: i * 1.5, when: new Date(Date.UTC(2020, i, 1)), flag: i % 2 === 0 });
    }
    ws.getColumn('name').font = { bold: true };
    ws.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
    ws.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF333333' } };
    ws.getRow(3).alignment = { vertical: 'top', wrapText: true };
    ws.getRow(4).border = { bottom: { style: 'thin' } };
    ws.getRow(5).numFmt = '0.000';
    // Styled row with no cells: the in-memory writer drops it today; kept so a fix shows up as a reference diff.
    ws.getRow(8).font = { color: { argb: 'FF0000FF' } };
  },
};
