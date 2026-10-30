module.exports = {
  name: 'stream-writer',
  writers: ['stream', 'stream-inline'],
  build(wb) {
    const ws = wb.addWorksheet('Stream');
    ws.columns = [
      { header: 'Name', key: 'name', width: 20 },
      { header: 'Amount', key: 'amount', width: 12, style: { numFmt: '#,##0.00' } },
      { header: 'When', key: 'when', width: 14, style: { numFmt: 'yyyy-mm-dd' } },
    ];
    ws.mergeCells('E1:F2');
    ws.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
    ws.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF333333' } };
    ws.getRow(1).commit();
    for (let i = 1; i <= 5; i++) {
      const row = ws.addRow({ name: `Item ${i}`, amount: i * 1.5, when: new Date(Date.UTC(2020, i, 1)) });
      row.getCell('name').border = { bottom: { style: 'thin' } };
      row.commit();
    }
    ws.commit();
  },
};
