module.exports = {
  name: 'comments-names-links',
  writers: ['memory', 'stream', 'stream-inline'],
  build(wb) {
    const ws = wb.addWorksheet('Misc');
    ws.getCell('A1').value = 'With note';
    ws.getCell('A1').note = 'Hello, ExcelJS!';
    ws.getCell('A2').value = 'Rich note';
    ws.getCell('A2').note = {
      texts: [
        { font: { size: 12, color: { argb: 'FFFF0000' }, name: 'Calibri' }, text: 'Red ' },
        { font: { size: 10, name: 'Calibri' }, text: 'plain' },
      ],
      editAs: 'twoCells',
    };
    ws.getCell('B1').value = 100;
    wb.definedNames.add('Misc!$B$1', 'MyName');
    ws.getCell('C1').value = { text: 'ExcelJS', hyperlink: 'https://github.com/exceljs/exceljs' };
    ws.getCell('C2').value = { text: 'Internal', hyperlink: '#Misc!A1' };
  },
};
