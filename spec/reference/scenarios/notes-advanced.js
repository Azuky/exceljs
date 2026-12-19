module.exports = {
  name: 'notes-advanced',
  writers: ['memory', 'stream', 'stream-inline'],
  build(wb) {
    const ws = wb.addWorksheet('Notes');
    ws.getCell('A1').value = 'Custom margins';
    ws.getCell('A1').note = {
      texts: [
        { font: { size: 12, color: { argb: 'FFFF0000' }, name: 'Calibri' }, text: 'Important: ' },
        { font: { size: 10, name: 'Calibri' }, text: 'check this value' },
      ],
      margins: { insetmode: 'custom', inset: [0.25, 0.25, 0.35, 0.35] },
      protection: { locked: 'False', lockText: 'False' },
      editAs: 'twoCells',
    };
    ws.getCell('A2').value = 'One cell';
    ws.getCell('A2').note = {
      texts: [{ font: { size: 10, name: 'Calibri' }, text: 'Moves but does not size with cells' }],
      editAs: 'oneCells',
    };
    ws.getCell('A3').value = 'Plain';
    ws.getCell('A3').note = 'Just a string note';
  },
};
