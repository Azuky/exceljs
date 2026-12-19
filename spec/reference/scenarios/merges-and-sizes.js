module.exports = {
  name: 'merges-and-sizes',
  writers: ['memory', 'stream', 'stream-inline'],
  build(wb) {
    const ws = wb.addWorksheet('Merges');
    ws.mergeCells('A1:C2');
    ws.getCell('A1').value = 'Merged';
    ws.mergeCells('E5', 'F7');
    ws.getColumn(1).width = 30;
    ws.getColumn(2).width = 5.5;
    ws.getColumn(3).hidden = true;
    ws.getRow(1).height = 42.5;
    ws.getRow(4).hidden = true;
    ws.getCell('A4').value = 'hidden row';
    ws.getRow(6).height = 10;
    ws.getCell('A6').value = 'short row';
  },
};
