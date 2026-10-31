// The stream writer cannot write shared-formula masters (spec/KNOWN-BUGS.md, worksheet-writer.js _writeRow), so C1..C3 are left out.
module.exports = {
  name: 'formulas-stream',
  writers: ['stream', 'stream-inline'],
  build(wb) {
    const ws = wb.addWorksheet('Formulas');
    ws.getCell('A1').value = 1;
    ws.getCell('A2').value = 2;
    ws.getCell('A3').value = 3;
    ws.getCell('B1').value = { formula: 'SUM(A1:A3)' };
    ws.getCell('B2').value = { formula: 'SUM(A1:A3)*2', result: 12 };
    ws.getCell('B3').value = { formula: 'A1&"x"', result: '1x' };
    ws.getCell('C1').value = { formula: 'A1*10', result: 10 };
    ws.getCell('D1').value = {
      formula: 'A1:A3*2',
      result: 2,
      shareType: 'array',
      ref: 'D1:D3',
    };
    ws.getCell('D2').value = 4;
    ws.getCell('D3').value = 6;
    ws.getCell('E1').value = { formula: 'A1>0', result: true };
    ws.getCell('E2').value = { formula: 'NA()', result: { error: '#N/A' } };
  },
};
