const DATES = [
  new Date(Date.UTC(1900, 0, 1)),
  new Date(Date.UTC(1900, 2, 1)),
  new Date(Date.UTC(1970, 0, 1)),
  new Date(Date.UTC(2020, 1, 29, 13, 45, 30)),
  new Date(Date.UTC(2099, 11, 31)),
];

// Shared with data-types-1904.
function buildDataTypes(wb) {
  const ws = wb.addWorksheet('Types');
  ws.getCell('A1').value = 42;
  ws.getCell('A2').value = -0.5;
  ws.getCell('A3').value = 1e21;
  ws.getCell('B1').value = 'text';
  ws.getCell('B2').value = 'with <xml> & "chars"';
  ws.getCell('B3').value = '  padded\nmultiline  ';
  ws.getCell('C1').value = true;
  ws.getCell('C2').value = false;
  ws.getCell('D1').value = { error: '#DIV/0!' };
  ws.getCell('D2').value = { error: '#REF!' };
  DATES.forEach((date, i) => {
    ws.getCell(i + 1, 5).value = date;
  });
  ws.getCell('F1').value = { text: 'External', hyperlink: 'https://example.com/' };
  ws.getCell('F2').value = { text: 'Internal', hyperlink: '#Types!A1' };
  ws.getCell('F3').value = { text: 'Tooltip', hyperlink: 'https://example.com/tip', tooltip: 'Go to example' };
  ws.getCell('G1').value = { formula: 'E4+1', result: new Date(Date.UTC(2020, 2, 1, 13, 45, 30)) };
  ws.getCell('G2').value = { formula: 'DATE(2020,1,1)', result: new Date(Date.UTC(2020, 0, 1)) };
}

module.exports = {
  name: 'data-types',
  writers: ['memory', 'stream', 'stream-inline'],
  DATES,
  buildDataTypes,
  build(wb) {
    buildDataTypes(wb);
  },
};
