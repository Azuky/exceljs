module.exports = {
  name: 'workbook-calc-properties',
  writers: ['memory'],
  build(wb) {
    wb.calcProperties.fullCalcOnLoad = true;
    const ws = wb.addWorksheet('Calc');
    ws.getCell('A1').value = 1;
    ws.getCell('A2').value = { formula: 'A1*2', result: 2 };
  },
};
