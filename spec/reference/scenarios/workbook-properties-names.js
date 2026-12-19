module.exports = {
  name: 'workbook-properties-names',
  writers: ['memory', 'stream', 'stream-inline'],
  build(wb) {
    wb.creator = 'Reference Author';
    wb.lastModifiedBy = 'Reference Editor';
    wb.title = 'Reference title';
    wb.subject = 'Reference subject';
    wb.keywords = 'one, two';
    wb.category = 'Reference category';
    wb.description = 'Reference description';
    wb.company = 'Reference Co';
    wb.manager = 'Reference Manager';
    wb.lastPrinted = new Date(Date.UTC(2020, 0, 3));
    wb.views = [
      { x: 10, y: 20, width: 20000, height: 10000, firstSheet: 0, activeTab: 1, visibility: 'visible', tabRatio: 700 },
    ];

    const one = wb.addWorksheet('One');
    const two = wb.addWorksheet('Two Words');
    one.getCell('A1').value = 1;
    one.getCell('B2').value = 2;
    two.getCell('A1').value = 3;

    wb.definedNames.add('One!$A$1', 'SingleCell');
    wb.definedNames.add('One!$A$1:$B$2', 'CellRange');
    wb.definedNames.add('One!$A$1', 'MultiRange');
    wb.definedNames.add("'Two Words'!$A$1", 'MultiRange');
  },
};
