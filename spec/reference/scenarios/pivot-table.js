module.exports = {
  name: 'pivot-table',
  writers: ['memory'],
  build(wb) {
    const source = wb.addWorksheet('Source');
    source.addRows([
      ['Region', 'Product', 'Quarter', 'Sales'],
      ['North', 'Apples', 'Q1', 10],
      ['North', 'Pears', 'Q2', 20],
      ['South', 'Apples', 'Q1', 30],
      ['South', 'Pears', 'Q2', 40],
      ['East', 'Apples', 'Q2', 50],
      ['East', 'Pears', 'Q1', 60],
    ]);
    const pivot = wb.addWorksheet('Pivot');
    pivot.addPivotTable({
      sourceSheet: source,
      rows: ['Region', 'Product'],
      columns: ['Quarter'],
      values: ['Sales'],
      metric: 'sum',
    });
  },
};
