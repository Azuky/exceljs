const fill = (argb) => ({ fill: { type: 'pattern', pattern: 'solid', bgColor: { argb } } });

module.exports = {
  name: 'conditional-formatting',
  writers: ['memory', 'stream', 'stream-inline'],
  build(wb) {
    const ws = wb.addWorksheet('Cf');
    for (let r = 1; r <= 8; r++) {
      for (let c = 1; c <= 9; c++) ws.getCell(r, c).value = r * c;
    }
    ws.getCell('J1').value = 'apple';
    ws.getCell('J2').value = 'banana';
    ws.getCell('J3').value = 'pineapple';
    ws.getCell('K1').value = new Date(Date.UTC(2020, 0, 1));
    ws.getCell('K2').value = new Date(Date.UTC(2020, 5, 15));
    ws.getCell('K3').value = new Date(Date.UTC(2021, 0, 1));

    const add = (ref, rule) => ws.addConditionalFormatting({ ref, rules: [rule] });
    add('A1:A8', { type: 'expression', formulae: ['MOD(ROW(),2)=0'], style: fill('FFFFFF00') });
    add('B1:B8', { type: 'cellIs', operator: 'greaterThan', formulae: [10], style: fill('FFFF0000') });
    add('C1:C8', { type: 'top10', rank: 3, percent: false, bottom: false, style: fill('FF00FF00') });
    add('D1:D8', { type: 'aboveAverage', aboveAverage: true, style: fill('FF0000FF') });
    add('E1:E8', {
      type: 'colorScale',
      cfvo: [{ type: 'min' }, { type: 'percentile', value: 50 }, { type: 'max' }],
      color: [{ argb: 'FFFF0000' }, { argb: 'FFFFFF00' }, { argb: 'FF00FF00' }],
    });
    add('F1:F8', {
      type: 'iconSet',
      iconSet: '3TrafficLights',
      cfvo: [
        { type: 'num', value: 0 },
        { type: 'num', value: 20 },
        { type: 'num', value: 40 },
      ],
    });
    add('G1:G8', {
      type: 'dataBar',
      cfvo: [{ type: 'min' }, { type: 'max' }],
      color: { argb: 'FF638EC6' },
      gradient: true,
    });
    add('H1:H8', {
      type: 'iconSet',
      iconSet: '3Stars',
      cfvo: [
        { type: 'num', value: 0 },
        { type: 'num', value: 20 },
        { type: 'num', value: 40 },
      ],
    });
    add('J1:J3', { type: 'containsText', operator: 'containsText', text: 'apple', style: fill('FFFFC000') });
    add('K1:K3', { type: 'timePeriod', timePeriod: 'lastWeek', style: fill('FFC0C0C0') });
  },
};
