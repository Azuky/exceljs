module.exports = {
  name: 'validation-and-cf',
  writers: ['memory', 'stream', 'stream-inline'],
  build(wb) {
    const ws = wb.addWorksheet('Validation');
    ws.getCell('A1').dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: ['"One,Two,Three,Four"'],
      showErrorMessage: true,
      errorTitle: 'Bad',
      error: 'Pick from the list',
    };
    ws.getCell('A2').dataValidation = {
      type: 'whole',
      operator: 'between',
      allowBlank: true,
      formulae: [1, 10],
      showInputMessage: true,
      promptTitle: 'Number',
      prompt: 'A whole number 1-10',
    };
    for (let r = 1; r <= 7; r++) {
      for (let c = 3; c <= 7; c++) ws.getCell(r, c).value = r * c;
    }
    ws.addConditionalFormatting({
      ref: 'C1:G7',
      rules: [
        {
          type: 'expression',
          formulae: ['MOD(ROW()+COLUMN(),2)=0'],
          style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FF00FF00' } } },
        },
        {
          type: 'cellIs',
          operator: 'greaterThan',
          formulae: [20],
          style: { font: { color: { argb: 'FFFF0000' } } },
        },
      ],
    });
    ws.addConditionalFormatting({
      ref: 'I1:I7',
      rules: [
        {
          type: 'colorScale',
          cfvo: [{ type: 'min' }, { type: 'max' }],
          color: [{ argb: 'FFFFFFFF' }, { argb: 'FF00AA00' }],
        },
      ],
    });
  },
};
