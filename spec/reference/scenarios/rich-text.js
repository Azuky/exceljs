module.exports = {
  name: 'rich-text',
  writers: ['memory', 'stream', 'stream-inline'],
  build(wb) {
    const ws = wb.addWorksheet('Rich');
    ws.getCell('A1').value = {
      richText: [
        { font: { size: 12, color: { argb: 'FFFF0000' }, name: 'Calibri', family: 2, scheme: 'minor' }, text: 'Red ' },
        { font: { bold: true, name: 'Arial', size: 10 }, text: 'bold arial ' },
        { font: { italic: true, underline: true, strike: true, name: 'Courier New', size: 9 }, text: 'italic' },
      ],
    };
    ws.getCell('A2').value = {
      richText: [{ text: 'no font ' }, { font: { vertAlign: 'superscript' }, text: 'super' }],
    };
    ws.getCell('A3').value = 'plain neighbour';
    // rich text beside a formula whose result is not rich
    ws.getCell('B1').value = { formula: 'LEN(A3)', result: 15 };
    ws.getCell('B2').value = {
      richText: [{ font: { bold: true }, text: 'after formula' }],
    };
  },
};
