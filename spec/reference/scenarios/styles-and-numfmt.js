module.exports = {
  name: 'styles-and-numfmt',
  writers: ['memory', 'stream', 'stream-inline'],
  build(wb) {
    const ws = wb.addWorksheet('Styles');
    ws.getCell('A1').value = 'Bold red';
    ws.getCell('A1').font = { name: 'Arial', size: 14, bold: true, italic: true, color: { argb: 'FFFF0000' } };
    ws.getCell('A2').value = 'Solid fill';
    ws.getCell('A2').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF00FF00' } };
    ws.getCell('A3').value = 'Gradient';
    ws.getCell('A3').fill = {
      type: 'gradient',
      gradient: 'angle',
      degree: 0,
      stops: [
        { position: 0, color: { argb: 'FF0000FF' } },
        { position: 1, color: { argb: 'FFFFFF00' } },
      ],
    };
    ws.getCell('A4').value = 'Borders';
    ws.getCell('A4').border = {
      top: { style: 'thin', color: { argb: 'FF000000' } },
      left: { style: 'double' },
      bottom: { style: 'thick', color: { argb: 'FF0000FF' } },
      right: { style: 'dashed' },
    };
    ws.getCell('A5').value = 'Aligned wrapped text that is long';
    ws.getCell('A5').alignment = {
      horizontal: 'center',
      vertical: 'middle',
      wrapText: true,
      indent: 1,
      textRotation: 45,
    };
    ws.getCell('B1').value = 1234.5678;
    ws.getCell('B1').numFmt = '#,##0.00';
    ws.getCell('B2').value = 0.256;
    ws.getCell('B2').numFmt = '0.00%';
    ws.getCell('B3').value = new Date(Date.UTC(2021, 5, 15, 12, 30));
    ws.getCell('B3').numFmt = 'yyyy-mm-dd hh:mm';
    ws.getCell('B4').value = new Date(Date.UTC(2021, 11, 31));
    ws.getCell('B5').value = 42;
    ws.getCell('B5').numFmt = '"$"#,##0;[Red]-"$"#,##0';
    ws.getCell('B5').protection = { locked: false, hidden: true };
  },
};
