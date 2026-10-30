module.exports = {
  name: 'page-setup-print',
  writers: ['memory', 'stream', 'stream-inline'],
  build(wb) {
    const ws = wb.addWorksheet('Print', {
      pageSetup: {
        orientation: 'landscape',
        paperSize: 9,
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: 0,
        margins: { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 },
        printArea: 'A1:F20',
        printTitlesRow: '1:2',
        horizontalCentered: true,
        verticalCentered: true,
        showGridLines: true,
        blackAndWhite: true,
        draft: true,
      },
      headerFooter: {
        differentFirst: true,
        differentOddEven: true,
        oddHeader: '&CPage &P of &N',
        oddFooter: '&LOdd footer&R&D',
        evenHeader: '&CEven header',
        evenFooter: '&LEven footer',
        firstHeader: '&CFirst header',
        firstFooter: '&LFirst footer',
      },
    });
    for (let r = 1; r <= 20; r++) {
      for (let c = 1; c <= 6; c++) ws.getCell(r, c).value = `R${r}C${c}`;
    }
    ws.getRow(10).addPageBreak();
    ws.getRow(15).addPageBreak();
  },
};
