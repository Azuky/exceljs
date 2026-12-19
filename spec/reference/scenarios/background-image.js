const path = require('path');

const IMAGE_PATH = path.resolve(__dirname, '../../integration/data/image.png');

module.exports = {
  name: 'background-image',
  writers: ['memory', 'stream', 'stream-inline'],
  build(wb) {
    const ws = wb.addWorksheet('Background');
    ws.getCell('A1').value = 'background';
    ws.addBackgroundImage(wb.addImage({ filename: IMAGE_PATH, extension: 'png' }));
  },
};
