const path = require('path');

const IMAGE_PATH = path.resolve(__dirname, '../../integration/data/image.png');

module.exports = {
  name: 'image',
  writers: ['memory'],
  build(wb) {
    const ws = wb.addWorksheet('Image');
    const id = wb.addImage({ filename: IMAGE_PATH, extension: 'png' });
    ws.addImage(id, 'B2:D6');
    ws.addImage(id, { tl: { col: 5, row: 1 }, ext: { width: 100, height: 80 } });
  },
};
