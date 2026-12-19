const { buildDataTypes } = require('./data-types');

module.exports = {
  name: 'data-types-1904',
  writers: ['memory'],
  build(wb) {
    wb.properties.date1904 = true;
    buildDataTypes(wb);
  },
};
