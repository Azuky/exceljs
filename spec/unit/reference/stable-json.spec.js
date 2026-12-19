const { toStableJson } = require('../../reference/lib/stable-json');

describe('toStableJson', () => {
  it('sorts keys at every depth', () => {
    const a = toStableJson({ b: 1, a: { d: 1, c: 2 } });
    expect(a).to.equal(toStableJson({ a: { c: 2, d: 1 }, b: 1 }));
    expect(a.indexOf('"a"')).to.be.below(a.indexOf('"b"'));
    expect(a.indexOf('"c"')).to.be.below(a.indexOf('"d"'));
  });

  it('encodes Date, Buffer, NaN, Infinity', () => {
    expect(toStableJson(new Date(Date.UTC(2020, 0, 1)))).to.equal('{\n  "$date": "2020-01-01T00:00:00.000Z"\n}\n');
    expect(JSON.parse(toStableJson(Buffer.from('abc')))).to.deep.equal({
      $bytes: { length: 3, sha256: 'ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad' },
    });
    expect(JSON.parse(toStableJson([NaN, Infinity, -Infinity]))).to.deep.equal([
      { $number: 'NaN' },
      { $number: 'Infinity' },
      { $number: '-Infinity' },
    ]);
  });

  it('drops undefined properties, keeps null', () => {
    expect(JSON.parse(toStableJson({ a: undefined, b: null, c: [undefined] }))).to.deep.equal({ b: null, c: [null] });
  });

  it('throws with path on circular reference', () => {
    const a = { b: {} };
    a.b.self = a;
    const root = { a };
    expect(() => toStableJson(root)).to.throw(TypeError, '$.a.b');
  });

  it('throws with path on function', () => {
    expect(() => toStableJson({ worksheets: [{ x: () => 1 }] })).to.throw(TypeError, '$.worksheets[0].x');
  });

  it('is byte-identical across two calls on equal values', () => {
    const make = () => ({ z: [1, { y: 2, x: new Date(0) }], a: Buffer.from('q') });
    expect(toStableJson(make())).to.equal(toStableJson(make()));
  });
});
