const JSZip = require('jszip');
const { unpackXlsx, normalizeParts, diffParts } = require('../../reference/lib/parts');

const parts = (obj) => new Map(Object.entries(obj).map(([k, v]) => [k, Buffer.from(v)]));

describe('reference parts', () => {
  it('reports missing and extra parts', () => {
    expect(diffParts(parts({ b: 'x', c: 'x' }), parts({ a: 'x', b: 'x' }))).to.deep.equal([
      'extra part: c',
      'missing part: a',
    ]);
  });

  it('diff message names part and first differing line', () => {
    const big = (n) => `${'same line\n'.repeat(2)}${'x'.repeat(1024 * 1024)}${n}\n`;
    const out = diffParts(parts({ p: big('A') }), parts({ p: big('B') }));
    expect(out).to.have.length(1);
    expect(out[0]).to.include('differs: p line 3').and.to.include('«').and.to.include('»');
    expect(out[0].length).to.be.below(400);
    expect(diffParts(parts({ p: 'a' }), parts({ p: 'a' }))).to.deep.equal([]);
  });

  it('detects byte-only differences such as a BOM', () => {
    const a = new Map([['p', Buffer.from([0xef, 0xbb, 0xbf, 0x61])]]);
    const e = new Map([['p', Buffer.from([0x61])]]);
    const out = diffParts(a, e);
    expect(out).to.have.length(1);
    expect(out[0]).to.match(/^differs: p/);
  });

  it('reports binary parts by sha256', () => {
    const a = new Map([['b', Buffer.from([0, 1, 2])]]);
    const e = new Map([['b', Buffer.from([0, 1, 3])]]);
    expect(diffParts(a, e)[0]).to.match(/^differs: b \(binary, sha256 [0-9a-f]+… vs [0-9a-f]+…\)$/);
  });

  it('normalizes only core.xml timestamps', () => {
    const core =
      '<cp:coreProperties><dc:title>T</dc:title>' +
      '<dcterms:created xsi:type="dcterms:W3CDTF">2024-05-01T10:00:00Z</dcterms:created>' +
      '<dcterms:modified xsi:type="dcterms:W3CDTF">2024-05-02T11:00:00Z</dcterms:modified></cp:coreProperties>';
    const other = '<x>2024-05-01T10:00:00Z</x>';
    const out = normalizeParts(parts({ 'docProps/core.xml': core, 'xl/other.xml': other }));
    const text = out.get('docProps/core.xml').toString();
    expect(text).to.include('<dc:title>T</dc:title>');
    expect(text).to.include('>1970-01-01T00:00:00Z</dcterms:created>');
    expect(text).to.include('>1970-01-01T00:00:00Z</dcterms:modified>');
    expect(text).to.not.include('2024');
    expect(out.get('xl/other.xml').toString()).to.equal(other);
    // uuids outside worksheet parts are left alone
    const styles = '<x>{11111111-2222-3333-4444-555555555555}</x>';
    expect(
      normalizeParts(parts({ 'xl/styles.xml': styles }))
        .get('xl/styles.xml')
        .toString(),
    ).to.equal(styles);
  });

  it('normalizes worksheet uuids by first appearance', () => {
    const norm = (text) =>
      normalizeParts(parts({ 'xl/worksheets/sheet1.xml': text }))
        .get('xl/worksheets/sheet1.xml')
        .toString();
    const A = '{AAAAAAAA-0000-0000-0000-000000000001}';
    const B = '{bbbbbbbb-0000-0000-0000-000000000002}';
    const C = '{CCCCCCCC-0000-0000-0000-000000000003}';
    const D = '{DDDDDDDD-0000-0000-0000-000000000004}';
    const P = (n) => `{00000000-0000-0000-0000-00000000000${n}}`;
    expect(norm(`${A}|${B}|${A}`)).to.equal(`${P(1)}|${P(2)}|${P(1)}`);
    expect(norm(`${A}|${B}|${A}`)).to.equal(norm(`${C}|${D}|${C}`));
    expect(norm(`${A}|${B}|${A}`)).to.not.equal(norm(`${A}|${B}|${B}`));
  });

  it('unpackXlsx returns sorted part names', async () => {
    const zip = new JSZip();
    zip.file('z.xml', 'z');
    zip.file('dir/m.xml', 'm');
    zip.file('a.xml', 'a');
    const map = await unpackXlsx(await zip.generateAsync({ type: 'nodebuffer' }));
    expect([...map.keys()]).to.deep.equal(['a.xml', 'dir/m.xml', 'z.xml']);
    expect(map.get('a.xml').toString()).to.equal('a');
  });
});
