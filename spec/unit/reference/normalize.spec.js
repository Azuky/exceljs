const { normalizeModel } = require('../../reference/lib/normalize');
const { toStableJson } = require('../../reference/lib/stable-json');

const A = '{41F85E98-DC0F-4C3D-B3CD-6E0ACE6C7D3A}';
const B = '{FA8EAEFF-15D4-417A-90B8-D716F86D45D8}';
const C = '{897FD53D-4071-4516-905C-E8E703939CA4}';
const model = (first, second) => ({ sheets: [{ cf: [{ x14Id: first }, { x14Id: second }] }] });

describe('reference normalizeModel', () => {
  it('different x14Id values in the same pattern normalize identically', () => {
    expect(toStableJson(normalizeModel(model(A, B)))).to.equal(toStableJson(normalizeModel(model(C, A))));
  });

  it('a repeated id maps to the same placeholder', () => {
    const { cf } = normalizeModel(model(A, A)).sheets[0];
    expect(cf[0].x14Id).to.equal('{00000000-0000-0000-0000-000000000001}');
    expect(cf[1].x14Id).to.equal(cf[0].x14Id);
    expect(normalizeModel(model(A, B)).sheets[0].cf[1].x14Id).to.equal('{00000000-0000-0000-0000-000000000002}');
  });

  it('leaves non-x14Id guid properties and non-guid x14Id values untouched', () => {
    const out = normalizeModel({ id: A, x14id: B, nested: { x14Id: 'plain' }, when: new Date(0) });
    expect(out.id).to.equal(A);
    expect(out.x14id).to.equal(B);
    expect(out.nested.x14Id).to.equal('plain');
    expect(out.when).to.be.instanceOf(Date);
  });

  it('numbers a shared object once, not once per visit', () => {
    const rule = { x14Id: A };
    const out = normalizeModel({ a: [rule], b: [rule] });
    expect(out.a[0].x14Id).to.equal('{00000000-0000-0000-0000-000000000001}');
    expect(out.b[0].x14Id).to.equal(out.a[0].x14Id);
  });

  it('is idempotent', () => {
    const once = toStableJson(normalizeModel(model(A, B)));
    expect(toStableJson(normalizeModel(normalizeModel(model(A, B))))).to.equal(once);
  });
});
