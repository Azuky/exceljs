const EPOCH = '1970-01-01T00:00:00Z';

const UUID = /\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}/gi;

// The only sanctioned normalizations; every entry must say why it is safe.
const RULES = [
  {
    part: 'docProps/core.xml',
    why: 'created/modified timestamps (pre-approved in the Stage 3 design)',
    apply: (buf) =>
      Buffer.from(
        buf
          .toString('utf8')
          .replace(/(<dcterms:created\b[^>]*>)[^<]*(<\/dcterms:created>)/g, `$1${EPOCH}$2`)
          .replace(/(<dcterms:modified\b[^>]*>)[^<]*(<\/dcterms:modified>)/g, `$1${EPOCH}$2`),
      ),
  },
  {
    part: /^xl\/worksheets\/[^/]+\.xml$/,
    why: 'cf ext rule x14Id is a random uuid on every write (lib/xlsx/xform/sheet/cf-ext/cf-rule-ext-xform.js:43; owner-approved 2026-10-30)',
    apply: (buf) => {
      const seen = new Map();
      return Buffer.from(
        buf.toString('utf8').replace(UUID, (id) => {
          const key = id.toUpperCase();
          if (!seen.has(key)) seen.set(key, seen.size + 1);
          return `{00000000-0000-0000-0000-${String(seen.get(key)).padStart(12, '0')}}`;
        }),
      );
    },
  },
];

function matches(rule, name) {
  return rule.part instanceof RegExp ? rule.part.test(name) : rule.part === name;
}

function normalizeParts(parts) {
  const out = new Map();
  for (const [name, buf] of parts) {
    out.set(
      name,
      RULES.filter((rule) => matches(rule, name)).reduce((b, rule) => rule.apply(b), buf),
    );
  }
  return out;
}

module.exports = { RULES, normalizeParts };
