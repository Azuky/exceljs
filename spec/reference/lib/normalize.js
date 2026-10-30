const EPOCH = '1970-01-01T00:00:00Z';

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
];

function normalizeParts(parts) {
  const out = new Map();
  for (const [name, buf] of parts) {
    out.set(
      name,
      RULES.filter((rule) => rule.part === name).reduce((b, rule) => rule.apply(b), buf),
    );
  }
  return out;
}

module.exports = { RULES, normalizeParts };
