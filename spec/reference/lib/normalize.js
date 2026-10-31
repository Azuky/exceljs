const EPOCH = '1970-01-01T00:00:00Z';

const GUID = '\\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\\}';
// Only the random x14Id positions: id="{GUID}" attributes and <x14:id>{GUID}</x14:id> text (uppercase, as the lib emits).
const CF_EXT_ID = new RegExp(`(\\bid=")(${GUID})(")|(<x14:id>)(${GUID})(</x14:id>)`, 'g');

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
    why: 'cf ext rule x14Id (id attribute and <x14:id> text only) is a random uuid on every write (lib/xlsx/xform/sheet/cf-ext/cf-rule-ext-xform.js:43; owner-approved 2026-10-30)',
    apply: (buf) => {
      const seen = new Map();
      const placeholder = (id) => {
        if (!seen.has(id)) seen.set(id, seen.size + 1);
        return `${PLACEHOLDER_PREFIX}${String(seen.get(id)).padStart(12, '0')}}`;
      };
      return Buffer.from(
        buf
          .toString('utf8')
          .replace(CF_EXT_ID, (m, a1, a2, a3, e1, e2, e3) =>
            a2 ? `${a1}${placeholder(a2)}${a3}` : `${e1}${placeholder(e2)}${e3}`,
          ),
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

// Model-level rules, applied to scenario read-back models only (never CSV or fixture models).
const PLACEHOLDER_PREFIX = '{00000000-0000-0000-0000-';
const GUID_RE = new RegExp(`^${GUID}$`);
const MODEL_RULES = [
  {
    key: 'x14Id',
    why: 'cf ext rule x14Id is a random uuid on every write (lib/xlsx/xform/sheet/cf-ext/cf-rule-ext-xform.js:43; owner-approved 2026-10-30)',
  },
];

// Mutates the model in place and returns it: every own property named exactly `x14Id` holding an uppercase braced GUID
// becomes a placeholder numbered by first appearance (sorted keys, array order); equal ids share a placeholder.
function normalizeModel(model) {
  const keys = new Set(MODEL_RULES.map((rule) => rule.key));
  const seen = new Map();
  const placeholder = (id) => {
    if (!seen.has(id)) seen.set(id, seen.size + 1);
    return `${PLACEHOLDER_PREFIX}${String(seen.get(id)).padStart(12, '0')}}`;
  };
  const visited = new WeakSet();
  const walk = (node) => {
    if (node === null || typeof node !== 'object' || visited.has(node)) return;
    visited.add(node);
    if (Array.isArray(node)) {
      node.forEach(walk);
    } else if (Object.getPrototypeOf(node) === Object.prototype) {
      for (const key of Object.keys(node).sort()) {
        const value = node[key];
        if (keys.has(key) && typeof value === 'string' && GUID_RE.test(value)) {
          if (!value.startsWith(PLACEHOLDER_PREFIX)) node[key] = placeholder(value);
        } else walk(value);
      }
    }
  };
  walk(model);
  return model;
}

module.exports = { RULES, normalizeParts, MODEL_RULES, normalizeModel };
