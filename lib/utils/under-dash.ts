const { toString } = Object.prototype;
const escapeHtmlRegex = /["&<>]/;
type Collection = unknown[] | Record<string, unknown> | null | undefined;
// TODO(ts): any: the implementation serves arrays (index key) and objects (string key);
// the overloads below carry the exact types
type Iteratee<R> = (value: any, key: any) => R;

// Overloads keep the callback's key type exact for arrays (number) and objects (string).
function each<T>(obj: T[] | null | undefined, cb: (value: T, index: number) => void): void;
function each<T>(obj: Record<string, T> | null | undefined, cb: (value: T, key: string) => void): void;
function each(obj: Collection, cb: Iteratee<void>): void {
  if (obj) {
    if (Array.isArray(obj)) {
      obj.forEach(cb);
    } else {
      Object.keys(obj).forEach((key) => {
        cb(obj[key], key);
      });
    }
  }
}

function some<T>(obj: T[] | null | undefined, cb: (value: T, index: number) => unknown): boolean;
function some<T>(obj: Record<string, T> | null | undefined, cb: (value: T, key: string) => unknown): boolean;
function some(obj: Collection, cb: Iteratee<unknown>): boolean {
  if (obj) {
    if (Array.isArray(obj)) {
      return obj.some(cb);
    }
    return Object.keys(obj).some((key) => cb(obj[key], key));
  }
  return false;
}

function every<T>(obj: T[] | null | undefined, cb: (value: T, index: number) => unknown): boolean;
function every<T>(obj: Record<string, T> | null | undefined, cb: (value: T, key: string) => unknown): boolean;
function every(obj: Collection, cb: Iteratee<unknown>): boolean {
  if (obj) {
    if (Array.isArray(obj)) {
      return obj.every(cb);
    }
    return Object.keys(obj).every((key) => cb(obj[key], key));
  }
  return true;
}

function map<T, R>(obj: T[] | null | undefined, cb: (value: T, index: number) => R): R[];
function map<T, R>(obj: Record<string, T> | null | undefined, cb: (value: T, key: string) => R): R[];
function map(obj: Collection, cb: Iteratee<unknown>): unknown[] {
  if (obj) {
    if (Array.isArray(obj)) {
      return obj.map(cb);
    }
    return Object.keys(obj).map((key) => cb(obj[key], key));
  }
  return [];
}

const _: _.UnderDash = {
  each,
  some,
  every,
  map,

  keyBy<T extends Record<string, unknown>>(a: T[], p: string): Record<string, T> {
    return a.reduce<Record<string, T>>((o, v) => {
      o[v[p] as string] = v; // key values may be numbers; the object coerces them to strings
      return o;
    }, {});
  },

  isEqual: function isEqual(a: unknown, b: unknown): boolean {
    const aType = typeof a;
    const bType = typeof b;
    const aArray = Array.isArray(a);
    const bArray = Array.isArray(b);
    let keys: string[];
    let aObject: Record<string, unknown>;
    let bObject: Record<string, unknown>;

    if (aType !== bType) {
      return false;
    }
    switch (typeof a) {
      case 'object':
        if (aArray || bArray) {
          if (aArray && bArray) {
            return (
              a.length === b.length &&
              a.every((aValue, index) => {
                const bValue = b[index];
                return _.isEqual(aValue, bValue);
              })
            );
          }
          return false;
        }

        if (a === null || b === null) {
          return a === b;
        }

        // Compare object keys and values (typeof a === typeof b was checked above, so b is an object too)
        aObject = a as Record<string, unknown>;
        bObject = b as Record<string, unknown>;
        keys = Object.keys(aObject);

        if (Object.keys(bObject).length !== keys.length) {
          return false;
        }

        for (const key of keys) {
          if (!bObject.hasOwnProperty(key)) {
            return false;
          }
        }

        return _.every(aObject, (aValue, key) => {
          const bValue = bObject[key];
          return _.isEqual(aValue, bValue);
        });

      default:
        return a === b;
    }
  },

  escapeHtml(html: string): string {
    const regexResult = escapeHtmlRegex.exec(html);
    if (!regexResult) return html;

    let result = '';
    let escape = '';
    let lastIndex = 0;
    let i = regexResult.index;
    for (; i < html.length; i++) {
      switch (html.charAt(i)) {
        case '"':
          escape = '&quot;';
          break;
        case '&':
          escape = '&amp;';
          break;
        case "'":
          escape = '&apos;';
          break;
        case '<':
          escape = '&lt;';
          break;
        case '>':
          escape = '&gt;';
          break;
        default:
          continue;
      }
      if (lastIndex !== i) result += html.substring(lastIndex, i);
      lastIndex = i + 1;
      result += escape;
    }
    if (lastIndex !== i) return result + html.substring(lastIndex, i);
    return result;
  },

  strcmp(a: string | number, b: string | number): number {
    if (a < b) return -1;
    if (a > b) return 1;
    return 0;
  },

  isUndefined(val: unknown): val is undefined {
    return toString.call(val) === '[object Undefined]';
  },

  isObject(val: unknown): val is Record<string, unknown> {
    return toString.call(val) === '[object Object]';
  },

  // TODO(ts): any via arguments; overload at 225 carries the type
  deepMerge(): Record<string, unknown> {
    const target = arguments[0] || {};
    const { length } = arguments;
    // eslint-disable-next-line one-var
    let src, clone, copyIsArray;

    function assignValue(val: unknown, key: string): void {
      src = target[key];
      copyIsArray = Array.isArray(val);
      if (_.isObject(val) || copyIsArray) {
        if (copyIsArray) {
          copyIsArray = false;
          clone = src && Array.isArray(src) ? src : [];
        } else {
          clone = src && _.isObject(src) ? src : {};
        }
        target[key] = _.deepMerge(clone, val);
      } else if (!_.isUndefined(val)) {
        target[key] = val;
      }
    }

    for (let i = 0; i < length; i++) {
      _.each(arguments[i], assignValue);
    }
    return target;
  },
};

declare namespace _ {
  interface UnderDash {
    each<T>(obj: T[] | null | undefined, cb: (value: T, index: number) => void): void;
    each<T>(obj: Record<string, T> | null | undefined, cb: (value: T, key: string) => void): void;
    some<T>(obj: T[] | null | undefined, cb: (value: T, index: number) => unknown): boolean;
    some<T>(obj: Record<string, T> | null | undefined, cb: (value: T, key: string) => unknown): boolean;
    every<T>(obj: T[] | null | undefined, cb: (value: T, index: number) => unknown): boolean;
    every<T>(obj: Record<string, T> | null | undefined, cb: (value: T, key: string) => unknown): boolean;
    map<T, R>(obj: T[] | null | undefined, cb: (value: T, index: number) => R): R[];
    map<T, R>(obj: Record<string, T> | null | undefined, cb: (value: T, key: string) => R): R[];
    keyBy<T extends Record<string, unknown>>(a: T[], p: string): Record<string, T>;
    isEqual(a: unknown, b: unknown): boolean;
    escapeHtml(html: string): string;
    strcmp(a: string | number, b: string | number): number;
    isUndefined(val: unknown): val is undefined;
    isObject(val: unknown): val is Record<string, unknown>;
    // reads `arguments`, so the implementation declares no parameters
    deepMerge(...sources: unknown[]): Record<string, unknown>;
  }
}

export = _;
