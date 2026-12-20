import fs = require('fs');

// useful stuff
const inherits: utils.Inherits = function (
  cls: utils.ClassLike,
  superCtor: { prototype: object },
  statics?: object | null,
  prototype?: object | null,
): void {
  // eslint-disable-next-line no-underscore-dangle
  cls.super_ = superCtor;

  if (!prototype) {
    prototype = statics;
    statics = null;
  }

  if (statics) {
    Object.keys(statics).forEach((i) => {
      // i comes from Object.keys, so the descriptor always exists
      Object.defineProperty(cls, i, Object.getOwnPropertyDescriptor(statics, i) as PropertyDescriptor);
    });
  }

  const properties: PropertyDescriptorMap = {
    constructor: {
      value: cls,
      enumerable: false,
      writable: false,
      configurable: true,
    },
  };
  if (prototype) {
    Object.keys(prototype).forEach((i) => {
      properties[i] = Object.getOwnPropertyDescriptor(prototype, i) as PropertyDescriptor; // i comes from Object.keys
    });
  }

  cls.prototype = Object.create(superCtor.prototype, properties);
};

// eslint-disable-next-line no-control-regex
const xmlEscapeRegex = /[<>&'"\x7F\x00-\x08\x0B-\x0C\x0E-\x1F]/;
const utils: utils.Utils = {
  nop(): void {},
  promiseImmediate<T>(value: T): Promise<T> {
    return new Promise((resolve) => {
      // @ts-expect-error setImmediate is always defined on Node >= 22; the fallback is kept to avoid a behavior change
      if (global.setImmediate) {
        setImmediate(() => {
          resolve(value);
        });
      } else {
        // poorman's setImmediate - must wait at least 1ms
        setTimeout(() => {
          resolve(value);
        }, 1);
      }
    });
  },
  inherits,
  dateToExcel(d: Date, date1904?: boolean): number {
    // eslint-disable-next-line no-mixed-operators
    return 25569 + d.getTime() / (24 * 3600 * 1000) - (date1904 ? 1462 : 0);
  },
  excelToDate(v: number, date1904?: boolean): Date {
    // eslint-disable-next-line no-mixed-operators
    const millisecondSinceEpoch = Math.round((v - 25569 + (date1904 ? 1462 : 0)) * 24 * 3600 * 1000);
    return new Date(millisecondSinceEpoch);
  },
  parsePath(filepath: string): { path: string; name: string } {
    const last = filepath.lastIndexOf('/');
    return {
      path: filepath.substring(0, last),
      name: filepath.substring(last + 1),
    };
  },
  getRelsPath(filepath: string): string {
    const path = utils.parsePath(filepath);
    return `${path.path}/_rels/${path.name}.rels`;
  },
  xmlEncode(text: string): string {
    const regexResult = xmlEscapeRegex.exec(text);
    if (!regexResult) return text;

    let result = '';
    let escape = '';
    let lastIndex = 0;
    let i = regexResult.index;
    for (; i < text.length; i++) {
      const charCode = text.charCodeAt(i);
      switch (charCode) {
        case 34: // "
          escape = '&quot;';
          break;
        case 38: // &
          escape = '&amp;';
          break;
        case 39: // '
          escape = '&apos;';
          break;
        case 60: // <
          escape = '&lt;';
          break;
        case 62: // >
          escape = '&gt;';
          break;
        case 127:
          escape = '';
          break;
        default: {
          if (charCode <= 31 && (charCode <= 8 || (charCode >= 11 && charCode !== 13))) {
            escape = '';
            break;
          }
          continue;
        }
      }
      if (lastIndex !== i) result += text.substring(lastIndex, i);
      lastIndex = i + 1;
      if (escape) result += escape;
    }
    if (lastIndex !== i) return result + text.substring(lastIndex, i);
    return result;
  },
  xmlDecode(text: string): string {
    return text.replace(/&([a-z]*);/g, (c) => {
      switch (c) {
        case '&lt;':
          return '<';
        case '&gt;':
          return '>';
        case '&amp;':
          return '&';
        case '&apos;':
          return "'";
        case '&quot;':
          return '"';
        default:
          return c;
      }
    });
  },
  parseIntOrZero(value: string | number | undefined): number {
    // callers also pass numbers and undefined: parseInt coerces them, and NaN falls back to 0 below
    const i = parseInt(value as string, 10);
    return !Number.isNaN(i) ? i : 0;
  },

  isDateFormat(fmt: string | null | undefined): boolean {
    if (!fmt) {
      return false;
    }

    // must remove all chars inside quotes and []
    fmt = fmt.replace(/\[[^\]]*]/g, '');
    fmt = fmt.replace(/"[^"]*"/g, '');
    // then check for date formatting chars
    const result = fmt.match(/[ymdhMsb]+/) !== null;
    return result;
  },

  fs: {
    exists(path: string): Promise<boolean> {
      return new Promise((resolve) => {
        fs.access(path, fs.constants.F_OK, (err) => {
          resolve(!err);
        });
      });
    },
  },

  parseBoolean(value: unknown): boolean {
    return value === true || value === 'true' || value === 1 || value === '1';
  },

  *range(start: number, stop: number, step = 1): Generator<number, void, undefined> {
    const compareOrder = step > 0 ? (a: number, b: number) => a < b : (a: number, b: number) => a > b;
    for (let value = start; compareOrder(value, stop); value += step) {
      yield value;
    }
  },

  toSortedArray<T extends number | string>(values: Iterable<T>): T[] {
    const result = Array.from(values);

    // Note: per default, `Array.prototype.sort()` converts values
    // to strings when comparing. Here, if we have numbers, we use
    // numeric sort.
    if (result.every((item) => Number.isFinite(item))) {
      const compareNumbers = (a: T, b: T) => (a as number) - (b as number); // every item is a finite number here
      return result.sort(compareNumbers);
    }

    return result.sort();
  },

  objectFromProps(props: string[], value: unknown = null): Record<string, unknown> {
    // *Note*: Using `reduce` as `Object.fromEntries` requires Node 12+;
    // ExcelJs is >=8.3.0 (as of 2023-10-08).
    // return Object.fromEntries(props.map(property => [property, value]));
    return props.reduce<Record<string, unknown>>((result, property) => {
      result[property] = value;
      return result;
    }, {});
  },
};

declare namespace utils {
  // the second form passes the prototype in place of statics
  interface Inherits {
    (cls: ClassLike, superCtor: { prototype: object }, prototype: object): void;
    (cls: ClassLike, superCtor: { prototype: object }, statics: object | null, prototype?: object | null): void;
  }

  interface ClassLike {
    prototype: object;
    super_?: unknown;
  }

  interface Utils {
    nop(): void;
    promiseImmediate<T>(value: T): Promise<T>;
    inherits: Inherits;
    dateToExcel(d: Date, date1904?: boolean): number;
    excelToDate(v: number, date1904?: boolean): Date;
    parsePath(filepath: string): { path: string; name: string };
    getRelsPath(filepath: string): string;
    xmlEncode(text: string): string;
    xmlDecode(text: string): string;
    parseIntOrZero(value: string | number | undefined): number;
    isDateFormat(fmt: string | null | undefined): boolean;
    fs: { exists(path: string): Promise<boolean> };
    parseBoolean(value: unknown): boolean;
    range(start: number, stop: number, step?: number): Generator<number, void, undefined>;
    toSortedArray<T extends number | string>(values: Iterable<T>): T[];
    objectFromProps(props: string[], value?: unknown): Record<string, unknown>;
  }
}

export = utils;
