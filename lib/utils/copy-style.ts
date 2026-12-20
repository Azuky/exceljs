const copyWithNestedKeys = (obj, nestKeys) => ({
  ...obj,
  ...nestKeys.reduce((memo, key) => {
    if (obj[key]) memo[key] = { ...obj[key] };
    return memo;
  }, {}),
});

const copyKeyIfPresent = (src, dst, key, nestKeys = []) => {
  if (src[key]) dst[key] = copyWithNestedKeys(src[key], nestKeys);
};

const isEmptyObject = (obj) => Object.keys(obj).length === 0;

const copyStyle = (style) => {
  if (!style) return style;
  if (isEmptyObject(style)) return {};

  const copied = { ...style };

  copyKeyIfPresent(style, copied, 'font', ['color']);
  copyKeyIfPresent(style, copied, 'alignment');
  copyKeyIfPresent(style, copied, 'protection');
  if (style.border) {
    copyKeyIfPresent(style, copied, 'border');
    copyKeyIfPresent(style.border, copied.border, 'top', ['color']);
    copyKeyIfPresent(style.border, copied.border, 'left', ['color']);
    copyKeyIfPresent(style.border, copied.border, 'bottom', ['color']);
    copyKeyIfPresent(style.border, copied.border, 'right', ['color']);
    copyKeyIfPresent(style.border, copied.border, 'diagonal', ['color']);
  }

  if (style.fill) {
    copyKeyIfPresent(style, copied, 'fill', ['fgColor', 'bgColor', 'center']);
    if (style.fill.stops) {
      copied.fill.stops = style.fill.stops.map((s) => copyWithNestedKeys(s, ['color']));
    }
  }

  return copied;
};

export = { copyStyle };
