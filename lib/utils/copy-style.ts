type Dict = Record<string, unknown>;

interface Style extends Dict {
  border?: Dict;
  fill?: Dict & { stops?: Dict[] };
}

const copyWithNestedKeys = (obj: Dict, nestKeys: string[]): Dict => ({
  ...obj,
  ...nestKeys.reduce<Dict>((memo, key) => {
    if (obj[key]) memo[key] = { ...(obj[key] as Dict) };
    return memo;
  }, {}),
});

const copyKeyIfPresent = (src: Dict, dst: Dict, key: string, nestKeys: string[] = []): void => {
  if (src[key]) dst[key] = copyWithNestedKeys(src[key] as Dict, nestKeys);
};

const isEmptyObject = (obj: Dict): boolean => Object.keys(obj).length === 0;

function copyStyle(style: Style): Style;
function copyStyle(style: Style | null | undefined): Style | null | undefined;
function copyStyle(style: Style | null | undefined): Style | null | undefined {
  if (!style) return style;
  if (isEmptyObject(style)) return {};

  const copied = { ...style };

  copyKeyIfPresent(style, copied, 'font', ['color']);
  copyKeyIfPresent(style, copied, 'alignment');
  copyKeyIfPresent(style, copied, 'protection');
  if (style.border) {
    copyKeyIfPresent(style, copied, 'border');
    const copiedBorder = copied.border as Dict; // set by the call above
    copyKeyIfPresent(style.border, copiedBorder, 'top', ['color']);
    copyKeyIfPresent(style.border, copiedBorder, 'left', ['color']);
    copyKeyIfPresent(style.border, copiedBorder, 'bottom', ['color']);
    copyKeyIfPresent(style.border, copiedBorder, 'right', ['color']);
    copyKeyIfPresent(style.border, copiedBorder, 'diagonal', ['color']);
  }

  if (style.fill) {
    copyKeyIfPresent(style, copied, 'fill', ['fgColor', 'bgColor', 'center']);
    if (style.fill.stops) {
      // copied.fill was set by the copyKeyIfPresent call above
      (copied.fill as NonNullable<Style['fill']>).stops = style.fill.stops.map((s) => copyWithNestedKeys(s, ['color']));
    }
  }

  return copied;
}

const copyStyleModule: { copyStyle: typeof copyStyle } = { copyStyle };

export = copyStyleModule;
