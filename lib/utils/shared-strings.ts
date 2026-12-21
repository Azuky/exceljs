class SharedStrings {
  private strings: string[];
  private referenceCount: number;
  private indexByString: Record<string, number>;
  constructor() {
    this.strings = [];
    this.referenceCount = 0;
    this.indexByString = Object.create(null);
  }

  /** @internal */
  get count(): number {
    return this.strings.length;
  }

  /** @internal */
  get values(): string[] {
    return this.strings;
  }

  /** @internal */
  get totalRefs(): number {
    return this.referenceCount;
  }

  /** @internal */
  getString(index: number): string {
    return this.strings[index];
  }

  /** @internal */
  add(value: string): number {
    let index = this.indexByString[value];
    if (index === undefined) {
      index = this.indexByString[value] = this.strings.length;
      this.strings.push(value);
    }
    this.referenceCount++;
    return index;
  }
}

export = SharedStrings;
