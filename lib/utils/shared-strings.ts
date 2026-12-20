class SharedStrings {
  constructor() {
    this.strings = [];
    this.referenceCount = 0;
    this.indexByString = Object.create(null);
  }

  get count() {
    return this.strings.length;
  }

  get values() {
    return this.strings;
  }

  get totalRefs() {
    return this.referenceCount;
  }

  getString(index) {
    return this.strings[index];
  }

  add(value) {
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
