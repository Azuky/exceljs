// StringBuf - a way to keep string memory operations to a minimum
// while building the strings for the xml files
class StringBuf {
  constructor(options) {
    this.backingBuffer = Buffer.alloc((options && options.size) || 16384);
    this.encoding = (options && options.encoding) || 'utf8';

    // where in the buffer we are at
    this.writePosition = 0;

    // for use by toBuffer()
    this.cachedCopy = undefined;
  }

  get length() {
    return this.writePosition;
  }

  get capacity() {
    return this.backingBuffer.length;
  }

  get buffer() {
    return this.backingBuffer;
  }

  toBuffer() {
    // return the current data as a single enclosing buffer
    if (!this.cachedCopy) {
      this.cachedCopy = Buffer.alloc(this.length);
      this.backingBuffer.copy(this.cachedCopy, 0, 0, this.length);
    }
    return this.cachedCopy;
  }

  reset(position) {
    position = position || 0;
    this.cachedCopy = undefined;
    this.writePosition = position;
  }

  grow(min) {
    let size = this.backingBuffer.length * 2;
    while (size < min) {
      size *= 2;
    }
    const buf = Buffer.alloc(size);
    this.backingBuffer.copy(buf, 0);
    this.backingBuffer = buf;
  }

  addText(text) {
    this.cachedCopy = undefined;

    let inPos = this.writePosition + this.backingBuffer.write(text, this.writePosition, this.encoding);

    // if we've hit (or nearing capacity), grow the buf
    while (inPos >= this.backingBuffer.length - 4) {
      this.grow(this.writePosition + text.length);

      // keep trying to write until we've completely written the text
      inPos = this.writePosition + this.backingBuffer.write(text, this.writePosition, this.encoding);
    }

    this.writePosition = inPos;
  }

  addStringBuf(inBuf) {
    if (inBuf.length) {
      this.cachedCopy = undefined;

      if (this.length + inBuf.length > this.capacity) {
        this.grow(this.length + inBuf.length);
      }
      // eslint-disable-next-line no-underscore-dangle
      inBuf.backingBuffer.copy(this.backingBuffer, this.writePosition, 0, inBuf.length);
      this.writePosition += inBuf.length;
    }
  }
}

export = StringBuf;
