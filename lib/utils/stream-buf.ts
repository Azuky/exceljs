/* eslint-disable max-classes-per-file */
import Stream = require('readable-stream');

import utils = require('./utils');
import StringBuf = require('./string-buf');

// =============================================================================
// data chunks - encapsulating incoming data
class StringChunk {
  constructor(data, encoding) {
    this.source = data;
    this.encoding = encoding;
  }

  get length() {
    return this.toBuffer().length;
  }

  // copy to target buffer
  copy(target, targetOffset, offset, length) {
    return this.toBuffer().copy(target, targetOffset, offset, length);
  }

  toBuffer() {
    if (!this.encodedBuffer) {
      this.encodedBuffer = Buffer.from(this.source, this.encoding);
    }
    return this.encodedBuffer;
  }
}

class StringBufChunk {
  constructor(data) {
    this.stringBuf = data;
  }

  get length() {
    return this.stringBuf.length;
  }

  // copy to target buffer
  copy(target, targetOffset, offset, length) {
    return this.stringBuf.buffer.copy(target, targetOffset, offset, length);
  }

  toBuffer() {
    return this.stringBuf.toBuffer();
  }
}

class BufferChunk {
  constructor(data) {
    this.buffer = data;
  }

  get length() {
    return this.buffer.length;
  }

  // copy to target buffer
  copy(target, targetOffset, offset, length) {
    this.buffer.copy(target, targetOffset, offset, length);
  }

  toBuffer() {
    return this.buffer;
  }
}

// =============================================================================
// ReadWriteBuf - a single buffer supporting simple read-write
class ReadWriteBuf {
  constructor(size) {
    this.size = size;
    // the buffer
    this.buffer = Buffer.alloc(size);
    // read index
    this.readIndex = 0;
    // write index
    this.writeIndex = 0;
  }

  toBuffer() {
    if (this.readIndex === 0 && this.writeIndex === this.size) {
      return this.buffer;
    }

    const buf = Buffer.alloc(this.writeIndex - this.readIndex);
    this.buffer.copy(buf, 0, this.readIndex, this.writeIndex);
    return buf;
  }

  get length() {
    return this.writeIndex - this.readIndex;
  }

  get isFullyRead() {
    return this.readIndex === this.writeIndex;
  }

  get isFull() {
    return this.writeIndex === this.size;
  }

  read(size) {
    let buf;
    // read size bytes from buffer and return buffer
    if (size === 0) {
      // special case - return null if no data requested
      return null;
    }

    if (size === undefined || size >= this.length) {
      // if no size specified or size is at least what we have then return all of the bytes
      buf = this.toBuffer();
      this.readIndex = this.writeIndex;
      return buf;
    }

    // otherwise return a chunk
    buf = Buffer.alloc(size);
    this.buffer.copy(buf, 0, this.readIndex, size);
    this.readIndex += size;
    return buf;
  }

  write(chunk, offset, length) {
    // write as many bytes from data from optional source offset
    // and return number of bytes written
    const size = Math.min(length, this.size - this.writeIndex);
    chunk.copy(this.buffer, this.writeIndex, offset, offset + size);
    this.writeIndex += size;
    return size;
  }
}

// =============================================================================
// StreamBuf - a multi-purpose read-write stream
//  As MemBuf - write as much data as you like. Then call toBuffer() to consolidate
//  As StreamHub - pipe to multiple writables
//  As readable stream - feed data into the writable part and have some other code read from it.

// Not "extends Stream.Duplex": super() would run the Duplex constructor and add its stream state
// (_readableState etc.), which changes how archiver wraps this stream. The prototype chain is linked below instead.
class StreamBuf {
  constructor(options) {
    options = options || {};
    this.bufSize = options.bufSize || 1024 * 1024;
    this.buffers = [];

    // batch mode fills a buffer completely before passing the data on
    // to pipes or 'readable' event listeners
    this.batch = options.batch || false;

    this.corked = false;
    // where in the current writable buffer we're up to
    this.inPos = 0;

    // where in the current readable buffer we've read up to
    this.outPos = 0;

    // consuming pipe streams go here
    this.pipes = [];

    // controls emit('data')
    this.paused = false;

    this.encoding = null;
  }

  toBuffer() {
    switch (this.buffers.length) {
      case 0:
        return null;
      case 1:
        return this.buffers[0].toBuffer();
      default:
        return Buffer.concat(this.buffers.map((rwBuf) => rwBuf.toBuffer()));
    }
  }

  // writable
  // event drain - if write returns false (which it won't), indicates when safe to write again.
  // finish - end() has been called
  // pipe(src) - pipe() has been called on readable
  // unpipe(src) - unpipe() has been called on readable
  // error - duh

  getWritableBuffer() {
    if (this.buffers.length) {
      const last = this.buffers[this.buffers.length - 1];
      if (!last.isFull) {
        return last;
      }
    }
    const buf = new ReadWriteBuf(this.bufSize);
    this.buffers.push(buf);
    return buf;
  }

  async writeToPipes(chunk) {
    const write = function (pipe) {
      return new Promise((resolve) => {
        pipe.write(chunk.toBuffer(), () => {
          resolve();
        });
      });
    };
    await Promise.all(this.pipes.map(write));
  }
  writeToBuffers(chunk) {
    let inPos = 0;
    const inLen = chunk.length;
    while (inPos < inLen) {
      // find writable buffer
      const buffer = this.getWritableBuffer();

      // write some data
      inPos += buffer.write(chunk, inPos, inLen - inPos);
    }
  }
  async write(data, encoding, callback) {
    if (encoding instanceof Function) {
      callback = encoding;
      encoding = 'utf8';
    }
    callback = callback || utils.nop;

    // encapsulate data into a chunk
    let chunk;
    if (data instanceof StringBuf) {
      chunk = new StringBufChunk(data);
    } else if (data instanceof Buffer) {
      chunk = new BufferChunk(data);
    } else if (typeof data === 'string' || data instanceof String || data instanceof ArrayBuffer) {
      chunk = new StringChunk(data, encoding);
    } else {
      throw new Error('Chunk must be one of type String, Buffer or StringBuf.');
    }

    // now, do something with the chunk
    if (this.pipes.length) {
      if (this.batch) {
        this.writeToBuffers(chunk);
        while (!this.corked && this.buffers.length > 1) {
          this.writeToPipes(this.buffers.shift());
        }
      } else if (!this.corked) {
        await this.writeToPipes(chunk);
        callback();
      } else {
        this.writeToBuffers(chunk);
        process.nextTick(callback);
      }
    } else {
      if (!this.paused) {
        this.emit('data', chunk.toBuffer());
      }

      this.writeToBuffers(chunk);
      this.emit('readable');
    }

    return true;
  }
  cork() {
    this.corked = true;
  }
  flushToPipes(/* destination */) {
    // if we have comsumers...
    if (this.pipes.length) {
      // and there's stuff not written
      while (this.buffers.length) {
        this.writeToPipes(this.buffers.shift());
      }
    }
  }
  uncork() {
    this.corked = false;
    this.flushToPipes();
  }
  end(chunk, encoding, callback) {
    const writeComplete = (error) => {
      if (error) {
        callback(error);
      } else {
        this.flushToPipes();
        this.pipes.forEach((pipe) => {
          pipe.end();
        });
        this.emit('finish');
      }
    };
    if (chunk) {
      this.write(chunk, encoding, writeComplete);
    } else {
      writeComplete();
    }
  }

  // readable
  // event readable - some data is now available
  // event data - switch to flowing mode - feeds chunks to handler
  // event end - no more data
  // event close - optional, indicates upstream close
  // event error - duh
  read(size) {
    let buffers;
    // read min(buffer, size || infinity)
    if (size) {
      buffers = [];
      while (size && this.buffers.length && !this.buffers[0].isFullyRead) {
        const first = this.buffers[0];
        const buffer = first.read(size);
        size -= buffer.length;
        buffers.push(buffer);
        if (first.isFullyRead && first.isFull) {
          this.buffers.shift();
        }
      }
      return Buffer.concat(buffers);
    }

    buffers = this.buffers.map((buf) => buf.toBuffer()).filter(Boolean);
    this.buffers = [];
    return Buffer.concat(buffers);
  }
  setEncoding(encoding) {
    // causes stream.read or stream.on('data) to return strings of encoding instead of Buffer objects
    this.encoding = encoding;
  }
  pause() {
    this.paused = true;
  }
  resume() {
    this.paused = false;
  }
  isPaused() {
    return !!this.paused;
  }
  pipe(destination) {
    // add destination to pipe list & write current buffer
    this.pipes.push(destination);
    if (!this.paused && this.buffers.length) {
      this.end();
    }
  }
  unpipe(destination) {
    // remove destination from pipe list
    this.pipes = this.pipes.filter((pipe) => pipe !== destination);
  }
  unshift(/* chunk */) {
    // some numpty has read some data that's not for them and they want to put it back!
    // Might implement this some day
    throw new Error('Not Implemented');
  }
  wrap(/* stream */) {
    // not implemented
    throw new Error('Not Implemented');
  }
}

Object.setPrototypeOf(StreamBuf.prototype, Stream.Duplex.prototype);
Object.setPrototypeOf(StreamBuf, Stream.Duplex);

export = StreamBuf;
