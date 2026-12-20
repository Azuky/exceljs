import events = require('events');
import JSZip = require('jszip');

import StreamBuf = require('./stream-buf');
import browserBufferEncode = require('./browser-buffer-encode');
const { stringToBuffer } = browserBufferEncode;

// =============================================================================
// The ZipWriter class
// Packs streamed data into an output zip stream
class ZipWriter extends events.EventEmitter {
  private options: ZipWriter.Options;
  private zip: JSZip;
  /** @internal */
  stream: StreamBuf;
  constructor(options?: Partial<ZipWriter.Options>) {
    super();
    this.options = Object.assign(
      {
        type: 'nodebuffer',
        compression: 'DEFLATE',
      },
      options,
    );

    this.zip = new JSZip();
    this.stream = new StreamBuf();
  }

  /** @internal */
  append(data: string | Buffer, options: ZipWriter.AppendOptions): void {
    if (options.hasOwnProperty('base64') && options.base64) {
      this.zip.file(options.name, data, { base64: true });
    } else {
      // https://www.npmjs.com/package/process
      if ((process as NodeJS.Process & { browser?: boolean }).browser && typeof data === 'string') {
        // use TextEncoder in browser
        data = stringToBuffer(data);
      }
      this.zip.file(options.name, data);
    }
  }

  /** @internal */
  async finalize(): Promise<void> {
    const content = await this.zip.generateAsync(this.options);
    this.stream.end(content);
    this.emit('finish');
  }

  // ==========================================================================
  // Stream.Readable interface
  /** @internal */
  read(size?: number): Buffer {
    return this.stream.read(size);
  }

  /** @internal */
  setEncoding(encoding: BufferEncoding): void {
    return this.stream.setEncoding(encoding);
  }

  /** @internal */
  pause(): void {
    return this.stream.pause();
  }

  /** @internal */
  resume(): void {
    return this.stream.resume();
  }

  /** @internal */
  isPaused(): boolean {
    return this.stream.isPaused();
  }

  /** @internal */
  pipe(destination: NodeJS.WritableStream, options?: { end?: boolean }): void {
    return this.stream.pipe(destination, options);
  }

  /** @internal */
  unpipe(destination?: NodeJS.WritableStream): void {
    return this.stream.unpipe(destination);
  }

  /** @internal */
  unshift(chunk: unknown): void {
    return this.stream.unshift(chunk);
  }

  /** @internal */
  wrap(stream: NodeJS.ReadableStream): void {
    return this.stream.wrap(stream);
  }
}

// =============================================================================

declare namespace ZipWriter {
  type Options = JSZip.JSZipGeneratorOptions<'nodebuffer'>;
  interface AppendOptions {
    name: string;
    base64?: boolean;
  }
}

const zipStream: { ZipWriter: typeof ZipWriter } = {
  ZipWriter,
};

export = zipStream;
