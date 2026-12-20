import nodeStream = require('node:stream');
import saxes = require('saxes');
const { SaxesParser } = saxes;
import readableStream = require('readable-stream');
const { PassThrough } = readableStream;
import browserBufferDecode = require('./browser-buffer-decode');
const { bufferToString } = browserBufferDecode;

async function* parseSax(iterable: parseSax.Source): AsyncGenerator<parseSax.Event[], void, undefined> {
  // TODO: Remove once node v8 is deprecated
  // Detect and upgrade old streams
  if ('pipe' in iterable && !iterable[Symbol.asyncIterator]) {
    iterable = iterable.pipe(new PassThrough());
  }
  const saxesParser = new SaxesParser();
  let error: Error | undefined;
  saxesParser.on('error', (err) => {
    error = err;
  });
  let events: parseSax.Event[] = [];
  saxesParser.on('opentag', (value) => events.push({ eventType: 'opentag', value }));
  saxesParser.on('text', (value) => events.push({ eventType: 'text', value }));
  saxesParser.on('closetag', (value) => events.push({ eventType: 'closetag', value }));
  for await (const chunk of iterable) {
    saxesParser.write(bufferToString(chunk));
    // saxesParser.write and saxesParser.on() are synchronous,
    // so we can only reach the below line once all events have been emitted
    if (error) throw error;
    // As a performance optimization, we gather all events instead of passing
    // them one by one, which would cause each event to go through the event queue
    yield events;
    events = [];
  }
}

declare namespace parseSax {
  type Source = nodeStream.Readable | AsyncIterable<string | Uint8Array>;
  interface Event {
    eventType: 'opentag' | 'text' | 'closetag';
    value: saxes.SaxesTagPlain | string;
  }
}

export = parseSax;
