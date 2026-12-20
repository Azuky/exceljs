async function* iterateStream(stream) {
  const contents = [];
  stream.on('data', (data) => contents.push(data));

  let resolveStreamEndedPromise;
  const streamEndedPromise = new Promise((resolve) => (resolveStreamEndedPromise = resolve));

  let ended = false;
  stream.on('end', () => {
    // unzipper's Parse emits a manual 'end' on writable 'finish', before buffered entries are read.
    // A genuine end sets readableEnded; streams without the property (readable-stream v3) keep the old behavior.
    if (stream.readableEnded === false) return;
    ended = true;
    resolveStreamEndedPromise();
  });

  let error = false;
  stream.on('error', (err) => {
    error = err;
    resolveStreamEndedPromise();
  });

  while (!ended || contents.length > 0) {
    if (contents.length === 0) {
      stream.resume();
      // eslint-disable-next-line no-await-in-loop
      await Promise.race([waitForEvent(stream, 'data'), streamEndedPromise]);
    } else {
      stream.pause();
      const data = contents.shift();
      yield data;
    }
    if (error) throw error;
  }
  resolveStreamEndedPromise();
}

function waitForEvent(eventEmitter, type) {
  // TODO: Use require('events').once when node v10 is dropped
  return new Promise((resolve) => {
    let fired = false;
    const handler = () => {
      if (!fired) {
        fired = true;
        eventEmitter.removeListener(type, handler);
        resolve();
      }
    };
    eventEmitter.addListener(type, handler);
  });
}

export = iterateStream;
