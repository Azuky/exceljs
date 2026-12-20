// readable-stream 3 ships no types; its API matches node:stream for what lib/ uses
declare module 'readable-stream' {
  import stream = require('node:stream');
  export = stream;
}
