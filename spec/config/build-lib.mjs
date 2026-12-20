import { execFileSync } from 'node:child_process';
import fs from 'node:fs';
import { createRequire } from 'node:module';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const root = fileURLToPath(new URL('../..', import.meta.url));
const require = createRequire(import.meta.url);

// Builds lib/ into build/lib (or $BUILD_LIB_OUT) so the specs load the same modules the bundle is made from.
// (11 lib files carry their own 'use strict' and keep it here; dist/index.cjs has none: pre-existing.)
function build() {
  // run tsdown's bin through node: the .bin shim is not directly executable on Windows
  const pkgPath = require.resolve('tsdown/package.json');
  const bin = path.join(path.dirname(pkgPath), require(pkgPath).bin.tsdown);
  execFileSync(process.execPath, [bin, '-c', 'tsdown.lib.config.ts'], { cwd: root, stdio: 'inherit' });
}

// vitest runs globalSetup once per process: rebuild on watch/IDE re-runs so they don't test a stale build
export default function setup(project) {
  build();
  project.onTestsRerun(() => {
    try {
      build();
    } catch {
      // tsdown already printed it, and the specs then fail loudly on missing modules; the watcher stays up
    }
  });
}

if (process.argv[1] && import.meta.url === pathToFileURL(fs.realpathSync(process.argv[1])).href) build();
