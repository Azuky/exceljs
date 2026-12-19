import { execFileSync } from 'node:child_process';
import { createRequire } from 'node:module';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = fileURLToPath(new URL('../..', import.meta.url));
const require = createRequire(import.meta.url);

// Builds lib/ into build/lib (or $BUILD_LIB_OUT) so the specs load the same files the bundle is made of.
export default function setup() {
  // run tsdown's bin through node: the .bin shim is not directly executable on Windows
  const pkgPath = require.resolve('tsdown/package.json');
  const bin = path.join(path.dirname(pkgPath), require(pkgPath).bin.tsdown);
  execFileSync(process.execPath, [bin, '-c', 'tsdown.lib.config.ts'], { cwd: root, stdio: 'inherit' });
}

if (process.argv.includes('--standalone')) setup();
