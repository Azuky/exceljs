import { execFileSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const root = fileURLToPath(new URL('../..', import.meta.url));

// Builds lib/ into build/lib (or $BUILD_LIB_OUT) so the specs load the same files the bundle is made of.
export default function setup() {
  execFileSync(`${root}node_modules/.bin/tsdown`, ['-c', 'tsdown.lib.config.ts'], { cwd: root, stdio: 'inherit' });
}

if (process.argv.includes('--standalone')) setup();
