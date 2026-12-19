import { defineConfig } from 'tsdown';

// Per-file CJS build of lib/ that the specs and reference scripts load (not shipped).
export default defineConfig({
  entry: 'lib/**/*.{js,ts}',
  unbundle: true,
  root: 'lib',
  format: 'cjs',
  platform: 'node',
  target: 'node22',
  outDir: process.env.BUILD_LIB_OUT ?? 'build/lib',
  tsconfig: 'tsconfig.lib.json',
  dts: false,
  clean: true,
  sourcemap: true,
  outExtensions: () => ({ js: '.js' }),
});
