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
  // an override folder is never emptied: tsdown's clean deletes everything in it, dotfiles included
  clean: !process.env.BUILD_LIB_OUT,
  report: false,
  sourcemap: true,
  outExtensions: () => ({ js: '.js' }),
});
