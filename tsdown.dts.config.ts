import { defineConfig } from 'tsdown';

// Declaration check: every exported declaration in lib/**/*.ts must carry explicit types (isolatedDeclarations).
// Output is thrown away; only the errors matter.
export default defineConfig({
  entry: 'lib/**/*.ts',
  unbundle: true,
  root: 'lib',
  format: 'cjs',
  platform: 'node',
  target: 'node22',
  outDir: 'build/dts',
  tsconfig: 'tsconfig.dts.json',
  dts: true,
  clean: true,
  report: false,
});
