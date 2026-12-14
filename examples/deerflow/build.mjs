import { build } from 'esbuild';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const dir = path.dirname(fileURLToPath(import.meta.url));
await build({
  entryPoints: [path.join(dir, 'host.js')],
  bundle: true,
  format: 'esm',
  platform: 'browser',
  target: 'es2022',
  outfile: path.join(dir, 'dist/host.js'),
  loader: { '.css': 'css' },
  minify: false,
  sourcemap: false,
  define: { 'process.env.NODE_ENV': '"production"' },
});
console.log('examples/deerflow/dist/host.js built');
