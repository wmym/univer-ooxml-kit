/** Copy root engines into the self-contained ooxml-pro package. */
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const srcDir = path.join(root, 'engines');
const dstDir = path.join(root, 'ooxml-pro/src/engines');
fs.mkdirSync(dstDir, { recursive: true });
for (const name of fs.readdirSync(srcDir)) {
  if (!name.endsWith('.js')) continue;
  fs.copyFileSync(path.join(srcDir, name), path.join(dstDir, name));
  console.log('synced', name);
}
