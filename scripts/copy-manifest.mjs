import { copyFileSync, existsSync, mkdirSync } from 'node:fs';
import { resolve } from 'node:path';

const root = resolve(import.meta.dirname, '..');
const src = resolve(root, 'manifest.xml');
const destDir = resolve(root, 'dist');
const dest = resolve(destDir, 'manifest.xml');

if (!existsSync(src)) {
  throw new Error(`Missing manifest.xml at ${src}`);
}
mkdirSync(destDir, { recursive: true });
copyFileSync(src, dest);
console.log(`Copied ${src} -> ${dest}`);
