// Builds the local files the app needs: the Tailwind CSS and the bundled libraries. Edit www/index.html directly.
import { execFileSync } from 'node:child_process';
import { copyFileSync, existsSync, mkdirSync, statSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const run = (args) => execFileSync(process.execPath, args, { cwd: root, stdio: 'inherit' });

mkdirSync(join(root, 'www/assets/libs'), { recursive: true });

// 1. libraries -> www/assets/libs (SheetJS reads the .xlsx / .xls templates and writes exports)
copyFileSync(join(root, 'node_modules/xlsx/dist/xlsx.full.min.js'), join(root, 'www/assets/libs/xlsx.full.min.js'));
console.log('Library copied: xlsx.full.min.js');

// 2. Tailwind -> www/assets/app.css (scans www/index.html for classes)
run([join(root, 'node_modules/tailwindcss/lib/cli.js'),
  '-c', 'tailwind.config.cjs', '-i', 'scripts/tailwind.input.css', '-o', 'www/assets/app.css', '--minify']);
console.log('Tailwind compiled: www/assets/app.css (' + Math.round(statSync(join(root, 'www/assets/app.css')).size / 1024) + ' KB)');

// 3. refuse to continue if anything would load from the network
run([join(root, 'scripts/check-offline.mjs')]);

if (!existsSync(join(root, 'www/icon.png'))) console.warn('\nNote: www/icon.png is missing. Put your icon.png in www/ (this build never touches it).');
