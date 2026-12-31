// Android patches applied after every `cap sync`. Safe to run any number of times.
//
// Screenshot block: sets Android's FLAG_SECURE on the app window. Screenshots and screen recording come out black,
// and the recent-apps preview is hidden. It covers the WHOLE app, so your own screenshots inside the APK are black too.
// Set to false and run `npm run android:sync` to switch it off again.
const BLOCK_SCREENSHOTS = true;

import { readdirSync, readFileSync, statSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { dirname } from 'node:path';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const BEGIN = '    // STUDY-BUDDY-SECURE-BEGIN';
const END = '    // STUDY-BUDDY-SECURE-END';

function find(dir, name) {
  for (const f of readdirSync(dir)) {
    const p = join(dir, f);
    if (statSync(p).isDirectory()) { const r = find(p, name); if (r) return r; }
    else if (f === name) return p;
  }
  return null;
}

const file = find(join(root, 'android/app/src/main/java'), 'MainActivity.java');
if (!file) { console.error('android-patch: MainActivity.java not found.'); process.exit(1); }
let src = readFileSync(file, 'utf8');

// 1. remove any earlier version of our block
src = src.replace(new RegExp(`\\n?${BEGIN}[\\s\\S]*?${END}\\n?`, 'g'), '\n');
src = src.replace(/import android\.os\.Bundle;\n/g, '').replace(/import android\.view\.WindowManager;\n/g, '');

// 2. add it back if wanted
if (BLOCK_SCREENSHOTS) {
  src = src.replace(/(package [^;]+;\n)/, '$1\nimport android.os.Bundle;\nimport android.view.WindowManager;');
  const block = `\n${BEGIN}
    @Override
    public void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);
        getWindow().setFlags(WindowManager.LayoutParams.FLAG_SECURE, WindowManager.LayoutParams.FLAG_SECURE);
    }
${END}\n`;
  if (!/class MainActivity extends BridgeActivity\s*\{/.test(src)) { console.error('android-patch: unexpected MainActivity.java layout.'); process.exit(1); }
  src = src.replace(/(class MainActivity extends BridgeActivity\s*\{)\s*/, `$1${block}`);
}
src = src.replace(/\n{3,}/g, '\n\n');
writeFileSync(file, src);
console.log(BLOCK_SCREENSHOTS ? 'Android patch: screenshots and screen recording blocked (FLAG_SECURE).' : 'Android patch: screenshot block is off.');
