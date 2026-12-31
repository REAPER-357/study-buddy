// npm run android:sync  ->  build, then copy www/ into the Android project.
import { execFileSync } from 'node:child_process';
import { existsSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
const run = (args) => execFileSync(process.execPath, args, { cwd: root, stdio: 'inherit' });
const cap = join(root, 'node_modules/@capacitor/cli/bin/capacitor');

run([join(root, 'scripts/build.mjs')]);

if (!existsSync(join(root, 'android'))) {
  console.log('\nNo android/ folder yet: creating it (first run only).');
  run([cap, 'add', 'android']);
}
run([cap, 'sync', 'android']);
run([join(root, 'scripts/android-patch.mjs')]);
console.log('\nDone. Open the android/ folder in Android Studio and build the APK.');
