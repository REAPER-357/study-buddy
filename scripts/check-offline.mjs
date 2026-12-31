// Fails if anything in www/ would load from the network (CDN scripts, fonts, icon packs, remote images/CSS).
import { readdirSync, readFileSync, statSync } from 'node:fs';
import { join, extname } from 'node:path';

const root = new URL('../www/', import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1');
const TEXT = new Set(['.html', '.js', '.css', '.webmanifest', '.json']);
const SKIP_DIRS = new Set(['libs']);            // vendored libraries are checked by the browser test, not by text scan
const patterns = [
  [/<script[^>]+src=["']?(?:https?:)?\/\//gi, 'remote <script src>'],
  [/<link[^>]+href=["']?(?:https?:)?\/\/(?!www\.w3\.org)/gi, 'remote <link href>'],
  [/@import\s+(?:url\()?["']?(?:https?:)?\/\//gi, 'CSS @import from network'],
  [/url\(\s*["']?(?:https?:)?\/\//gi, 'CSS url() from network'],
  [/<img[^>]+src=["']?https?:\/\//gi, 'remote <img>'],
  [/importScripts\(\s*["']https?:/gi, 'importScripts from network'],
  [/(?:cdn\.tailwindcss|unpkg\.com|jsdelivr|cdnjs|fonts\.googleapis|fonts\.gstatic|fontawesome|font-awesome)/gi, 'known CDN / font host'],
];

let bad = 0;
(function walk(dir) {
  for (const name of readdirSync(dir)) {
    const p = join(dir, name);
    if (statSync(p).isDirectory()) { if (!SKIP_DIRS.has(name)) walk(p); continue; }
    if (!TEXT.has(extname(name))) continue;
    const src = readFileSync(p, 'utf8');
    for (const [re, what] of patterns) {
      for (const m of src.matchAll(re)) {
        const line = src.slice(0, m.index).split('\n').length;
        console.error(`  ${p.slice(root.length)}:${line}  ${what}`); bad++;
      }
    }
  }
})(root);

if (bad) { console.error(`\nOffline check FAILED: ${bad} network reference(s).`); process.exit(1); }
console.log('Offline check passed: nothing in www/ loads from the network.');
