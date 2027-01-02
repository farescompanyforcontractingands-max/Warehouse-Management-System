// Copies the v15 PWA (web/) into www/ for Capacitor. Fails loudly if anything required is missing.
const fs = require('fs');
const path = require('path');

const root = path.resolve(__dirname, '..');
const src = path.join(root, 'web');
const out = path.join(root, 'www');
const html = fs.readFileSync(path.join(src, 'index.html'), 'utf8');
if (!html.includes('name="app-version" content="v15')) throw new Error('Refusing to package stale web build: expected v15.');
if (!html.includes("const needSign=t=>t.type==='Issue'||t.type==='Transfer Out'||t.type==='Return for Inspection'")) throw new Error('v15 signature policy missing from PWA build.');
if (html.includes("function signTx(") || html.includes("data-act=\"deleteTx\"")) throw new Error('Legacy insecure v14 transaction actions found in PWA build.');

const required = ['index.html', 'manifest.json', 'sw.js', 'icons/icon-192.png', 'icons/icon-512.png', 'vendor/jsQR.js', 'vendor/qrcode.js'];

for (const file of required) {
  if (!fs.existsSync(path.join(src, file))) {
    console.error('Missing required web app file: web/' + file);
    process.exit(1);
  }
}
fs.rmSync(out, { recursive: true, force: true });
fs.cpSync(src, out, { recursive: true });
fs.rmSync(path.join(out, '_headers'), { force: true }); // static-host file, not used inside the APK
console.log('Prepared Warehouse Pro v15 in www/ for Capacitor');
