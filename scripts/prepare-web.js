// Copies the generated Warehouse Pro v15 PWA (web/) into www/ for Capacitor. Fails loudly if anything required is missing.
const fs = require('fs');
const path = require('path');

const root = path.resolve(__dirname, '..');
const src = path.join(root, 'web');
const out = path.join(root, 'www');
const required = ['index.html', 'manifest.json', 'sw.js', 'icons/icon-192.png', 'icons/icon-512.png'];

for (const file of required) {
  if (!fs.existsSync(path.join(src, file))) {
    console.error('Missing required web app file: web/' + file);
    process.exit(1);
  }
}
fs.rmSync(out, { recursive: true, force: true });
fs.cpSync(src, out, { recursive: true });
fs.rmSync(path.join(out, '_headers'), { force: true }); // static-host file, not used inside the APK
console.log('Prepared web application in www/ from web/ (v15)');
