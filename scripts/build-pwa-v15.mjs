// Build the standalone v15 PWA from the same page embedded in Code_single.gs.
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
let html = fs.readFileSync(path.join(root, 'web-src', 'app-page.html'), 'utf8');
const jsqrPath = path.join(root, 'web-src', 'node_modules', 'jsqr', 'dist', 'jsQR.js');
const qrPath = path.join(root, 'web-src', 'node_modules', 'qrcode-generator', 'qrcode.js');
for (const p of [jsqrPath, qrPath]) if (!fs.existsSync(p)) throw new Error('Missing PWA library: ' + p + '. Run npm ci --prefix web-src first.');
const vendorDir = path.join(root, 'web', 'vendor');
fs.mkdirSync(vendorDir, { recursive: true });
fs.copyFileSync(jsqrPath, path.join(vendorDir, 'jsQR.js'));
fs.copyFileSync(qrPath, path.join(vendorDir, 'qrcode.js'));
const tags = [
  '<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">',
  '<meta name="theme-color" content="#0f6b5c">',
  '<link rel="manifest" href="manifest.json">',
  '<link rel="icon" type="image/png" sizes="32x32" href="icons/favicon-32.png">',
  '<link rel="apple-touch-icon" href="icons/apple-touch-icon.png">',
  '<meta name="apple-mobile-web-app-capable" content="yes">',
  '<meta name="apple-mobile-web-app-title" content="Warehouse Pro">',
  '<meta name="application-name" content="Warehouse Pro">',
  '<meta name="mobile-web-app-capable" content="yes">'
].join('\n');
if (!html.includes('name="app-version" content="v15')) throw new Error('Source app-page.html is not v15.');
if (!html.includes('id="base"')) throw new Error('v15 page is missing its data bootstrap.');
const jsqrTag = '<script src="https://cdn.jsdelivr.net/npm/jsqr@1.4.0/dist/jsQR.js"></script>';
const qrTag = '<script src="https://cdnjs.cloudflare.com/ajax/libs/qrcode-generator/1.4.4/qrcode.min.js"></script>';
if (!html.includes(jsqrTag) || !html.includes(qrTag)) throw new Error('Expected QR library tags were not found in v15 page.');
html = html.replace(jsqrTag, '<script src="vendor/jsQR.js"></script>');
html = html.replace(qrTag, '<script src="vendor/qrcode.js"></script>');
html = html.replace('</head>', tags + '\n</head>');
fs.writeFileSync(path.join(root, 'web', 'index.html'), html, 'utf8');
console.log('Built standalone Warehouse Pro v15 PWA from web-src/app-page.html');
