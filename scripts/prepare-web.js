const fs = require('fs');
const path = require('path');

const root = path.resolve(__dirname, '..');
const out = path.join(root, 'www');
const required = ['index.html', 'manifest.json', 'sw.js', 'icon-192.png', 'icon-512.png'];

for (const file of required) {
  const source = path.join(root, file);
  if (!fs.existsSync(source)) {
    console.error('Missing required web app file: ' + file);
    process.exit(1);
  }
}

fs.rmSync(out, { recursive: true, force: true });
fs.mkdirSync(out, { recursive: true });
for (const file of required) {
  fs.copyFileSync(path.join(root, file), path.join(out, file));
}
console.log('Prepared web application in www/');
