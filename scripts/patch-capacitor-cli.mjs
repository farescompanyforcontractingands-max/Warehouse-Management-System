import { readFileSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const root = process.cwd();
const cliRoot = resolve(root, 'node_modules/@capacitor/cli');
const cliPackagePath = resolve(cliRoot, 'package.json');
const requireFromCli = createRequire(cliPackagePath);
const tarPackagePath = requireFromCli.resolve('tar/package.json');
const cliPackage = JSON.parse(readFileSync(cliPackagePath, 'utf8'));
const tarPackage = JSON.parse(readFileSync(tarPackagePath, 'utf8'));
const version = tarPackage.version.split('.').map(Number);

if (!cliPackage.version.startsWith('6.')) {
  throw new Error(`Expected Capacitor CLI 6.x, found ${cliPackage.version}; review this compatibility patch.`);
}
if (!(version[0] > 8 || (version[0] === 8 && (version[1] > 2 || (version[1] === 2 && version[2] >= 3))))) {
  throw new Error(`Refusing to build with tar ${tarPackage.version}; require tar >=8.2.3.`);
}

const tarModule = requireFromCli('tar');
if (typeof tarModule.extract !== 'function') {
  throw new Error(`tar ${tarPackage.version} does not expose the named extract API.`);
}

const templatePath = resolve(cliRoot, 'dist/util/template.js');
let source = readFileSync(templatePath, 'utf8');
const legacyImport = 'const tar_1 = tslib_1.__importDefault(require("tar"));';
const namedImport = 'const tar_1 = require("tar");';
const legacyCall = 'await tar_1.default.extract({ file: src, cwd: dir });';
const namedCall = 'await tar_1.extract({ file: src, cwd: dir });';

if (source.includes(namedImport) && source.includes(namedCall)) {
  console.log(`Capacitor CLI ${cliPackage.version} already uses tar ${tarPackage.version}'s named extract API.`);
} else {
  if (source.split(legacyImport).length !== 2 || source.split(legacyCall).length !== 2) {
    throw new Error(`Unexpected CLI template.js structure for ${cliPackage.version}; refusing a partial patch.`);
  }
  source = source.replace(legacyImport, namedImport).replace(legacyCall, namedCall);
  writeFileSync(templatePath, source, 'utf8');
  console.log(`Patched build-only Capacitor CLI ${cliPackage.version} for tar ${tarPackage.version}.`);
}
