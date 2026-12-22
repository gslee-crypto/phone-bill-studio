import fs from 'node:fs';
import path from 'node:path';

const rootDir = process.cwd();
const distDir = path.resolve(rootDir, 'dist');
const indexHtmlPath = path.join(distDir, 'index.html');
const constantsPath = path.join(rootDir, 'src', 'constants.ts');

if (!fs.existsSync(indexHtmlPath)) {
  console.error('[postbuild] dist/index.html not found.');
  process.exit(1);
}

const constantsSrc = fs.existsSync(constantsPath) ? fs.readFileSync(constantsPath, 'utf-8') : '';
const extractConst = (name, fallback) => {
  const m = constantsSrc.match(new RegExp(`export const ${name}\\s*=\\s*'([^']*)'`));
  return m ? m[1] : fallback;
};

const appVersion = extractConst('APP_VERSION', 'v261222.3');
const releaseNotes = extractConst('RELEASE_NOTES', '');
const webAppUrl = extractConst('WEB_APP_URL', 'https://gslee-crypto.github.io/research-check-phase2/');
const standaloneFile = extractConst('STANDALONE_FILENAME', '전화요금_스튜디오_단독실행.html');

const html = fs.readFileSync(indexHtmlPath, 'utf-8');

const requiredTokens = [
  'btnDownloadStandalone',
  'btnOpenHelpModal',
  'updateBanner',
  'masterEditorModal',
  'templateBuilderModal',
  'mappingModal',
  'tbodySummary',
  'tbodyDetail',
  'tbodyUnregistered',
  'mailCardsContainer'
];

const missing = requiredTokens.filter(tok => !html.includes(tok));
if (missing.length > 0) {
  console.error('[postbuild] Integrity check failed! Missing required DOM IDs:', missing.join(', '));
  process.exit(1);
}

const standalonePath = path.join(distDir, standaloneFile);
fs.copyFileSync(indexHtmlPath, standalonePath);

const versionManifest = {
  version: appVersion,
  notes: releaseNotes,
  webUrl: webAppUrl,
  standaloneFile,
  builtAt: new Date().toISOString()
};
fs.writeFileSync(path.join(distDir, 'version.json'), JSON.stringify(versionManifest, null, 2), 'utf-8');

const kb = (Buffer.byteLength(html, 'utf-8') / 1024).toFixed(1);
console.log(`[postbuild] OK! Single-file bundle verified (${kb} KB, ${appVersion}).`);
console.log(`[postbuild] Created: ${standaloneFile} & version.json`);
