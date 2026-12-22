import fs from 'node:fs';
import path from 'node:path';

const distDir = path.resolve(process.cwd(), 'dist');
const indexHtmlPath = path.join(distDir, 'index.html');
const standalonePath = path.join(distDir, '전화요금_스튜디오_단독실행.html');

if (!fs.existsSync(indexHtmlPath)) {
  console.error('[postbuild] dist/index.html not found.');
  process.exit(1);
}

const html = fs.readFileSync(indexHtmlPath, 'utf-8');

const requiredTokens = [
  'btnDownloadStandalone',
  'btnOpenHelpModal',
  'masterEditorModal',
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

fs.copyFileSync(indexHtmlPath, standalonePath);

const kb = (Buffer.byteLength(html, 'utf-8') / 1024).toFixed(1);
console.log(`[postbuild] OK! Single-file bundle verified (${kb} KB).`);
console.log(`[postbuild] Standalone copy created: ${path.basename(standalonePath)}`);
