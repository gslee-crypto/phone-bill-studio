import { APP_VERSION, STANDALONE_FILENAME, WEB_APP_URL } from '../constants';
import { $, showToast, triggerDownload } from './dom';

export interface VersionManifest {
  version: string;
  notes?: string;
  webUrl?: string;
  standaloneFile?: string;
  builtAt?: string;
}

let latestManifest: VersionManifest | null = null;

export function compareVersions(remote: string, current: string): number {
  const parse = (v: string) =>
    String(v || '')
      .replace(/^v/i, '')
      .split('.')
      .map(part => {
        const n = Number(part.replace(/[^\d]/g, ''));
        return Number.isFinite(n) ? n : 0;
      });

  const a = parse(remote);
  const b = parse(current);
  const len = Math.max(a.length, b.length);
  for (let i = 0; i < len; i++) {
    const diff = (a[i] || 0) - (b[i] || 0);
    if (diff !== 0) return diff > 0 ? 1 : -1;
  }
  return 0;
}

function getBaseWebUrl(): string {
  const raw = latestManifest?.webUrl || WEB_APP_URL;
  return raw.endsWith('/') ? raw : `${raw}/`;
}

function renderUpdateBanner(manifest: VersionManifest): void {
  const isLocalFile = window.location.protocol === 'file:';
  const banner = $('updateBanner');
  if (!banner) return;

  $('updateBannerTitle').textContent = `새 버전 ${manifest.version}이 배포되었습니다! (현재: ${APP_VERSION})`;
  const notesEl = $('updateBannerNotes');
  if (manifest.notes) {
    notesEl.textContent = manifest.notes;
    notesEl.classList.remove('hidden');
  } else {
    notesEl.classList.add('hidden');
  }

  const goBtn = $('btnUpdateGoWeb');
  const dlBtn = $('btnUpdateDownloadHtml');
  if (isLocalFile) {
    goBtn.textContent = '새 버전 웹으로 이동';
    dlBtn.classList.remove('hidden');
  } else {
    goBtn.textContent = '지금 새 버전 적용';
    dlBtn.classList.add('hidden');
  }

  banner.classList.remove('hidden');
}

export async function checkForAppUpdate(manual = false): Promise<void> {
  const isLocalFile = window.location.protocol === 'file:';
  const manifestUrl = isLocalFile
    ? `${WEB_APP_URL}version.json?t=${Date.now()}`
    : `./version.json?t=${Date.now()}`;

  try {
    const res = await fetch(manifestUrl, { cache: 'no-store' });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const data = (await res.json()) as VersionManifest;
    if (!data || !data.version) throw new Error('Invalid version manifest');

    latestManifest = data;
    if (compareVersions(data.version, APP_VERSION) > 0) {
      renderUpdateBanner(data);
      if (manual) {
        showToast(`새 버전(${data.version})이 있습니다. 상단 안내 바에서 바로 이동할 수 있습니다.`, 'info');
      }
    } else if (manual) {
      showToast(`현재 최신 버전(${APP_VERSION})을 사용 중입니다.`, 'success');
    }
  } catch {
    if (manual) {
      showToast('최신 버전 정보를 확인하지 못했습니다. 인터넷 연결 상태를 확인해 주세요.', 'warning');
    }
  }
}

export async function downloadLatestStandaloneFile(): Promise<void> {
  const fileName = latestManifest?.standaloneFile || STANDALONE_FILENAME;
  const isLocalFile = window.location.protocol === 'file:';
  const targetUrl = isLocalFile
    ? `${getBaseWebUrl()}${encodeURIComponent(fileName)}?t=${Date.now()}`
    : `./${encodeURIComponent(fileName)}?t=${Date.now()}`;

  try {
    const res = await fetch(targetUrl, { cache: 'no-store' });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const htmlText = await res.text();
    const verSuffix = latestManifest?.version ? `_${latestManifest.version}` : '';
    const saveName = verSuffix ? fileName.replace(/\.html$/i, `${verSuffix}.html`) : fileName;
    triggerDownload(new Blob([htmlText], { type: 'text/html;charset=utf-8' }), saveName);
    showToast(`최신 단독실행 파일(${saveName})을 내려받았습니다.`, 'success');
  } catch {
    window.open(getBaseWebUrl(), '_blank', 'noopener');
    showToast('직접 다운로드에 실패해 최신 웹 페이지로 이동했습니다.', 'warning');
  }
}

export function bindUpdateBannerEvents(): void {
  const badge = $('appVersionBadge');
  if (badge) {
    badge.title = '클릭하여 최신 버전 확인';
    badge.classList.add('cursor-pointer', 'hover:bg-indigo-100', 'transition-colors');
    badge.addEventListener('click', () => {
      checkForAppUpdate(true);
    });
  }

  $('btnDismissUpdateBanner')?.addEventListener('click', () => {
    $('updateBanner')?.classList.add('hidden');
  });

  $('btnUpdateGoWeb')?.addEventListener('click', () => {
    const ver = latestManifest?.version || String(Date.now());
    const isLocalFile = window.location.protocol === 'file:';
    if (isLocalFile) {
      window.location.href = `${getBaseWebUrl()}?v=${encodeURIComponent(ver)}&t=${Date.now()}`;
    } else {
      const cleanUrl = `${window.location.origin}${window.location.pathname}`;
      window.location.href = `${cleanUrl}?v=${encodeURIComponent(ver)}&t=${Date.now()}`;
    }
  });

  $('btnUpdateDownloadHtml')?.addEventListener('click', () => {
    downloadLatestStandaloneFile();
  });
}
