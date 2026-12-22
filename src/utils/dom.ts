import { BADGE_THEMES } from '../constants';
import type { BadgeTheme } from '../types';

export function $<T extends HTMLElement = HTMLElement>(id: string): T {
  return document.getElementById(id) as T;
}

export function showToast(msg: string, type: 'success' | 'error' | 'warning' | 'info' = 'info'): void {
  const colors: Record<string, string> = {
    success: 'bg-emerald-600 text-white',
    error: 'bg-rose-600 text-white',
    warning: 'bg-amber-500 text-white',
    info: 'bg-slate-800 text-white'
  };
  const container = $('toastContainer');
  if (!container) return;
  const el = document.createElement('div');
  el.className = `pointer-events-auto px-4 py-2.5 rounded-xl shadow-lg text-xs font-semibold transition-all duration-300 ${colors[type] || colors.info}`;
  el.textContent = msg;
  container.appendChild(el);
  setTimeout(() => {
    el.style.opacity = '0';
    el.style.transform = 'translateY(6px)';
    setTimeout(() => el.remove(), 300);
  }, 3200);
}

export function ensureExcelJS(): boolean {
  if (typeof globalThis.ExcelJS === 'undefined') {
    showToast('ExcelJS 라이브러리가 로드되지 않았습니다. 인터넷 연결을 확인해 주세요.', 'error');
    return false;
  }
  return true;
}

export function setFileBadge(elOrId: string | HTMLElement | null, text: string, theme: BadgeTheme = 'default'): void {
  const el = typeof elOrId === 'string' ? $(elOrId) : elOrId;
  if (!el) return;
  el.textContent = text;
  el.className = BADGE_THEMES[theme] || BADGE_THEMES.default;
}

export function syncMomChipUI(root: ParentNode, activeVal: string): void {
  root.querySelectorAll<HTMLElement>('.mom-chip').forEach(ch => {
    const on = ch.dataset.mom === activeVal;
    ch.className = on
      ? 'mom-chip px-2.5 py-1 rounded-lg text-xs font-semibold bg-indigo-600 text-white cursor-pointer'
      : 'mom-chip px-2.5 py-1 rounded-lg text-xs font-semibold bg-slate-100 text-slate-600 hover:bg-slate-200 cursor-pointer';
  });
}

export function debounce<T extends (...args: any[]) => void>(fn: T, delay = 150): (...args: Parameters<T>) => void {
  let timer: ReturnType<typeof setTimeout> | null = null;
  return (...args: Parameters<T>) => {
    if (timer) clearTimeout(timer);
    timer = setTimeout(() => fn(...args), delay);
  };
}

export function triggerDownload(blob: Blob, fileName: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
