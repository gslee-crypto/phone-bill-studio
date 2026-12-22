export function escapeHtml(str: unknown): string {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

export function getTodayStamp(): string {
  const d = new Date();
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return `${y}${m}${day}`;
}

export function formatMoney(n: number | null | undefined): string {
  return Number(n || 0).toLocaleString('ko-KR');
}

export function sanitizeHex(hex: unknown, fallback = 'E2EFDA'): string {
  const cleaned = String(hex || '').replace('#', '').trim().toUpperCase();
  return /^[0-9A-F]{6}$/.test(cleaned) ? cleaned : fallback;
}

export function normalizeStr(v: unknown): string {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) {
    const y = v.getFullYear();
    const m = String(v.getMonth() + 1).padStart(2, '0');
    const d = String(v.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }
  if (typeof v === 'object') {
    const obj = v as Record<string, any>;
    if (obj.error) return '';
    if (Array.isArray(obj.richText)) {
      return obj.richText.map((t: any) => t.text || '').join('').trim();
    }
    if (obj.hyperlink !== undefined) {
      return normalizeStr(obj.text ?? obj.hyperlink);
    }
    if (obj.result !== undefined) {
      return normalizeStr(obj.result);
    }
    return '';
  }
  return String(v).trim();
}

export function normalizePhone(v: unknown): string {
  const raw = normalizeStr(v).replace(/\s+/g, '');
  if (!raw) return '';
  if (/^\d{1,4}$/.test(raw)) return raw.padStart(4, '0');
  if (/^\d+-\d+(-\d+)?$/.test(raw)) {
    const lastPart = raw.split('-').pop() || '';
    if (/^\d{1,4}$/.test(lastPart)) return lastPart.padStart(4, '0');
  }
  return raw;
}

export function parseNum(v: unknown): number {
  const s = normalizeStr(v).replace(/,/g, '');
  if (!s) return 0;
  const n = Number(s);
  return Number.isFinite(n) ? n : 0;
}
