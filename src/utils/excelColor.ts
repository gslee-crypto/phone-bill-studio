import { EXCEL_THEME_COLORS } from '../constants';
import { sanitizeHex } from './format';

export function applyExcelTint(hex: string, tint: number): string {
  const t = Number(tint);
  if (!Number.isFinite(t) || t === 0) return hex;
  const r = parseInt(hex.slice(0, 2), 16);
  const g = parseInt(hex.slice(2, 4), 16);
  const b = parseInt(hex.slice(4, 6), 16);
  const adjust = (ch: number) => {
    const v = t > 0 ? Math.round(ch + (255 - ch) * t) : Math.round(ch * (1 + t));
    return Math.max(0, Math.min(255, v)).toString(16).padStart(2, '0');
  };
  return (adjust(r) + adjust(g) + adjust(b)).toUpperCase();
}

export function extractCellFillHex(cell: any, fallback = 'E2EFDA'): string {
  try {
    const fill = cell?.fill;
    if (fill && fill.type === 'pattern' && fill.fgColor) {
      if (fill.fgColor.argb) {
        const argb = String(fill.fgColor.argb).toUpperCase();
        if (argb.length === 8) return sanitizeHex(argb.slice(2), fallback);
        if (argb.length === 6) return sanitizeHex(argb, fallback);
      }
      if (fill.fgColor.theme !== undefined) {
        const base = EXCEL_THEME_COLORS[fill.fgColor.theme];
        if (base) return sanitizeHex(applyExcelTint(base, fill.fgColor.tint || 0), fallback);
      }
    }
  } catch {
    // ignore fallback
  }
  return sanitizeHex(fallback);
}

export function colIndexToLetter(colIdx: number): string {
  let s = '';
  let n = colIdx;
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s || '?';
}
