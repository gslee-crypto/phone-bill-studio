import type { BadgeTheme, PastelColor } from './types';

export const APP_VERSION = 'v261222.3';
export const RELEASE_NOTES = '맞춤 기준표 서식 생성기 추가 및 구버전 HTML 자동 업데이트 이동 안내 지원';
export const WEB_APP_URL = 'https://gslee-crypto.github.io/research-check-phase2/';
export const STANDALONE_FILENAME = '전화요금_스튜디오_단독실행.html';

export const PASTEL_PALETTE: PastelColor[] = [
  { hex: 'E2EFDA', label: '연녹색' },
  { hex: 'DDEBF7', label: '연파랑' },
  { hex: 'FFF2CC', label: '연노랑' },
  { hex: 'FCE4D6', label: '연주황' },
  { hex: 'EAD1DC', label: '연분홍' },
  { hex: 'E8EAF6', label: '연보라' },
  { hex: 'F1F5F9', label: '연회색' }
];

export const EXCEL_THEME_COLORS: string[] = [
  'FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4',
  'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47'
];

export const EXCEL_THIN_BORDER = {
  top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
  left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
  bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
  right: { style: 'thin', color: { argb: 'FFCBD5E1' } }
};

export const EXCEL_HEADER_FILL = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FFE2E8F0' }
};

export const BADGE_THEMES: Record<BadgeTheme, string> = {
  default: 'mt-3 px-2.5 py-1 rounded-lg bg-slate-100 text-xs font-medium text-slate-500 max-w-full truncate',
  indigo: 'mt-3 px-2.5 py-1 rounded-lg bg-indigo-50 text-xs font-semibold text-indigo-700 max-w-full truncate',
  emerald: 'mt-3 px-2.5 py-1 rounded-lg bg-emerald-50 text-xs font-semibold text-emerald-700 max-w-full truncate',
  amber: 'mt-3 px-2.5 py-1 rounded-lg bg-amber-50 text-xs font-semibold text-amber-700 max-w-full truncate'
};

export const DANGER_BTN_CLS =
  'bg-rose-50 text-rose-600 border border-rose-200 hover:bg-rose-600 hover:text-white transition-colors cursor-pointer';
