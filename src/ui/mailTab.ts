import { AppState } from '../state';
import type { SummaryAccountRow } from '../types';
import { $, showToast } from '../utils/dom';
import { escapeHtml, formatMoney, getTodayStamp } from '../utils/format';

interface ManagerMailGroup {
  manager: string;
  items: SummaryAccountRow[];
  total: number;
  lines: number;
}

function buildManagerMailGroups(): ManagerMailGroup[] {
  const map = new Map<string, ManagerMailGroup>();
  for (const r of AppState.computed?.summaryRows || []) {
    const mgr = r.manager || '미지정';
    if (!map.has(mgr)) map.set(mgr, { manager: mgr, items: [], total: 0, lines: 0 });
    const g = map.get(mgr)!;
    g.items.push(r);
    g.total += r.total;
    g.lines += r.count;
  }
  return Array.from(map.values());
}

function formatMailText(group: ManagerMailGroup): string {
  const title = AppState.current?.titleText || `전화요금 정산 (${getTodayStamp()})`;
  const lines = [
    `[${title}] 계정책임자별 전화요금 안내`,
    `안녕하세요, ${group.manager} 책임자님.`,
    `당월 담당 집행계정별 전화요금 내역을 안내드립니다.`,
    ``
  ];
  for (const it of group.items) {
    lines.push(`- ${it.deptName}(${it.deptNum}) | ${it.code} : ${formatMoney(it.total)}원 (${it.count}회선)`);
  }
  lines.push(``, `▶ 합계: ${formatMoney(group.total)}원 (총 ${group.lines}회선)`);
  return lines.join('\n');
}

function copyTextSafe(text: string): boolean {
  const ta = document.createElement('textarea');
  ta.value = text;
  ta.style.position = 'fixed';
  ta.style.opacity = '0';
  document.body.appendChild(ta);
  ta.select();
  let ok = false;
  try {
    ok = document.execCommand('copy');
  } catch {
    ok = false;
  }
  ta.remove();
  return ok;
}

// [P3 UX] 복사 완료 시 버튼에 1.5초간 '복사됨 ✓' 초록색 피드백 표시
function flashCopiedFeedback(btn: HTMLElement, defaultText: string, copiedCls: string): void {
  const origClass = btn.className;
  btn.textContent = '복사됨 ✓';
  btn.className = copiedCls;
  setTimeout(() => {
    btn.textContent = defaultText;
    btn.className = origClass;
  }, 1500);
}

export function renderMailTab(): void {
  const groups = buildManagerMailGroups();
  const allCollapsed = groups.length > 0 && groups.every(g => AppState.collapsedMailManagers.has(g.manager));
  const toggleBtn = $('btnToggleAllMailCards');
  if (toggleBtn) toggleBtn.textContent = allCollapsed ? '본문 모두 펼치기' : '본문 모두 접기';

  if (groups.length === 0) {
    $('mailCardsContainer').innerHTML =
      `<div class="col-span-full py-10 text-center text-sm text-slate-400">기준표와 당월 요금 데이터를 올리면 책임자별 메일 안내 문구가 생성됩니다.</div>`;
    return;
  }

  $('mailCardsContainer').innerHTML = groups
    .map((g, idx) => {
      const txt = formatMailText(g);
      const isCollapsed = AppState.collapsedMailManagers.has(g.manager);
      return `
        <div class="border border-slate-200 rounded-xl p-4 bg-slate-50/50 space-y-2.5 flex flex-col justify-between">
          <div class="flex items-center justify-between gap-2">
            <div class="flex items-center gap-2 min-w-0">
              <button data-toggle-mail="${escapeHtml(g.manager)}" type="button" class="btn-toggle-mail-card w-6 h-6 rounded-lg bg-white border border-slate-200 hover:bg-slate-100 text-slate-600 text-xs flex items-center justify-center shrink-0 cursor-pointer" title="${isCollapsed ? '본문 펼치기' : '본문 접기'}">${isCollapsed ? '▸' : '▾'}</button>
              <div class="truncate">
                <div class="text-sm font-bold text-slate-900 truncate">${escapeHtml(g.manager)} 책임자</div>
                <div class="text-xs text-slate-500">${g.items.length}개 계정 · ${g.lines}회선 · <b class="text-indigo-700">${formatMoney(g.total)}원</b></div>
              </div>
            </div>
            <button data-copy-mail="${idx}" type="button" class="btn-copy-mail px-3 py-1.5 rounded-lg bg-white border border-slate-300 hover:bg-indigo-50 hover:border-indigo-300 text-xs font-semibold text-slate-700 shrink-0 cursor-pointer transition-colors">
              복사
            </button>
          </div>
          ${isCollapsed ? '' : `<pre class="text-xs bg-white border border-slate-200 rounded-lg p-3 whitespace-pre-wrap font-sans text-slate-700 leading-relaxed">${escapeHtml(txt)}</pre>`}
        </div>`;
    })
    .join('');
}

export function bindMailTabEvents(): void {
  $('btnToggleAllMailCards').addEventListener('click', () => {
    const groups = buildManagerMailGroups();
    if (!groups.length) return;
    const allCollapsed = groups.every(g => AppState.collapsedMailManagers.has(g.manager));
    if (allCollapsed) AppState.collapsedMailManagers.clear();
    else groups.forEach(g => AppState.collapsedMailManagers.add(g.manager));
    renderMailTab();
  });

  $('btnCopyAllMail').addEventListener('click', e => {
    const groups = buildManagerMailGroups();
    if (!groups.length) return;
    const allText = groups.map(formatMailText).join('\n\n------------------------------\n\n');
    if (copyTextSafe(allText)) {
      flashCopiedFeedback(
        e.currentTarget as HTMLElement,
        '전체 책임자 요약 복사',
        'px-3.5 py-1.5 rounded-xl text-xs font-semibold bg-emerald-600 text-white cursor-pointer transition-colors'
      );
      showToast('전체 책임자 요약 문구를 복사했습니다.', 'success');
    } else {
      showToast('복사에 실패했습니다. 텍스트를 직접 선택해 복사해 주세요.', 'warning');
    }
  });

  $('mailCardsContainer').addEventListener('click', e => {
    const target = e.target as HTMLElement;
    const toggleBtn = target.closest<HTMLElement>('.btn-toggle-mail-card');
    if (toggleBtn) {
      const mgr = toggleBtn.dataset.toggleMail || '';
      if (AppState.collapsedMailManagers.has(mgr)) AppState.collapsedMailManagers.delete(mgr);
      else AppState.collapsedMailManagers.add(mgr);
      renderMailTab();
      return;
    }

    const btn = target.closest<HTMLElement>('.btn-copy-mail');
    if (!btn) return;
    const groups = buildManagerMailGroups();
    const g = groups[Number(btn.dataset.copyMail)];
    if (!g) return;
    if (copyTextSafe(formatMailText(g))) {
      flashCopiedFeedback(
        btn,
        '복사',
        'btn-copy-mail px-3 py-1.5 rounded-lg bg-emerald-50 border border-emerald-300 text-xs font-bold text-emerald-700 shrink-0 cursor-pointer transition-colors'
      );
      showToast(`${g.manager} 책임자 안내 문구를 복사했습니다.`, 'success');
    } else {
      showToast('복사에 실패했습니다. 텍스트를 직접 선택해 복사해 주세요.', 'warning');
    }
  });
}
