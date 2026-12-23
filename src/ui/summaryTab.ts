import { AppState } from '../state';
import { $ } from '../utils/dom';
import { escapeHtml, formatMoney, sanitizeHex } from '../utils/format';

let mismatchCycleIdx = 0;

export function renderSummaryTab(): void {
  const c = AppState.computed;
  if (!c) return;

  const validDepts = c.byDeptList.filter(d => d.summaryRows.length > 0);
  const allCollapsed = validDepts.length > 0 && validDepts.every(d => AppState.collapsedSummaryDepts.has(d.deptNum));
  const toggleAllBtn = $('btnToggleAllSummaryDepts');
  if (toggleAllBtn) {
    toggleAllBtn.textContent = allCollapsed ? '모두 펼치기' : '모두 접기';
  }

  // [P2 UX] 불일치 부서 바로가기 배지 갱신
  const mismatchedDepts = validDepts.filter(d => d.status === '불일치');
  const mismatchWrap = $('summaryMismatchBadgeWrap');
  if (mismatchWrap) {
    if (mismatchedDepts.length > 0) {
      mismatchWrap.innerHTML = `<button id="btnJumpMismatchDept" type="button" class="px-2.5 py-1 rounded-xl text-xs font-bold bg-rose-100 text-rose-700 border border-rose-200 hover:bg-rose-200 transition-colors cursor-pointer" title="클릭하면 불일치 부서로 바로 스크롤합니다">⚠ 불일치 ${mismatchedDepts.length}개 부서 바로가기 ↓</button>`;
      mismatchWrap.classList.remove('hidden');
    } else {
      mismatchWrap.innerHTML = '';
      mismatchWrap.classList.add('hidden');
      mismatchCycleIdx = 0;
    }
  }

  if (!c.byDeptList.length) {
    $('tbodySummary').innerHTML =
      `<tr><td colspan="8" class="px-4 py-10 text-center text-slate-400">기준표 파일(.xlsx 또는 .json)을 업로드하면 부서별 집행계정 요약이 표시됩니다.</td></tr>`;
    return;
  }

  let html = '';
  for (const deptObj of c.byDeptList) {
    const rows = deptObj.summaryRows;
    if (rows.length === 0) continue;
    const isCollapsed = AppState.collapsedSummaryDepts.has(deptObj.deptNum);
    const badgeCls =
      deptObj.status === '일치'
        ? 'bg-emerald-100 text-emerald-700'
        : deptObj.status === '불일치'
          ? 'bg-rose-100 text-rose-700'
          : 'bg-slate-100 text-slate-500';
    const refHint =
      deptObj.status === '불일치' && deptObj.refTotal !== null
        ? `<div class="text-[10px] text-rose-500 mt-0.5">기준: ${formatMoney(deptObj.refTotal)} (${deptObj.refCount}건)</div>`
        : '';
    const toggleBtn = `<button type="button" data-summary-dept="${escapeHtml(deptObj.deptNum)}" class="btn-toggle-summary-dept inline-flex items-center justify-center w-5 h-5 mr-1 rounded hover:bg-slate-200 text-slate-500 text-[11px] cursor-pointer" title="${isCollapsed ? '펼치기' : '접기'}">${isCollapsed ? '▸' : '▾'}</button>`;
    const rowAttr = `data-summary-row-dept="${escapeHtml(deptObj.deptNum)}"`;

    if (isCollapsed) {
      html += `
        <tr ${rowAttr} class="border-t-2 border-slate-200 bg-slate-50/70">
          <td class="px-3 py-2.5 text-center font-bold border-r border-slate-100 whitespace-nowrap">${toggleBtn}${escapeHtml(deptObj.deptNum)}</td>
          <td class="px-3 py-2.5 font-semibold border-r border-slate-100">${escapeHtml(deptObj.deptName)}</td>
          <td colspan="2" class="px-3 py-2 text-center text-xs text-slate-500">${rows.length}개 계정 접힘 (클릭하여 펼치기)</td>
          <td class="px-3 py-2 text-right font-mono font-semibold text-slate-700">${deptObj.groupLines}</td>
          <td class="px-3 py-2 text-right font-mono text-slate-400">-</td>
          <td class="px-3 py-2.5 text-right font-mono font-bold border-l border-slate-100">${formatMoney(deptObj.groupTotal)}</td>
          <td class="px-3 py-2.5 text-center border-l border-slate-100">
            <span class="px-2 py-0.5 rounded-full text-[11px] font-bold ${badgeCls}">${escapeHtml(deptObj.status)}</span>
            ${refHint}
          </td>
        </tr>`;
      continue;
    }

    rows.forEach((r, idx) => {
      const isFirst = idx === 0;
      const borderTop = isFirst ? 'border-t-2 border-slate-200' : '';
      html += `<tr ${isFirst ? rowAttr : ''} class="${borderTop}">`;
      if (isFirst) {
        html += `
          <td rowspan="${rows.length}" class="px-3 py-2.5 text-center font-bold bg-slate-50/70 align-middle border-r border-slate-100 whitespace-nowrap">${toggleBtn}${escapeHtml(deptObj.deptNum)}</td>
          <td rowspan="${rows.length}" class="px-3 py-2.5 font-semibold bg-slate-50/70 align-middle border-r border-slate-100">${escapeHtml(deptObj.deptName)}</td>
        `;
      }
      html += `
        <td class="px-3 py-2 text-center font-mono font-semibold" style="background-color:#${escapeHtml(sanitizeHex(r.colorHex))}">${escapeHtml(r.code)}</td>
        <td class="px-3 py-2 text-center" style="background-color:#${escapeHtml(sanitizeHex(r.colorHex))}">${escapeHtml(r.manager)}</td>
        <td class="px-3 py-2 text-right font-mono">${r.count}</td>
        <td class="px-3 py-2 text-right font-mono font-semibold">${formatMoney(r.total)}</td>
      `;
      if (isFirst) {
        html += `
          <td rowspan="${rows.length}" class="px-3 py-2.5 text-right font-mono font-bold bg-slate-50/70 align-middle border-l border-slate-100">${formatMoney(deptObj.groupTotal)}</td>
          <td rowspan="${rows.length}" class="px-3 py-2.5 text-center bg-slate-50/70 align-middle border-l border-slate-100">
            <span class="px-2 py-0.5 rounded-full text-[11px] font-bold ${badgeCls}">${escapeHtml(deptObj.status)}</span>
            ${refHint}
          </td>
        `;
      }
      html += `</tr>`;
    });
  }

  html += `
    <tr class="bg-slate-900 text-white font-bold">
      <td colspan="4" class="px-3 py-2.5 text-center">총 합계</td>
      <td class="px-3 py-2.5 text-right font-mono">${c.totalLines}</td>
      <td class="px-3 py-2.5 text-right font-mono">${formatMoney(c.totalAmount)}</td>
      <td class="px-3 py-2.5 text-right font-mono">${formatMoney(c.totalAmount)}</td>
      <td class="px-3 py-2.5 text-center text-xs">${c.totalDeptCount}개 부서</td>
    </tr>
  `;
  $('tbodySummary').innerHTML = html;
}

export function bindSummaryTabEvents(): void {
  $('btnToggleAllSummaryDepts').addEventListener('click', () => {
    const validDepts = (AppState.computed?.byDeptList || []).filter(d => d.summaryRows.length > 0);
    if (!validDepts.length) return;
    const allCollapsed = validDepts.every(d => AppState.collapsedSummaryDepts.has(d.deptNum));
    if (allCollapsed) AppState.collapsedSummaryDepts.clear();
    else validDepts.forEach(d => AppState.collapsedSummaryDepts.add(d.deptNum));
    renderSummaryTab();
  });

  $('summaryMismatchBadgeWrap')?.addEventListener('click', e => {
    if (!(e.target as HTMLElement).closest('#btnJumpMismatchDept')) return;
    const mismatched = (AppState.computed?.byDeptList || []).filter(
      d => d.summaryRows.length > 0 && d.status === '불일치'
    );
    if (!mismatched.length) return;
    const targetDept = mismatched[mismatchCycleIdx % mismatched.length];
    mismatchCycleIdx = (mismatchCycleIdx + 1) % mismatched.length;

    const targetRow = $('tbodySummary').querySelector<HTMLElement>(
      `tr[data-summary-row-dept="${CSS.escape(targetDept.deptNum)}"]`
    );
    if (targetRow) {
      targetRow.scrollIntoView({ behavior: 'smooth', block: 'center' });
      targetRow.classList.add('ring-2', 'ring-rose-500');
      setTimeout(() => targetRow.classList.remove('ring-2', 'ring-rose-500'), 1400);
    }
  });

  $('tbodySummary').addEventListener('click', e => {
    const btn = (e.target as HTMLElement).closest<HTMLElement>('.btn-toggle-summary-dept');
    if (!btn) return;
    const dn = btn.dataset.summaryDept || '';
    if (AppState.collapsedSummaryDepts.has(dn)) AppState.collapsedSummaryDepts.delete(dn);
    else AppState.collapsedSummaryDepts.add(dn);
    renderSummaryTab();
  });
}
