import { DANGER_BTN_CLS } from '../constants';
import { AppState, nextActionLogId } from '../state';
import type { MoMFilter } from '../types';
import { $, showToast, syncMomChipUI } from '../utils/dom';
import { escapeHtml, formatMoney } from '../utils/format';

// [P1 UX] 부서별 직전 배정 계정 기억 (동일 부서 다건 배정 시 클릭 수 약 50% 단축)
const lastAssignedAccByDept = new Map<string, number>();

export function resetExceptionHints(): void {
  lastAssignedAccByDept.clear();
}

export function renderExceptionsTab(): void {
  const c = AppState.computed;
  if (!c) return;
  const activeZeroCount = c.zeroBills.filter(z => !z.isRemoved).length;
  $('countUnregistered').textContent = `${c.unregistered.length}건`;
  $('countDuplicate').textContent = `${c.duplicates.length}건`;
  $('countZeroBill').textContent = `${activeZeroCount}건`;

  if (c.unregistered.length === 0) {
    $('tbodyUnregistered').innerHTML =
      `<tr><td colspan="6" class="px-4 py-6 text-center text-emerald-600 font-medium">미등록 번호가 없습니다. 모두 정상 매칭되었습니다.</td></tr>`;
  } else {
    $('tbodyUnregistered').innerHTML = c.unregistered
      .map((r, idx) => {
        const deptObj = AppState.master?.depts.find(d => d.deptNum === r.deptNum);
        const preferredIdx = lastAssignedAccByDept.get(r.deptNum) ?? 0;
        const options =
          deptObj && deptObj.accounts.length > 0
            ? deptObj.accounts
                .map((a, aIdx) => {
                  const sel = aIdx === preferredIdx ? ' selected' : '';
                  return `<option value="${aIdx}"${sel}>${escapeHtml(a.code)} (${escapeHtml(a.manager)})</option>`;
                })
                .join('')
            : '<option value="">해당 부서 계정 없음</option>';
        return `
          <tr>
            <td class="px-3 py-2 text-center font-semibold">${escapeHtml(r.deptNum)}</td>
            <td class="px-3 py-2">${escapeHtml(r.deptName)}</td>
            <td class="px-3 py-2 text-center">${escapeHtml(r.userName)}</td>
            <td class="px-3 py-2 text-center font-mono font-bold text-rose-600">${escapeHtml(r.phone)}</td>
            <td class="px-3 py-2 text-right font-mono">${formatMoney(r.amount)}</td>
            <td class="px-3 py-2">
              <div class="flex items-center gap-1.5">
                <select id="assignSel_${idx}" class="px-2 py-1 rounded-lg border border-slate-300 text-xs bg-white">${options}</select>
                <button data-assign-idx="${idx}" data-dept="${escapeHtml(r.deptNum)}" data-phone="${escapeHtml(r.phone)}" class="btn-assign-phone px-2.5 py-1 rounded-lg bg-indigo-600 text-white text-xs font-semibold hover:bg-indigo-700 cursor-pointer">배정</button>
              </div>
            </td>
          </tr>`;
      })
      .join('');
  }

  if (AppState.manualAssignLog.length > 0) {
    $('manualAssignHistoryBox').classList.remove('hidden');
    $('manualAssignHistoryList').innerHTML = AppState.manualAssignLog
      .map(
        item => `
        <span class="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-white border border-emerald-200 text-emerald-800">
          <b>${escapeHtml(item.deptNum)}</b> / ${escapeHtml(item.phone)} → ${escapeHtml(item.accRef.code)} (${escapeHtml(item.accRef.manager)})
          <button data-undo-assign="${item.id}" class="btn-undo-assign text-rose-500 hover:text-rose-700 font-bold cursor-pointer">✕ 취소</button>
        </span>`
      )
      .join('');
  } else {
    $('manualAssignHistoryBox').classList.add('hidden');
  }

  if (c.duplicates.length === 0) {
    $('tbodyDuplicate').innerHTML =
      `<tr><td colspan="2" class="px-4 py-6 text-center text-emerald-600 font-medium">중복 등록 또는 중복 청구된 내선번호가 없습니다.</td></tr>`;
  } else {
    $('tbodyDuplicate').innerHTML = c.duplicates
      .map(d => {
        if (d.kind === 'billing') {
          return `
            <tr class="bg-rose-50/40">
              <td class="px-3 py-2 text-center">
                <span class="inline-block px-1.5 py-0.5 rounded bg-rose-100 text-rose-700 text-[10px] font-bold mb-0.5">당월 중복청구</span>
                <div class="font-mono font-bold text-rose-700">${escapeHtml(d.phone)}</div>
              </td>
              <td class="px-3 py-2 space-y-0.5">
                <div class="font-semibold text-rose-700">${escapeHtml(d.deptNum)} 부서에서 ${d.rows.length}건 중복 청구됨</div>
                ${d.rows.map(r => `<div class="text-slate-600">${escapeHtml(r.userName || '-')} · ${formatMoney(r.amount)}원</div>`).join('')}
              </td>
            </tr>`;
        }
        return `
          <tr>
            <td class="px-3 py-2 text-center">
              <span class="inline-block px-1.5 py-0.5 rounded bg-amber-100 text-amber-700 text-[10px] font-bold mb-0.5">기준표 중복</span>
              <div class="font-mono font-bold text-amber-700">${escapeHtml(d.phone)}</div>
            </td>
            <td class="px-3 py-2 space-y-0.5">
              ${d.occs.map(o => `<div>${escapeHtml(o.deptNum)} ${escapeHtml(o.deptName)} · <b>${escapeHtml(o.code)}</b> (${escapeHtml(o.manager)})</div>`).join('')}
            </td>
          </tr>`;
      })
      .join('');
  }

  if (c.zeroBills.length === 0) {
    const msg = AppState.current
      ? `<span class="text-emerald-600 font-medium">0원/미청구 번호가 없습니다.</span>`
      : `<span class="text-slate-400">당월 요금 파일 업로드 시 자동 진단됩니다.</span>`;
    $('tbodyZeroBill').innerHTML = `<tr><td colspan="4" class="px-4 py-6 text-center">${msg}</td></tr>`;
  } else {
    $('tbodyZeroBill').innerHTML = c.zeroBills
      .map(z => {
        const typeBadge =
          z.kind === 'zero_amount'
            ? '<span class="px-1.5 py-0.5 rounded bg-amber-100 text-amber-700 text-[10px] font-bold">0원 청구</span>'
            : '<span class="px-1.5 py-0.5 rounded bg-slate-200 text-slate-700 text-[10px] font-bold">미청구</span>';
        const btnAttr = z.isRemoved
          ? `data-restore-rem="${z.remLogId}"`
          : `data-rem-didx="${z.dIdx}" data-rem-aidx="${z.aIdx}" data-rem-phone="${escapeHtml(z.phone)}" data-rem-kind="${escapeHtml(z.kind)}"`;
        return `
          <tr class="${z.isRemoved ? 'bg-slate-100 line-through text-slate-400' : ''}">
            <td class="px-3 py-2 text-center">${typeBadge}</td>
            <td class="px-3 py-2 text-center">${escapeHtml(z.deptNum)} · ${escapeHtml(z.code)}</td>
            <td class="px-3 py-2 text-center font-mono">${escapeHtml(z.phone)}</td>
            <td class="px-3 py-2 text-center">
              <button ${btnAttr} class="btn-toggle-remove px-2 py-0.5 rounded text-[11px] font-semibold ${z.isRemoved ? 'bg-slate-300 text-slate-700 cursor-pointer' : DANGER_BTN_CLS}">
                ${z.isRemoved ? '제외 취소' : '기준표 제외'}
              </button>
            </td>
          </tr>`;
      })
      .join('');
  }

  const f = AppState.momFilter;
  const momList = c.momEvents.filter(e => f === 'all' || e.type === f);
  if (!AppState.prev) {
    $('tbodyMoM').innerHTML =
      `<tr><td colspan="8" class="px-4 py-6 text-center text-slate-400">전월 전화요금 파일을 올리면 신규 발급·제외 번호·요금 급증을 자동 탐지합니다.</td></tr>`;
  } else if (momList.length === 0) {
    $('tbodyMoM').innerHTML =
      `<tr><td colspan="8" class="px-4 py-6 text-center text-emerald-600 font-medium">해당 조건의 전월 대비 변동 내역이 없습니다.</td></tr>`;
  } else {
    const badgeMap: Record<string, string> = {
      new: '<span class="px-2 py-0.5 rounded-full text-[11px] font-semibold bg-indigo-100 text-indigo-700">신규 발급</span>',
      removed: '<span class="px-2 py-0.5 rounded-full text-[11px] font-semibold bg-slate-200 text-slate-700">제외(빠짐)</span>',
      surge: '<span class="px-2 py-0.5 rounded-full text-[11px] font-semibold bg-rose-100 text-rose-700">요금 급증</span>'
    };
    $('tbodyMoM').innerHTML = momList
      .map(e => {
        const isRem = Boolean(e.remLogId);
        const diffSign = e.diff > 0 ? '+' : '';
        const diffCls = e.diff > 0 ? 'text-rose-600' : e.diff < 0 ? 'text-slate-500' : 'text-slate-600';
        const rateTxt = e.rate !== null ? ` (${e.rate > 0 ? '+' : ''}${e.rate}%)` : '';
        let actionHtml = '<span class="text-[11px] text-slate-400">-</span>';
        if (e.type === 'removed' && (isRem || (e.dIdx !== undefined && e.dIdx >= 0))) {
          const btnAttr = isRem
            ? `data-restore-rem="${e.remLogId}"`
            : `data-rem-didx="${e.dIdx}" data-rem-aidx="${e.aIdx}" data-rem-phone="${escapeHtml(e.phone)}" data-rem-kind="unbilled"`;
          actionHtml = `<button ${btnAttr} class="btn-toggle-remove px-2 py-0.5 rounded text-[11px] font-semibold ${isRem ? 'bg-slate-300 text-slate-700 cursor-pointer' : DANGER_BTN_CLS}">${isRem ? '제외 취소' : '기준표 제외'}</button>`;
        } else if (e.type === 'new') {
          actionHtml = '<span class="text-[11px] text-indigo-600 font-medium">미등록 시 상단 배정</span>';
        }
        return `
          <tr class="${isRem ? 'bg-slate-100 line-through text-slate-400' : ''}">
            <td class="px-3 py-2 text-center">${badgeMap[e.type] || ''}</td>
            <td class="px-3 py-2 text-center">${escapeHtml(e.deptNum)} ${escapeHtml(e.deptName)}</td>
            <td class="px-3 py-2 text-center">${escapeHtml(e.userName || '-')}</td>
            <td class="px-3 py-2 text-center font-mono font-semibold">${escapeHtml(e.phone)}</td>
            <td class="px-3 py-2 text-right font-mono">${formatMoney(e.prevAmount)}</td>
            <td class="px-3 py-2 text-right font-mono font-semibold">${formatMoney(e.currAmount)}</td>
            <td class="px-3 py-2 text-right font-mono font-semibold ${diffCls}">${diffSign}${formatMoney(e.diff)}${rateTxt}</td>
            <td class="px-3 py-2 text-center">${actionHtml}</td>
          </tr>`;
      })
      .join('');
  }
}

export function bindExceptionsTabEvents(onRecompute: () => void): void {
  $('panel-exceptions').addEventListener('click', e => {
    const target = e.target as HTMLElement;

    const exToggle = target.closest<HTMLElement>('.btn-toggle-ex-sec');
    if (exToggle) {
      const sec = exToggle.dataset.exSec || '';
      const bodyEl = $(`exBody-${sec}`);
      if (bodyEl) {
        const willCollapse = !AppState.collapsedExceptionSections.has(sec);
        if (willCollapse) AppState.collapsedExceptionSections.add(sec);
        else AppState.collapsedExceptionSections.delete(sec);
        bodyEl.classList.toggle('hidden', willCollapse);
        exToggle.textContent = willCollapse ? '▸' : '▾';
      }
      return;
    }

    const momChip = target.closest<HTMLElement>('.mom-chip');
    if (momChip) {
      AppState.momFilter = (momChip.dataset.mom as MoMFilter) || 'all';
      syncMomChipUI($('panel-exceptions'), AppState.momFilter);
      renderExceptionsTab();
      return;
    }

    const assignBtn = target.closest<HTMLElement>('.btn-assign-phone');
    if (assignBtn) {
      const idx = assignBtn.dataset.assignIdx || '';
      const deptNum = assignBtn.dataset.dept || '';
      const phone = assignBtn.dataset.phone || '';
      const sel = $<HTMLSelectElement>(`assignSel_${idx}`);
      const aIdxStr = sel ? sel.value : '';
      if (aIdxStr === '') {
        showToast('배정할 계정을 선택해 주세요.', 'warning');
        return;
      }
      const aIdxNum = Number(aIdxStr);
      const deptObj = AppState.master?.depts.find(d => d.deptNum === deptNum);
      const accObj = deptObj?.accounts[aIdxNum];
      if (!accObj) return;
      lastAssignedAccByDept.set(deptNum, aIdxNum);
      if (!accObj.phones.includes(phone)) accObj.phones.push(phone);
      AppState.manualAssignLog.push({ id: nextActionLogId(), deptNum, accRef: accObj, phone });
      onRecompute();
      showToast(`${phone} 번호를 ${accObj.code}(${accObj.manager}) 계정에 배정했습니다.`, 'success');
      return;
    }

    const undoBtn = target.closest<HTMLElement>('.btn-undo-assign');
    if (undoBtn) {
      const logId = Number(undoBtn.dataset.undoAssign);
      const logIdx = AppState.manualAssignLog.findIndex(x => x.id === logId);
      if (logIdx !== -1) {
        const [entry] = AppState.manualAssignLog.splice(logIdx, 1);
        const pIdx = entry.accRef.phones.indexOf(entry.phone);
        if (pIdx !== -1) entry.accRef.phones.splice(pIdx, 1);
        onRecompute();
        showToast(`${entry.phone} 배정을 취소했습니다.`, 'info');
      }
      return;
    }

    const remBtn = target.closest<HTMLElement>('.btn-toggle-remove');
    if (remBtn) {
      if (remBtn.dataset.restoreRem) {
        const logId = Number(remBtn.dataset.restoreRem);
        const logIdx = AppState.removedLog.findIndex(x => x.id === logId);
        if (logIdx !== -1) {
          const [entry] = AppState.removedLog.splice(logIdx, 1);
          if (!entry.accRef.phones.includes(entry.phone)) entry.accRef.phones.push(entry.phone);
          onRecompute();
          showToast(`${entry.phone} 번호를 기준표에 복원했습니다.`, 'info');
        }
      } else if (remBtn.dataset.remPhone) {
        const dIdx = Number(remBtn.dataset.remDidx);
        const aIdx = Number(remBtn.dataset.remAidx);
        const phone = remBtn.dataset.remPhone;
        const kind = (remBtn.dataset.remKind as 'unbilled' | 'zero_amount') || 'unbilled';
        const dept = AppState.master?.depts[dIdx];
        const acc = dept?.accounts[aIdx];
        if (dept && acc) {
          const pIdx = acc.phones.indexOf(phone);
          if (pIdx !== -1) acc.phones.splice(pIdx, 1);
          AppState.removedLog.push({
            id: nextActionLogId(),
            deptNum: dept.deptNum,
            deptName: dept.deptName,
            accRef: acc,
            phone,
            kind
          });
          onRecompute();
          showToast(`${phone} 번호를 기준표에서 제외했습니다.`, 'info');
        }
      }
    }
  });
}
