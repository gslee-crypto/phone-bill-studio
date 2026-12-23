import { DANGER_BTN_CLS } from '../constants';
import { AppState, nextManualRowId } from '../state';
import { $, debounce, setFileBadge, showToast } from '../utils/dom';
import { escapeHtml, formatMoney, getTodayStamp, normalizePhone, normalizeStr, parseNum, sanitizeHex } from '../utils/format';

const CHUNK_SIZE = 300;
let currentVisibleLimit = CHUNK_SIZE;

export function resetDetailVisibleLimit(): void {
  currentVisibleLimit = CHUNK_SIZE;
  $('btnClearDetailSearch')?.classList.add('hidden');
}

export function renderDetailTab(): void {
  const c = AppState.computed;
  if (!c) return;
  const q = AppState.detailSearch.toLowerCase();
  const deptF = AppState.detailDeptFilter;

  $('btnClearDetailSearch')?.classList.toggle('hidden', !AppState.detailSearch);

  const list = c.classifiedDetails.filter(r => {
    if (deptF && r.deptNum !== deptF) return false;
    if (!q) return true;
    return (
      r.deptNum.toLowerCase().includes(q) ||
      r.deptName.toLowerCase().includes(q) ||
      r.userName.toLowerCase().includes(q) ||
      r.phone.toLowerCase().includes(q) ||
      r.accountCode.toLowerCase().includes(q) ||
      r.manager.toLowerCase().includes(q)
    );
  });

  if (list.length === 0) {
    $('tbodyDetail').innerHTML =
      `<tr><td colspan="8" class="px-4 py-10 text-center text-slate-400">표시할 전화요금 상세 내역이 없습니다.</td></tr>`;
    return;
  }

  const slice = list.slice(0, currentVisibleLimit);
  const remaining = list.length - slice.length;

  let html = slice
    .map(r => {
      const bg = sanitizeHex(r.colorHex, 'FFFFFF');
      const manualBadge = r.isManual
        ? `<span class="ml-1 px-1.5 py-0.5 rounded bg-indigo-100 text-indigo-700 text-[10px] font-bold">수동</span>`
        : '';
      const actionCell = r.isManual
        ? `<button data-del-manual-row="${escapeHtml(r.id)}" class="btn-del-manual-row px-2 py-0.5 rounded text-[11px] font-semibold ${DANGER_BTN_CLS}">삭제</button>`
        : `<span class="text-[11px] text-slate-400">원본</span>`;
      return `
        <tr style="background-color:#${escapeHtml(bg)}">
          <td class="px-3 py-2 text-center font-semibold">${escapeHtml(r.deptNum)}</td>
          <td class="px-3 py-2">${escapeHtml(r.deptName)}</td>
          <td class="px-3 py-2 text-center">${escapeHtml(r.userName)}${manualBadge}</td>
          <td class="px-3 py-2 text-center font-mono font-semibold">${escapeHtml(r.phone)}</td>
          <td class="px-3 py-2 text-right font-mono font-semibold">${formatMoney(r.amount)}</td>
          <td class="px-3 py-2 text-center font-mono font-bold ${r.matched ? 'text-slate-800' : 'text-rose-600'}">${escapeHtml(r.accountCode)}</td>
          <td class="px-3 py-2 text-center">${escapeHtml(r.manager)}</td>
          <td class="px-3 py-2 text-center">${actionCell}</td>
        </tr>`;
    })
    .join('');

  if (remaining > 0) {
    html += `
      <tr>
        <td colspan="8" class="px-4 py-3 text-center bg-slate-50">
          <button type="button" id="btnLoadMoreDetail" class="px-4 py-1.5 rounded-xl bg-white border border-slate-300 hover:bg-indigo-50 hover:border-indigo-300 text-xs font-semibold text-indigo-700 transition-colors cursor-pointer">
            + ${remaining}건 더 보기 (현재 ${slice.length} / 전체 ${list.length}건)
          </button>
        </td>
      </tr>`;
  }

  $('tbodyDetail').innerHTML = html;
}

export function bindDetailTabEvents(onRecompute: () => void): void {
  $<HTMLSelectElement>('detailDeptFilter').addEventListener('change', e => {
    AppState.detailDeptFilter = (e.target as HTMLSelectElement).value;
    currentVisibleLimit = CHUNK_SIZE;
    AppState.dirtyTabs.add('detail');
    renderDetailTab();
  });

  const searchInput = $<HTMLInputElement>('detailSearchInput');
  searchInput.addEventListener(
    'input',
    debounce((e: Event) => {
      AppState.detailSearch = (e.target as HTMLInputElement).value.trim();
      currentVisibleLimit = CHUNK_SIZE;
      AppState.dirtyTabs.add('detail');
      renderDetailTab();
    }, 150)
  );

  // [P3 UX] 검색어 1클릭 초기화 버튼
  $('btnClearDetailSearch')?.addEventListener('click', () => {
    searchInput.value = '';
    AppState.detailSearch = '';
    currentVisibleLimit = CHUNK_SIZE;
    AppState.dirtyTabs.add('detail');
    renderDetailTab();
    searchInput.focus();
  });

  $('btnToggleAddRow').addEventListener('click', () => {
    $('addDetailRowForm').classList.toggle('hidden');
  });
  $('btnCancelAddRow').addEventListener('click', () => {
    $('addDetailRowForm').classList.add('hidden');
  });

  $<HTMLInputElement>('addDeptNum').addEventListener('change', e => {
    const dn = normalizeStr((e.target as HTMLInputElement).value);
    const found = AppState.master?.depts.find(d => d.deptNum === dn);
    const nameEl = $<HTMLInputElement>('addDeptName');
    if (found && !nameEl.value) nameEl.value = found.deptName;
  });

  $('btnConfirmAddRow').addEventListener('click', () => {
    const deptNum = normalizeStr($<HTMLInputElement>('addDeptNum').value);
    const deptName = normalizeStr($<HTMLInputElement>('addDeptName').value);
    const userName = normalizeStr($<HTMLInputElement>('addUserName').value);
    const phone = normalizePhone($<HTMLInputElement>('addPhone').value);
    const amount = parseNum($<HTMLInputElement>('addAmount').value);
    const syncDept = $<HTMLInputElement>('addSyncDeptTotal').checked;

    if (!deptNum || !phone) {
      showToast('부서번호와 내선번호는 필수입니다.', 'warning');
      return;
    }

    if (AppState.master && !AppState.master.depts.some(d => d.deptNum === deptNum)) {
      AppState.master.depts.push({
        deptNum,
        deptName: deptName || `부서 ${deptNum}`,
        accounts: []
      });
      showToast(`기준표에 없던 부서(${deptNum})를 자동 추가했습니다. [기준표 편집]에서 계정을 등록하세요.`, 'warning');
    }

    if (!AppState.current) {
      AppState.current = {
        fileName: `직접입력_전화요금_${getTodayStamp()}.xlsx`,
        metaInfo: '직접 입력',
        titleText: `전화요금 정산 (${getTodayStamp()})`,
        detailRows: [],
        deptSummaryMap: new Map()
      };
    }

    const masterDept = AppState.master?.depts.find(d => d.deptNum === deptNum);
    const newRow = {
      id: nextManualRowId(),
      deptNum,
      deptName: deptName || masterDept?.deptName || '',
      userName: userName || '-',
      phone,
      amount,
      isManual: true,
      syncedToDeptTotal: syncDept
    };

    const lastIdx = AppState.current.detailRows.map(r => r.deptNum).lastIndexOf(deptNum);
    if (lastIdx !== -1) AppState.current.detailRows.splice(lastIdx + 1, 0, newRow);
    else AppState.current.detailRows.push(newRow);

    if (syncDept && AppState.current.deptSummaryMap?.has(deptNum)) {
      const ref = AppState.current.deptSummaryMap.get(deptNum)!;
      ref.total += amount;
      ref.count += 1;
    }

    setFileBadge('badgeCurrent', `${AppState.current.fileName} (${AppState.current.detailRows.length}건)`, 'emerald');
    ['addUserName', 'addPhone', 'addAmount'].forEach(id => {
      $<HTMLInputElement>(id).value = '';
    });
    onRecompute();
    showToast(`${deptNum} 부서에 ${phone} (${formatMoney(amount)}원) 행을 추가했습니다.`, 'success');
  });

  $('tbodyDetail').addEventListener('click', e => {
    const target = e.target as HTMLElement;

    if (target.closest('#btnLoadMoreDetail')) {
      currentVisibleLimit += CHUNK_SIZE;
      renderDetailTab();
      return;
    }

    const delBtn = target.closest<HTMLElement>('.btn-del-manual-row');
    if (!delBtn || !AppState.current) return;
    const rowId = delBtn.dataset.delManualRow;
    const idx = AppState.current.detailRows.findIndex(r => r.id === rowId);
    if (idx === -1) return;
    const [removed] = AppState.current.detailRows.splice(idx, 1);
    if (removed.syncedToDeptTotal && AppState.current.deptSummaryMap?.has(removed.deptNum)) {
      const ref = AppState.current.deptSummaryMap.get(removed.deptNum)!;
      ref.total -= removed.amount;
      ref.count = Math.max(0, ref.count - 1);
    }
    setFileBadge('badgeCurrent', `${AppState.current.fileName} (${AppState.current.detailRows.length}건)`, 'emerald');
    onRecompute();
    showToast(`수동 추가 행(${removed.phone})을 삭제했습니다.`, 'info');
  });
}
