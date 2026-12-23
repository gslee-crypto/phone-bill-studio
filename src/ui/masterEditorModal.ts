import { DANGER_BTN_CLS, PASTEL_PALETTE } from '../constants';
import { exportMasterExcel, exportMasterJson } from '../engine/masterExporter';
import { AppState, applyNewMaster } from '../state';
import { $, debounce, showToast } from '../utils/dom';
import { escapeHtml, getTodayStamp, normalizePhone, normalizeStr, sanitizeHex } from '../utils/format';

let pendingConfirmAction: (() => void) | null = null;

function openConfirmModal(title: string, message: string, onConfirm: () => void): void {
  $('confirmModalTitle').textContent = title;
  $('confirmModalMessage').textContent = message;
  pendingConfirmAction = onConfirm;
  $('confirmModal').classList.remove('hidden');
}

export function closeConfirmModal(): void {
  $('confirmModal').classList.add('hidden');
  pendingConfirmAction = null;
}

export function syncSpareColsLabel(): void {
  $('masterSpareColsLabel').textContent = `+${AppState.excelSpareCols}칸`;
}

export function openMasterEditorModal(): void {
  if (!AppState.master) {
    showToast('먼저 기준표를 업로드하거나 [새 기준표 직접 만들기]를 눌러주세요.', 'warning');
    return;
  }
  AppState.editingPhoneTarget = null;
  AppState.openColorPopover = null;
  syncSpareColsLabel();
  renderMasterEditorModal();
  $('masterEditorModal').classList.remove('hidden');
  document.body.classList.add('overflow-hidden');
}

export function closeMasterEditorModal(): void {
  $('masterEditorModal').classList.add('hidden');
  document.body.classList.remove('overflow-hidden');
  AppState.editingPhoneTarget = null;
  AppState.openColorPopover = null;
}

export function startBlankMaster(onRecompute: () => void): void {
  const fileName = `직접작성_기준표_${getTodayStamp()}.json`;
  applyNewMaster(
    {
      fileName,
      metaInfo: '직접 작성 모드',
      depts: [
        {
          deptNum: '',
          deptName: '',
          accounts: [{ code: '', manager: '', colorHex: PASTEL_PALETTE[0].hex, phones: [] }]
        }
      ]
    },
    `${fileName} (직접 작성)`
  );
  onRecompute();
  openMasterEditorModal();
  showToast('빈 기준표 작성을 시작합니다. 부서·계정·내선번호를 직접 입력해 주세요.', 'info');
}

export function renderMasterEditorModal(): void {
  const container = $('masterEditorContainer');
  const statsEl = $('masterModalStats');
  if (!AppState.master) {
    container.innerHTML = '';
    statsEl.textContent = '0개 부서 · 0개 계정 · 0개 내선번호';
    return;
  }

  const depts = AppState.master.depts;
  const totalAccs = depts.reduce((s, d) => s + d.accounts.length, 0);
  const totalPhones = depts.reduce((s, d) => s + d.accounts.reduce((as, a) => as + a.phones.length, 0), 0);
  statsEl.textContent = `${depts.length}개 부서 · ${totalAccs}개 계정 · ${totalPhones}개 내선번호`;

  const allCollapsed = depts.length > 0 && depts.every(d => AppState.collapsedMasterDepts.has(d));
  const toggleAllBtn = $('btnToggleAllMasterDepts');
  if (toggleAllBtn) toggleAllBtn.textContent = allCollapsed ? '모두 펼치기' : '모두 접기';

  const deptNumCounts = new Map<string, number>();
  depts.forEach(d => deptNumCounts.set(d.deptNum, (deptNumCounts.get(d.deptNum) || 0) + 1));

  const q = AppState.masterSearch.toLowerCase();
  const filteredDepts = depts
    .map((dept, dIdx) => ({ dept, dIdx }))
    .filter(({ dept }) => {
      if (!q) return true;
      if (dept.deptNum.toLowerCase().includes(q) || dept.deptName.toLowerCase().includes(q)) return true;
      return dept.accounts.some(
        a =>
          a.code.toLowerCase().includes(q) ||
          a.manager.toLowerCase().includes(q) ||
          a.phones.some(p => p.toLowerCase().includes(q))
      );
    });

  if (filteredDepts.length === 0) {
    container.innerHTML = `<div class="py-10 text-center text-sm text-slate-400">검색어("${escapeHtml(AppState.masterSearch)}")와 일치하는 부서·계정·내선번호가 없습니다.</div>`;
    return;
  }

  container.innerHTML = filteredDepts
    .map(({ dept, dIdx }) => {
      const isDupDept = Boolean(dept.deptNum) && (deptNumCounts.get(dept.deptNum) || 0) > 1;
      const isCollapsed = !q && AppState.collapsedMasterDepts.has(dept);
      const deptPhoneCount = dept.accounts.reduce((s, a) => s + a.phones.length, 0);
      const accCodeCounts = new Map<string, number>();
      dept.accounts.forEach(a => accCodeCounts.set(a.code, (accCodeCounts.get(a.code) || 0) + 1));

      // [P2 UX] 필수 입력(부서번호 또는 집행계정) 누락 시 헤더에 '미입력' 배지 표시
      const hasMissingRequired = !dept.deptNum.trim() || dept.accounts.some(a => !a.code.trim());

      return `
      <div class="border ${isDupDept ? 'border-rose-300' : 'border-slate-200'} rounded-xl overflow-visible bg-white shadow-xs">
        <div class="bg-slate-100/90 px-4 py-2.5 flex flex-wrap items-center justify-between gap-2 ${isCollapsed ? 'rounded-xl' : 'border-b border-slate-200 rounded-t-xl'}">
          <div class="flex flex-wrap items-center gap-2">
            <button data-toggle-dept="${dIdx}" type="button" class="btn-toggle-dept-collapse w-6 h-6 rounded-lg bg-white border border-slate-300 hover:bg-indigo-50 hover:border-indigo-300 text-slate-600 text-xs flex items-center justify-center transition-colors cursor-pointer" title="${isCollapsed ? '부서 펼치기' : '부서 접기'}">${isCollapsed ? '▸' : '▾'}</button>
            <span class="text-[11px] font-bold text-slate-500">부서</span>
            <input data-didx="${dIdx}" data-field="deptNum" value="${escapeHtml(dept.deptNum)}" placeholder="부서번호" class="master-dept-input px-2.5 py-1 rounded-lg border ${isDupDept ? 'border-rose-400 bg-rose-50' : 'border-slate-300 bg-white'} text-xs font-bold placeholder:text-slate-400 placeholder:font-normal w-24 focus:outline-none focus:ring-2 focus:ring-indigo-500" />
            <input data-didx="${dIdx}" data-field="deptName" value="${escapeHtml(dept.deptName)}" placeholder="부서명 입력" class="master-dept-input px-2.5 py-1 rounded-lg border border-slate-300 bg-white text-xs font-semibold placeholder:text-slate-400 placeholder:font-normal w-48 sm:w-60 focus:outline-none focus:ring-2 focus:ring-indigo-500" />
            <span class="px-2 py-0.5 rounded-full bg-white border border-slate-200 text-[11px] font-medium text-slate-500">${dept.accounts.length}개 계정 · ${deptPhoneCount}개 내선</span>
            ${hasMissingRequired ? `<span class="px-2 py-0.5 rounded-full bg-amber-100 text-amber-700 text-[10px] font-bold" title="부서번호 또는 집행계정 번호가 비어 있습니다">미입력</span>` : ''}
            ${isDupDept ? `<span class="px-2 py-0.5 rounded-full bg-rose-100 text-rose-700 text-[10px] font-bold">중복 부서번호</span>` : ''}
          </div>
          <div class="flex items-center gap-1.5">
            <button data-add-acc="${dIdx}" type="button" class="btn-add-acc px-2.5 py-1 rounded-lg text-xs font-semibold bg-indigo-600 text-white hover:bg-indigo-700 cursor-pointer">+ 계정 추가</button>
            <button data-del-dept="${dIdx}" type="button" class="btn-del-dept px-2.5 py-1 rounded-lg text-xs font-semibold ${DANGER_BTN_CLS}">부서 제외</button>
          </div>
        </div>

        ${
          isCollapsed
            ? ''
            : `<div class="divide-y divide-slate-100">
          ${dept.accounts
            .map((acc, aIdx) => {
              const accKey = `${dIdx}:${aIdx}`;
              const normHex = sanitizeHex(acc.colorHex);
              const matchedPreset = PASTEL_PALETTE.find(p => p.hex === normHex);
              const colorLabel = matchedPreset ? matchedPreset.label : `#${normHex}`;
              const isPopoverOpen = AppState.openColorPopover === accKey;
              const isDupAcc = Boolean(acc.code) && (accCodeCounts.get(acc.code) || 0) > 1;
              return `
            <div class="p-3.5 space-y-2.5">
              <div class="flex flex-wrap items-center justify-between gap-2">
                <div class="flex flex-wrap items-center gap-2 text-xs">
                  <div class="color-picker-wrap relative inline-flex items-center">
                    <button type="button" data-color-toggle="${accKey}" style="background-color:#${escapeHtml(normHex)}" title="배경색: ${escapeHtml(colorLabel)} (클릭하여 변경)" class="btn-color-chip w-7 h-7 rounded-full border-2 ${isPopoverOpen ? 'border-indigo-500 ring-2 ring-indigo-200' : 'border-slate-300 hover:border-indigo-400'} shadow-xs hover:scale-105 transition-all cursor-pointer shrink-0"></button>
                    ${
                      isPopoverOpen
                        ? `
                      <div class="absolute left-0 top-full mt-1.5 z-30 bg-white border border-slate-200 rounded-xl shadow-lg p-2 flex items-center gap-1.5 whitespace-nowrap">
                        ${PASTEL_PALETTE.map(
                          p => `
                          <button type="button" data-pick-color="${accKey}|${p.hex}" style="background-color:#${p.hex}" title="${p.label}" class="btn-pick-color w-6 h-6 rounded-full border ${p.hex === normHex ? 'border-slate-700 ring-2 ring-indigo-200' : 'border-slate-300/80'} hover:scale-110 transition-transform cursor-pointer flex items-center justify-center text-[11px] font-bold text-slate-700">${p.hex === normHex ? '✓' : ''}</button>
                        `
                        ).join('')}
                        <span class="w-px h-4 bg-slate-200 mx-0.5"></span>
                        <label title="원하는 색상 직접 선택" class="w-6 h-6 rounded-full border border-dashed border-slate-400 hover:border-indigo-500 bg-slate-50 hover:bg-indigo-50 flex items-center justify-center text-xs font-bold text-slate-600 cursor-pointer relative overflow-hidden">
                          +
                          <input type="color" data-custom-color="${accKey}" value="#${escapeHtml(normHex)}" class="master-custom-color opacity-0 absolute inset-0 w-full h-full cursor-pointer" />
                        </label>
                      </div>
                    `
                        : ''
                    }
                  </div>
                  <input data-didx="${dIdx}" data-aidx="${aIdx}" data-field="code" value="${escapeHtml(acc.code)}" placeholder="집행계정" class="master-acc-input px-2.5 py-1.5 rounded-lg border ${isDupAcc ? 'border-amber-400 bg-amber-50' : 'border-slate-300'} font-mono font-bold text-slate-800 placeholder:font-sans placeholder:text-slate-400 placeholder:font-normal w-32 focus:outline-none focus:ring-2 focus:ring-indigo-500" />
                  <input data-didx="${dIdx}" data-aidx="${aIdx}" data-field="manager" value="${escapeHtml(acc.manager)}" placeholder="계정책임자" class="master-acc-input px-2.5 py-1.5 rounded-lg border border-slate-300 font-medium placeholder:text-slate-400 placeholder:font-normal w-28 focus:outline-none focus:ring-2 focus:ring-indigo-500" />
                  <span class="text-[11px] text-slate-400 font-medium">내선 ${acc.phones.length}개</span>
                  ${isDupAcc ? `<span class="px-2 py-0.5 rounded-full bg-amber-100 text-amber-700 text-[10px] font-bold">중복 계정</span>` : ''}
                </div>
                <button data-del-acc="${dIdx}:${aIdx}" type="button" class="btn-del-acc px-2.5 py-1 rounded-lg text-xs font-semibold ${DANGER_BTN_CLS}">계정 제외</button>
              </div>

              <div class="flex flex-wrap items-center gap-1.5">
                ${acc.phones
                  .map((phone, pIdx) => {
                    const isEditing =
                      AppState.editingPhoneTarget &&
                      AppState.editingPhoneTarget.dIdx === dIdx &&
                      AppState.editingPhoneTarget.aIdx === aIdx &&
                      AppState.editingPhoneTarget.pIdx === pIdx;
                    if (isEditing) {
                      return `<input id="inlinePhoneEditInput" data-didx="${dIdx}" data-aidx="${aIdx}" data-pidx="${pIdx}" value="${escapeHtml(phone)}" class="px-2 py-1 rounded-lg border-2 border-indigo-500 bg-white font-mono text-xs font-bold w-20 focus:outline-none" />`;
                    }
                    return `
                    <span class="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-slate-100 border border-slate-200 text-xs font-mono font-semibold text-slate-700">
                      <button type="button" data-edit-phone="${dIdx}:${aIdx}:${pIdx}" title="클릭하여 번호 수정" class="btn-edit-phone hover:text-indigo-600 cursor-pointer">${escapeHtml(phone)}</button>
                      <button type="button" data-del-phone="${dIdx}:${aIdx}:${pIdx}" title="번호 제외" class="btn-del-phone text-slate-400 hover:text-rose-600 ml-0.5 cursor-pointer">×</button>
                    </span>`;
                  })
                  .join('')}

                <div class="inline-flex items-center gap-1">
                  <input data-add-phone-input="${dIdx}:${aIdx}" type="text" placeholder="내선번호 입력 (쉼표 다중)" class="input-add-phone px-2.5 py-1 rounded-lg border border-dashed border-slate-300 text-xs font-mono placeholder:font-sans placeholder:text-slate-400 w-48 focus:outline-none focus:border-indigo-500" />
                  <button data-add-phone-btn="${dIdx}:${aIdx}" type="button" class="btn-add-phone px-2.5 py-1 rounded-lg bg-slate-800 text-white text-xs font-semibold hover:bg-slate-900 cursor-pointer">+ 추가</button>
                </div>
              </div>
            </div>`;
            })
            .join('')}
        </div>`
        }
      </div>`;
    })
    .join('');

  if (AppState.editingPhoneTarget) {
    const inp = $<HTMLInputElement>('inlinePhoneEditInput');
    if (inp) {
      inp.focus();
      inp.select();
    }
  }
}

export function bindMasterEditorEvents(onRecompute: () => void): void {
  $('btnConfirmCancel').addEventListener('click', closeConfirmModal);
  $('confirmModal').addEventListener('click', e => {
    if (e.target === $('confirmModal')) closeConfirmModal();
  });
  $('btnConfirmOk').addEventListener('click', () => {
    const fn = pendingConfirmAction;
    closeConfirmModal();
    if (fn) fn();
  });

  $('btnCloseMasterModal').addEventListener('click', closeMasterEditorModal);
  $('btnDoneMasterEditor').addEventListener('click', closeMasterEditorModal);
  $('btnModalExportExcel').addEventListener('click', exportMasterExcel);
  $('btnModalExportJson').addEventListener('click', exportMasterJson);
  $('masterEditorModal').addEventListener('click', e => {
    if (e.target === $('masterEditorModal')) closeMasterEditorModal();
  });

  $('btnSpareColsMinus').addEventListener('click', () => {
    AppState.excelSpareCols = Math.max(5, AppState.excelSpareCols - 5);
    syncSpareColsLabel();
  });
  $('btnSpareColsPlus').addEventListener('click', () => {
    AppState.excelSpareCols = Math.min(30, AppState.excelSpareCols + 5);
    syncSpareColsLabel();
  });

  $<HTMLInputElement>('masterSearchInput').addEventListener(
    'input',
    debounce((e: Event) => {
      AppState.masterSearch = (e.target as HTMLInputElement).value.trim();
      renderMasterEditorModal();
    }, 150)
  );

  $('btnBulkReplaceAccount').addEventListener('click', () => {
    const from = normalizeStr($<HTMLInputElement>('replaceFromInput').value);
    const to = normalizeStr($<HTMLInputElement>('replaceToInput').value);
    if (!from || !AppState.master) {
      showToast('치환할 기존 문자열을 입력해 주세요.', 'warning');
      return;
    }
    let changed = 0;
    for (const dept of AppState.master.depts) {
      for (const acc of dept.accounts) {
        if (acc.code.includes(from)) {
          acc.code = acc.code.split(from).join(to);
          changed++;
        }
      }
    }
    onRecompute();
    showToast(`${changed}개 집행계정 코드를 일괄 변경했습니다 (${from} → ${to}).`, 'success');
  });

  $('btnAddDept').addEventListener('click', () => {
    if (!AppState.master) return;
    AppState.master.depts.push({
      deptNum: '',
      deptName: '',
      accounts: [{ code: '', manager: '', colorHex: PASTEL_PALETTE[0].hex, phones: [] }]
    });
    onRecompute();
    showToast('새 부서 입력 칸을 추가했습니다.', 'success');
  });

  $('btnToggleAllMasterDepts').addEventListener('click', () => {
    const depts = AppState.master?.depts || [];
    if (!depts.length) return;
    const allCollapsed = depts.every(d => AppState.collapsedMasterDepts.has(d));
    if (allCollapsed) AppState.collapsedMasterDepts.clear();
    else depts.forEach(d => AppState.collapsedMasterDepts.add(d));
    AppState.openColorPopover = null;
    AppState.editingPhoneTarget = null;
    renderMasterEditorModal();
  });

  $('masterEditorContainer').addEventListener('click', e => {
    const target = e.target as HTMLElement;
    if (!AppState.master) return;

    const toggleDeptBtn = target.closest<HTMLElement>('.btn-toggle-dept-collapse');
    if (toggleDeptBtn) {
      const dIdx = Number(toggleDeptBtn.dataset.toggleDept);
      const dept = AppState.master.depts[dIdx];
      if (dept) {
        if (AppState.collapsedMasterDepts.has(dept)) AppState.collapsedMasterDepts.delete(dept);
        else AppState.collapsedMasterDepts.add(dept);
        AppState.openColorPopover = null;
        AppState.editingPhoneTarget = null;
        renderMasterEditorModal();
      }
      return;
    }

    const colorToggleBtn = target.closest<HTMLElement>('.btn-color-chip');
    if (colorToggleBtn) {
      const key = colorToggleBtn.dataset.colorToggle || null;
      AppState.openColorPopover = AppState.openColorPopover === key ? null : key;
      renderMasterEditorModal();
      return;
    }

    const pickColorBtn = target.closest<HTMLElement>('.btn-pick-color');
    if (pickColorBtn) {
      const [accKey, hex] = (pickColorBtn.dataset.pickColor || '').split('|');
      const [dIdx, aIdx] = accKey.split(':').map(Number);
      AppState.master.depts[dIdx].accounts[aIdx].colorHex = sanitizeHex(hex);
      AppState.openColorPopover = null;
      onRecompute();
      return;
    }

    if (AppState.openColorPopover && !target.closest('.color-picker-wrap')) {
      AppState.openColorPopover = null;
      renderMasterEditorModal();
    }

    const addAccBtn = target.closest<HTMLElement>('.btn-add-acc');
    if (addAccBtn) {
      const dIdx = Number(addAccBtn.dataset.addAcc);
      const dept = AppState.master.depts[dIdx];
      AppState.collapsedMasterDepts.delete(dept);
      dept.accounts.push({
        code: '',
        manager: '',
        colorHex: PASTEL_PALETTE[dept.accounts.length % PASTEL_PALETTE.length].hex,
        phones: []
      });
      onRecompute();
      showToast(`${dept.deptName || '선택한 부서'}에 새 계정 입력 칸을 추가했습니다.`, 'success');
      return;
    }

    const delDeptBtn = target.closest<HTMLElement>('.btn-del-dept');
    if (delDeptBtn) {
      const dIdx = Number(delDeptBtn.dataset.delDept);
      const dept = AppState.master.depts[dIdx];
      const phoneCnt = dept.accounts.reduce((s, a) => s + a.phones.length, 0);
      openConfirmModal(
        '부서 제외 확인',
        `[${dept.deptNum || '미입력'} ${dept.deptName || '부서명 없음'}] 부서와 하위 ${dept.accounts.length}개 계정(내선 ${phoneCnt}개)을 기준표에서 제외하시겠습니까?`,
        () => {
          if (!AppState.master) return;
          const [removed] = AppState.master.depts.splice(dIdx, 1);
          AppState.collapsedMasterDepts.delete(removed);
          onRecompute();
          showToast(`${removed.deptName || '부서'} 항목을 제외했습니다.`, 'info');
        }
      );
      return;
    }

    const delAccBtn = target.closest<HTMLElement>('.btn-del-acc');
    if (delAccBtn) {
      const [dIdx, aIdx] = (delAccBtn.dataset.delAcc || '').split(':').map(Number);
      const acc = AppState.master.depts[dIdx].accounts[aIdx];
      openConfirmModal(
        '계정 제외 확인',
        `[${acc.code || '계정 미입력'} (${acc.manager || '책임자 미입력'})] 계정과 소속 내선 ${acc.phones.length}개를 기준표에서 제외하시겠습니까?`,
        () => {
          if (!AppState.master) return;
          const [removed] = AppState.master.depts[dIdx].accounts.splice(aIdx, 1);
          onRecompute();
          showToast(`${removed.code || '계정'} 항목을 제외했습니다.`, 'info');
        }
      );
      return;
    }

    const editPhoneBtn = target.closest<HTMLElement>('.btn-edit-phone');
    if (editPhoneBtn) {
      const [dIdx, aIdx, pIdx] = (editPhoneBtn.dataset.editPhone || '').split(':').map(Number);
      AppState.editingPhoneTarget = { dIdx, aIdx, pIdx };
      renderMasterEditorModal();
      return;
    }

    const delPhoneBtn = target.closest<HTMLElement>('.btn-del-phone');
    if (delPhoneBtn) {
      const [dIdx, aIdx, pIdx] = (delPhoneBtn.dataset.delPhone || '').split(':').map(Number);
      const [removed] = AppState.master.depts[dIdx].accounts[aIdx].phones.splice(pIdx, 1);
      onRecompute();
      showToast(`내선번호 ${removed}을 제외했습니다.`, 'info');
      return;
    }

    const addPhoneBtn = target.closest<HTMLElement>('.btn-add-phone');
    if (addPhoneBtn) {
      const key = addPhoneBtn.dataset.addPhoneBtn || '';
      const [dIdx, aIdx] = key.split(':').map(Number);
      const inp = $('masterEditorContainer').querySelector<HTMLInputElement>(`input[data-add-phone-input="${key}"]`);
      const raw = inp ? inp.value : '';
      const phones = raw.split(/[,\s]+/).map(normalizePhone).filter(Boolean);
      if (!phones.length) return;
      const list = AppState.master.depts[dIdx].accounts[aIdx].phones;
      let added = 0;
      for (const p of phones) {
        if (!list.includes(p)) {
          list.push(p);
          added++;
        }
      }
      if (inp) inp.value = '';
      onRecompute();
      showToast(`내선번호 ${added}개를 추가했습니다.`, 'success');
    }
  });

  $('masterEditorContainer').addEventListener('change', e => {
    const target = e.target as HTMLInputElement;
    if (!AppState.master) return;

    if (target.classList.contains('master-custom-color')) {
      const [dIdx, aIdx] = (target.dataset.customColor || '').split(':').map(Number);
      AppState.master.depts[dIdx].accounts[aIdx].colorHex = sanitizeHex(target.value);
      AppState.openColorPopover = null;
      onRecompute();
      return;
    }

    if (target.classList.contains('master-dept-input')) {
      const dIdx = Number(target.dataset.didx);
      const field = target.dataset.field as 'deptNum' | 'deptName';
      AppState.master.depts[dIdx][field] = normalizeStr(target.value);
      onRecompute();
      return;
    }

    if (target.classList.contains('master-acc-input')) {
      const dIdx = Number(target.dataset.didx);
      const aIdx = Number(target.dataset.aidx);
      const field = target.dataset.field as 'code' | 'manager';
      AppState.master.depts[dIdx].accounts[aIdx][field] = normalizeStr(target.value);
      onRecompute();
      return;
    }

    if (target.id === 'inlinePhoneEditInput') {
      const dIdx = Number(target.dataset.didx);
      const aIdx = Number(target.dataset.aidx);
      const pIdx = Number(target.dataset.pidx);
      const nextVal = normalizePhone(target.value);
      if (nextVal) AppState.master.depts[dIdx].accounts[aIdx].phones[pIdx] = nextVal;
      AppState.editingPhoneTarget = null;
      onRecompute();
    }
  });

  $('masterEditorContainer').addEventListener('keydown', e => {
    const target = e.target as HTMLInputElement;
    if (e.key === 'Enter' && target.classList.contains('input-add-phone')) {
      e.preventDefault();
      const key = target.dataset.addPhoneInput || '';
      const btn = $('masterEditorContainer').querySelector<HTMLButtonElement>(`button[data-add-phone-btn="${key}"]`);
      if (btn) btn.click();
      return;
    }
    if (target.id === 'inlinePhoneEditInput') {
      if (e.key === 'Enter') {
        e.preventDefault();
        target.blur();
      } else if (e.key === 'Escape') {
        AppState.editingPhoneTarget = null;
        renderMasterEditorModal();
      }
    }
  });
}
