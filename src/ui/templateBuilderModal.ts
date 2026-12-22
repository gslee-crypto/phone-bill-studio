import { DANGER_BTN_CLS, PASTEL_PALETTE } from '../constants';
import { downloadCustomMasterTemplate } from '../engine/masterExporter';
import { AppState } from '../state';
import type { MasterDept } from '../types';
import { $, setFileBadge, showToast } from '../utils/dom';
import { escapeHtml, getTodayStamp, normalizeStr } from '../utils/format';
import { openMasterEditorModal } from './masterEditorModal';

interface TemplateDeptDraft {
  deptNum: string;
  deptName: string;
  accountCount: number;
}

let draftDepts: TemplateDeptDraft[] = [];
let draftPhoneCols = 10;

function resetDefaultDraft(): void {
  draftDepts = [
    { deptNum: '', deptName: '', accountCount: 3 },
    { deptNum: '', deptName: '', accountCount: 3 },
    { deptNum: '', deptName: '', accountCount: 3 }
  ];
  draftPhoneCols = 10;
}

function buildMasterDeptsFromDraft(): MasterDept[] {
  return draftDepts.map(d => ({
    deptNum: normalizeStr(d.deptNum),
    deptName: normalizeStr(d.deptName),
    accounts: Array.from({ length: Math.max(1, d.accountCount) }, (_, idx) => ({
      code: '',
      manager: '',
      colorHex: PASTEL_PALETTE[idx % PASTEL_PALETTE.length].hex,
      phones: []
    }))
  }));
}

function renderTemplateBuilderList(): void {
  const listEl = $('templateDeptList');
  const statsEl = $('templateBuilderStats');
  const colsLabel = $('templatePhoneColsLabel');
  if (colsLabel) colsLabel.textContent = `${draftPhoneCols}칸`;

  const totalAccs = draftDepts.reduce((s, d) => s + d.accountCount, 0);
  if (statsEl) {
    statsEl.textContent = `총 ${draftDepts.length}개 부서 · ${totalAccs}개 계정 · 내선 입력 ${draftPhoneCols}칸`;
  }

  if (draftDepts.length === 0) {
    listEl.innerHTML = `<div class="py-8 text-center text-xs text-slate-400">부서를 1개 이상 추가하거나 상단에서 일괄 생성해 주세요.</div>`;
    return;
  }

  listEl.innerHTML = draftDepts
    .map((d, idx) => {
      const dots = Array.from({ length: Math.min(d.accountCount, 7) }, (_, cIdx) => {
        const hex = PASTEL_PALETTE[cIdx % PASTEL_PALETTE.length].hex;
        return `<span class="w-2.5 h-2.5 rounded-full border border-slate-300/80 inline-block" style="background-color:#${hex}"></span>`;
      }).join('');
      const moreDots = d.accountCount > 7 ? `<span class="text-[10px] text-slate-400 font-mono">+${d.accountCount - 7}</span>` : '';

      return `
        <div class="flex flex-wrap items-center justify-between gap-2 px-3.5 py-2.5 rounded-xl bg-white border border-slate-200">
          <div class="flex flex-wrap items-center gap-2">
            <span class="w-6 h-6 rounded-lg bg-slate-100 text-slate-600 text-[11px] font-bold flex items-center justify-center shrink-0">${idx + 1}</span>
            <input data-tpl-idx="${idx}" data-tpl-field="deptNum" value="${escapeHtml(d.deptNum)}" placeholder="부서번호 (선택)" class="tpl-dept-input px-2.5 py-1 rounded-lg border border-slate-300 text-xs font-semibold placeholder:font-normal placeholder:text-slate-400 w-28 focus:outline-none focus:ring-2 focus:ring-indigo-500" />
            <input data-tpl-idx="${idx}" data-tpl-field="deptName" value="${escapeHtml(d.deptName)}" placeholder="부서명 입력 (선택)" class="tpl-dept-input px-2.5 py-1 rounded-lg border border-slate-300 text-xs placeholder:text-slate-400 w-40 sm:w-48 focus:outline-none focus:ring-2 focus:ring-indigo-500" />
          </div>

          <div class="flex items-center gap-2.5">
            <div class="hidden sm:flex items-center gap-1" title="엑셀에 자동 순환 적용될 파스텔 색상 미리보기">${dots}${moreDots}</div>
            <div class="inline-flex items-center gap-1 bg-slate-50 border border-slate-200 rounded-lg px-2 py-1 text-xs">
              <span class="text-[11px] font-semibold text-slate-500 mr-0.5">계정</span>
              <button type="button" data-tpl-minus="${idx}" class="btn-tpl-acc-minus w-5 h-5 rounded bg-white border border-slate-300 hover:bg-slate-100 font-bold text-slate-600 leading-none cursor-pointer">-</button>
              <span class="font-mono font-bold text-indigo-700 min-w-[28px] text-center">${d.accountCount}개</span>
              <button type="button" data-tpl-plus="${idx}" class="btn-tpl-acc-plus w-5 h-5 rounded bg-white border border-slate-300 hover:bg-slate-100 font-bold text-slate-600 leading-none cursor-pointer">+</button>
            </div>
            <button type="button" data-tpl-del="${idx}" title="부서 행 삭제" class="btn-tpl-del-dept px-2 py-1 rounded-lg text-xs font-semibold ${DANGER_BTN_CLS}">삭제</button>
          </div>
        </div>
      `;
    })
    .join('');
}

export function openTemplateBuilderModal(): void {
  if (draftDepts.length === 0) resetDefaultDraft();
  $<HTMLInputElement>('tplQuickDeptCount').value = String(draftDepts.length);
  $<HTMLInputElement>('tplQuickAccCount').value = String(draftDepts[0]?.accountCount || 3);
  renderTemplateBuilderList();
  $('templateBuilderModal').classList.remove('hidden');
  document.body.classList.add('overflow-hidden');
}

export function closeTemplateBuilderModal(): void {
  $('templateBuilderModal').classList.add('hidden');
  document.body.classList.remove('overflow-hidden');
}

export function bindTemplateBuilderEvents(onRecompute: () => void): void {
  $('btnCloseTemplateModal').addEventListener('click', closeTemplateBuilderModal);
  $('templateBuilderModal').addEventListener('click', e => {
    if (e.target === $('templateBuilderModal')) closeTemplateBuilderModal();
  });

  $('btnTplQuickApply').addEventListener('click', () => {
    const dCnt = Math.max(1, Math.min(30, Number($<HTMLInputElement>('tplQuickDeptCount').value) || 1));
    const aCnt = Math.max(1, Math.min(20, Number($<HTMLInputElement>('tplQuickAccCount').value) || 1));
    $<HTMLInputElement>('tplQuickDeptCount').value = String(dCnt);
    $<HTMLInputElement>('tplQuickAccCount').value = String(aCnt);

    draftDepts = Array.from({ length: dCnt }, (_, i) => ({
      deptNum: draftDepts[i]?.deptNum || '',
      deptName: draftDepts[i]?.deptName || '',
      accountCount: aCnt
    }));
    renderTemplateBuilderList();
    showToast(`${dCnt}개 부서 × 각 ${aCnt}개 계정으로 뼈대를 구성했습니다.`, 'info');
  });

  $('btnTplAddDept').addEventListener('click', () => {
    if (draftDepts.length >= 30) {
      showToast('부서는 한 번에 최대 30개까지 구성할 수 있습니다.', 'warning');
      return;
    }
    const defaultAcc = Math.max(1, Math.min(20, Number($<HTMLInputElement>('tplQuickAccCount').value) || 3));
    draftDepts.push({ deptNum: '', deptName: '', accountCount: defaultAcc });
    $<HTMLInputElement>('tplQuickDeptCount').value = String(draftDepts.length);
    renderTemplateBuilderList();
  });

  $('btnTplPhoneColsMinus').addEventListener('click', () => {
    draftPhoneCols = Math.max(10, draftPhoneCols - 5);
    renderTemplateBuilderList();
  });
  $('btnTplPhoneColsPlus').addEventListener('click', () => {
    draftPhoneCols = Math.min(30, draftPhoneCols + 5);
    renderTemplateBuilderList();
  });

  $('templateDeptList').addEventListener('click', e => {
    const target = e.target as HTMLElement;
    const minusBtn = target.closest<HTMLElement>('.btn-tpl-acc-minus');
    if (minusBtn) {
      const idx = Number(minusBtn.dataset.tplMinus);
      if (draftDepts[idx]) {
        draftDepts[idx].accountCount = Math.max(1, draftDepts[idx].accountCount - 1);
        renderTemplateBuilderList();
      }
      return;
    }

    const plusBtn = target.closest<HTMLElement>('.btn-tpl-acc-plus');
    if (plusBtn) {
      const idx = Number(plusBtn.dataset.tplPlus);
      if (draftDepts[idx]) {
        draftDepts[idx].accountCount = Math.min(20, draftDepts[idx].accountCount + 1);
        renderTemplateBuilderList();
      }
      return;
    }

    const delBtn = target.closest<HTMLElement>('.btn-tpl-del-dept');
    if (delBtn) {
      const idx = Number(delBtn.dataset.tplDel);
      if (draftDepts.length <= 1) {
        showToast('최소 1개 부서는 유지해야 합니다.', 'warning');
        return;
      }
      draftDepts.splice(idx, 1);
      $<HTMLInputElement>('tplQuickDeptCount').value = String(draftDepts.length);
      renderTemplateBuilderList();
    }
  });

  $('templateDeptList').addEventListener('input', e => {
    const target = e.target as HTMLInputElement;
    if (!target.classList.contains('tpl-dept-input')) return;
    const idx = Number(target.dataset.tplIdx);
    const field = target.dataset.tplField as 'deptNum' | 'deptName';
    if (draftDepts[idx]) {
      draftDepts[idx][field] = target.value;
    }
  });

  $('btnTplDownloadExcel').addEventListener('click', async () => {
    const depts = buildMasterDeptsFromDraft();
    await downloadCustomMasterTemplate(depts, draftPhoneCols);
  });

  $('btnTplOpenInEditor').addEventListener('click', () => {
    const depts = buildMasterDeptsFromDraft();
    if (!depts.length) {
      showToast('최소 1개 이상의 부서를 구성해 주세요.', 'warning');
      return;
    }
    AppState.master = {
      fileName: `직접작성_기준표_${getTodayStamp()}.json`,
      metaInfo: `직접 작성 모드 (${depts.length}개 부서)`,
      depts
    };
    AppState.manualAssignLog = [];
    AppState.removedLog = [];
    AppState.collapsedMasterDepts.clear();
    AppState.collapsedSummaryDepts.clear();
    AppState.collapsedMailManagers.clear();
    setFileBadge('badgeMaster', `${AppState.master.fileName} (${depts.length}개 부서)`, 'indigo');
    $('metaMaster').textContent = AppState.master.metaInfo;
    $('metaMaster').classList.remove('hidden');

    closeTemplateBuilderModal();
    onRecompute();
    openMasterEditorModal();
    showToast(`${depts.length}개 부서 뼈대를 웹 편집기에 불러왔습니다. 바로 입력해 보세요.`, 'success');
  });
}
