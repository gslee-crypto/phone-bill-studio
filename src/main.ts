import { APP_VERSION, STANDALONE_FILENAME } from './constants';
import { loadDemoSampleData } from './demo/sampleData';
import { computeSettlement } from './engine/calculator';
import { exportMasterExcel, exportMasterJson } from './engine/masterExporter';
import { exportResultExcel } from './engine/resultExporter';
import { autoDetectBillMapping, extractBillDataFromWorkbook } from './parsers/billParser';
import { parseMasterFile } from './parsers/masterParser';
import { AppState } from './state';
import type { BillData, TabKey } from './types';
import { bindDetailTabEvents, renderDetailTab } from './ui/detailTab';
import { bindExceptionsTabEvents, renderExceptionsTab } from './ui/exceptionsTab';
import { bindHelpModalEvents, closeHelpModal } from './ui/helpModal';
import { bindMailTabEvents, renderMailTab } from './ui/mailTab';
import { bindMappingModalEvents, closeMappingModal, openMappingModal } from './ui/mappingModal';
import {
  bindMasterEditorEvents,
  closeConfirmModal,
  closeMasterEditorModal,
  openMasterEditorModal,
  renderMasterEditorModal,
  startBlankMaster,
  syncSpareColsLabel
} from './ui/masterEditorModal';
import { bindSummaryTabEvents, renderSummaryTab } from './ui/summaryTab';
import {
  bindTemplateBuilderEvents,
  closeTemplateBuilderModal,
  openTemplateBuilderModal
} from './ui/templateBuilderModal';
import { $, ensureExcelJS, setFileBadge, showToast, syncMomChipUI, triggerDownload } from './utils/dom';
import { escapeHtml, formatMoney } from './utils/format';

function updateKPIsAndFilters(): void {
  const c = AppState.computed;
  if (!c) return;

  const statusParts: string[] = [];
  if (AppState.master) statusParts.push(`기준표 ${AppState.master.depts.length}개 부서`);
  if (AppState.current) statusParts.push(`당월 ${c.classifiedDetails.length}건`);
  if (AppState.prev) statusParts.push(`전월 비교 활성`);
  $('statusSummaryText').textContent = statusParts.join(' · ') || '준비 완료';

  $('kpiTotalAmount').textContent = `${formatMoney(c.totalAmount)}원`;
  $('kpiTotalLines').textContent = `${c.totalLines}회선 (등록 부서 ${c.totalDeptCount}개)`;

  const refCount = AppState.current?.deptSummaryMap?.size || 0;
  if (refCount > 0 && c.totalDeptCount > 0) {
    const allOk = c.matchedDeptCount === c.totalDeptCount;
    $('kpiValidation').textContent = allOk ? '전 부서 일치' : `${c.matchedDeptCount} / ${c.totalDeptCount} 일치`;
    $('kpiValidation').className = `text-xl sm:text-2xl font-bold mt-1 ${allOk ? 'text-emerald-600' : 'text-rose-600'}`;
    $('kpiValidationSub').textContent = allOk
      ? '부서별요금 시트와 100% 일치'
      : `${c.totalDeptCount - c.matchedDeptCount}개 부서 불일치 확인 필요`;
  } else {
    $('kpiValidation').textContent = AppState.current ? '대조 시트 없음' : '기준표 단독 모드';
    $('kpiValidation').className = 'text-xl sm:text-2xl font-bold mt-1 text-slate-500';
    $('kpiValidationSub').textContent = '부서별요금 시트 업로드 시 자동 검증';
  }

  const activeZeroCount = c.zeroBills.filter(z => !z.isRemoved).length;
  const exCount = c.unregistered.length + c.duplicates.length + activeZeroCount;
  $('kpiExceptions').textContent = `${exCount}건`;
  $('kpiExceptions').className = `text-xl sm:text-2xl font-bold mt-1 ${exCount > 0 ? 'text-rose-600' : 'text-emerald-600'}`;
  $('kpiExceptionsSub').textContent = `미등록 ${c.unregistered.length} · 중복 ${c.duplicates.length} · 0원/미청구 ${activeZeroCount}`;

  const badge = $('tabExceptionBadge');
  if (exCount > 0) {
    badge.textContent = String(exCount);
    badge.classList.remove('hidden');
  } else {
    badge.classList.add('hidden');
  }

  if (AppState.prev && AppState.current) {
    const nNew = c.momEvents.filter(e => e.type === 'new').length;
    const nRem = c.momEvents.filter(e => e.type === 'removed').length;
    const nSurge = c.momEvents.filter(e => e.type === 'surge').length;
    $('kpiMoM').textContent = `${c.momEvents.length}건 감지`;
    $('kpiMoM').className = `text-xl sm:text-2xl font-bold mt-1 ${c.momEvents.length > 0 ? 'text-indigo-600' : 'text-emerald-600'}`;
    $('kpiMoMSub').textContent = `신규 ${nNew} · 제외 ${nRem} · 급증 ${nSurge}`;
  } else {
    $('kpiMoM').textContent = '-';
    $('kpiMoM').className = 'text-xl sm:text-2xl font-bold mt-1 text-slate-400';
    $('kpiMoMSub').textContent = '전월 파일 업로드 시 자동 분석';
  }

  const deptFilterEl = $<HTMLSelectElement>('detailDeptFilter');
  const prevSel = deptFilterEl.value;
  const deptOpts = new Map<string, string>();
  (AppState.master?.depts || []).forEach(d => deptOpts.set(d.deptNum, d.deptName));
  c.classifiedDetails.forEach(r => {
    if (!deptOpts.has(r.deptNum)) deptOpts.set(r.deptNum, r.deptName);
  });

  deptFilterEl.innerHTML =
    `<option value="">전체 부서</option>` +
    Array.from(deptOpts.entries())
      .map(([num, name]) => `<option value="${escapeHtml(num)}">${escapeHtml(num)} ${escapeHtml(name)}</option>`)
      .join('');
  if (deptOpts.has(prevSel)) deptFilterEl.value = prevSel;
  else AppState.detailDeptFilter = '';

  $('deptNumDatalist').innerHTML = Array.from(deptOpts.entries())
    .map(([num, name]) => `<option value="${escapeHtml(num)}">${escapeHtml(name)}</option>`)
    .join('');
}

function renderActiveTab(): void {
  if (!AppState.computed) return;
  const tab = AppState.activeTab;
  if (!AppState.dirtyTabs.has(tab)) return;
  AppState.dirtyTabs.delete(tab);
  if (tab === 'summary') renderSummaryTab();
  else if (tab === 'detail') renderDetailTab();
  else if (tab === 'exceptions') renderExceptionsTab();
  else if (tab === 'mail') renderMailTab();
}

function switchTab(tabName: TabKey): void {
  AppState.activeTab = tabName;
  document.querySelectorAll<HTMLElement>('.tab-btn').forEach(btn => {
    const active = btn.dataset.tab === tabName;
    btn.className = active
      ? 'tab-btn px-4 py-2.5 text-xs sm:text-sm font-bold border-b-2 border-indigo-600 text-indigo-700 whitespace-nowrap cursor-pointer flex items-center gap-1.5'
      : 'tab-btn px-4 py-2.5 text-xs sm:text-sm font-semibold border-b-2 border-transparent text-slate-500 hover:text-slate-800 whitespace-nowrap cursor-pointer flex items-center gap-1.5';
  });
  document.querySelectorAll<HTMLElement>('.tab-panel').forEach(p => {
    p.classList.toggle('hidden', p.id !== `panel-${tabName}`);
  });
  renderActiveTab();
}

function recomputeAll(): void {
  const hasMaster = Boolean(AppState.master);
  const hasCurrent = Boolean(AppState.current);
  if (!hasMaster && !hasCurrent) {
    $('actionToolbar').classList.add('hidden');
    $('kpiSection').classList.add('hidden');
    $('workspaceSection').classList.add('hidden');
    return;
  }

  $('actionToolbar').classList.remove('hidden');
  $('kpiSection').classList.remove('hidden');
  $('workspaceSection').classList.remove('hidden');
  $<HTMLButtonElement>('btnExportResult').disabled = !hasCurrent || !hasMaster;
  $<HTMLButtonElement>('btnOpenMasterEditor').disabled = !hasMaster;

  AppState.computed = computeSettlement(AppState.master, AppState.current, AppState.prev, AppState.removedLog);
  updateKPIsAndFilters();
  AppState.dirtyTabs = new Set<TabKey>(['summary', 'detail', 'exceptions', 'mail']);
  renderActiveTab();
  if (!$('masterEditorModal').classList.contains('hidden')) {
    renderMasterEditorModal();
  }
}

function applyParsedBillToState(parsed: BillData, targetType: 'current' | 'prev'): void {
  if (targetType === 'current') {
    AppState.current = parsed;
    setFileBadge('badgeCurrent', `${parsed.fileName} (${parsed.detailRows.length}건)`, 'emerald');
    $('metaCurrent').textContent = parsed.metaInfo || '';
    $('metaCurrent').classList.toggle('hidden', !parsed.metaInfo);
    $('btnMapCurrent').classList.toggle('hidden', !AppState.currentRaw);
  } else {
    AppState.prev = parsed;
    setFileBadge('badgePrev', `${parsed.fileName} (${parsed.detailRows.length}건)`, 'amber');
    $('metaPrev').textContent = parsed.metaInfo || '';
    $('metaPrev').classList.toggle('hidden', !parsed.metaInfo);
    $('btnMapPrev').classList.toggle('hidden', !AppState.prevRaw);
  }
  recomputeAll();
}

async function loadBillFile(file: File, targetType: 'current' | 'prev'): Promise<void> {
  if (!ensureExcelJS()) return;
  const buf = await file.arrayBuffer();
  const wb = new globalThis.ExcelJS.Workbook();
  await wb.xlsx.load(buf);

  const mapping = autoDetectBillMapping(wb);
  const rawObj = { fileName: file.name, wb, mapping };
  if (targetType === 'current') AppState.currentRaw = rawObj;
  else AppState.prevRaw = rawObj;

  const parsed = extractBillDataFromWorkbook(wb, file.name, mapping);
  applyParsedBillToState(parsed, targetType);

  if (!mapping.confident) {
    showToast('서식이 표준과 달라 시트·열 매핑 확인창을 열었습니다. 열 위치를 확인해 주세요.', 'warning');
    openMappingModal(targetType);
  } else {
    showToast(`${targetType === 'current' ? '당월' : '전월'} 요금 로드 완료: ${parsed.detailRows.length}건`, 'success');
  }
}

async function downloadStandaloneHtml(): Promise<void> {
  if (window.location.protocol === 'file:') {
    showToast('현재 이미 단독실행 HTML 파일로 실행 중입니다. 이 파일 자체를 그대로 공유하시면 됩니다.', 'info');
    return;
  }
  try {
    const res = await fetch(`./${encodeURIComponent(STANDALONE_FILENAME)}?t=${Date.now()}`);
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    const htmlText = await res.text();
    triggerDownload(new Blob([htmlText], { type: 'text/html;charset=utf-8' }), STANDALONE_FILENAME);
    showToast(`개인정보 0% 단독실행 파일(${STANDALONE_FILENAME})을 저장했습니다.`, 'success');
  } catch {
    showToast('단독실행 파일은 GitHub Pages 배포 주소에서 내려받을 수 있습니다.', 'warning');
  }
}

function resetAppState(): void {
  AppState.master = null;
  AppState.current = null;
  AppState.prev = null;
  AppState.currentRaw = null;
  AppState.prevRaw = null;
  AppState.computed = null;
  AppState.manualAssignLog = [];
  AppState.removedLog = [];
  AppState.momFilter = 'all';
  AppState.detailSearch = '';
  AppState.detailDeptFilter = '';
  AppState.masterSearch = '';
  AppState.editingPhoneTarget = null;
  AppState.openColorPopover = null;
  AppState.excelSpareCols = 5;
  AppState.collapsedMasterDepts.clear();
  AppState.collapsedSummaryDepts.clear();
  AppState.collapsedExceptionSections.clear();
  AppState.collapsedMailManagers.clear();

  ['exBody-unregistered', 'exBody-duplicate', 'exBody-zeroBill', 'exBody-mom'].forEach(id => {
    $(id)?.classList.remove('hidden');
  });
  document.querySelectorAll<HTMLElement>('.btn-toggle-ex-sec').forEach(btn => {
    btn.textContent = '▾';
  });
  syncSpareColsLabel();
  closeMasterEditorModal();
  closeTemplateBuilderModal();
  closeMappingModal();
  closeHelpModal();
  closeConfirmModal();

  ['inputMaster', 'inputCurrent', 'inputPrev', 'detailSearchInput', 'masterSearchInput', 'replaceFromInput', 'replaceToInput'].forEach(id => {
    const el = $<HTMLInputElement>(id);
    if (el) el.value = '';
  });
  ['badgeMaster', 'badgeCurrent', 'badgePrev'].forEach(id => setFileBadge(id, '선택된 파일 없음', 'default'));
  ['metaMaster', 'metaCurrent', 'metaPrev'].forEach(id => {
    $(id).textContent = '';
    $(id).classList.add('hidden');
  });
  ['btnMapCurrent', 'btnMapPrev'].forEach(id => $(id).classList.add('hidden'));
  syncMomChipUI(document, 'all');
  $('addDetailRowForm').classList.add('hidden');
  recomputeAll();
  showToast('모든 데이터를 초기화했습니다.', 'info');
}

function bindDropZone(zoneId: string, inputId: string, handler: (file: File) => void): void {
  const zone = $(zoneId);
  const input = $<HTMLInputElement>(inputId);
  zone.addEventListener('click', e => {
    if ((e.target as HTMLElement).closest('button')) return;
    input.click();
  });
  input.addEventListener('change', e => {
    const f = (e.target as HTMLInputElement).files?.[0];
    if (f) handler(f);
    input.value = '';
  });
  zone.addEventListener('dragover', e => {
    e.preventDefault();
    zone.classList.add('drop-active');
  });
  zone.addEventListener('dragleave', () => zone.classList.remove('drop-active'));
  zone.addEventListener('drop', e => {
    e.preventDefault();
    zone.classList.remove('drop-active');
    const f = e.dataTransfer?.files?.[0];
    if (f) handler(f);
  });
}

function initApp(): void {
  $('appVersionBadge').textContent = APP_VERSION;
  if (typeof globalThis.ExcelJS === 'undefined') {
    $('cdnErrorBanner').classList.remove('hidden');
  }

  bindDropZone('dropMaster', 'inputMaster', async file => {
    try {
      if (!file.name.toLowerCase().endsWith('.json') && !ensureExcelJS()) return;
      const parsed = await parseMasterFile(file);
      AppState.master = parsed;
      AppState.manualAssignLog = [];
      AppState.removedLog = [];
      AppState.collapsedMasterDepts.clear();
      AppState.collapsedSummaryDepts.clear();
      AppState.collapsedMailManagers.clear();
      setFileBadge('badgeMaster', `${file.name} (${parsed.depts.length}개 부서)`, 'indigo');
      $('metaMaster').textContent = parsed.metaInfo || '';
      $('metaMaster').classList.toggle('hidden', !parsed.metaInfo);
      recomputeAll();
      showToast(`기준표 로드 완료: ${parsed.depts.length}개 부서`, 'success');
    } catch (err: any) {
      showToast(`기준표 오류: ${err?.message || err}`, 'error');
    }
  });

  bindDropZone('dropCurrent', 'inputCurrent', async file => {
    try {
      await loadBillFile(file, 'current');
    } catch (err: any) {
      showToast(`당월 파일 오류: ${err?.message || err}`, 'error');
    }
  });

  bindDropZone('dropPrev', 'inputPrev', async file => {
    try {
      await loadBillFile(file, 'prev');
    } catch (err: any) {
      showToast(`전월 파일 오류: ${err?.message || err}`, 'error');
    }
  });

  $('btnDownloadStandalone').addEventListener('click', downloadStandaloneHtml);
  $('btnLoadSample').addEventListener('click', () => {
    loadDemoSampleData(() => {
      recomputeAll();
      switchTab('summary');
    });
  });
  $('btnReset').addEventListener('click', resetAppState);
  $('btnDownloadTemplate').addEventListener('click', openTemplateBuilderModal);
  $('btnStartBlankMaster').addEventListener('click', () => startBlankMaster(recomputeAll));

  $('btnOpenMasterEditor').addEventListener('click', openMasterEditorModal);
  $('btnExportResult').addEventListener('click', exportResultExcel);
  $('btnExportMasterExcel').addEventListener('click', exportMasterExcel);
  $('btnExportMasterJson').addEventListener('click', exportMasterJson);

  document.querySelectorAll<HTMLElement>('.tab-btn').forEach(btn => {
    btn.addEventListener('click', () => switchTab((btn.dataset.tab as TabKey) || 'summary'));
  });

  bindSummaryTabEvents();
  bindDetailTabEvents(recomputeAll);
  bindExceptionsTabEvents(recomputeAll);
  bindMailTabEvents();
  bindMasterEditorEvents(recomputeAll);
  bindTemplateBuilderEvents(recomputeAll);
  bindMappingModalEvents(applyParsedBillToState);
  bindHelpModalEvents();

  document.addEventListener('keydown', e => {
    if (e.key !== 'Escape') return;
    if (!$('confirmModal').classList.contains('hidden')) {
      closeConfirmModal();
      return;
    }
    if (!$('templateBuilderModal').classList.contains('hidden')) {
      closeTemplateBuilderModal();
      return;
    }
    if (!$('helpModal').classList.contains('hidden')) {
      closeHelpModal();
      return;
    }
    if (!$('mappingModal').classList.contains('hidden')) {
      closeMappingModal();
      return;
    }
    if (!$('masterEditorModal').classList.contains('hidden')) {
      if (AppState.openColorPopover) {
        AppState.openColorPopover = null;
        renderMasterEditorModal();
      } else if (AppState.editingPhoneTarget) {
        AppState.editingPhoneTarget = null;
        renderMasterEditorModal();
      } else {
        closeMasterEditorModal();
      }
    }
  });
}

initApp();
