import { detectDetailHeaders, extractBillDataFromWorkbook } from '../parsers/billParser';
import { AppState } from '../state';
import type { BillData, BillMapping } from '../types';
import { $, showToast } from '../utils/dom';
import { colIndexToLetter } from '../utils/excelColor';
import { escapeHtml, normalizeStr } from '../utils/format';

export function populateMappingColumnsAndPreview(wb: any, presetMap?: Partial<BillMapping>): void {
  const sheetName = $<HTMLSelectElement>('mapDetailSheet').value;
  const headerRowIdx = Number($<HTMLSelectElement>('mapHeaderRow').value) || 1;
  const ws = wb.getWorksheet(sheetName) || wb.worksheets[0];
  if (!ws) return;

  const maxCols = Math.max(6, Math.min(25, ws.columnCount || 10));
  const hRow = ws.getRow(headerRowIdx);
  const colOptions = (allowNone: boolean) => {
    let html = allowNone ? `<option value="0">(선택 안 함)</option>` : '';
    for (let c = 1; c <= maxCols; c++) {
      const label = normalizeStr(hRow.getCell(c).value);
      html += `<option value="${c}">${colIndexToLetter(c)}열${label ? ` (${escapeHtml(label)})` : ''}</option>`;
    }
    return html;
  };

  $('mapColDeptNum').innerHTML = colOptions(false);
  $('mapColDeptName').innerHTML = colOptions(true);
  $('mapColUser').innerHTML = colOptions(true);
  $('mapColPhone').innerHTML = colOptions(false);
  $('mapColAmount').innerHTML = colOptions(false);

  const det = detectDetailHeaders(ws);
  const m = {
    cDeptNum: presetMap?.cDeptNum ?? det.cDeptNum,
    cDeptName: presetMap?.cDeptName ?? det.cDeptName,
    cUser: presetMap?.cUser ?? det.cUser,
    cPhone: presetMap?.cPhone ?? det.cPhone,
    cAmount: presetMap?.cAmount ?? det.cAmount
  };
  $<HTMLSelectElement>('mapColDeptNum').value = String(m.cDeptNum > 0 ? m.cDeptNum : 1);
  $<HTMLSelectElement>('mapColDeptName').value = String(m.cDeptName >= 0 ? m.cDeptName : 2);
  $<HTMLSelectElement>('mapColUser').value = String(m.cUser >= 0 ? m.cUser : 3);
  $<HTMLSelectElement>('mapColPhone').value = String(m.cPhone > 0 ? m.cPhone : 4);
  $<HTMLSelectElement>('mapColAmount').value = String(m.cAmount > 0 ? m.cAmount : 5);

  const previewCols = Math.min(maxCols, 12);
  let html = `<thead class="bg-slate-100 text-slate-600 border-b border-slate-200"><tr><th class="px-2 py-1.5 text-center w-10">행</th>`;
  for (let c = 1; c <= previewCols; c++) {
    html += `<th class="px-2 py-1.5 text-center">${colIndexToLetter(c)}열</th>`;
  }
  html += `</tr></thead><tbody class="divide-y divide-slate-100">`;
  for (let r = 1; r <= Math.min(6, ws.rowCount); r++) {
    const isH = r === headerRowIdx;
    html += `<tr class="${isH ? 'bg-indigo-50 font-bold text-indigo-800' : 'bg-white'}"><td class="px-2 py-1 text-center text-slate-400">${r}</td>`;
    for (let c = 1; c <= previewCols; c++) {
      html += `<td class="px-2 py-1 truncate max-w-[120px]">${escapeHtml(normalizeStr(ws.getRow(r).getCell(c).value))}</td>`;
    }
    html += `</tr>`;
  }
  html += `</tbody>`;
  $('mappingPreviewTable').innerHTML = html;
}

export function openMappingModal(targetType: 'current' | 'prev'): void {
  const raw = targetType === 'current' ? AppState.currentRaw : AppState.prevRaw;
  if (!raw) {
    showToast('매핑할 엑셀 파일이 로드되어 있지 않습니다.', 'warning');
    return;
  }
  AppState.mappingTarget = targetType;
  $('mappingModalTitle').textContent = `${targetType === 'current' ? '당월' : '전월'} 파일 시트 · 열 매핑 설정 (${raw.fileName})`;

  const sheetOpts = raw.wb.worksheets
    .map((s: any) => `<option value="${escapeHtml(s.name)}">${escapeHtml(s.name)}</option>`)
    .join('');
  $('mapDetailSheet').innerHTML = sheetOpts;
  $<HTMLSelectElement>('mapDetailSheet').value = raw.mapping.detailSheetName;

  $('mapDeptSheet').innerHTML = `<option value="">(사용 안 함)</option>` + sheetOpts;
  $<HTMLSelectElement>('mapDeptSheet').value = raw.mapping.deptSheetName || '';

  $('mapHeaderRow').innerHTML = Array.from({ length: 10 }, (_, i) => `<option value="${i + 1}">${i + 1}행</option>`).join('');
  $<HTMLSelectElement>('mapHeaderRow').value = String(raw.mapping.headerRow || 1);

  populateMappingColumnsAndPreview(raw.wb, raw.mapping);
  $('mappingModal').classList.remove('hidden');
  document.body.classList.add('overflow-hidden');
}

export function closeMappingModal(): void {
  $('mappingModal').classList.add('hidden');
  document.body.classList.remove('overflow-hidden');
  AppState.mappingTarget = null;
}

export function bindMappingModalEvents(onApply: (parsed: BillData, target: 'current' | 'prev') => void): void {
  $('btnMapCurrent').addEventListener('click', e => {
    e.stopPropagation();
    openMappingModal('current');
  });
  $('btnMapPrev').addEventListener('click', e => {
    e.stopPropagation();
    openMappingModal('prev');
  });
  $('btnCloseMappingModal').addEventListener('click', closeMappingModal);
  $('btnCancelMapping').addEventListener('click', closeMappingModal);
  $('mappingModal').addEventListener('click', e => {
    if (e.target === $('mappingModal')) closeMappingModal();
  });

  $('mapDetailSheet').addEventListener('change', () => {
    const raw = AppState.mappingTarget === 'current' ? AppState.currentRaw : AppState.prevRaw;
    if (!raw) return;
    const ws = raw.wb.getWorksheet($<HTMLSelectElement>('mapDetailSheet').value);
    if (ws) {
      const det = detectDetailHeaders(ws);
      $<HTMLSelectElement>('mapHeaderRow').value = String(det.headerRow);
      populateMappingColumnsAndPreview(raw.wb, det);
    }
  });

  $('mapHeaderRow').addEventListener('change', () => {
    const raw = AppState.mappingTarget === 'current' ? AppState.currentRaw : AppState.prevRaw;
    if (!raw) return;
    populateMappingColumnsAndPreview(raw.wb, {
      cDeptNum: Number($<HTMLSelectElement>('mapColDeptNum').value),
      cDeptName: Number($<HTMLSelectElement>('mapColDeptName').value),
      cUser: Number($<HTMLSelectElement>('mapColUser').value),
      cPhone: Number($<HTMLSelectElement>('mapColPhone').value),
      cAmount: Number($<HTMLSelectElement>('mapColAmount').value)
    });
  });

  $('btnApplyMapping').addEventListener('click', () => {
    const target = AppState.mappingTarget;
    const raw = target === 'current' ? AppState.currentRaw : AppState.prevRaw;
    if (!raw || !target) return;
    const newMapping: BillMapping = {
      detailSheetName: $<HTMLSelectElement>('mapDetailSheet').value,
      deptSheetName: $<HTMLSelectElement>('mapDeptSheet').value,
      headerRow: Number($<HTMLSelectElement>('mapHeaderRow').value) || 1,
      cDeptNum: Number($<HTMLSelectElement>('mapColDeptNum').value) || 1,
      cDeptName: Number($<HTMLSelectElement>('mapColDeptName').value) || 0,
      cUser: Number($<HTMLSelectElement>('mapColUser').value) || 0,
      cPhone: Number($<HTMLSelectElement>('mapColPhone').value) || 4,
      cAmount: Number($<HTMLSelectElement>('mapColAmount').value) || 5,
      confident: true
    };
    raw.mapping = newMapping;
    try {
      const parsed = extractBillDataFromWorkbook(raw.wb, raw.fileName, newMapping);
      onApply(parsed, target);
      closeMappingModal();
      showToast(`매핑을 적용해 ${parsed.detailRows.length}건을 다시 불러왔습니다.`, 'success');
    } catch (err: any) {
      showToast(`매핑 적용 오류: ${err?.message || err}`, 'error');
    }
  });
}
