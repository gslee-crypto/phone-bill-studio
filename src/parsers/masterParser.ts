import { PASTEL_PALETTE } from '../constants';
import type { MasterData, MasterDept } from '../types';
import { colIndexToLetter, extractCellFillHex } from '../utils/excelColor';
import { normalizePhone, normalizeStr, sanitizeHex } from '../utils/format';

export function getMergedEndCol(ws: any, rowIdx: number, colIdx: number): number {
  try {
    const merges: string[] = ws.model?.merges || [];
    for (const ref of merges) {
      const [startRef, endRef] = ref.split(':');
      if (!endRef) continue;
      const sCell = ws.getCell(startRef);
      const eCell = ws.getCell(endRef);
      if (sCell.row <= rowIdx && rowIdx <= eCell.row && sCell.col <= colIdx && colIdx <= eCell.col) {
        return eCell.col;
      }
    }
  } catch {
    // ignore
  }
  return -1;
}

export function parseMasterJsonText(text: string, fileName: string): MasterData {
  const data = JSON.parse(text);
  if (!Array.isArray(data.depts)) {
    throw new Error('유효한 기준표 JSON 형식이 아닙니다 (depts 배열 필요).');
  }
  const depts: MasterDept[] = data.depts.map((d: any) => ({
    deptNum: normalizeStr(d.deptNum),
    deptName: normalizeStr(d.deptName),
    accounts: (d.accounts || []).map((a: any, idx: number) => ({
      code: normalizeStr(a.code),
      manager: normalizeStr(a.manager),
      colorHex: sanitizeHex(a.colorHex, PASTEL_PALETTE[idx % PASTEL_PALETTE.length].hex),
      phones: (a.phones || []).map(normalizePhone).filter(Boolean)
    }))
  }));
  return { fileName, metaInfo: 'JSON 형식', depts };
}

export function parseMasterWorkbook(wb: any, fileName: string): MasterData {
  const ws = wb.worksheets.find((s: any) => s.name.includes('계정분할')) || wb.worksheets[0];
  if (!ws) throw new Error('기준표 시트를 찾을 수 없습니다.');

  let bestRow = -1;
  let bestScore = 0;
  let bestCols = { deptNum: -1, deptName: -1, code: -1, manager: -1, phoneStart: -1 };

  for (let r = 1; r <= Math.min(10, ws.rowCount); r++) {
    const row = ws.getRow(r);
    const cols = { deptNum: -1, deptName: -1, code: -1, manager: -1, phoneStart: -1 };
    row.eachCell({ includeEmpty: false }, (cell: any, c: number) => {
      const v = normalizeStr(cell.value).replace(/\s+/g, '');
      if (!v) return;
      if (cols.deptNum === -1 && v.includes('부서번호')) cols.deptNum = c;
      else if (cols.deptName === -1 && (v.includes('사용부서') || v.includes('부서명'))) cols.deptName = c;
      else if (cols.code === -1 && (v.includes('집행계정') || v.includes('실행계정') || v === '계정')) cols.code = c;
      else if (cols.manager === -1 && (v.includes('계정책임자') || v.includes('책임자'))) cols.manager = c;
      else if (cols.phoneStart === -1 && (v.includes('전화번호') || v.includes('내선번호') || v === '내선')) cols.phoneStart = c;
    });
    const score = Object.values(cols).filter(v => v !== -1).length;
    if (cols.code !== -1 && cols.phoneStart !== -1 && score > bestScore) {
      bestScore = score;
      bestRow = r;
      bestCols = cols;
    }
  }

  if (bestRow === -1) {
    throw new Error('기준표 헤더(집행계정, 전화번호/내선번호)를 찾을 수 없습니다.');
  }

  const headerRowIdx = bestRow;
  const colCode = bestCols.code;
  const colPhoneStart = bestCols.phoneStart;
  const colDeptNum = bestCols.deptNum !== -1 ? bestCols.deptNum : Math.max(1, colCode - 2);
  const colDeptName = bestCols.deptName !== -1 ? bestCols.deptName : Math.max(2, colCode - 1);
  const colManager = bestCols.manager !== -1 ? bestCols.manager : colCode + 1;

  let colPhoneEnd = getMergedEndCol(ws, headerRowIdx, colPhoneStart);
  const hRow = ws.getRow(headerRowIdx);
  const maxScan = Math.min(ws.columnCount, colPhoneStart + 40);
  if (colPhoneEnd === -1) {
    colPhoneEnd = maxScan;
    for (let c = colPhoneStart + 1; c <= maxScan; c++) {
      const hv = normalizeStr(hRow.getCell(c).value);
      if (hv && !hv.includes('전화') && !hv.includes('내선')) {
        colPhoneEnd = c - 1;
        break;
      }
    }
  } else {
    for (let c = colPhoneEnd + 1; c <= maxScan; c++) {
      const hv = normalizeStr(hRow.getCell(c).value);
      if (hv) break;
      colPhoneEnd = c;
    }
  }

  const deptMap = new Map<string, MasterDept>();
  const deptOrder: MasterDept[] = [];
  let lastDeptNum = '';
  let lastDeptName = '';

  for (let r = headerRowIdx + 1; r <= ws.rowCount; r++) {
    const row = ws.getRow(r);
    const rawDeptNum = normalizeStr(row.getCell(colDeptNum).value);
    const rawDeptName = normalizeStr(row.getCell(colDeptName).value);
    if (rawDeptNum) lastDeptNum = rawDeptNum;
    if (rawDeptName) lastDeptName = rawDeptName;

    const code = normalizeStr(row.getCell(colCode).value);
    if (!code || !lastDeptNum) continue;

    const manager = normalizeStr(row.getCell(colManager).value);
    const colorHex = extractCellFillHex(row.getCell(colCode), PASTEL_PALETTE[r % PASTEL_PALETTE.length].hex);

    const phones: string[] = [];
    for (let c = colPhoneStart; c <= colPhoneEnd; c++) {
      const rawVal = normalizeStr(row.getCell(c).value);
      if (!rawVal) continue;
      if (/[가-힣a-zA-Z]{2,}/.test(rawVal) || rawVal.length > 15) continue;
      const p = normalizePhone(rawVal);
      if (p) phones.push(p);
    }

    if (!deptMap.has(lastDeptNum)) {
      const deptObj: MasterDept = { deptNum: lastDeptNum, deptName: lastDeptName, accounts: [] };
      deptMap.set(lastDeptNum, deptObj);
      deptOrder.push(deptObj);
    }
    deptMap.get(lastDeptNum)!.accounts.push({ code, manager, colorHex, phones });
  }

  if (deptOrder.length === 0) {
    throw new Error('기준표에서 유효한 부서·계정 데이터를 찾지 못했습니다.');
  }
  const metaInfo = `인식: [${ws.name}] ${headerRowIdx}행 헤더 · ${colIndexToLetter(colPhoneStart)}~${colIndexToLetter(colPhoneEnd)}열`;
  return { fileName, metaInfo, depts: deptOrder };
}

export async function parseMasterFile(file: File): Promise<MasterData> {
  const ext = file.name.split('.').pop()?.toLowerCase() || '';
  if (ext === 'json') {
    const text = await file.text();
    return parseMasterJsonText(text, file.name);
  }
  const buf = await file.arrayBuffer();
  const wb = new globalThis.ExcelJS.Workbook();
  await wb.xlsx.load(buf);
  return parseMasterWorkbook(wb, file.name);
}
