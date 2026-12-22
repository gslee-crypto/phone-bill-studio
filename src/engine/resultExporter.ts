import { APP_VERSION, EXCEL_HEADER_FILL, EXCEL_THIN_BORDER } from '../constants';
import { AppState } from '../state';
import type { BillData, ComputedSettlement, MasterData } from '../types';
import { ensureExcelJS, showToast, triggerDownload } from '../utils/dom';
import { colIndexToLetter } from '../utils/excelColor';
import { formatMoney, getTodayStamp, sanitizeHex } from '../utils/format';

export interface ResultExportContext {
  master: MasterData | null;
  current: BillData | null;
  prev: BillData | null;
  computed: ComputedSettlement;
}

export function writeDetailSheet(wb: any, ctx: ResultExportContext): void {
  const ws = wb.addWorksheet('번호별요금');
  const headerRow = ws.addRow(['부서번호', '부서명', '성명', '전화번호', '전화요금']);
  headerRow.height = 24;
  for (let c = 1; c <= 5; c++) {
    const cell = headerRow.getCell(c);
    cell.font = { name: '맑은 고딕', size: 10, bold: true, color: { argb: 'FF1E293B' } };
    cell.alignment = { vertical: 'middle', horizontal: 'center' };
    cell.fill = EXCEL_HEADER_FILL;
    cell.border = EXCEL_THIN_BORDER;
  }

  const deptOrderMap = new Map<string, number>();
  (ctx.master?.depts || []).forEach((d, idx) => {
    if (!deptOrderMap.has(d.deptNum)) deptOrderMap.set(d.deptNum, idx);
  });
  const details = ctx.computed.classifiedDetails.slice().sort((a, b) => {
    const oa = deptOrderMap.has(a.deptNum) ? deptOrderMap.get(a.deptNum)! : 999999;
    const ob = deptOrderMap.has(b.deptNum) ? deptOrderMap.get(b.deptNum)! : 999999;
    if (oa !== ob) return oa - ob;
    return a.deptNum.localeCompare(b.deptNum, 'ko');
  });

  // PASS 1: Sequential detail rows (zero blank rows guaranteed)
  let prevDept = '';
  const deptFirstRows: Array<{ deptNum: string; startRow: number }> = [];

  details.forEach(r => {
    const isNewDept = r.deptNum !== prevDept;
    const row = ws.addRow([r.deptNum, r.deptName, r.userName, r.phone, r.amount]);
    row.height = 21;
    const bgHex = sanitizeHex(r.colorHex, 'FFFFFF');

    if (isNewDept) {
      deptFirstRows.push({ deptNum: r.deptNum, startRow: row.number });
      prevDept = r.deptNum;
    }

    for (let c = 1; c <= 5; c++) {
      const cell = row.getCell(c);
      cell.font = {
        name: '맑은 고딕',
        size: 10,
        bold: !r.matched && (c === 3 || c === 4),
        color: { argb: r.matched ? 'FF1E293B' : 'FFB91C1C' }
      };
      cell.alignment = { vertical: 'middle', horizontal: c === 5 ? 'right' : c === 2 ? 'left' : 'center' };
      if (c === 1 || c === 4) cell.numFmt = '@';
      if (c === 5) cell.numFmt = '#,##0';
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + bgHex } };
      cell.border = {
        ...EXCEL_THIN_BORDER,
        top: isNewDept ? { style: 'medium', color: { argb: 'FF991B1B' } } : EXCEL_THIN_BORDER.top
      };
    }
  });

  // PASS 2: Right-side department summary blocks via getCell()
  let nextAllowedSummaryRow = 2;
  let maxRightCol = 10;

  for (const { deptNum, startRow } of deptFirstRows) {
    const matchedEntries = ctx.computed.byDeptList.filter(d => d.deptNum === deptNum);
    const combinedSummaryRows = matchedEntries.flatMap(d => d.summaryRows);
    if (combinedSummaryRows.length === 0) continue;

    const combinedTotal = matchedEntries.reduce((s, d) => s + d.groupTotal, 0);
    const sRowIdx = Math.max(startRow, nextAllowedSummaryRow);

    [sRowIdx, sRowIdx + 1, sRowIdx + 2].forEach(rIdx => {
      const rObj = ws.getRow(rIdx);
      if (!rObj.height) rObj.height = 21;
    });

    combinedSummaryRows.forEach((acc, aIdx) => {
      const col = 7 + aIdx;
      const hex = sanitizeHex(acc.colorHex);
      const c1 = ws.getCell(sRowIdx, col);
      const c2 = ws.getCell(sRowIdx + 1, col);
      const c3 = ws.getCell(sRowIdx + 2, col);
      c1.value = acc.code;
      c2.value = acc.manager;
      c3.value = acc.total;
      c3.numFmt = '#,##0';
      [c1, c2, c3].forEach((cc, i) => {
        cc.font = { name: '맑은 고딕', size: 10, bold: i === 2, color: { argb: 'FF1E293B' } };
        cc.alignment = { vertical: 'middle', horizontal: i === 2 ? 'right' : 'center' };
        cc.border = EXCEL_THIN_BORDER;
        if (i < 2) cc.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + hex } };
        else cc.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFFFF' } };
      });
    });

    const totCol = 7 + combinedSummaryRows.length;
    if (totCol > maxRightCol) maxRightCol = totCol;

    ws.mergeCells(sRowIdx, totCol, sRowIdx + 1, totCol);
    const totLbl1 = ws.getCell(sRowIdx, totCol);
    const totLbl2 = ws.getCell(sRowIdx + 1, totCol);
    totLbl1.value = '부서 합계';
    [totLbl1, totLbl2].forEach(cc => {
      cc.font = { name: '맑은 고딕', size: 9, bold: true, color: { argb: 'FF334155' } };
      cc.alignment = { vertical: 'middle', horizontal: 'center' };
      cc.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
      cc.border = EXCEL_THIN_BORDER;
    });

    const totCell = ws.getCell(sRowIdx + 2, totCol);
    const firstAccLetter = colIndexToLetter(7);
    const lastAccLetter = colIndexToLetter(totCol - 1);
    totCell.value = { formula: `SUM(${firstAccLetter}${sRowIdx + 2}:${lastAccLetter}${sRowIdx + 2})`, result: combinedTotal };
    totCell.numFmt = '#,##0';
    totCell.font = { name: '맑은 고딕', size: 10, bold: true, color: { argb: 'FF0F172A' } };
    totCell.alignment = { vertical: 'middle', horizontal: 'right' };
    totCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
    totCell.border = EXCEL_THIN_BORDER;

    nextAllowedSummaryRow = sRowIdx + 3;
  }

  ws.getColumn(1).width = 11;
  ws.getColumn(2).width = 24;
  ws.getColumn(3).width = 12;
  ws.getColumn(4).width = 12;
  ws.getColumn(5).width = 14;
  ws.getColumn(6).width = 4;
  for (let c = 7; c <= maxRightCol; c++) ws.getColumn(c).width = 14;

  ws.views = [{ state: 'frozen', ySplit: 1 }];
  ws.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };
}

export function writeDeptSummarySheet(wb: any, ctx: ResultExportContext): void {
  const ws = wb.addWorksheet('부서별요금');
  const hRow = ws.addRow(['부서번호', '부서명', '전화요금', '회선 수']);
  hRow.height = 24;
  hRow.eachCell((cell: any) => {
    cell.font = { name: '맑은 고딕', size: 10, bold: true, color: { argb: 'FF1E293B' } };
    cell.alignment = { vertical: 'middle', horizontal: 'center' };
    cell.fill = EXCEL_HEADER_FILL;
    cell.border = EXCEL_THIN_BORDER;
  });

  let sumTotal = 0;
  let sumLines = 0;
  for (const d of ctx.computed.byDeptList) {
    const tVal = d.refTotal ?? d.groupTotal;
    const cVal = d.refCount ?? d.groupLines;
    sumTotal += tVal;
    sumLines += cVal;
    const row = ws.addRow([d.deptNum, d.deptName, tVal, cVal]);
    row.height = 22;
    row.getCell(1).numFmt = '@';
    row.getCell(3).numFmt = '#,##0';
    row.getCell(4).numFmt = '#,##0';
    row.eachCell((cell: any, c: number) => {
      cell.font = { name: '맑은 고딕', size: 10, color: { argb: 'FF1E293B' } };
      cell.alignment = { vertical: 'middle', horizontal: c >= 3 ? 'right' : c === 2 ? 'left' : 'center' };
      cell.border = EXCEL_THIN_BORDER;
    });
  }

  const lastDataRow = ws.rowCount;
  const totRow = ws.addRow(['총 합계', '', null, null]);
  totRow.height = 24;
  ws.mergeCells(totRow.number, 1, totRow.number, 2);
  if (lastDataRow >= 2) {
    totRow.getCell(3).value = { formula: `SUM(C2:C${lastDataRow})`, result: sumTotal };
    totRow.getCell(4).value = { formula: `SUM(D2:D${lastDataRow})`, result: sumLines };
  } else {
    totRow.getCell(3).value = 0;
    totRow.getCell(4).value = 0;
  }
  totRow.getCell(3).numFmt = '#,##0';
  totRow.getCell(4).numFmt = '#,##0';
  for (let c = 1; c <= 4; c++) {
    const cell = totRow.getCell(c);
    cell.font = { name: '맑은 고딕', size: 10, bold: true, color: { argb: 'FF0F172A' } };
    cell.alignment = { vertical: 'middle', horizontal: c >= 3 ? 'right' : 'center' };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
    cell.border = EXCEL_THIN_BORDER;
  }

  ws.getColumn(1).width = 12;
  ws.getColumn(2).width = 26;
  ws.getColumn(3).width = 16;
  ws.getColumn(4).width = 12;

  ws.views = [{ state: 'frozen', ySplit: 1 }];
  ws.pageSetup = { orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };
}

export function writeAISummarySheet(wb: any, ctx: ResultExportContext): void {
  const ws = wb.addWorksheet('1.부서별_계정요약');
  const titleRow = ws.addRow([ctx.current?.titleText || `전화요금 정산 (${getTodayStamp()})`]);
  titleRow.height = 28;
  ws.mergeCells('A1:H1');
  ws.getCell('A1').font = { name: '맑은 고딕', size: 13, bold: true, color: { argb: 'FF0F172A' } };
  ws.getCell('A1').alignment = { vertical: 'middle', horizontal: 'center' };

  const spacer = ws.addRow([]);
  spacer.height = 8;

  const headerRow = ws.addRow(['부서번호', '부서명', '집행계정', '계정책임자', '회선 수', '계정별 합계', '부서 합계', '정산 검증']);
  headerRow.height = 24;
  headerRow.eachCell((cell: any) => {
    cell.font = { name: '맑은 고딕', size: 10, bold: true, color: { argb: 'FF1E293B' } };
    cell.alignment = { vertical: 'middle', horizontal: 'center' };
    cell.fill = EXCEL_HEADER_FILL;
    cell.border = EXCEL_THIN_BORDER;
  });

  let curRow = 4;
  const firstDataRow = 4;
  for (const deptObj of ctx.computed.byDeptList) {
    if (deptObj.summaryRows.length === 0) continue;
    const startRow = curRow;
    const endRow = curRow + deptObj.summaryRows.length - 1;

    const statusStyle =
      deptObj.status === '일치'
        ? { fill: 'FFDCFCE7', font: 'FF15803D' }
        : deptObj.status === '불일치'
          ? { fill: 'FFFEE2E2', font: 'FFB91C1C' }
          : { fill: 'FFF8FAFC', font: 'FF64748B' };

    deptObj.summaryRows.forEach((r, idx) => {
      const isFirst = idx === 0;
      const row = ws.addRow([
        deptObj.deptNum,
        deptObj.deptName,
        r.code,
        r.manager,
        r.count,
        r.total,
        isFirst ? { formula: `SUM(F${startRow}:F${endRow})`, result: deptObj.groupTotal } : null,
        isFirst ? deptObj.status : null
      ]);
      row.height = 22;
      const hex = sanitizeHex(r.colorHex);
      for (let c = 1; c <= 8; c++) {
        const cell = row.getCell(c);
        cell.font = {
          name: '맑은 고딕',
          size: 10,
          bold: c === 1 || c === 7 || c === 8,
          color: { argb: c === 8 ? statusStyle.font : 'FF1E293B' }
        };
        cell.alignment = {
          vertical: 'middle',
          horizontal: c === 5 || c === 6 || c === 7 ? 'right' : c === 2 ? 'left' : 'center'
        };
        if (c === 1) cell.numFmt = '@';
        if (c === 5 || c === 6 || c === 7) cell.numFmt = '#,##0';
        if (c === 3 || c === 4) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + hex } };
        } else if (c === 8) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: statusStyle.fill } };
        } else if (c === 1 || c === 2 || c === 7) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFAFAFA' } };
        }
        cell.border = EXCEL_THIN_BORDER;
      }
      curRow++;
    });

    if (endRow > startRow) {
      ws.mergeCells(startRow, 1, endRow, 1);
      ws.mergeCells(startRow, 2, endRow, 2);
      ws.mergeCells(startRow, 7, endRow, 7);
      ws.mergeCells(startRow, 8, endRow, 8);
    }
  }

  const lastDataRow = curRow - 1;
  const totRow = ws.addRow([
    '총 합계',
    '',
    '',
    '',
    lastDataRow >= firstDataRow ? { formula: `SUM(E${firstDataRow}:E${lastDataRow})`, result: ctx.computed.totalLines } : 0,
    lastDataRow >= firstDataRow ? { formula: `SUM(F${firstDataRow}:F${lastDataRow})`, result: ctx.computed.totalAmount } : 0,
    lastDataRow >= firstDataRow ? { formula: `SUM(G${firstDataRow}:G${lastDataRow})`, result: ctx.computed.totalAmount } : 0,
    `${ctx.computed.totalDeptCount}개 부서`
  ]);
  totRow.height = 24;
  ws.mergeCells(curRow, 1, curRow, 4);
  for (let c = 1; c <= 8; c++) {
    const cell = totRow.getCell(c);
    cell.font = { name: '맑은 고딕', size: 10, bold: true, color: { argb: 'FF0F172A' } };
    cell.alignment = { vertical: 'middle', horizontal: c >= 5 && c <= 7 ? 'right' : 'center' };
    if (c >= 5 && c <= 7) cell.numFmt = '#,##0';
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
    cell.border = EXCEL_THIN_BORDER;
  }

  ws.getColumn(1).width = 11;
  ws.getColumn(2).width = 24;
  ws.getColumn(3).width = 14;
  ws.getColumn(4).width = 13;
  ws.getColumn(5).width = 10;
  ws.getColumn(6).width = 15;
  ws.getColumn(7).width = 15;
  ws.getColumn(8).width = 14;

  ws.views = [{ state: 'frozen', ySplit: 3 }];
  ws.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };
}

export function writeAuditLogSheet(wb: any, ctx: ResultExportContext): void {
  const ws = wb.addWorksheet('_검증로그');
  const c = ctx.computed;
  const activeZeros = c.zeroBills.filter(z => !z.isRemoved);

  const summaryRows = [
    ['항목', '내용', '비고'],
    ['스튜디오 버전', APP_VERSION, ''],
    ['생성 일시', new Date().toLocaleString('ko-KR'), ''],
    ['기준표 파일', ctx.master?.fileName || '-', ctx.master?.metaInfo || ''],
    ['당월 요금 파일', ctx.current?.fileName || '-', ctx.current?.metaInfo || ''],
    ['전월 요금 파일', ctx.prev?.fileName || '-', ctx.prev?.metaInfo || ''],
    ['총 분할 금액', `${formatMoney(c.totalAmount)}원 (${c.totalLines}회선)`, `${c.matchedDeptCount}/${c.totalDeptCount} 부서 일치`],
    ['미등록 번호 건수', `${c.unregistered.length}건`, c.unregistered.length > 0 ? '하단 상세 목록 확인' : '이상 없음'],
    ['중복 등록·청구 건수', `${c.duplicates.length}건`, c.duplicates.length > 0 ? '하단 상세 목록 확인' : '이상 없음'],
    ['0원/미청구 건수', `${activeZeros.length}건`, activeZeros.length > 0 ? '하단 상세 목록 확인' : '이상 없음']
  ];

  summaryRows.forEach((r, idx) => {
    const row = ws.addRow(r);
    row.height = idx === 0 ? 24 : 21;
    row.eachCell((cell: any, colIdx: number) => {
      cell.font = { name: '맑은 고딕', size: 10, bold: idx === 0 || colIdx === 1, color: { argb: 'FF1E293B' } };
      cell.alignment = { vertical: 'middle', horizontal: colIdx === 1 ? 'center' : 'left' };
      cell.border = EXCEL_THIN_BORDER;
      if (idx === 0) cell.fill = EXCEL_HEADER_FILL;
      else if (colIdx === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
    });
  });

  const addSectionTable = (title: string, headers: string[], items: string[][]) => {
    if (!items.length) return;
    ws.addRow([]);
    const tRow = ws.addRow([title, '', '']);
    tRow.height = 22;
    ws.mergeCells(tRow.number, 1, tRow.number, 3);
    tRow.getCell(1).font = { name: '맑은 고딕', size: 10, bold: true, color: { argb: 'FF1E293B' } };
    tRow.getCell(1).alignment = { vertical: 'middle', horizontal: 'left' };

    const hRow = ws.addRow(headers);
    hRow.height = 22;
    hRow.eachCell((cell: any) => {
      cell.font = { name: '맑은 고딕', size: 10, bold: true, color: { argb: 'FF1E293B' } };
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
      cell.fill = EXCEL_HEADER_FILL;
      cell.border = EXCEL_THIN_BORDER;
    });

    items.forEach(arr => {
      const row = ws.addRow(arr);
      row.height = 20;
      row.eachCell((cell: any, colIdx: number) => {
        cell.font = { name: '맑은 고딕', size: 10, color: { argb: 'FF334155' } };
        cell.alignment = { vertical: 'middle', horizontal: colIdx === 1 ? 'center' : 'left' };
        cell.numFmt = '@';
        cell.border = EXCEL_THIN_BORDER;
      });
    });
  };

  addSectionTable(
    '■ 미등록 번호 상세 목록',
    ['부서번호 / 내선번호', '부서명 / 성명', '당월 요금'],
    c.unregistered.map(r => [`${r.deptNum} / ${r.phone}`, `${r.deptName || '-'} / ${r.userName || '-'}`, `${formatMoney(r.amount)}원`])
  );

  addSectionTable(
    '■ 중복 등록 · 당월 중복 청구 목록',
    ['구분 / 내선번호', '상세 내역', '건수'],
    c.duplicates.map(d =>
      d.kind === 'billing'
        ? [
            `당월 중복청구 / ${d.phone}`,
            `${d.deptNum} 부서 (${d.rows.map(r => `${r.userName || '-'}:${formatMoney(r.amount)}원`).join(', ')})`,
            `${d.rows.length}건`
          ]
        : [`기준표 중복 / ${d.phone}`, d.occs.map(o => `${o.deptNum}(${o.code}/${o.manager})`).join(', '), `${d.occs.length}곳`]
    )
  );

  addSectionTable(
    '■ 0원 / 미청구 번호 목록',
    ['유형 / 내선번호', '부서 / 집행계정', '계정책임자'],
    activeZeros.map(z => [
      `${z.kind === 'zero_amount' ? '0원 청구' : '미청구'} / ${z.phone}`,
      `${z.deptNum} ${z.deptName} / ${z.code}`,
      z.manager || '-'
    ])
  );

  ws.getColumn(1).width = 24;
  ws.getColumn(2).width = 48;
  ws.getColumn(3).width = 26;

  ws.views = [{ state: 'frozen', ySplit: 1 }];
  ws.pageSetup = { orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };
}

export function buildResultWorkbook(ctx: ResultExportContext): any {
  const wb = new globalThis.ExcelJS.Workbook();
  writeAISummarySheet(wb, ctx);
  writeDetailSheet(wb, ctx);
  writeDeptSummarySheet(wb, ctx);
  writeAuditLogSheet(wb, ctx);
  return wb;
}

export async function exportResultExcel(): Promise<void> {
  if (!ensureExcelJS()) return;
  if (!AppState.master) {
    showToast('기준표 파일(.xlsx 또는 .json)을 먼저 업로드해 주세요.', 'warning');
    return;
  }
  if (!AppState.current || !AppState.computed) {
    showToast('저장할 당월 요금 데이터가 없습니다.', 'warning');
    return;
  }
  const wb = buildResultWorkbook({
    master: AppState.master,
    current: AppState.current,
    prev: AppState.prev,
    computed: AppState.computed
  });
  const buf = await wb.xlsx.writeBuffer();
  triggerDownload(
    new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
    `전화요금_분할완료_${getTodayStamp()}.xlsx`
  );
  showToast('분할·검증 결과 엑셀(.xlsx)을 저장했습니다.', 'success');
}
