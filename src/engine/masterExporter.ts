import { APP_VERSION, EXCEL_HEADER_FILL, EXCEL_THIN_BORDER, PASTEL_PALETTE } from '../constants';
import { AppState } from '../state';
import type { MasterData, MasterDept } from '../types';
import { ensureExcelJS, showToast, triggerDownload } from '../utils/dom';
import { colIndexToLetter } from '../utils/excelColor';
import { getTodayStamp, normalizePhone, sanitizeHex } from '../utils/format';

export function getEffectiveMasterDepts(master: MasterData | null = AppState.master): MasterDept[] {
  if (!master) return [];
  return master.depts.map(dept => ({
    deptNum: dept.deptNum,
    deptName: dept.deptName,
    accounts: dept.accounts.map(acc => ({
      code: acc.code,
      manager: acc.manager,
      colorHex: sanitizeHex(acc.colorHex),
      phones: acc.phones.map(normalizePhone).filter(Boolean)
    }))
  }));
}

export function buildMasterWorkbook(
  depts: MasterDept[],
  {
    isTemplate = false,
    spareCols = 5,
    minPhoneCols = 10
  }: { isTemplate?: boolean; spareCols?: number; minPhoneCols?: number } = {}
): { wb: any; totalPhoneCols: number; spareActual: number } {
  const wb = new globalThis.ExcelJS.Workbook();
  const ws = wb.addWorksheet('계정분할');

  const maxPhones = depts.reduce((m, d) => Math.max(m, ...d.accounts.map(a => a.phones.length), 0), 0);
  const totalPhoneCols = Math.max(minPhoneCols, Math.ceil((maxPhones + spareCols) / 5) * 5);
  const phoneStartCol = 8; // H열
  const phoneEndCol = phoneStartCol + totalPhoneCols - 1;
  const phoneEndLetter = colIndexToLetter(phoneEndCol);

  const totalAccountsCount = depts.reduce((s, d) => s + d.accounts.length, 0);
  const actualAccountCount = depts.reduce(
    (s, d) => s + d.accounts.filter(a => Boolean(a.code && a.code.trim())).length,
    0
  );
  const actualPhoneCount = depts.reduce(
    (s, d) => s + d.accounts.reduce((as, a) => as + a.phones.map(normalizePhone).filter(Boolean).length, 0),
    0
  );
  const formulaEndRow = Math.max(200, totalAccountsCount + 60);

  const borderOuterSide = { style: 'thin', color: { argb: 'FF94A3B8' } };
  const borderHeaderBottom = { style: 'medium', color: { argb: 'FF475569' } };
  const borderDeptBottom = { style: 'medium', color: { argb: 'FF64748B' } };
  const baseFont = { name: '맑은 고딕', size: 10, color: { argb: 'FF1E293B' } };
  const centerAlign = { vertical: 'middle', horizontal: 'center' };

  // Row 1: KPI Dashboard Banner
  const row1 = ws.getRow(1);
  row1.height = 28;
  ws.mergeCells('C1:E1');
  ws.mergeCells(1, 10, 1, phoneEndCol);

  for (let c = 3; c <= phoneEndCol; c++) {
    const cell = row1.getCell(c);
    cell.font = { ...baseFont };
    cell.alignment = centerAlign;
    cell.border = {
      top: borderOuterSide,
      bottom: EXCEL_THIN_BORDER.bottom,
      left: c === 3 ? borderOuterSide : EXCEL_THIN_BORDER.left,
      right: c === phoneEndCol ? borderOuterSide : EXCEL_THIN_BORDER.right
    };
  }

  const titleCell = ws.getCell('C1');
  titleCell.value = isTemplate ? '계정분할 기준표 (표준 서식)' : '계정분할 기준표';
  titleCell.font = { name: '맑은 고딕', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
  titleCell.alignment = centerAlign;
  for (let c = 3; c <= 5; c++) {
    row1.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E293B' } };
  }

  const kpiPairs = [
    {
      lblCol: 'F1',
      lbl: '총 계정 수',
      valCol: 'G1',
      formula: `COUNTA(E3:E${formulaEndRow})&"개"`,
      result: `${actualAccountCount}개`
    },
    {
      lblCol: 'H1',
      lbl: '총 내선 수',
      valCol: 'I1',
      formula: `SUM(G3:G${formulaEndRow})&"회선"`,
      result: `${actualPhoneCount}회선`
    }
  ];
  kpiPairs.forEach(k => {
    const lc = ws.getCell(k.lblCol);
    lc.value = k.lbl;
    lc.font = { name: '맑은 고딕', size: 10, bold: true, color: { argb: 'FF334155' } };
    lc.alignment = centerAlign;
    lc.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };

    const vc = ws.getCell(k.valCol);
    vc.value = { formula: k.formula, result: k.result };
    vc.font = { name: '맑은 고딕', size: 10, bold: true, color: { argb: 'FF1D4ED8' } };
    vc.alignment = centerAlign;
    vc.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEFF6FF' } };
  });

  const hintCell = ws.getCell(1, 10);
  hintCell.value = `※ 4자리 내선번호 입력 (텍스트 서식 적용 · 여유 열 ${totalPhoneCols - maxPhones}칸 확보 · 중복 입력 시 빨간색 자동 경고)`;
  hintCell.font = { name: '맑은 고딕', size: 9, color: { argb: 'FF475569' } };
  hintCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  for (let c = 10; c <= phoneEndCol; c++) {
    row1.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
  }

  // Row 2: Column Headers
  const headerArr: Array<string | null> = [null, null, '부서번호', '사용부서', '집행계정', '계정책임자', '회선 수', '전화번호'];
  while (headerArr.length < phoneEndCol) headerArr.push(null);
  const row2 = ws.addRow(headerArr);
  row2.height = 24;
  ws.mergeCells(2, phoneStartCol, 2, phoneEndCol);

  for (let c = 3; c <= phoneEndCol; c++) {
    const cell = row2.getCell(c);
    cell.font = { name: '맑은 고딕', size: 10, bold: true, color: { argb: 'FF1E293B' } };
    cell.alignment = centerAlign;
    cell.fill = EXCEL_HEADER_FILL;
    cell.border = {
      top: EXCEL_THIN_BORDER.top,
      bottom: borderHeaderBottom,
      left: c === 3 ? borderOuterSide : EXCEL_THIN_BORDER.left,
      right: c === phoneEndCol ? borderOuterSide : EXCEL_THIN_BORDER.right
    };
  }

  // Data Rows (Empty text cells MUST be null so COUNTA never counts blank template cells)
  let curRow = 3;
  for (const dept of depts) {
    if (!dept.accounts.length) continue;
    const startRow = curRow;
    dept.accounts.forEach((acc, aIdx) => {
      const isLastInDept = aIdx === dept.accounts.length - 1;
      const cleanPhones = acc.phones.map(normalizePhone).filter(Boolean);
      const rVals: Array<string | null> = [
        null,
        null,
        dept.deptNum || null,
        dept.deptName || null,
        acc.code || null,
        acc.manager || null,
        null,
        ...cleanPhones
      ];
      while (rVals.length < phoneEndCol) rVals.push(null);

      const row = ws.addRow(rVals);
      row.height = 22;

      const countCell = row.getCell(7);
      countCell.value = { formula: `COUNTA(H${curRow}:${phoneEndLetter}${curRow})`, result: cleanPhones.length };
      countCell.numFmt = '0';

      const hex = sanitizeHex(acc.colorHex);
      for (let c = 3; c <= phoneEndCol; c++) {
        const cell = row.getCell(c);
        cell.font = {
          name: '맑은 고딕',
          size: 10,
          bold: c === 3 || c === 5 || c === 7,
          color: { argb: 'FF1E293B' }
        };
        cell.alignment = {
          vertical: 'middle',
          horizontal: 'center',
          wrapText: c === 4
        };
        cell.border = {
          top: EXCEL_THIN_BORDER.top,
          bottom: isLastInDept ? borderDeptBottom : EXCEL_THIN_BORDER.bottom,
          left: c === 3 ? borderOuterSide : EXCEL_THIN_BORDER.left,
          right: c === phoneEndCol ? borderOuterSide : EXCEL_THIN_BORDER.right
        };
        if (c === 3 || c === 4) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFFFF' } };
        } else if (c === 7) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
        } else if (c >= 5) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + hex } };
        }
        if (c === 3 || c >= phoneStartCol) {
          cell.numFmt = '@';
        }
      }
      curRow++;
    });

    if (curRow - 1 > startRow) {
      ws.mergeCells(startRow, 3, curRow - 1, 3);
      ws.mergeCells(startRow, 4, curRow - 1, 4);
    }
  }

  for (let r = curRow; r < curRow + 10; r++) {
    const extraRow = ws.getRow(r);
    extraRow.height = 22;
    for (let c = 3; c <= phoneEndCol; c++) {
      const cell = extraRow.getCell(c);
      cell.font = { ...baseFont };
      cell.alignment = centerAlign;
      if (c === 3 || c >= phoneStartCol) cell.numFmt = '@';
    }
  }

  ws.addConditionalFormatting({
    ref: `H3:${phoneEndLetter}${formulaEndRow}`,
    rules: [
      {
        type: 'expression',
        formulae: [`AND(H3<>"",COUNTIF($H$3:$${phoneEndLetter}$${formulaEndRow},H3)>1)`],
        style: {
          fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFEE2E2' } },
          font: { color: { argb: 'FFB91C1C' }, bold: true }
        }
      }
    ]
  });

  ws.getColumn(1).width = 3;
  ws.getColumn(2).width = 3;
  ws.getColumn(3).width = 12;
  ws.getColumn(4).width = 24;
  ws.getColumn(5).width = 15;
  ws.getColumn(6).width = 13;
  ws.getColumn(7).width = 10;
  for (let c = phoneStartCol; c <= phoneEndCol; c++) ws.getColumn(c).width = 10;

  ws.views = [{ state: 'frozen', xSplit: 7, ySplit: 2 }];
  ws.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

  // Sheet 2: Guide & Palette
  const wsGuide = wb.addWorksheet('작성안내');
  const gTitle = wsGuide.addRow([`전화요금 기준표 편집 안내 및 색상 팔레트 (${APP_VERSION})`]);
  gTitle.height = 28;
  wsGuide.mergeCells('A1:C1');
  gTitle.getCell(1).font = { name: '맑은 고딕', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
  gTitle.getCell(1).alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  for (let c = 1; c <= 3; c++) {
    gTitle.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E293B' } };
    gTitle.getCell(c).border = EXCEL_THIN_BORDER;
  }
  wsGuide.addRow([]);

  const guideLines = [
    ['1. 열 구조', 'C열(부서번호), D열(사용부서), E열(집행계정), F열(계정책임자), G열(회선 수 자동 수식), H열 이후(4자리 내선번호)'],
    ['2. 앞자리 0 보존', 'C열(부서번호)과 H열 이후 전화번호 영역에는 텍스트 서식(@)이 적용되어 있어 0123처럼 0으로 시작하는 번호도 그대로 유지됩니다.'],
    ['3. 자동 중복 경고', '전화번호 영역에 이미 등록된 번호를 중복 입력하면 셀이 빨간색으로 자동 표시됩니다.'],
    ['4. 부서·계정 추가', '같은 부서에 계정을 추가할 때 C·D열은 병합하거나 비워두어도 앱에서 자동 인식됩니다. 합계가 1행에 있어 하단 행 추가가 자유롭습니다.'],
    ['5. 여유 열 자동 확장', '오른쪽 빈 열을 모두 채운 뒤 다음 칸에 이어서 입력해도 앱이 인식하며, 앱에서 다시 저장하면 여유 열이 5칸 단위로 자동 확장됩니다.']
  ];
  guideLines.forEach(line => {
    const r = wsGuide.addRow([line[0], line[1], null]);
    r.height = 22;
    wsGuide.mergeCells(r.number, 2, r.number, 3);
    r.getCell(1).font = { name: '맑은 고딕', size: 10, bold: true, color: { argb: 'FF1E293B' } };
    r.getCell(1).alignment = centerAlign;
    r.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
    r.getCell(2).font = { name: '맑은 고딕', size: 10, color: { argb: 'FF334155' } };
    r.getCell(2).alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
    for (let c = 1; c <= 3; c++) r.getCell(c).border = EXCEL_THIN_BORDER;
  });

  wsGuide.addRow([]);
  const palTitle = wsGuide.addRow(['공식 파스텔 색상 팔레트 (엑셀 "서식 복사"로 새 계정에 바로 적용하세요)']);
  palTitle.height = 22;
  wsGuide.mergeCells(palTitle.number, 1, palTitle.number, 3);
  palTitle.getCell(1).font = { name: '맑은 고딕', size: 10, bold: true, color: { argb: 'FF1E293B' } };
  palTitle.getCell(1).alignment = { vertical: 'middle', horizontal: 'left' };

  const palHeader = wsGuide.addRow(['색상명', '견본 (서식 복사용)', 'HEX 코드']);
  palHeader.height = 22;
  palHeader.eachCell((c: any) => {
    c.font = { name: '맑은 고딕', size: 10, bold: true, color: { argb: 'FF1E293B' } };
    c.alignment = centerAlign;
    c.fill = EXCEL_HEADER_FILL;
    c.border = EXCEL_THIN_BORDER;
  });
  PASTEL_PALETTE.forEach(p => {
    const r = wsGuide.addRow([p.label, '계정예시', `#${p.hex}`]);
    r.height = 21;
    for (let c = 1; c <= 3; c++) {
      const cell = r.getCell(c);
      cell.font = { name: '맑은 고딕', size: 10, bold: c === 2, color: { argb: 'FF1E293B' } };
      cell.alignment = centerAlign;
      cell.border = EXCEL_THIN_BORDER;
    }
    r.getCell(2).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + p.hex } };
  });

  wsGuide.getColumn(1).width = 22;
  wsGuide.getColumn(2).width = 74;
  wsGuide.getColumn(3).width = 16;

  return { wb, totalPhoneCols, spareActual: totalPhoneCols - maxPhones };
}

export function exportMasterJson(): void {
  const depts = getEffectiveMasterDepts();
  if (!depts.length) {
    showToast('저장할 기준표 데이터가 없습니다.', 'warning');
    return;
  }
  const payload = {
    version: APP_VERSION,
    exportedAt: new Date().toISOString(),
    depts
  };
  const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json;charset=utf-8' });
  triggerDownload(blob, `계정분할_기준표_${getTodayStamp()}.json`);
  showToast('기준표 JSON 파일을 저장했습니다.', 'success');
}

export async function exportMasterExcel(): Promise<void> {
  if (!ensureExcelJS()) return;
  const depts = getEffectiveMasterDepts();
  if (!depts.length) {
    showToast('저장할 기준표 데이터가 없습니다.', 'warning');
    return;
  }
  const emptyAccountDepts = depts.filter(d => d.accounts.length === 0).length;
  if (emptyAccountDepts > 0) {
    showToast(`계정이 없는 부서 ${emptyAccountDepts}개는 엑셀 시트에서 제외됩니다.`, 'warning');
  }

  const { wb, spareActual } = buildMasterWorkbook(depts, {
    isTemplate: false,
    spareCols: AppState.excelSpareCols
  });
  const buf = await wb.xlsx.writeBuffer();
  triggerDownload(
    new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
    `계정분할_기준표_${getTodayStamp()}.xlsx`
  );
  showToast(`기준표 엑셀(.xlsx)을 저장했습니다 (여유 열 ${spareActual}칸 · 수식·중복경고 포함).`, 'success');
}

export async function downloadCustomMasterTemplate(depts: MasterDept[], minPhoneCols = 10): Promise<void> {
  if (!ensureExcelJS()) return;
  if (!depts.length) {
    showToast('최소 1개 이상의 부서를 구성해 주세요.', 'warning');
    return;
  }
  const totalAccs = depts.reduce((s, d) => s + d.accounts.length, 0);
  const { wb, totalPhoneCols } = buildMasterWorkbook(depts, {
    isTemplate: true,
    spareCols: 5,
    minPhoneCols
  });
  const buf = await wb.xlsx.writeBuffer();
  triggerDownload(
    new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
    `전화요금_기준표_맞춤서식_${getTodayStamp()}.xlsx`
  );
  showToast(
    `맞춤 서식 저장 완료 (${depts.length}개 부서 · ${totalAccs}개 계정 · 내선 ${totalPhoneCols}칸 · 수식/병합/색상 포함)`,
    'success'
  );
}

export async function downloadMasterTemplate(): Promise<void> {
  const defaultDepts: MasterDept[] = [
    {
      deptNum: '',
      deptName: '',
      accounts: [
        { code: '', manager: '', colorHex: PASTEL_PALETTE[0].hex, phones: [] },
        { code: '', manager: '', colorHex: PASTEL_PALETTE[1].hex, phones: [] }
      ]
    }
  ];
  await downloadCustomMasterTemplate(defaultDepts, 10);
}
