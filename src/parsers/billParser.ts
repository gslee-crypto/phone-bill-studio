import type { BillData, BillDetailRow, BillMapping, DeptRefSummary } from '../types';
import { getTodayStamp, normalizePhone, normalizeStr, parseNum } from '../utils/format';

export interface DetailHeaderDetection {
  headerRow: number;
  score: number;
  cDeptNum: number;
  cDeptName: number;
  cUser: number;
  cPhone: number;
  cAmount: number;
}

export interface DeptSummaryHeaderDetection {
  headerRow: number;
  score: number;
  dNum: number;
  dName: number;
  dTotal: number;
  dCount: number;
}

export function detectDetailHeaders(ws: any): DetailHeaderDetection {
  let best: DetailHeaderDetection = {
    headerRow: 1,
    score: 0,
    cDeptNum: -1,
    cDeptName: -1,
    cUser: -1,
    cPhone: -1,
    cAmount: -1
  };
  for (let r = 1; r <= Math.min(10, ws.rowCount); r++) {
    let cDeptNum = -1;
    let cDeptName = -1;
    let cUser = -1;
    let cPhone = -1;
    let cPhoneStrict = false;
    let cAmount = -1;
    ws.getRow(r).eachCell({ includeEmpty: false }, (cell: any, c: number) => {
      const v = normalizeStr(cell.value).replace(/\s+/g, '');
      if (!v || v.length > 18) return;
      if (cDeptNum === -1 && (v.includes('부서번호') || v.includes('부서코드'))) cDeptNum = c;
      else if (cDeptName === -1 && (v.includes('부서명') || v.includes('사용부서') || v === '부서')) cDeptName = c;
      else if (cUser === -1 && (v.includes('성명') || v.includes('사용자') || v.includes('이름'))) cUser = c;
      else if (v.includes('전화번호') || v.includes('내선번호') || v === '내선' || v.includes('회선번호')) {
        cPhone = c;
        cPhoneStrict = true;
      } else if (!cPhoneStrict && cPhone === -1 && v === '번호') {
        cPhone = c;
      } else if (cAmount === -1 && (v.includes('전화요금') || v.includes('청구금액') || v.includes('요금') || v.includes('금액'))) {
        cAmount = c;
      }
    });
    const score = [cDeptNum, cDeptName, cUser, cPhone, cAmount].filter(x => x !== -1).length + (cPhoneStrict ? 1 : 0);
    if (score > best.score) {
      best = { headerRow: r, score, cDeptNum, cDeptName, cUser, cPhone, cAmount };
    }
  }
  return best;
}

export function detectDeptSummaryHeaders(ws: any): DeptSummaryHeaderDetection {
  let best: DeptSummaryHeaderDetection = {
    headerRow: 1,
    score: 0,
    dNum: -1,
    dName: -1,
    dTotal: -1,
    dCount: -1
  };
  for (let r = 1; r <= Math.min(10, ws.rowCount); r++) {
    let dNum = -1;
    let dName = -1;
    let dTotal = -1;
    let dCount = -1;
    ws.getRow(r).eachCell({ includeEmpty: false }, (cell: any, c: number) => {
      const v = normalizeStr(cell.value).replace(/\s+/g, '');
      if (!v || v.length > 18) return;
      if (dNum === -1 && (v.includes('부서번호') || v.includes('부서코드'))) dNum = c;
      else if (dName === -1 && (v.includes('부서명') || v.includes('사용부서') || v === '부서')) dName = c;
      else if (dTotal === -1 && (v.includes('요금') || v.includes('금액') || v.includes('합계'))) dTotal = c;
      else if (dCount === -1 && (v.includes('건수') || v.includes('회선') || v.includes('수량') || v.includes('비고'))) dCount = c;
    });
    const score = [dNum, dName, dTotal, dCount].filter(x => x !== -1).length;
    if (score > best.score) {
      best = { headerRow: r, score, dNum, dName, dTotal, dCount };
    }
  }
  return best;
}

export function autoDetectBillMapping(wb: any): BillMapping {
  const sheets: any[] = wb.worksheets;
  let detailSheetName = '';
  let deptSheetName = '';

  const byNameDetail = sheets.find(
    s => (s.name.includes('번호') || s.name.includes('상세') || s.name.includes('내역')) && s.name.includes('요금')
  );
  const byNameDept = sheets.find(
    s => (s.name.includes('부서') || s.name.includes('집계')) && s.name.includes('요금')
  );

  if (byNameDetail) detailSheetName = byNameDetail.name;
  if (byNameDept && byNameDept.name !== detailSheetName) deptSheetName = byNameDept.name;

  if (!detailSheetName) {
    let bestS: any = null;
    let bestScore = -1;
    for (const s of sheets) {
      const det = detectDetailHeaders(s);
      const bonus = (det.cPhone !== -1 ? 3 : 0) + (det.cAmount !== -1 ? 2 : 0) + (det.cDeptNum !== -1 ? 2 : 0);
      if (det.score + bonus > bestScore) {
        bestScore = det.score + bonus;
        bestS = s;
      }
    }
    if (bestS) detailSheetName = bestS.name;
  }

  if (!deptSheetName) {
    let bestS: any = null;
    let bestScore = 2;
    for (const s of sheets) {
      if (s.name === detailSheetName) continue;
      const dDet = detectDeptSummaryHeaders(s);
      if (dDet.dNum !== -1 && dDet.dTotal !== -1 && dDet.dCount !== -1 && dDet.score > bestScore) {
        bestScore = dDet.score;
        bestS = s;
      }
    }
    if (bestS) deptSheetName = bestS.name;
  }

  const wsDetail = wb.getWorksheet(detailSheetName) || sheets[0];
  const det = wsDetail
    ? detectDetailHeaders(wsDetail)
    : { headerRow: 1, score: 0, cDeptNum: 1, cDeptName: 2, cUser: 3, cPhone: 4, cAmount: 5 };
  const confident = det.cDeptNum !== -1 && det.cPhone !== -1 && det.cAmount !== -1;

  return {
    detailSheetName: wsDetail?.name || '',
    deptSheetName,
    headerRow: det.headerRow,
    cDeptNum: det.cDeptNum !== -1 ? det.cDeptNum : 1,
    cDeptName: det.cDeptName !== -1 ? det.cDeptName : 2,
    cUser: det.cUser !== -1 ? det.cUser : 3,
    cPhone: det.cPhone !== -1 ? det.cPhone : 4,
    cAmount: det.cAmount !== -1 ? det.cAmount : 5,
    confident
  };
}

export function extractBillDataFromWorkbook(wb: any, fileName: string, mapping: BillMapping): BillData {
  const wsDetail = wb.getWorksheet(mapping.detailSheetName) || wb.worksheets[0];
  const wsDept = mapping.deptSheetName ? wb.getWorksheet(mapping.deptSheetName) : null;
  const wsTitle =
    wb.worksheets.find(
      (s: any) =>
        s.name !== mapping.detailSheetName &&
        s.name !== mapping.deptSheetName &&
        (s.name.includes('요약') || s.name.includes('정산') || s.name.includes('집계'))
    ) || null;

  if (!wsDetail) throw new Error('상세 요금 시트를 찾을 수 없습니다.');

  const detailRows: BillDetailRow[] = [];
  for (let r = mapping.headerRow + 1; r <= wsDetail.rowCount; r++) {
    const row = wsDetail.getRow(r);
    const deptNum = normalizeStr(row.getCell(mapping.cDeptNum).value);
    const phone = normalizePhone(row.getCell(mapping.cPhone).value);
    if (!deptNum && !phone) continue;
    if (deptNum.includes('합계') || deptNum.includes('소계') || deptNum.includes('총계')) continue;
    detailRows.push({
      id: `file_${r}`,
      deptNum,
      deptName: mapping.cDeptName > 0 ? normalizeStr(row.getCell(mapping.cDeptName).value) : '',
      userName: mapping.cUser > 0 ? normalizeStr(row.getCell(mapping.cUser).value) : '',
      phone,
      amount: parseNum(row.getCell(mapping.cAmount).value),
      isManual: false
    });
  }

  const deptSummaryMap = new Map<string, DeptRefSummary>();
  if (wsDept) {
    const dDet = detectDeptSummaryHeaders(wsDept);
    const dHeader = dDet.score >= 2 ? dDet.headerRow : 1;
    const dNum = dDet.dNum !== -1 ? dDet.dNum : 1;
    const dName = dDet.dName !== -1 ? dDet.dName : 2;
    const dTotal = dDet.dTotal !== -1 ? dDet.dTotal : 3;
    const dCount = dDet.dCount !== -1 ? dDet.dCount : 4;

    for (let r = dHeader + 1; r <= wsDept.rowCount; r++) {
      const row = wsDept.getRow(r);
      const dn = normalizeStr(row.getCell(dNum).value);
      if (!dn || dn.includes('합계') || dn.includes('총계')) continue;
      deptSummaryMap.set(dn, {
        deptName: normalizeStr(row.getCell(dName).value),
        total: parseNum(row.getCell(dTotal).value),
        count: parseNum(row.getCell(dCount).value)
      });
    }
  }

  let titleText = `전화요금 정산 (${getTodayStamp()})`;
  if (wsTitle) {
    const pieces: string[] = [];
    for (let r = 1; r <= 3; r++) {
      wsTitle.getRow(r).eachCell((cell: any) => {
        const v = normalizeStr(cell.value);
        if (v) pieces.push(v);
      });
    }
    if (pieces.length) titleText = pieces.join('  ');
  }

  const metaInfo = `인식: [${wsDetail.name}] ${mapping.headerRow}행 헤더`;
  return { fileName, metaInfo, titleText, detailRows, deptSummaryMap };
}
