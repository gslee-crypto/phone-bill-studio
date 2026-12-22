import ExcelJS from 'exceljs';
import { beforeAll, describe, expect, it } from 'vitest';
import { computeSettlement } from '../src/engine/calculator';
import { getEffectiveMasterDepts } from '../src/engine/masterExporter';
import { autoDetectBillMapping, extractBillDataFromWorkbook } from '../src/parsers/billParser';
import type { BillData, MasterData } from '../src/types';
import { extractCellFillHex } from '../src/utils/excelColor';
import { normalizePhone, normalizeStr } from '../src/utils/format';

beforeAll(() => {
  globalThis.ExcelJS = ExcelJS;
});

describe('유틸리티 · 4자리 내선번호 보정 · 엑셀 테마색 변환', () => {
  it('1~4자리 숫자나 하이픈 번호를 4자리 내선번호로 보정한다', () => {
    expect(normalizePhone(916)).toBe('0916');
    expect(normalizePhone(' 0916 ')).toBe('0916');
    expect(normalizePhone('042-860-0916')).toBe('0916');
    expect(normalizePhone('860-5427')).toBe('5427');
  });

  it('수식 에러(#N/A) 및 리치텍스트 셀을 안전하게 정규화한다', () => {
    expect(normalizeStr({ error: '#N/A' })).toBe('');
    expect(normalizeStr({ result: { error: '#REF!' } })).toBe('');
    expect(normalizeStr({ richText: [{ text: '샘플' }, { text: '부서' }] })).toBe('샘플부서');
  });

  it('엑셀 테마 색상(theme + tint)을 올바른 6자리 HEX로 변환한다', () => {
    const fakeCell = { fill: { type: 'pattern', fgColor: { theme: 4, tint: 0.8 } } };
    const hex = extractCellFillHex(fakeCell, 'FFFFFF');
    expect(hex).toMatch(/^[0-9A-F]{6}$/);
    expect(hex).not.toBe('FFFFFF');
  });
});

describe('비표준 시트명 · 문서 제목 행 자동 탐지', () => {
  it('1행에 문서 제목이 있고 시트명이 변경되어도 헤더와 데이터를 정확히 파싱한다', () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('월별상세내역_변경됨');
    ws.addRow(['2026년 12월 전화요금 청구 내역']);
    ws.addRow(['부서코드', '사용부서', '사용자', '내선번호', '청구금액']);
    ws.addRow(['1000', '샘플부서A', '직원A', 916, 8500]);

    const mapping = autoDetectBillMapping(wb);
    expect(mapping.confident).toBe(true);
    expect(mapping.detailSheetName).toBe('월별상세내역_변경됨');
    expect(mapping.headerRow).toBe(2);

    const parsed = extractBillDataFromWorkbook(wb, 'test.xlsx', mapping);
    expect(parsed.detailRows).toHaveLength(1);
    expect(parsed.detailRows[0].phone).toBe('0916');
    expect(parsed.detailRows[0].amount).toBe(8500);
  });
});

describe('단일 진실 원천 · 중복청구 · 0원청구 계산 검증', () => {
  it('수동 배정 후 연도 일괄 치환(26→27)을 해도 배정 번호가 유실되지 않는다', () => {
    const master: MasterData = {
      fileName: 'm.json',
      metaInfo: '',
      depts: [
        {
          deptNum: '1000',
          deptName: '샘플부서A',
          accounts: [{ code: '26AA0001', manager: '담당자A', colorHex: 'E2EFDA', phones: ['1001'] }]
        }
      ]
    };

    // 수동 배정(직접 master 반영) 후 연도 일괄 치환
    master.depts[0].accounts[0].phones.push('9999');
    master.depts[0].accounts[0].code = master.depts[0].accounts[0].code.replace('26', '27');

    const effective = getEffectiveMasterDepts(master);
    expect(effective[0].accounts[0].code).toBe('27AA0001');
    expect(effective[0].accounts[0].phones).toContain('9999');
  });

  it('당월 동일 번호 중복 청구 및 0원 청구 건을 정확히 탐지한다', () => {
    const master: MasterData = {
      fileName: 'm.json',
      metaInfo: '',
      depts: [
        {
          deptNum: '1000',
          deptName: '샘플부서A',
          accounts: [{ code: '26AA0001', manager: '담당자A', colorHex: 'E2EFDA', phones: ['1001', '1002'] }]
        }
      ]
    };
    const current: BillData = {
      fileName: 'c.xlsx',
      metaInfo: '',
      detailRows: [
        { id: '1', deptNum: '1000', deptName: '샘플부서A', userName: '직원A', phone: '1001', amount: 5000, isManual: false },
        { id: '2', deptNum: '1000', deptName: '샘플부서A', userName: '직원A', phone: '1001', amount: 3000, isManual: false },
        { id: '3', deptNum: '1000', deptName: '샘플부서A', userName: '직원B', phone: '1002', amount: 0, isManual: false }
      ]
    };

    const res = computeSettlement(master, current, null, []);
    expect(res.duplicates.some(d => d.kind === 'billing' && d.phone === '1001')).toBe(true);
    expect(res.zeroBills.some(z => z.kind === 'zero_amount' && z.phone === '1002')).toBe(true);
  });
});
