import ExcelJS from 'exceljs';
import { beforeAll, describe, expect, it } from 'vitest';
import { computeSettlement } from '../src/engine/calculator';
import { buildMasterWorkbook } from '../src/engine/masterExporter';
import { buildResultWorkbook } from '../src/engine/resultExporter';
import type { BillData, MasterData } from '../src/types';
import { compareVersions } from '../src/utils/versionCheck';

beforeAll(() => {
  globalThis.ExcelJS = ExcelJS;
});

describe('버전 비교 유틸 회귀 테스트', () => {
  it('vYYMMDD.N 형식 버전을 숫자 기준으로 정확히 비교한다', () => {
    expect(compareVersions('v261222.4', 'v261222.3')).toBe(1);
    expect(compareVersions('v261222.10', 'v261222.2')).toBe(1);
    expect(compareVersions('v261223.1', 'v261222.9')).toBe(1);
    expect(compareVersions('v261222.3', 'v261222.3')).toBe(0);
    expect(compareVersions('v261222.2', 'v261222.3')).toBe(-1);
  });
});

describe('기준표 엑셀 출력 회귀 테스트', () => {
  it('여유 열은 빈 문자열이 아닌 null로 채워져 COUNTA 빈칸 오카운트가 발생하지 않는다', () => {
    const depts = [
      {
        deptNum: '1000',
        deptName: '샘플부서A',
        accounts: [{ code: '26AA0001', manager: '담당자A', colorHex: 'E2EFDA', phones: ['1001', '0102'] }]
      }
    ];
    const { wb, totalPhoneCols } = buildMasterWorkbook(depts, { isTemplate: false, spareCols: 5 });
    const ws = wb.getWorksheet('계정분할');
    expect(totalPhoneCols).toBe(10);

    const row3 = ws.getRow(3);
    expect(row3.getCell(7).value.result).toBe(2);
    expect(row3.getCell(8).value).toBe('1001');
    expect(row3.getCell(9).value).toBe('0102');
    expect(row3.getCell(10).value).toBeNull();
    expect(row3.getCell(11).value).toBeNull();
  });

  it('맞춤 빈 서식은 빈 코드 셀이 null로 생성되어 총 계정 수가 0개로 유지되고 지정한 내선 칸이 적용된다', () => {
    const customDepts = [
      {
        deptNum: '',
        deptName: '',
        accounts: [
          { code: '', manager: '', colorHex: 'E2EFDA', phones: [] },
          { code: '', manager: '', colorHex: 'DDEBF7', phones: [] }
        ]
      },
      {
        deptNum: '',
        deptName: '',
        accounts: [{ code: '', manager: '', colorHex: 'E2EFDA', phones: [] }]
      }
    ];
    const { wb, totalPhoneCols } = buildMasterWorkbook(customDepts, {
      isTemplate: true,
      spareCols: 5,
      minPhoneCols: 15
    });
    const ws = wb.getWorksheet('계정분할');
    expect(totalPhoneCols).toBe(15);
    expect(ws.getCell('G1').value.result).toBe('0개');
    expect(ws.getCell('I1').value.result).toBe('0회선');
    expect(ws.getCell('E3').value).toBeNull();
    expect(ws.getCell('E4').value).toBeNull();
    expect(ws.getCell('E5').value).toBeNull();
  });

  it('최다 내선 수가 10개이면 여유열 +5칸 적용 시 15칸으로 자동 확장된다', () => {
    const phones10 = Array.from({ length: 10 }, (_, i) => String(1000 + i));
    const depts = [
      {
        deptNum: '1000',
        deptName: '샘플부서A',
        accounts: [{ code: '26AA0001', manager: '담당자A', colorHex: 'E2EFDA', phones: phones10 }]
      }
    ];
    const { totalPhoneCols, spareActual } = buildMasterWorkbook(depts, { spareCols: 5 });
    expect(totalPhoneCols).toBe(15);
    expect(spareActual).toBe(5);
  });
});

describe('결과 엑셀 4시트 무공백 및 수식 회귀 테스트', () => {
  it('번호별요금 무공백 정렬 + 1.부서별_계정요약 SUM 수식 + _검증로그 상세 행 출력 확인', () => {
    const master: MasterData = {
      fileName: 'm.json',
      metaInfo: '',
      depts: [
        {
          deptNum: '1000',
          deptName: '샘플부서A',
          accounts: [
            { code: '26AA0001', manager: '담당자A', colorHex: 'E2EFDA', phones: ['1001'] },
            { code: '26BB0002', manager: '담당자B', colorHex: 'DDEBF7', phones: ['1002', '1003'] }
          ]
        },
        {
          deptNum: '2000',
          deptName: '샘플부서B',
          accounts: [{ code: '26CC0001', manager: '담당자C', colorHex: 'FCE4D6', phones: ['2001'] }]
        }
      ]
    };
    const current: BillData = {
      fileName: 'c.xlsx',
      metaInfo: '',
      detailRows: [
        { id: '1', deptNum: '1000', deptName: '샘플부서A', userName: '직원1', phone: '1001', amount: 6000, isManual: false },
        { id: '2', deptNum: '1000', deptName: '샘플부서A', userName: '직원2', phone: '1002', amount: 7000, isManual: false },
        { id: '3', deptNum: '1000', deptName: '샘플부서A', userName: '직원3', phone: '1003', amount: 8000, isManual: false },
        { id: '4', deptNum: '2000', deptName: '샘플부서B', userName: '직원4', phone: '2001', amount: 9000, isManual: false },
        { id: '5', deptNum: '2000', deptName: '샘플부서B', userName: '미등록자', phone: '9999', amount: 5000, isManual: false }
      ]
    };

    const computed = computeSettlement(master, current, null, []);
    const wb = buildResultWorkbook({ master, current, prev: null, computed });

    // 번호별요금 2-Pass 검증
    const wsDetail = wb.getWorksheet('번호별요금');
    expect(wsDetail.getCell('A2').value).toBe('1000');
    expect(wsDetail.getCell('A3').value).toBe('1000');
    expect(wsDetail.getCell('A4').value).toBe('1000');
    expect(wsDetail.getCell('A5').value).toBe('2000');
    expect(wsDetail.getCell('I2').value).toBe('부서 합계');
    expect(wsDetail.getCell('I4').value.result).toBe(21000);

    // 1.부서별_계정요약 SUM 수식 검증
    const wsSum = wb.getWorksheet('1.부서별_계정요약');
    expect(wsSum.getCell('G4').value.formula).toBe('SUM(F4:F5)');
    expect(wsSum.getCell('G4').value.result).toBe(21000);
    expect(wsSum.getCell('F7').value.result).toBe(30000);

    // _검증로그 미등록 상세 목록 출력 검증
    const wsLog = wb.getWorksheet('_검증로그');
    let foundUnreg = false;
    wsLog.eachRow((row: any) => {
      if (String(row.getCell(1).value || '').includes('9999')) foundUnreg = true;
    });
    expect(foundUnreg).toBe(true);
  });
});
