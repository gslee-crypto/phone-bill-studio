import ExcelJS from 'exceljs';
import { beforeAll, describe, expect, it } from 'vitest';
import { computeSettlement } from '../src/engine/calculator';
import { buildMasterWorkbook } from '../src/engine/masterExporter';
import { buildResultWorkbook } from '../src/engine/resultExporter';
import { parseMasterWorkbook } from '../src/parsers/masterParser';
import type { BillData, MasterData } from '../src/types';
import { compareVersions } from '../src/utils/versionCheck';

beforeAll(() => {
  globalThis.ExcelJS = ExcelJS;
});

describe('버전 비교 유틸 회귀 테스트', () => {
  it('vYYMMDD.N 형식 버전을 숫자 기준으로 정확히 비교한다', () => {
    expect(compareVersions('v261223.1', 'v261222.4')).toBe(1);
    expect(compareVersions('v261222.10', 'v261222.2')).toBe(1);
    expect(compareVersions('v261223.1', 'v261223.1')).toBe(0);
    expect(compareVersions('v261222.4', 'v261223.1')).toBe(-1);
  });
});

describe('기준표 엑셀 출력 및 재파싱(용어 통일 호환) 회귀 테스트', () => {
  it('통일된 헤더(부서명·내선번호)로 저장한 기준표가 파서에서 100% 다시 읽히고 여유 열은 null로 유지된다', () => {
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
    expect(ws.getCell('D2').value).toBe('부서명');
    expect(ws.getCell('H2').value).toBe('내선번호');

    const row3 = ws.getRow(3);
    expect(row3.getCell(7).value.result).toBe(2);
    expect(row3.getCell(8).value).toBe('1001');
    expect(row3.getCell(9).value).toBe('0102');
    expect(row3.getCell(10).value).toBeNull();
    expect(row3.getCell(11).value).toBeNull();

    const reparsed = parseMasterWorkbook(wb, 'reparse.xlsx');
    expect(reparsed.depts).toHaveLength(1);
    expect(reparsed.depts[0].deptName).toBe('샘플부서A');
    expect(reparsed.depts[0].accounts[0].phones).toEqual(['1001', '0102']);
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
    const { wb, totalPhoneCols } = buildMasterWorkbook(customDepts, { isTemplate: true, spareCols: 5, minPhoneCols: 15 });
    const ws = wb.getWorksheet('계정분할');
    expect(totalPhoneCols).toBe(15);
    expect(ws.getCell('G1').value.result).toBe('0개');
    expect(ws.getCell('I1').value.result).toBe('0회선');
    expect(ws.getCell('E3').value).toBeNull();
    expect(ws.getCell('E5').value).toBeNull();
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

    const wsDetail = wb.getWorksheet('번호별요금');
    expect(wsDetail.getCell('D1').value).toBe('내선번호');
    expect(wsDetail.getCell('A2').value).toBe('1000');
    expect(wsDetail.getCell('A5').value).toBe('2000');
    expect(wsDetail.getCell('I4').value.result).toBe(21000);

    const wsSum = wb.getWorksheet('1.부서별_계정요약');
    expect(wsSum.getCell('G4').value.formula).toBe('SUM(F4:F5)');
    expect(wsSum.getCell('G4').value.result).toBe(21000);

    const wsLog = wb.getWorksheet('_검증로그');
    let foundUnreg = false;
    wsLog.eachRow((row: any) => {
      if (String(row.getCell(1).value || '').includes('9999')) foundUnreg = true;
    });
    expect(foundUnreg).toBe(true);
  });
});
