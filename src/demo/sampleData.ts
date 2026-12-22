import { AppState } from '../state';
import { $, setFileBadge, showToast } from '../utils/dom';

export function loadDemoSampleData(onLoaded: () => void): void {
  AppState.master = {
    fileName: '샘플_계정분할_기준표.json',
    metaInfo: 'JSON 형식 (가상 샘플)',
    depts: [
      {
        deptNum: '1000',
        deptName: '샘플부서A',
        accounts: [
          { code: '26AA0001', manager: '담당자A', colorHex: 'E2EFDA', phones: ['1001', '1002'] },
          { code: '26BB0002', manager: '담당자B', colorHex: 'DDEBF7', phones: ['0103', '1004'] }
        ]
      },
      {
        deptNum: '2000',
        deptName: '샘플부서B',
        accounts: [
          { code: '26CC0001', manager: '담당자C', colorHex: 'FCE4D6', phones: ['2001'] },
          { code: '26DD0002', manager: '담당자D', colorHex: 'EAD1DC', phones: ['2002'] },
          { code: '26EE0003', manager: '담당자E', colorHex: 'E8EAF6', phones: ['2003'] }
        ]
      }
    ]
  };

  AppState.current = {
    fileName: '샘플_당월_전화요금.xlsx',
    metaInfo: '가상 샘플 데이터',
    titleText: '샘플기관  당월  전화요금 정산',
    detailRows: [
      { id: 's1', deptNum: '1000', deptName: '샘플부서A', userName: '직원A', phone: '1001', amount: 12400, isManual: false },
      { id: 's2', deptNum: '1000', deptName: '샘플부서A', userName: '직원B', phone: '0103', amount: 8500, isManual: false },
      { id: 's3', deptNum: '2000', deptName: '샘플부서B', userName: '직원C', phone: '2001', amount: 6763, isManual: false },
      { id: 's4', deptNum: '2000', deptName: '샘플부서B', userName: '직원D', phone: '2002', amount: 7199, isManual: false },
      { id: 's5', deptNum: '2000', deptName: '샘플부서B', userName: '직원E', phone: '2003', amount: 6479, isManual: false },
      { id: 's6', deptNum: '2000', deptName: '샘플부서B', userName: '신규입사자', phone: '9999', amount: 5200, isManual: false }
    ],
    deptSummaryMap: new Map([
      ['1000', { deptName: '샘플부서A', total: 20900, count: 2 }],
      ['2000', { deptName: '샘플부서B', total: 25641, count: 4 }]
    ])
  };

  AppState.prev = {
    fileName: '샘플_전월_전화요금.xlsx',
    metaInfo: '가상 샘플 데이터',
    detailRows: [
      { id: 'p1', deptNum: '1000', deptName: '샘플부서A', userName: '직원A', phone: '1001', amount: 7200, isManual: false },
      { id: 'p2', deptNum: '1000', deptName: '샘플부서A', userName: '직원B', phone: '0103', amount: 8400, isManual: false },
      { id: 'p3', deptNum: '1000', deptName: '샘플부서A', userName: '퇴사자', phone: '1004', amount: 6100, isManual: false },
      { id: 'p4', deptNum: '2000', deptName: '샘플부서B', userName: '직원C', phone: '2001', amount: 6600, isManual: false },
      { id: 'p5', deptNum: '2000', deptName: '샘플부서B', userName: '직원D', phone: '2002', amount: 7100, isManual: false },
      { id: 'p6', deptNum: '2000', deptName: '샘플부서B', userName: '직원E', phone: '2003', amount: 6400, isManual: false }
    ]
  };

  AppState.currentRaw = null;
  AppState.prevRaw = null;
  AppState.manualAssignLog = [];
  AppState.removedLog = [];
  AppState.collapsedMasterDepts.clear();
  AppState.collapsedSummaryDepts.clear();
  AppState.collapsedMailManagers.clear();

  setFileBadge('badgeMaster', '샘플_계정분할_기준표.json (2개 부서)', 'indigo');
  $('metaMaster').textContent = 'JSON 형식 (가상 샘플)';
  $('metaMaster').classList.remove('hidden');

  setFileBadge('badgeCurrent', '샘플_당월_전화요금.xlsx (6건)', 'emerald');
  $('metaCurrent').textContent = '가상 샘플 데이터';
  $('metaCurrent').classList.remove('hidden');
  $('btnMapCurrent').classList.add('hidden');

  setFileBadge('badgePrev', '샘플_전월_전화요금.xlsx (6건)', 'amber');
  $('metaPrev').textContent = '가상 샘플 데이터';
  $('metaPrev').classList.remove('hidden');
  $('btnMapPrev').classList.add('hidden');

  onLoaded();
  showToast('가상 샘플 데이터를 로드했습니다. 각 탭과 [결과 엑셀(.xlsx) 저장]을 체험해 보세요.', 'success');
}
