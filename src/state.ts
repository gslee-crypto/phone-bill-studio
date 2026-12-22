import type {
  BillData,
  ComputedSettlement,
  ManualAssignEntry,
  MasterData,
  MasterDept,
  MoMFilter,
  RawBillWorkbook,
  RemovedPhoneEntry,
  TabKey
} from './types';
import { $, setFileBadge } from './utils/dom';

export interface AppStateShape {
  master: MasterData | null;
  current: BillData | null;
  prev: BillData | null;
  currentRaw: RawBillWorkbook | null;
  prevRaw: RawBillWorkbook | null;
  mappingTarget: 'current' | 'prev' | null;
  manualAssignLog: ManualAssignEntry[];
  removedLog: RemovedPhoneEntry[];
  computed: ComputedSettlement | null;
  activeTab: TabKey;
  dirtyTabs: Set<TabKey>;
  momFilter: MoMFilter;
  detailSearch: string;
  detailDeptFilter: string;
  masterSearch: string;
  editingPhoneTarget: { dIdx: number; aIdx: number; pIdx: number } | null;
  openColorPopover: string | null;
  excelSpareCols: number;
  collapsedMasterDepts: Set<MasterDept>;
  collapsedSummaryDepts: Set<string>;
  collapsedExceptionSections: Set<string>;
  collapsedMailManagers: Set<string>;
}

export const AppState: AppStateShape = {
  master: null,
  current: null,
  prev: null,
  currentRaw: null,
  prevRaw: null,
  mappingTarget: null,
  manualAssignLog: [],
  removedLog: [],
  computed: null,
  activeTab: 'summary',
  dirtyTabs: new Set<TabKey>(['summary', 'detail', 'exceptions', 'mail']),
  momFilter: 'all',
  detailSearch: '',
  detailDeptFilter: '',
  masterSearch: '',
  editingPhoneTarget: null,
  openColorPopover: null,
  excelSpareCols: 5,
  collapsedMasterDepts: new Set<MasterDept>(),
  collapsedSummaryDepts: new Set<string>(),
  collapsedExceptionSections: new Set<string>(),
  collapsedMailManagers: new Set<string>()
};

let manualRowSeq = 1;
let actionLogSeq = 1;

export function nextManualRowId(): string {
  return `manual_${manualRowSeq++}`;
}

export function nextActionLogId(): number {
  return actionLogSeq++;
}

/**
 * [Step R1] 기준표 교체 시 중복으로 실행되던 초기화·배지 갱신을 단일 헬퍼로 통합
 */
export function applyNewMaster(master: MasterData, badgeLabel?: string): void {
  AppState.master = master;
  AppState.manualAssignLog = [];
  AppState.removedLog = [];
  AppState.collapsedMasterDepts.clear();
  AppState.collapsedSummaryDepts.clear();
  AppState.collapsedMailManagers.clear();

  setFileBadge('badgeMaster', badgeLabel || `${master.fileName} (${master.depts.length}개 부서)`, 'indigo');
  const metaEl = $('metaMaster');
  if (metaEl) {
    metaEl.textContent = master.metaInfo || '';
    metaEl.classList.toggle('hidden', !master.metaInfo);
  }
}
