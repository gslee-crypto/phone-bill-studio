declare global {
  // Loaded via CDN in browser, or injected via globalThis in Vitest
  // eslint-disable-next-line no-var
  var ExcelJS: any;
}

export interface PastelColor {
  hex: string;
  label: string;
}

export interface MasterAccount {
  code: string;
  manager: string;
  colorHex: string;
  phones: string[];
}

export interface MasterDept {
  deptNum: string;
  deptName: string;
  accounts: MasterAccount[];
}

export interface MasterData {
  fileName: string;
  metaInfo: string;
  depts: MasterDept[];
}

export interface BillDetailRow {
  id: string;
  deptNum: string;
  deptName: string;
  userName: string;
  phone: string;
  amount: number;
  isManual: boolean;
  syncedToDeptTotal?: boolean;
}

export interface DeptRefSummary {
  deptName: string;
  total: number;
  count: number;
}

export interface BillData {
  fileName: string;
  metaInfo: string;
  titleText?: string;
  detailRows: BillDetailRow[];
  deptSummaryMap?: Map<string, DeptRefSummary>;
}

export interface BillMapping {
  detailSheetName: string;
  deptSheetName: string;
  headerRow: number;
  cDeptNum: number;
  cDeptName: number;
  cUser: number;
  cPhone: number;
  cAmount: number;
  confident: boolean;
}

export interface RawBillWorkbook {
  fileName: string;
  wb: any;
  mapping: BillMapping;
}

export interface ManualAssignEntry {
  id: number;
  deptNum: string;
  accRef: MasterAccount;
  phone: string;
}

export interface RemovedPhoneEntry {
  id: number;
  deptNum: string;
  deptName: string;
  accRef: MasterAccount;
  phone: string;
  kind: 'unbilled' | 'zero_amount';
}

export interface ClassifiedDetailRow extends BillDetailRow {
  accountCode: string;
  manager: string;
  colorHex: string;
  matched: boolean;
}

export interface SummaryAccountRow {
  deptNum: string;
  deptName: string;
  code: string;
  manager: string;
  colorHex: string;
  total: number;
  count: number;
}

export interface DeptSummaryEntry {
  dIdx: number;
  deptNum: string;
  deptName: string;
  summaryRows: SummaryAccountRow[];
  groupTotal: number;
  groupLines: number;
  refTotal: number | null;
  refCount: number | null;
  status: '일치' | '불일치' | '비교대상없음';
}

export type DuplicateEntry =
  | {
      kind: 'master';
      phone: string;
      occs: Array<{ deptNum: string; deptName: string; code: string; manager: string }>;
    }
  | {
      kind: 'billing';
      deptNum: string;
      phone: string;
      rows: BillDetailRow[];
    };

export interface ZeroBillEntry {
  kind: 'unbilled' | 'zero_amount';
  dIdx?: number;
  aIdx?: number;
  remLogId?: number;
  deptNum: string;
  deptName: string;
  code: string;
  manager: string;
  phone: string;
  isRemoved: boolean;
}

export interface MoMEvent {
  type: 'new' | 'removed' | 'surge';
  deptNum: string;
  deptName: string;
  userName: string;
  phone: string;
  prevAmount: number;
  currAmount: number;
  diff: number;
  rate: number | null;
  dIdx?: number;
  aIdx?: number;
  remLogId?: number | null;
}

export interface ComputedSettlement {
  classifiedDetails: ClassifiedDetailRow[];
  summaryRows: SummaryAccountRow[];
  byDept: Map<string, DeptSummaryEntry>;
  byDeptList: DeptSummaryEntry[];
  totalAmount: number;
  totalLines: number;
  matchedDeptCount: number;
  totalDeptCount: number;
  unregistered: BillDetailRow[];
  duplicates: DuplicateEntry[];
  zeroBills: ZeroBillEntry[];
  momEvents: MoMEvent[];
}

export type TabKey = 'summary' | 'detail' | 'exceptions' | 'mail';
export type MoMFilter = 'all' | 'new' | 'removed' | 'surge';
export type BadgeTheme = 'default' | 'indigo' | 'emerald' | 'amber';
