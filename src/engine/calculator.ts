import type {
  BillData,
  BillDetailRow,
  ClassifiedDetailRow,
  ComputedSettlement,
  DeptSummaryEntry,
  DuplicateEntry,
  MasterData,
  MoMEvent,
  RemovedPhoneEntry,
  SummaryAccountRow,
  ZeroBillEntry
} from '../types';
import { sanitizeHex } from '../utils/format';

export interface MasterIndexResult {
  deptSet: Set<string>;
  deptNameMap: Map<string, string>;
  compositeMap: Map<
    string,
    { dIdx: number; aIdx: number; deptNum: string; code: string; manager: string; colorHex: string }
  >;
  phoneOccurrences: Map<string, Array<{ deptNum: string; deptName: string; code: string; manager: string }>>;
}

export function buildMasterIndexes(master: MasterData | null): MasterIndexResult {
  const deptSet = new Set<string>();
  const deptNameMap = new Map<string, string>();
  const compositeMap = new Map<
    string,
    { dIdx: number; aIdx: number; deptNum: string; code: string; manager: string; colorHex: string }
  >();
  const phoneOccurrences = new Map<string, Array<{ deptNum: string; deptName: string; code: string; manager: string }>>();

  if (!master) {
    return { deptSet, deptNameMap, compositeMap, phoneOccurrences };
  }

  master.depts.forEach((dept, dIdx) => {
    if (dept.deptNum) deptSet.add(dept.deptNum);
    if (dept.deptNum && !deptNameMap.has(dept.deptNum)) deptNameMap.set(dept.deptNum, dept.deptName);
    dept.accounts.forEach((acc, aIdx) => {
      for (const phone of acc.phones) {
        const compKey = `${dept.deptNum}|${phone}`;
        compositeMap.set(compKey, {
          dIdx,
          aIdx,
          deptNum: dept.deptNum,
          code: acc.code,
          manager: acc.manager,
          colorHex: sanitizeHex(acc.colorHex)
        });

        if (!phoneOccurrences.has(phone)) phoneOccurrences.set(phone, []);
        phoneOccurrences.get(phone)!.push({
          deptNum: dept.deptNum,
          deptName: dept.deptName,
          code: acc.code,
          manager: acc.manager
        });
      }
    });
  });

  return { deptSet, deptNameMap, compositeMap, phoneOccurrences };
}

export function computeSettlement(
  master: MasterData | null,
  current: BillData | null,
  prev: BillData | null,
  removedLog: RemovedPhoneEntry[]
): ComputedSettlement {
  const hasMaster = Boolean(master);
  const hasCurrent = Boolean(current);
  const { deptSet, deptNameMap, compositeMap, phoneOccurrences } = buildMasterIndexes(master);

  // [Step R2] removedLog 선형 탐색(O(N))을 O(1) Map 조회로 최적화
  const removedIdByKey = new Map<string, number>();
  for (const rem of removedLog) {
    removedIdByKey.set(`${rem.deptNum}|${rem.phone}`, rem.id);
  }

  const rawCurrentRows = current ? current.detailRows : [];
  const filteredRows =
    hasMaster && deptSet.size > 0
      ? rawCurrentRows.filter(r => deptSet.has(r.deptNum))
      : rawCurrentRows.slice();

  const classifiedDetails: ClassifiedDetailRow[] = [];
  const unregistered: BillDetailRow[] = [];
  const accTotals = new Map<string, { total: number; count: number }>();
  const seenPhonesInCurrent = new Set<string>();
  const billingCounts = new Map<string, BillDetailRow[]>();

  for (const row of filteredRows) {
    const compKey = `${row.deptNum}|${row.phone}`;
    seenPhonesInCurrent.add(compKey);
    if (!billingCounts.has(compKey)) billingCounts.set(compKey, []);
    billingCounts.get(compKey)!.push(row);

    const match = compositeMap.get(compKey);
    if (match) {
      classifiedDetails.push({
        ...row,
        deptName: row.deptName || deptNameMap.get(row.deptNum) || '',
        accountCode: match.code,
        manager: match.manager,
        colorHex: match.colorHex,
        matched: true
      });
      const ak = `${match.dIdx}|${match.aIdx}`;
      const prevAcc = accTotals.get(ak) || { total: 0, count: 0 };
      prevAcc.total += row.amount;
      prevAcc.count += 1;
      accTotals.set(ak, prevAcc);
    } else {
      classifiedDetails.push({
        ...row,
        deptName: row.deptName || deptNameMap.get(row.deptNum) || '',
        accountCode: '미등록',
        manager: '-',
        colorHex: 'FFE4E6',
        matched: false
      });
      unregistered.push(row);
    }
  }

  const byDeptList: DeptSummaryEntry[] = [];
  const byDept = new Map<string, DeptSummaryEntry>();
  const summaryRows: SummaryAccountRow[] = [];
  let totalAmount = 0;
  let totalLines = 0;
  let matchedDeptCount = 0;
  let totalDeptCount = 0;

  if (master) {
    master.depts.forEach((dept, dIdx) => {
      totalDeptCount++;
      let deptGroupTotal = 0;
      let deptGroupLines = 0;
      const deptSummaryRows: SummaryAccountRow[] = [];

      dept.accounts.forEach((acc, aIdx) => {
        const ak = `${dIdx}|${aIdx}`;
        const stat = accTotals.get(ak) || { total: 0, count: 0 };
        deptGroupTotal += stat.total;
        deptGroupLines += stat.count;
        const sRow: SummaryAccountRow = {
          deptNum: dept.deptNum,
          deptName: dept.deptName,
          code: acc.code,
          manager: acc.manager,
          colorHex: sanitizeHex(acc.colorHex),
          total: stat.total,
          count: stat.count
        };
        deptSummaryRows.push(sRow);
        summaryRows.push(sRow);
      });

      totalAmount += deptGroupTotal;
      totalLines += deptGroupLines;

      let status: DeptSummaryEntry['status'] = '비교대상없음';
      const ref = current?.deptSummaryMap?.get(dept.deptNum);
      if (ref) {
        if (Math.round(ref.total) === Math.round(deptGroupTotal) && ref.count === deptGroupLines) {
          status = '일치';
          matchedDeptCount++;
        } else {
          status = '불일치';
        }
      }

      const deptEntry: DeptSummaryEntry = {
        dIdx,
        deptNum: dept.deptNum,
        deptName: dept.deptName,
        summaryRows: deptSummaryRows,
        groupTotal: deptGroupTotal,
        groupLines: deptGroupLines,
        refTotal: ref ? ref.total : null,
        refCount: ref ? ref.count : null,
        status
      };
      byDeptList.push(deptEntry);
      if (!byDept.has(dept.deptNum)) byDept.set(dept.deptNum, deptEntry);
    });
  }

  const duplicates: DuplicateEntry[] = [];
  for (const [phone, occs] of phoneOccurrences.entries()) {
    if (occs.length > 1) duplicates.push({ kind: 'master', phone, occs });
  }
  for (const [compKey, rows] of billingCounts.entries()) {
    if (rows.length > 1) {
      const [deptNum, phone] = compKey.split('|');
      duplicates.push({ kind: 'billing', deptNum, phone, rows });
    }
  }

  const zeroBills: ZeroBillEntry[] = [];
  if (master && hasCurrent) {
    master.depts.forEach((dept, dIdx) => {
      dept.accounts.forEach((acc, aIdx) => {
        for (const phone of acc.phones) {
          const compKey = `${dept.deptNum}|${phone}`;
          if (!seenPhonesInCurrent.has(compKey)) {
            zeroBills.push({
              kind: 'unbilled',
              dIdx,
              aIdx,
              deptNum: dept.deptNum,
              deptName: dept.deptName,
              code: acc.code,
              manager: acc.manager,
              phone,
              isRemoved: false
            });
          } else {
            const rows = billingCounts.get(compKey) || [];
            const sumAmt = rows.reduce((s, r) => s + r.amount, 0);
            if (sumAmt === 0) {
              zeroBills.push({
                kind: 'zero_amount',
                dIdx,
                aIdx,
                deptNum: dept.deptNum,
                deptName: dept.deptName,
                code: acc.code,
                manager: acc.manager,
                phone,
                isRemoved: false
              });
            }
          }
        }
      });
    });

    for (const rem of removedLog) {
      zeroBills.push({
        kind: rem.kind || 'unbilled',
        remLogId: rem.id,
        deptNum: rem.deptNum,
        deptName: rem.deptName,
        code: rem.accRef.code,
        manager: rem.accRef.manager,
        phone: rem.phone,
        isRemoved: true
      });
    }
  }

  const momEvents: MoMEvent[] = [];
  if (prev && hasCurrent) {
    const prevFiltered =
      hasMaster && deptSet.size > 0
        ? prev.detailRows.filter(r => deptSet.has(r.deptNum))
        : prev.detailRows;

    const prevMap = new Map<string, BillDetailRow>();
    for (const r of prevFiltered) {
      const k = `${r.deptNum}|${r.phone}`;
      const ex = prevMap.get(k);
      if (ex) ex.amount += r.amount;
      else prevMap.set(k, { ...r });
    }

    const currMap = new Map<string, BillDetailRow>();
    for (const r of filteredRows) {
      const k = `${r.deptNum}|${r.phone}`;
      const ex = currMap.get(k);
      if (ex) ex.amount += r.amount;
      else currMap.set(k, { ...r });
    }

    for (const [k, cur] of currMap.entries()) {
      const prv = prevMap.get(k);
      if (!prv) {
        momEvents.push({
          type: 'new',
          deptNum: cur.deptNum,
          deptName: cur.deptName || deptNameMap.get(cur.deptNum) || '',
          userName: cur.userName,
          phone: cur.phone,
          prevAmount: 0,
          currAmount: cur.amount,
          diff: cur.amount,
          rate: null
        });
      } else if (prv.amount > 0 && cur.amount >= prv.amount * 1.3 && cur.amount - prv.amount >= 2000) {
        momEvents.push({
          type: 'surge',
          deptNum: cur.deptNum,
          deptName: cur.deptName || deptNameMap.get(cur.deptNum) || '',
          userName: cur.userName,
          phone: cur.phone,
          prevAmount: prv.amount,
          currAmount: cur.amount,
          diff: cur.amount - prv.amount,
          rate: Math.round(((cur.amount - prv.amount) / prv.amount) * 100)
        });
      }
    }

    for (const [k, prv] of prevMap.entries()) {
      if (!currMap.has(k)) {
        const match = compositeMap.get(k);
        const remLogId = removedIdByKey.get(k) ?? null;
        momEvents.push({
          type: 'removed',
          deptNum: prv.deptNum,
          deptName: prv.deptName || deptNameMap.get(prv.deptNum) || '',
          userName: prv.userName,
          phone: prv.phone,
          prevAmount: prv.amount,
          currAmount: 0,
          diff: -prv.amount,
          rate: -100,
          dIdx: match ? match.dIdx : -1,
          aIdx: match ? match.aIdx : -1,
          remLogId
        });
      }
    }
  }

  return {
    classifiedDetails,
    summaryRows,
    byDept,
    byDeptList,
    totalAmount,
    totalLines,
    matchedDeptCount,
    totalDeptCount,
    unregistered,
    duplicates,
    zeroBills,
    momEvents
  };
}
