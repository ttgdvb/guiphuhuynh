import { Fragment, useMemo, useState } from 'react';
import {
  Calculator,
  Download,
  FileSpreadsheet,
  RefreshCw,
  Search,
  X,
} from 'lucide-react';
import {
  exportAttendedSessionsToExcel,
  type AttendedSessionsExportRow,
} from '../lib/accountingExcel';
import {
  SLOT_KEYS,
  computeEffectiveAttendedCount,
  computeSubjectAmount,
  createBlankLedgerRow,
  formatStoppedBadge,
  formatClassJoinBadge,
  formatJoinDateDisplay,
  formatMonthHeading,
  formatNumberDisplay,
  formatParallelClasses,
  getParallelClassTag,
  isJoinedInYearMonth,
  normalizeNameKey,
  parseJoinDateToIso,
  type ParallelClass,
} from '../lib/accountingLogic';
import { formatDisplayDate, getTodayVietnamDate } from '../lib/reportLogic';
import type {
  AccountingAttendanceSnapshot,
  AccountingBranchConfig,
  AccountingLedgerRow,
  AccountingStudentProfile,
  AccountingSubjectKey,
  AccountingSubjectLabels,
  StudentAttendanceTally,
  StudentStoppedInfo,
  StudentClassJoinInfo,
  SubjectAttendanceBreakdown,
} from '../types/accounting';

export type AttendedBillingSortMode =
  | 'class'
  | 'name_asc'
  | 'join_newest'
  | 'join_oldest'
  | 'class_join_newest'
  | 'attended_desc';

export interface AttendedBillingRow {
  studentKey: string;
  fullName: string;
  fatherPhone: string;
  motherPhone: string;
  /** True admission date ("Ngày nhập học" / firstStartedOn), NEVER class transfer date */
  joinDate: string;
  /** Separate class-level start / transfer date metadata */
  classJoinInfo?: StudentClassJoinInfo | null;
  note: string;
  inLedger: boolean;
  stoppedInfo?: StudentStoppedInfo | null;
  counts: Record<AccountingSubjectKey, number>;
  amounts: Record<AccountingSubjectKey, number>;
  oldDebts: Record<AccountingSubjectKey, number>;
  scheduled: Record<AccountingSubjectKey, number>;
  breakdowns: Record<AccountingSubjectKey, SubjectAttendanceBreakdown>;
  totalAttended: number;
  totalAttendedAmount: number;
  totalOldDebt: number;
  grandTotal: number;
  totalPresent: number;
  totalMakeup: number;
  totalSupplementary: number;
  totalExcused: number;
  totalUnreachable: number;
  paidDate: string;
  collector: string;
  payer: string;
  highlightName: boolean;
  highlightFatherPhone: boolean;
  highlightMotherPhone: boolean;
}

export interface BuildAttendedBillingParams {
  snapshot: AccountingAttendanceSnapshot;
  config: AccountingBranchConfig;
  scopedLedgerRows: AccountingLedgerRow[];
  profilesMap: Map<string, AccountingStudentProfile>;
  serverPhoneMap: Map<string, { fatherPhone: string; motherPhone: string }>;
  noteOverrides: Record<string, string>;
  includeMakeup: boolean;
  includeSupplementary: boolean;
  includeOldDebt: boolean;
  /** Whether a student is billed in the selected class list; omit to include everyone */
  isStudentInScope?: ((studentKey: string, fullName: string) => boolean) | null;
  /** Authoritative student admission dates (`firstStartedOn` / `studyPeriods`) */
  admissionDateByStudent?: Record<string, string>;
  /** Students whose `joinDate` was manually edited in this session */
  manuallyEditedJoinKeys?: Set<string>;
  /** Separate class-level join / transfer metadata per student */
  classJoinInfoByStudent?: Record<string, StudentClassJoinInfo | null>;
  stoppedInfoByStudent?: Record<string, StudentStoppedInfo>;
  sortMode?: AttendedBillingSortMode;
}

function getLastNameSortKey(fullName: string): string {
  const parts = fullName.trim().split(/\s+/);
  if (parts.length <= 1) return fullName.trim();
  return `${parts[parts.length - 1]} ${fullName.trim()}`;
}

function emptyBreakdown(): SubjectAttendanceBreakdown {
  return {
    present: 0,
    makeup: 0,
    supplementary: 0,
    excused: 0,
    unreachable: 0,
  };
}

function getUnitPriceForSlot(config: AccountingBranchConfig, slotKey: AccountingSubjectKey): number {
  if (slotKey === 'math') return config.mathPrice;
  if (slotKey === 'chemistry') return config.chemistryPrice;
  if (slotKey === 'physics') return config.physicsPrice;
  return config.englishPrice;
}

export function buildAttendedBillingRows(params: BuildAttendedBillingParams): AttendedBillingRow[] {
  const {
    snapshot,
    config,
    scopedLedgerRows,
    profilesMap,
    serverPhoneMap,
    noteOverrides,
    includeMakeup,
    includeSupplementary,
    includeOldDebt,
    isStudentInScope,
    admissionDateByStudent,
    manuallyEditedJoinKeys,
    classJoinInfoByStudent,
    stoppedInfoByStudent,
    sortMode = 'name_asc',
  } = params;

  const countOptions = { includeMakeup, includeSupplementary };
  const map = new Map<string, AttendedBillingRow>();
  const normToKey = new Map<string, string>();

  const profileByNorm = new Map<string, AccountingStudentProfile>();
  for (const p of profilesMap.values()) {
    const n = normalizeNameKey(p.fullName);
    if (n) profileByNorm.set(n, p);
  }

  const buildRow = (
    studentKey: string,
    fullName: string,
    tally: StudentAttendanceTally | undefined,
    ledgerRow?: AccountingLedgerRow,
  ): AttendedBillingRow => {
    const norm = normalizeNameKey(fullName);
    const profile = profilesMap.get(studentKey) ?? (norm ? profileByNorm.get(norm) : undefined);
    const serverPhones = serverPhoneMap.get(studentKey);

    const fatherPhone =
      ledgerRow?.fatherPhone || serverPhones?.fatherPhone || profile?.fatherPhone || '';
    const motherPhone =
      ledgerRow?.motherPhone || serverPhones?.motherPhone || profile?.motherPhone || '';
    const isManualJoin = Boolean(manuallyEditedJoinKeys?.has(studentKey));
    const authoritativeAdmission = admissionDateByStudent?.[studentKey];
    const joinDate = formatJoinDateDisplay(
      (isManualJoin
        ? ledgerRow?.joinDate
        : authoritativeAdmission || ledgerRow?.joinDate) ||
        profile?.joinDate ||
        '',
    );
    const classJoinInfo =
      classJoinInfoByStudent?.[studentKey] ??
      (tally?.classJoinDate ? { startsOn: tally.classJoinDate, isTransfer: false } : null);

    const note =
      studentKey in noteOverrides
        ? noteOverrides[studentKey]
        : ledgerRow?.note || profile?.defaultNote || '';

    const breakdowns: Record<AccountingSubjectKey, SubjectAttendanceBreakdown> = {
      math: tally?.bySubject.math ?? emptyBreakdown(),
      chemistry: tally?.bySubject.chemistry ?? emptyBreakdown(),
      physics: tally?.bySubject.physics ?? emptyBreakdown(),
      english: tally?.bySubject.english ?? emptyBreakdown(),
    };

    const counts: Record<AccountingSubjectKey, number> = {
      math: computeEffectiveAttendedCount(breakdowns.math, countOptions),
      chemistry: computeEffectiveAttendedCount(breakdowns.chemistry, countOptions),
      physics: computeEffectiveAttendedCount(breakdowns.physics, countOptions),
      english: computeEffectiveAttendedCount(breakdowns.english, countOptions),
    };

    const amounts: Record<AccountingSubjectKey, number> = {
      math: computeSubjectAmount(counts.math, config.mathPrice, note),
      chemistry: computeSubjectAmount(counts.chemistry, config.chemistryPrice, note),
      physics: computeSubjectAmount(counts.physics, config.physicsPrice, note),
      english: computeSubjectAmount(counts.english, config.englishPrice, note),
    };

    const oldDebts: Record<AccountingSubjectKey, number> = {
      math: ledgerRow?.mathOldDebt ?? 0,
      chemistry: ledgerRow?.chemistryOldDebt ?? 0,
      physics: ledgerRow?.physicsOldDebt ?? 0,
      english: ledgerRow?.englishOldDebt ?? 0,
    };

    const scheduled: Record<AccountingSubjectKey, number> = {
      math: ledgerRow?.mathSessions ?? 0,
      chemistry: ledgerRow?.chemistrySessions ?? 0,
      physics: ledgerRow?.physicsSessions ?? 0,
      english: ledgerRow?.englishSessions ?? 0,
    };

    let totalAttended = 0;
    let totalAttendedAmount = 0;
    let totalOldDebt = 0;
    let totalPresent = 0;
    let totalMakeup = 0;
    let totalSupplementary = 0;
    let totalExcused = 0;
    let totalUnreachable = 0;

    for (const k of SLOT_KEYS) {
      totalAttended += counts[k];
      totalAttendedAmount += amounts[k];
      totalOldDebt += oldDebts[k];
      totalPresent += breakdowns[k].present;
      totalMakeup += breakdowns[k].makeup;
      totalSupplementary += breakdowns[k].supplementary;
      totalExcused += breakdowns[k].excused;
      totalUnreachable += breakdowns[k].unreachable;
    }

    return {
      studentKey,
      fullName,
      fatherPhone,
      motherPhone,
      joinDate,
      classJoinInfo,
      note,
      inLedger: Boolean(ledgerRow),
      stoppedInfo: stoppedInfoByStudent?.[studentKey] ?? null,
      counts,
      amounts,
      oldDebts,
      scheduled,
      breakdowns,
      totalAttended,
      totalAttendedAmount,
      totalOldDebt,
      grandTotal: includeOldDebt ? totalAttendedAmount + totalOldDebt : totalAttendedAmount,
      totalPresent,
      totalMakeup,
      totalSupplementary,
      totalExcused,
      totalUnreachable,
      paidDate: ledgerRow?.paidDate ?? '',
      collector: ledgerRow?.collector ?? '',
      payer: ledgerRow?.payer ?? '',
      highlightName: Boolean(ledgerRow?.highlightName),
      highlightFatherPhone: Boolean(ledgerRow?.highlightFatherPhone),
      highlightMotherPhone: Boolean(ledgerRow?.highlightMotherPhone),
    };
  };

  // 1. Seed from scoped ledger rows so all known students in scope appear
  for (const r of scopedLedgerRows) {
    const norm = normalizeNameKey(r.fullName);
    const tally =
      snapshot.byStudentId[r.studentKey] ?? (norm ? snapshot.byNormName[norm] : undefined);
    const item = buildRow(r.studentKey, r.fullName, tally, r);
    map.set(r.studentKey, item);
    if (norm) normToKey.set(norm, r.studentKey);
  }

  // 2. Include students present in server attendance registers who match the active class filter
  for (const tally of Object.values(snapshot.byStudentId)) {
    if (!tally.fullName) continue;
    if (isStudentInScope && !isStudentInScope(tally.studentKey, tally.fullName)) continue;
    const norm = normalizeNameKey(tally.fullName);
    if (map.has(tally.studentKey) || (norm && normToKey.has(norm))) continue;
    const item = buildRow(tally.studentKey, tally.fullName, tally);
    map.set(tally.studentKey, item);
    if (norm) normToKey.set(norm, tally.studentKey);
  }

  return Array.from(map.values()).sort((a, b) => {
    if (sortMode === 'join_newest' || sortMode === 'join_oldest') {
      const isoA = parseJoinDateToIso(a.joinDate);
      const isoB = parseJoinDateToIso(b.joinDate);
      if (isoA && !isoB) return -1;
      if (!isoA && isoB) return 1;
      if (isoA && isoB && isoA !== isoB) {
        return sortMode === 'join_newest' ? isoB.localeCompare(isoA) : isoA.localeCompare(isoB);
      }
    } else if (sortMode === 'class_join_newest') {
      const isoA = parseJoinDateToIso(a.classJoinInfo?.startsOn);
      const isoB = parseJoinDateToIso(b.classJoinInfo?.startsOn);
      if (isoA && !isoB) return -1;
      if (!isoA && isoB) return 1;
      if (isoA && isoB && isoA !== isoB) {
        return isoB.localeCompare(isoA);
      }
    } else if (sortMode === 'attended_desc') {
      if (b.totalAttended !== a.totalAttended) return b.totalAttended - a.totalAttended;
    }
    return getLastNameSortKey(a.fullName).localeCompare(getLastNameSortKey(b.fullName), 'vi');
  });
}

/**
 * Converts attended billing rows into standard AccountingLedgerRow items
 * so they can be exported using the exact Việt Bắc PDF/Excel accounting template.
 */
export function convertAttendedBillingToLedgerRows(
  billingRows: AttendedBillingRow[],
  includeOldDebt: boolean,
): AccountingLedgerRow[] {
  return billingRows.map((row, idx) => {
    const blank = createBlankLedgerRow(row.studentKey, idx + 1, row.fullName, 'server');
    return {
      ...blank,
      fatherPhone: row.fatherPhone,
      motherPhone: row.motherPhone,
      joinDate: row.joinDate,
      mathSessions: row.counts.math,
      mathAmount: row.amounts.math,
      mathOldDebt: includeOldDebt ? row.oldDebts.math : 0,
      chemistrySessions: row.counts.chemistry,
      chemistryAmount: row.amounts.chemistry,
      chemistryOldDebt: includeOldDebt ? row.oldDebts.chemistry : 0,
      physicsSessions: row.counts.physics,
      physicsAmount: row.amounts.physics,
      physicsOldDebt: includeOldDebt ? row.oldDebts.physics : 0,
      englishSessions: row.counts.english,
      englishAmount: row.amounts.english,
      englishOldDebt: includeOldDebt ? row.oldDebts.english : 0,
      paidAmount: -1,
      paidDate: row.paidDate,
      collector: row.collector,
      payer: row.payer,
      note: row.note,
      highlightName: row.highlightName,
      highlightFatherPhone: row.highlightFatherPhone,
      highlightMotherPhone: row.highlightMotherPhone,
    };
  });
}

function formatBreakdownMini(
  b: SubjectAttendanceBreakdown,
  opts: { includeMakeup: boolean; includeSupplementary: boolean },
): string {
  const parts: string[] = [];
  if (b.present > 0) parts.push(`${b.present}Đ`);
  if (opts.includeMakeup && b.makeup > 0) parts.push(`${b.makeup}B`);
  if (opts.includeSupplementary && b.supplementary > 0) parts.push(`${b.supplementary}TC`);
  if (b.excused > 0) parts.push(`${b.excused}P`);
  if (b.unreachable > 0) parts.push(`${b.unreachable}K`);
  return parts.join('·');
}

/** Classes a student studies in at the same time, one per line */
export function ParallelClassList({ classes }: { classes: ParallelClass[] }) {
  return (
    <>
      {classes.map((cls) => {
        const tag = getParallelClassTag(cls);
        return (
          <div key={cls.classId} className="whitespace-nowrap font-sans text-[11px] leading-snug">
            <span className="font-semibold text-slate-900">{cls.className}</span>
            {tag && <span className="text-slate-600"> ({tag})</span>}
          </div>
        );
      })}
    </>
  );
}

interface AccountingAttendancePanelProps {
  branchSelected: boolean;
  branchName: string;
  gradeLevel: string;
  yearMonth: string;
  classFilterLabel?: string;
  subjectLabels: AccountingSubjectLabels;
  config: AccountingBranchConfig;
  snapshot: AccountingAttendanceSnapshot | null;
  billingRows: AttendedBillingRow[];
  parallelClassesOf: (studentKey: string, fullName: string) => ParallelClass[];
  /** Class a student is listed under */
  classNameOf: (studentKey: string, fullName: string) => string;
  cutoffDate: string;
  onCutoffDateChange: (nextDate: string) => void;
  includeMakeup: boolean;
  onIncludeMakeupChange: (next: boolean) => void;
  includeSupplementary: boolean;
  onIncludeSupplementaryChange: (next: boolean) => void;
  includeOldDebt: boolean;
  onIncludeOldDebtChange: (next: boolean) => void;
  onlyWithAttendance: boolean;
  onOnlyWithAttendanceChange: (next: boolean) => void;
  sortMode: AttendedBillingSortMode;
  onSortModeChange: (next: AttendedBillingSortMode) => void;
  onNoteOverrideChange: (studentKey: string, nextNote: string) => void;
  loading: boolean;
  onRefresh: () => void;
  onExportLedgerTemplate: () => void;
  exportingTemplate: boolean;
}

export function AccountingAttendancePanel({
  branchSelected,
  branchName,
  gradeLevel,
  yearMonth,
  classFilterLabel,
  subjectLabels,
  config,
  snapshot,
  billingRows,
  parallelClassesOf,
  classNameOf,
  cutoffDate,
  onCutoffDateChange,
  includeMakeup,
  onIncludeMakeupChange,
  includeSupplementary,
  onIncludeSupplementaryChange,
  includeOldDebt,
  onIncludeOldDebtChange,
  onlyWithAttendance,
  onOnlyWithAttendanceChange,
  sortMode,
  onSortModeChange,
  onNoteOverrideChange,
  loading,
  onRefresh,
  onExportLedgerTemplate,
  exportingTemplate,
}: AccountingAttendancePanelProps) {
  const [search, setSearch] = useState('');
  const [exportingDetail, setExportingDetail] = useState(false);

  const todayIso = getTodayVietnamDate();
  const countOptions = useMemo(
    () => ({ includeMakeup, includeSupplementary }),
    [includeMakeup, includeSupplementary],
  );

  const filteredRows = useMemo(() => {
    const q = search.trim().toLowerCase();
    return billingRows.filter((r) => {
      if (onlyWithAttendance && r.totalAttended === 0) return false;
      if (q) {
        const hay = `${r.fullName} ${r.fatherPhone} ${r.motherPhone} ${r.joinDate} ${r.note}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [billingRows, search, onlyWithAttendance]);

  const summary = useMemo(() => {
    let studentsWithAttendance = 0;
    let totalAttended = 0;
    let totalAttendedAmount = 0;
    let totalOldDebt = 0;
    let grandTotal = 0;
    let totalExcused = 0;
    let totalUnreachable = 0;
    let totalSupplementary = 0;
    const bySubSessions: Record<AccountingSubjectKey, number> = {
      math: 0,
      chemistry: 0,
      physics: 0,
      english: 0,
    };
    const bySubAmounts: Record<AccountingSubjectKey, number> = {
      math: 0,
      chemistry: 0,
      physics: 0,
      english: 0,
    };

    for (const r of filteredRows) {
      if (r.totalAttended > 0) studentsWithAttendance += 1;
      totalAttended += r.totalAttended;
      totalAttendedAmount += r.totalAttendedAmount;
      totalOldDebt += r.totalOldDebt;
      grandTotal += r.grandTotal;
      totalExcused += r.totalExcused;
      totalUnreachable += r.totalUnreachable;
      totalSupplementary += r.totalSupplementary;
      for (const k of SLOT_KEYS) {
        bySubSessions[k] += r.counts[k];
        bySubAmounts[k] += r.amounts[k];
      }
    }

    return {
      studentsWithAttendance,
      totalAttended,
      totalAttendedAmount,
      totalOldDebt,
      grandTotal,
      totalExcused,
      totalUnreachable,
      totalSupplementary,
      bySubSessions,
      bySubAmounts,
    };
  }, [filteredRows]);

  const handleExportDetail = async () => {
    if (exportingDetail || filteredRows.length === 0) return;
    setExportingDetail(true);
    try {
      const exportRows: AttendedSessionsExportRow[] = filteredRows.map((r) => {
        const details: string[] = [];
        const stoppedBadge = formatStoppedBadge(r.stoppedInfo);
        if (stoppedBadge) details.push(stoppedBadge);
        for (const k of SLOT_KEYS) {
          const mini = formatBreakdownMini(r.breakdowns[k], countOptions);
          if (mini) details.push(`${subjectLabels[k]}: ${mini}`);
        }
        return {
          fullName: r.fullName,
          fatherPhone: r.fatherPhone,
          motherPhone: r.motherPhone,
          joinDate: r.joinDate,
          mathAttended: r.counts.math,
          mathAmount: r.amounts.math,
          mathScheduled: r.scheduled.math,
          chemistryAttended: r.counts.chemistry,
          chemistryAmount: r.amounts.chemistry,
          chemistryScheduled: r.scheduled.chemistry,
          physicsAttended: r.counts.physics,
          physicsAmount: r.amounts.physics,
          physicsScheduled: r.scheduled.physics,
          englishAttended: r.counts.english,
          englishAmount: r.amounts.english,
          englishScheduled: r.scheduled.english,
          totalAttended: r.totalAttended,
          totalAttendedAmount: r.totalAttendedAmount,
          totalOldDebt: r.totalOldDebt,
          grandTotal: r.grandTotal,
          totalExcused: r.totalExcused,
          totalUnreachable: r.totalUnreachable,
          totalSupplementary: r.totalSupplementary,
          note: r.note,
          detailNote: details.join(' | '),
          className: classNameOf(r.studentKey, r.fullName),
          parallelClasses: formatParallelClasses(parallelClassesOf(r.studentKey, r.fullName)),
        };
      });

      await exportAttendedSessionsToExcel({
        branchName,
        gradeLevel,
        yearMonth,
        cutoffDateDisplay: formatDisplayDate(cutoffDate),
        classFilterLabel,
        subjectLabels,
        unitPrices: {
          math: config.mathPrice,
          chemistry: config.chemistryPrice,
          physics: config.physicsPrice,
          english: config.englishPrice,
        },
        includeMakeup,
        includeSupplementary,
        includeOldDebt,
        rows: exportRows,
      });
    } finally {
      setExportingDetail(false);
    }
  };

  if (!branchSelected) {
    return (
      <div className="bg-white border border-slate-200 rounded-xl py-16 px-6 text-center text-sm text-slate-500">
        Vui lòng chọn <strong>Cơ sở</strong> ở phía trên để tính học phí theo số buổi đã học.
      </div>
    );
  }

  return (
    <section
      aria-label="Tính học phí theo số buổi đã học từ điểm danh máy chủ"
      className="bg-white border border-slate-200 rounded-xl overflow-hidden flex-1 flex flex-col"
    >
      {/* Task Header & Date Cutoff */}
      <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50/70 flex flex-wrap items-center justify-between gap-3">
        <div className="min-w-0">
          <h2 className="text-sm font-bold text-slate-900 leading-tight">
            Tính tiền theo số buổi đã học đến {formatDisplayDate(cutoffDate)}
          </h2>
          <p className="text-xs text-slate-600 mt-0.5">
            {formatMonthHeading(yearMonth)}
            <span className="mx-1.5 text-slate-300" aria-hidden="true">·</span>
            <strong className="text-teal-800">{classFilterLabel || `Khối ${gradeLevel}`}</strong>
            {snapshot && (
              <>
                <span className="mx-1.5 text-slate-300" aria-hidden="true">·</span>
                <span>
                  Quét {snapshot.classesScanned} lớp ({snapshot.sessionsCounted} buổi điểm danh)
                </span>
              </>
            )}
            <span className="mx-1.5 text-slate-300" aria-hidden="true">·</span>
            <span>Đơn vị tính: Nghìn đồng</span>
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <label className="inline-flex items-center gap-1.5 text-xs font-semibold text-slate-700">
            <span className="whitespace-nowrap">Tính đến ngày:</span>
            <input
              type="date"
              value={cutoffDate}
              onChange={(e) => {
                if (e.target.value) onCutoffDateChange(e.target.value);
              }}
              className="h-8 rounded-lg border border-slate-300 bg-white px-2 text-xs font-mono-tabular text-slate-900 focus:outline-none focus:ring-2 focus:ring-teal-600"
            />
          </label>

          {cutoffDate !== todayIso && (
            <button
              type="button"
              onClick={() => onCutoffDateChange(todayIso)}
              className="h-8 px-2.5 rounded-lg border border-slate-300 bg-white text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap"
            >
              Hôm nay
            </button>
          )}

          <button
            type="button"
            onClick={onRefresh}
            disabled={loading}
            className="h-8 inline-flex items-center gap-1.5 rounded-lg border border-teal-600 bg-teal-50 px-3 text-xs font-semibold text-teal-800 hover:bg-teal-100 disabled:opacity-50 whitespace-nowrap"
          >
            <RefreshCw className={`w-3.5 h-3.5 ${loading ? 'animate-spin' : ''}`} aria-hidden="true" />
            {loading ? 'Đang tải điểm danh...' : 'Cập nhật điểm danh'}
          </button>
        </div>
      </div>

      {/* Rules, Search & Export Toolbar */}
      <div className="px-5 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-x-4 gap-y-2 text-xs">
          <div className="relative min-w-[190px]">
            <Search
              className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none"
              aria-hidden="true"
            />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Tìm tên HS, SĐT, ghi chú..."
              className="w-full h-8 pl-8 pr-6 rounded-lg border border-slate-300 bg-slate-50/50 text-xs text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-teal-600"
            />
            {search && (
              <button
                type="button"
                onClick={() => setSearch('')}
                aria-label="Xóa tìm kiếm"
                className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700"
              >
                <X className="w-3 h-3" />
              </button>
            )}
          </div>

          <select
            value={sortMode}
            onChange={(e) => onSortModeChange(e.target.value as AttendedBillingSortMode)}
            aria-label="Sắp xếp danh sách tính tiền theo buổi đã học"
            className={`h-8 rounded-lg border px-2.5 text-xs font-medium focus:outline-none focus:ring-2 focus:ring-teal-600 ${
              sortMode === 'join_newest' ||
              sortMode === 'join_oldest' ||
              sortMode === 'class_join_newest'
                ? 'border-teal-600 bg-teal-50/70 text-teal-900'
                : 'border-slate-300 bg-white text-slate-800'
            }`}
          >
            <option value="class">Sắp xếp: Theo lớp (Toán/KNS trước)</option>
            <option value="name_asc">Sắp xếp: Tên A-Z</option>
            <option value="join_newest">Sắp xếp: Mới nhập học trước</option>
            <option value="join_oldest">Sắp xếp: Nhập học cũ nhất</option>
            <option value="class_join_newest">Sắp xếp: Mới vào/chuyển lớp</option>
            <option value="attended_desc">Sắp xếp: Nhiều buổi nhất</option>
          </select>

          <label className="inline-flex items-center gap-1.5 text-slate-700 select-none whitespace-nowrap">
            <input
              type="checkbox"
              checked
              disabled
              className="h-3.5 w-3.5 rounded border-slate-300 text-teal-700"
            />
            <span>Đi học (Đ)</span>
          </label>

          <label className="inline-flex items-center gap-1.5 text-slate-700 cursor-pointer select-none whitespace-nowrap">
            <input
              type="checkbox"
              checked={includeMakeup}
              onChange={(e) => onIncludeMakeupChange(e.target.checked)}
              className="h-3.5 w-3.5 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
            />
            <span>Tính học bù (B)</span>
          </label>

          <label className="inline-flex items-center gap-1.5 text-slate-700 cursor-pointer select-none whitespace-nowrap">
            <input
              type="checkbox"
              checked={includeSupplementary}
              onChange={(e) => onIncludeSupplementaryChange(e.target.checked)}
              className="h-3.5 w-3.5 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
            />
            <span>Tính tăng cường (TC)</span>
          </label>

          <label className="inline-flex items-center gap-1.5 text-slate-700 cursor-pointer select-none whitespace-nowrap">
            <input
              type="checkbox"
              checked={includeOldDebt}
              onChange={(e) => onIncludeOldDebtChange(e.target.checked)}
              className="h-3.5 w-3.5 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
            />
            <span>Cộng nợ cũ</span>
          </label>

          <label className="inline-flex items-center gap-1.5 text-slate-600 cursor-pointer select-none whitespace-nowrap">
            <input
              type="checkbox"
              checked={onlyWithAttendance}
              onChange={(e) => onOnlyWithAttendanceChange(e.target.checked)}
              className="h-3.5 w-3.5 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
            />
            <span>Chỉ HS đã có buổi học</span>
          </label>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={() => void handleExportDetail()}
            disabled={filteredRows.length === 0 || exportingDetail}
            className="h-8 inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 text-xs font-semibold text-slate-700 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" aria-hidden="true" />
            {exportingDetail ? 'Đang xuất...' : 'Xuất bảng chi tiết'}
          </button>

          <button
            type="button"
            onClick={onExportLedgerTemplate}
            disabled={filteredRows.length === 0 || exportingTemplate}
            title="Xuất đúng mẫu sổ kế toán 21 cột (Bố/Mẹ) tính theo số buổi đã học thực tế"
            className="h-8 inline-flex items-center gap-1.5 rounded-lg bg-teal-700 px-3 text-xs font-semibold text-white hover:bg-teal-800 disabled:bg-slate-200 disabled:text-slate-500 whitespace-nowrap"
          >
            <Download className="w-3.5 h-3.5" aria-hidden="true" />
            {exportingTemplate ? 'Đang xuất...' : 'Xuất sổ thu Excel'}
          </button>
        </div>
      </div>

      {/* Summary Metadata Strip */}
      {snapshot && (
        <div className="px-5 py-2.5 border-b border-slate-100 bg-white flex flex-wrap items-center justify-between gap-2 text-xs font-mono-tabular text-slate-600">
          <div className="flex flex-wrap items-center gap-x-3 gap-y-1">
            <span>
              HS đã đi học:{' '}
              <strong className="text-slate-900">
                {summary.studentsWithAttendance}/{filteredRows.length}
              </strong>
            </span>
            <span aria-hidden="true">·</span>
            <span>
              Tổng buổi đã học:{' '}
              <strong className="text-slate-900">{summary.totalAttended} buổi</strong>
            </span>
            <span aria-hidden="true">·</span>
            <span>
              Tiền buổi đã học:{' '}
              <strong className="text-teal-800">
                {formatNumberDisplay(summary.totalAttendedAmount) || '0'}k
              </strong>
            </span>
            {includeOldDebt && (
              <>
                <span aria-hidden="true">·</span>
                <span>
                  Nợ cũ:{' '}
                  <strong className="text-slate-900">
                    {formatNumberDisplay(summary.totalOldDebt) || '0'}k
                  </strong>
                </span>
                <span aria-hidden="true">·</span>
                <span>
                  Tổng phải thu:{' '}
                  <strong className="text-red-700">
                    {formatNumberDisplay(summary.grandTotal) || '0'}k
                  </strong>
                </span>
              </>
            )}
          </div>
          <span className="font-sans text-[11px] text-slate-500">
            Mẹo: Nhập tỷ lệ % (VD: 70%) vào cột Ghi chú để tự nhân giảm học phí
          </span>
        </div>
      )}

      {/* Main Content Area */}
      {loading && !snapshot ? (
        <div className="p-6 space-y-3">
          <div className="h-8 w-1/2 bg-slate-100 rounded animate-pulse" />
          {Array.from({ length: 7 }).map((_, idx) => (
            <div key={idx} className="h-11 w-full bg-slate-100 rounded animate-pulse" />
          ))}
        </div>
      ) : !snapshot ? (
        <div className="py-16 px-6 text-center space-y-3">
          <p className="text-sm font-medium text-slate-700">
            Chưa tải dữ liệu điểm danh {formatMonthHeading(yearMonth)} cho Khối {gradeLevel}.
          </p>
          <p className="text-xs text-slate-500 max-w-lg mx-auto">
            Bấm nút bên dưới để đọc bảng điểm danh các lớp trên máy chủ Việt Bắc và tự động tính tiền học phí theo số buổi học sinh thực tế đã học đến ngày{' '}
            <strong>{formatDisplayDate(cutoffDate)}</strong>.
          </p>
          <div className="pt-2">
            <button
              type="button"
              onClick={onRefresh}
              disabled={loading}
              className="h-9 inline-flex items-center gap-1.5 rounded-lg bg-teal-700 px-4 text-xs font-semibold text-white hover:bg-teal-800 disabled:opacity-50"
            >
              <Calculator className="w-3.5 h-3.5" aria-hidden="true" />
              {loading ? 'Đang tải điểm danh...' : 'Tải điểm danh & tính tiền'}
            </button>
          </div>
        </div>
      ) : (
        <div className="overflow-x-auto flex-1">
          <table className="min-w-full border-collapse text-xs">
            <thead className="sticky top-0 z-10 bg-slate-100 text-slate-800 border-b border-slate-300">
              <tr>
                <th
                  rowSpan={2}
                  className="px-2 py-2 text-center font-semibold w-10 border-r border-slate-200"
                >
                  STT
                </th>
                <th
                  rowSpan={2}
                  className="px-3 py-2 text-left font-semibold min-w-[190px] border-r border-slate-200"
                >
                  Họ tên học sinh
                </th>
                <th
                  rowSpan={2}
                  className="px-2 py-2 text-center font-semibold min-w-[72px] border-r border-slate-200"
                >
                  Lớp
                </th>
                <th
                  rowSpan={2}
                  className="px-2 py-2 text-center font-semibold min-w-[92px] border-r border-slate-200 whitespace-nowrap"
                >
                  Ngày nhập học
                </th>
                <th
                  rowSpan={2}
                  className="px-2 py-2 text-center font-semibold min-w-[104px] border-r border-slate-200"
                >
                  Lớp học song song
                </th>
                {SLOT_KEYS.map((slotKey) => {
                  const unitPrice = getUnitPriceForSlot(config, slotKey);
                  return (
                    <th
                      key={slotKey}
                      colSpan={2}
                      className="px-2 py-1.5 text-center font-semibold border-r border-b border-slate-200 whitespace-nowrap"
                    >
                      <div>{subjectLabels[slotKey]}</div>
                      <div className="text-[10px] font-normal font-mono-tabular text-slate-500">
                        {unitPrice}k/buổi
                      </div>
                    </th>
                  );
                })}
                <th
                  rowSpan={2}
                  className="px-2 py-2 text-center font-semibold min-w-[70px] border-r border-slate-200"
                >
                  Tổng buổi
                </th>
                <th
                  rowSpan={2}
                  className="px-2.5 py-2 text-center font-bold text-teal-900 bg-teal-50/80 min-w-[92px] border-r border-slate-200"
                >
                  Tiền đã học
                </th>
                {includeOldDebt && (
                  <>
                    <th
                      rowSpan={2}
                      className="px-2 py-2 text-center font-semibold bg-[#ECECE2] min-w-[76px] border-r border-slate-200"
                    >
                      Nợ cũ
                    </th>
                    <th
                      rowSpan={2}
                      className="px-2.5 py-2 text-center font-bold text-slate-900 bg-amber-50/70 min-w-[96px] border-r border-slate-200"
                    >
                      Tổng thu
                    </th>
                  </>
                )}
                <th
                  rowSpan={2}
                  className="px-2 py-2 text-center font-semibold text-amber-800 min-w-[74px] border-r border-slate-200"
                >
                  Nghỉ (P/K)
                </th>
                <th
                  rowSpan={2}
                  className="px-2 py-2 text-center font-semibold min-w-[88px]"
                >
                  Ghi chú / %
                </th>
              </tr>
              <tr className="text-[11px] text-slate-600 bg-slate-50">
                {SLOT_KEYS.map((slotKey) => (
                  <Fragment key={slotKey}>
                    <th className="px-1.5 py-1 text-center font-semibold min-w-[54px] border-r border-slate-200">
                      Buổi
                    </th>
                    <th className="px-1.5 py-1 text-center font-semibold min-w-[66px] border-r border-slate-200">
                      Tiền
                    </th>
                  </Fragment>
                ))}
              </tr>
            </thead>

            <tbody className="divide-y divide-slate-200">
              {filteredRows.length === 0 ? (
                <tr>
                  <td
                    colSpan={includeOldDebt ? 19 : 17}
                    className="px-4 py-10 text-center text-slate-500"
                  >
                    Chưa có học sinh nào khớp bộ lọc trong khoảng thời gian này.
                  </td>
                </tr>
              ) : (
                filteredRows.map((row, idx) => {
                  const phones = [
                    row.fatherPhone ? `B: ${row.fatherPhone}` : '',
                    row.motherPhone ? `M: ${row.motherPhone}` : '',
                  ]
                    .filter(Boolean)
                    .join(' · ');

                  const stoppedBadge = formatStoppedBadge(row.stoppedInfo);
                  const isNewThisMonth = isJoinedInYearMonth(row.joinDate, yearMonth);
                  const classJoinBadge = formatClassJoinBadge(
                    row.classJoinInfo,
                    row.joinDate,
                    yearMonth,
                  );
                  return (
                    <tr key={row.studentKey} className="hover:bg-slate-50/80">
                      <td className="px-2 py-2 text-center font-mono-tabular text-slate-500 border-r border-slate-100">
                        {idx + 1}
                      </td>
                      <td className="px-3 py-2 border-r border-slate-100">
                        <div className="flex flex-wrap items-center gap-1.5">
                          <span className="font-semibold text-slate-900 leading-snug">
                            {row.fullName}
                          </span>
                          {stoppedBadge && (
                            <span className="inline-block rounded bg-amber-100/90 px-1.5 py-0.5 text-[10px] font-semibold text-amber-900 leading-none">
                              {stoppedBadge}
                            </span>
                          )}
                        </div>
                        {phones && (
                          <div className="text-[11px] font-mono-tabular text-slate-500 mt-0.5">
                            {phones}
                          </div>
                        )}
                      </td>
                      <td className="px-2 py-2 text-center font-semibold text-slate-800 border-r border-slate-200">
                        {classNameOf(row.studentKey, row.fullName)}
                      </td>
                      <td
                        className={`px-2 py-2 text-center font-mono-tabular text-[11.5px] border-r border-slate-200 whitespace-nowrap ${
                          isNewThisMonth ? 'bg-teal-50/60 text-teal-900 font-semibold' : 'text-slate-700'
                        }`}
                      >
                        <div>{row.joinDate || <span className="text-slate-300">—</span>}</div>
                        {isNewThisMonth && (
                          <div className="text-[9.5px] font-sans font-semibold text-teal-700 leading-tight mt-0.5">
                            Mới nhập học
                          </div>
                        )}
                        {classJoinBadge && (
                          <div
                            title={classJoinBadge.title}
                            className={`mt-0.5 inline-block rounded px-1 py-0.5 font-sans text-[9.5px] font-medium leading-none ${
                              classJoinBadge.isTransfer
                                ? 'bg-sky-100/90 text-sky-900'
                                : 'bg-slate-100 text-slate-600'
                            }`}
                          >
                            {classJoinBadge.text}
                          </div>
                        )}
                      </td>
                      <td className="px-2 py-2 text-center border-r border-slate-200">
                        <ParallelClassList
                          classes={parallelClassesOf(row.studentKey, row.fullName)}
                        />
                      </td>

                      {SLOT_KEYS.map((slotKey) => {
                        const count = row.counts[slotKey];
                        const amount = row.amounts[slotKey];
                        const sched = row.scheduled[slotKey];
                        const bd = row.breakdowns[slotKey];
                        const mini = formatBreakdownMini(bd, countOptions);
                        const hasSpecialBreakdown =
                          bd.makeup > 0 ||
                          bd.excused > 0 ||
                          bd.unreachable > 0 ||
                          (includeSupplementary && bd.supplementary > 0);

                        return (
                          <Fragment key={slotKey}>
                            <td
                              className="px-1.5 py-1.5 text-center border-r border-slate-100 align-middle"
                              title={`Đi học: ${bd.present}, Bù: ${bd.makeup}, Tăng cường: ${bd.supplementary}, Nghỉ P: ${bd.excused}, Nghỉ K: ${bd.unreachable}`}
                            >
                              <div className="font-mono-tabular">
                                <span
                                  className={
                                    count > 0
                                      ? 'font-bold text-slate-900 text-[12.5px]'
                                      : 'text-slate-300'
                                  }
                                >
                                  {count > 0 ? count : '—'}
                                </span>
                                {sched > 0 && (
                                  <span
                                    className="text-[10px] text-slate-400 ml-0.5"
                                    title={`Lịch tháng trên sổ TKB: ${sched} buổi`}
                                  >
                                    /{sched}
                                  </span>
                                )}
                              </div>
                              {mini && hasSpecialBreakdown && (
                                <div className="text-[10px] text-slate-500 font-mono-tabular leading-tight mt-0.5">
                                  {mini}
                                </div>
                              )}
                            </td>
                            <td className="px-1.5 py-1.5 text-center font-mono-tabular border-r border-slate-200 align-middle">
                              {amount > 0 ? (
                                <span className="font-medium text-slate-800">
                                  {formatNumberDisplay(amount)}
                                </span>
                              ) : (
                                <span className="text-slate-300">—</span>
                              )}
                            </td>
                          </Fragment>
                        );
                      })}

                      <td className="px-2 py-2 text-center font-mono-tabular font-semibold text-slate-900 border-r border-slate-100">
                        {row.totalAttended > 0 ? row.totalAttended : <span className="text-slate-300">0</span>}
                      </td>

                      <td className="px-2.5 py-2 text-center font-mono-tabular font-bold text-teal-800 bg-teal-50/40 border-r border-slate-200">
                        {row.totalAttendedAmount > 0
                          ? formatNumberDisplay(row.totalAttendedAmount)
                          : '0'}
                      </td>

                      {includeOldDebt && (
                        <>
                          <td className="px-2 py-2 text-center font-mono-tabular text-slate-800 bg-[#ECECE2]/70 border-r border-slate-200">
                            {row.totalOldDebt !== 0 ? (
                              formatNumberDisplay(row.totalOldDebt)
                            ) : (
                              <span className="text-slate-400">—</span>
                            )}
                          </td>
                          <td className="px-2.5 py-2 text-center font-mono-tabular font-bold text-slate-900 bg-amber-50/40 border-r border-slate-200">
                            {formatNumberDisplay(row.grandTotal) || '0'}
                          </td>
                        </>
                      )}

                      <td className="px-2 py-2 text-center font-mono-tabular border-r border-slate-100">
                        {row.totalExcused + row.totalUnreachable > 0 ? (
                          <span className="text-amber-800 font-medium">
                            {row.totalExcused > 0 ? `${row.totalExcused}P` : ''}
                            {row.totalExcused > 0 && row.totalUnreachable > 0 ? '·' : ''}
                            {row.totalUnreachable > 0 ? (
                              <span className="text-red-700">{row.totalUnreachable}K</span>
                            ) : null}
                          </span>
                        ) : (
                          <span className="text-slate-300">—</span>
                        )}
                      </td>

                      <td className="px-1.5 py-1 align-middle">
                        <input
                          type="text"
                          value={row.note}
                          onChange={(e) => onNoteOverrideChange(row.studentKey, e.target.value)}
                          placeholder="VD: 70%"
                          aria-label={`Ghi chú miễn giảm của ${row.fullName}`}
                          className="w-full h-7 px-1.5 rounded border border-transparent hover:border-slate-200 bg-transparent text-center text-xs text-slate-900 placeholder:text-slate-300 focus:border-teal-600 focus:bg-white focus:outline-none"
                        />
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>

            {filteredRows.length > 0 && (
              <tfoot className="sticky bottom-0 bg-slate-100 border-t-2 border-slate-300 font-semibold text-slate-900">
                <tr>
                  <td colSpan={5} className="px-3 py-2.5 text-left border-r border-slate-200">
                    Tổng cộng ({summary.studentsWithAttendance}/{filteredRows.length} HS đã đi học)
                  </td>
                  {SLOT_KEYS.map((slotKey) => (
                    <Fragment key={slotKey}>
                      <td className="px-1.5 py-2.5 text-center font-mono-tabular border-r border-slate-200">
                        {summary.bySubSessions[slotKey] || '—'}
                      </td>
                      <td className="px-1.5 py-2.5 text-center font-mono-tabular text-slate-800 border-r border-slate-200">
                        {summary.bySubAmounts[slotKey]
                          ? formatNumberDisplay(summary.bySubAmounts[slotKey])
                          : '—'}
                      </td>
                    </Fragment>
                  ))}
                  <td className="px-2 py-2.5 text-center font-mono-tabular border-r border-slate-200">
                    {summary.totalAttended}
                  </td>
                  <td className="px-2.5 py-2.5 text-center font-mono-tabular font-bold text-teal-900 bg-teal-100/70 border-r border-slate-200">
                    {formatNumberDisplay(summary.totalAttendedAmount) || '0'}
                  </td>
                  {includeOldDebt && (
                    <>
                      <td className="px-2 py-2.5 text-center font-mono-tabular bg-[#ECECE2] border-r border-slate-200">
                        {formatNumberDisplay(summary.totalOldDebt) || '—'}
                      </td>
                      <td className="px-2.5 py-2.5 text-center font-mono-tabular font-bold text-slate-900 bg-amber-100/70 border-r border-slate-200">
                        {formatNumberDisplay(summary.grandTotal) || '0'}
                      </td>
                    </>
                  )}
                  <td className="px-2 py-2.5 text-center font-mono-tabular text-amber-900 border-r border-slate-200">
                    {summary.totalExcused + summary.totalUnreachable > 0
                      ? `${summary.totalExcused}P/${summary.totalUnreachable}K`
                      : '—'}
                  </td>
                  <td className="px-2 py-2.5 text-center text-[11px] text-slate-500">
                    {summary.totalSupplementary > 0 ? `${summary.totalSupplementary} TC` : ''}
                  </td>
                </tr>
              </tfoot>
            )}
          </table>
        </div>
      )}
    </section>
  );
}
