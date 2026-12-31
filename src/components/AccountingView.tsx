import { Fragment, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowDownUp,
  Calculator,
  CalendarDays,
  Check,
  CheckCircle2,
  CloudDownload,
  Download,
  Highlighter,
  History,
  Save,
  Search,
  Settings2,
  Trash2,
  Upload,
  UserPlus,
  X,
} from 'lucide-react';
import {
  ApiError,
  fetchActiveBranchClasses,
  fetchCancelledTuitionSessions,
  fetchClassEnrollments,
  fetchClassMonthlyAttendance,
  fetchClassSchedules,
  fetchEnrollmentCatchupSchedules,
  fetchMonthlyCalendar,
  fetchNotTaughtSessions,
  fetchStudentDetailsBatch,
  fetchStudentFacets,
  fetchStudentsAllPages,
  fetchSubjects,
  fetchTuitionDebts,
  fetchTuitionNotices,
  fetchTuitionSettings,
  fetchTuitionVouchers,
  toIdKey,
  type ServerClass,
  type ServerClassEnrollment,
  type ServerClassSchedule,
  type ServerMonthlyAttendanceResponse,
  type ServerStudentRecord,
  type ServerSubject,
} from '../lib/api';
import {
  exportAccountingToExcel,
  importAccountingFromExcel,
  type AccountingExportInput,
} from '../lib/accountingExcel';
import {
  DEFAULT_GRADE_OPTIONS,
  SLOT_KEYS,
  aggregateMonthlyAttendanceToDate,
  autoResolveGradeSubjectSlots,
  buildImportedStudentKey,
  computeEffectiveAttendedCount,
  computeRowAutoTotal,
  computeSubjectAmount,
  countEarlierStaySessionsInMonth,
  countSessionsForEnrollmentInMonth,
  createBlankLedgerRow,
  createDefaultBranchConfig,
  createDefaultSubjectSlots,
  extractServerUnitPriceThousand,
  extractStudentAdmissionDateIso,
  extractStudentClassJoinHistory,
  extractStudentStoppedInfo,
  extractSubjectLabels,
  findMissingSessionsBeforeTimetableChange,
  formatAccountingListHeading,
  formatClassJoinBadge,
  formatJoinDateDisplay,
  formatMonthHeading,
  formatNumberDisplay,
  formatPhoneClean,
  formatStoppedBadge,
  getCurrentYearMonthVietnam,
  getMonthDateBounds,
  getPreviousYearMonth,
  getRowDisplayTotal,
  isJoinedInYearMonth,
  isLifeSkillsServerClass,
  isMathServerClass,
  isMonthlyAttendanceStudentInMonth,
  isRootAccountingClass,
  buildTuitionClassStay,
  pickTuitionHomeStay,
  resolveTuitionPlacements,
  listStaysInMonth,
  listParallelClasses,
  formatParallelClasses,
  listAttendedSessionDatesInMonth,
  listClosedClassStays,
  normalizeGradeLevel,
  normalizeNameKey,
  parseJoinDateToIso,
  parseMonthlyCalendarAndExclusions,
  pickLaterIsoDate,
  pickRelevantClassJoinInfo,
  recalculateRowAmounts,
  resolveClassExitEffectiveEndDate,
  resolveSubjectToSlot,
  sortLedgerRowsByJoinDate,
  sortLedgerRowsByName,
  toThousandVnd,
} from '../lib/accountingLogic';
import {
  getAccountingBranchConfig,
  getAccountingGradeLayout,
  listAccountingLedgerEntries,
  listAccountingStudentProfiles,
  saveAccountingBranchConfig,
  saveAccountingGradeLayout,
  saveAccountingLedgerToFirebase,
} from '../lib/accountingService';
import { formatDisplayDate, getTodayVietnamDate } from '../lib/reportLogic';
import type {
  AccountingBranchConfig,
  AccountingLedgerRow,
  AccountingStudentProfile,
  AccountingSubjectKey,
  AccountingSubjectSlots,
  AccountingSyncSummary,
  StudentStoppedInfo,
  StudentClassJoinInfo,
} from '../types/accounting';
import type { AuthUser, Branch } from '../types/report';
import {
  AccountingAttendancePanel,
  ParallelClassList,
  buildAttendedBillingRows,
  convertAttendedBillingToLedgerRows,
  type AttendedBillingSortMode,
} from './AccountingAttendancePanel';
import type { ParallelClass, TuitionClassStay } from '../lib/accountingLogic';

interface AccountingViewProps {
  user: AuthUser;
  branches: Branch[];
  branchesLoading: boolean;
  selectedBranchId: string;
  onBranchChange: (branchId: string) => void;
  onExportDataChange: (data: AccountingExportInput | null) => void;
  onRequestExport: () => void;
  exporting: boolean;
}

type PaymentFilter = 'all' | 'unpaid' | 'paid' | 'has_debt' | 'missing_phone' | 'new_this_month';
type LedgerSortMode = 'class' | 'default' | 'join_newest' | 'join_oldest' | 'class_join_newest' | 'name_asc';
type AccountingTaskMode = 'schedule_ledger' | 'attended_billing';

function formatShortDateFromIso(raw: string | null | undefined): string {
  if (!raw) return '';
  const match = /^(\d{4})-(\d{2})-(\d{2})/.exec(raw.trim());
  if (match) return `${match[3]}/${match[2]}/${match[1]}`;
  return raw.trim().slice(0, 32);
}

/** Lists classes whose subject has no ledger column, so their sessions are missing from the totals */
function describeUnmappedClasses(
  classes: ServerClass[],
  subjectsById: Map<string, ServerSubject>,
): string {
  if (classes.length === 0) return '';
  const items = classes.map((cls) => {
    const subjectId = toIdKey(cls.subjectId);
    const subjectName =
      (subjectId && subjectsById.get(subjectId)?.name) || cls.subjectName || 'chưa rõ môn';
    return `${subjectName} (lớp ${cls.name})`;
  });
  return `CHƯA TÍNH TIỀN các môn không có trong 4 cột: ${items.join(', ')}. Có thể đổi cột trong "Môn học & Đơn giá".`;
}

interface ClassRoster {
  studentIds: string[];
  normNames: string[];
  /** Students still in the class at the end of the month */
  currentIds?: string[];
  /** Normalized name per student id */
  nameById?: Record<string, string>;
}

/** Same subject by server id, or by name when the id is missing */
function isSameSubjectClass(a: ServerClass, b: ServerClass): boolean {
  const idA = toIdKey(a.subjectId);
  const idB = toIdKey(b.subjectId);
  if (idA && idB) return idA === idB;
  return Boolean(a.subjectName) && normalizeNameKey(a.subjectName!) === normalizeNameKey(b.subjectName ?? '');
}

/** Attendance of the other grades' classes, to find students who study in two grades at once */
async function loadOtherGradeAttendance(
  branchId: string,
  classes: ServerClass[],
  yearMonth: string,
): Promise<{
  results: Array<{ cls: ServerClass; data: ServerMonthlyAttendanceResponse }>;
  failedNames: string[];
}> {
  const results: Array<{ cls: ServerClass; data: ServerMonthlyAttendanceResponse }> = [];
  const failedNames: string[] = [];
  let next = 0;
  await Promise.all(
    Array.from({ length: 8 }, async () => {
      while (next < classes.length) {
        const cls = classes[next++];
        try {
          const data = await fetchClassMonthlyAttendance(branchId, cls.id, yearMonth);
          if (data) results.push({ cls, data });
          else failedNames.push(cls.name);
        } catch (err) {
          if (err instanceof ApiError && err.status === 401) throw err;
          failedNames.push(cls.name);
        }
      }
    }),
  );
  return { results, failedNames };
}

/** Joins names for a warning, shortening long lists */
function summarizeNames(items: string[], max = 10): string {
  if (items.length <= max) return items.join(', ');
  return `${items.slice(0, max).join(', ')} và ${items.length - max} em khác`;
}

export function AccountingView({
  user,
  branches,
  branchesLoading,
  selectedBranchId,
  onBranchChange,
  onExportDataChange,
  onRequestExport,
  exporting,
}: AccountingViewProps) {
  const [yearMonth, setYearMonth] = useState<string>(() => getCurrentYearMonthVietnam());
  const [gradeLevel, setGradeLevel] = useState<string>('12');
  const [branchActiveClasses, setBranchActiveClasses] = useState<ServerClass[]>([]);
  const [branchSubjects, setBranchSubjects] = useState<ServerSubject[]>([]);
  const [gradeOptions, setGradeOptions] = useState<string[]>(DEFAULT_GRADE_OPTIONS);
  const [gradeClassCounts, setGradeClassCounts] = useState<Record<string, number>>({});
  const [gradeStudentCounts, setGradeStudentCounts] = useState<Record<string, number>>({});
  const [gradesLoading, setGradesLoading] = useState(false);
  const [classesLoadError, setClassesLoadError] = useState<string | null>(null);

  const [config, setConfig] = useState<AccountingBranchConfig>(() =>
    createDefaultBranchConfig(selectedBranchId || '1', 100),
  );
  const [subjectSlots, setSubjectSlots] = useState<AccountingSubjectSlots>(() =>
    createDefaultSubjectSlots(),
  );
  const [hasSavedLayout, setHasSavedLayout] = useState(false);
  const [layoutDirty, setLayoutDirty] = useState(false);
  const [showPricePanel, setShowPricePanel] = useState(false);
  const [savingConfig, setSavingConfig] = useState(false);

  const [rows, setRows] = useState<AccountingLedgerRow[]>([]);
  const [profilesMap, setProfilesMap] = useState<Map<string, AccountingStudentProfile>>(
    () => new Map(),
  );
  const [removedKeys, setRemovedKeys] = useState<string[]>([]);
  const [hasUnsavedChanges, setHasUnsavedChanges] = useState(false);

  const [loadingLedger, setLoadingLedger] = useState(false);
  const [syncingServer, setSyncingServer] = useState(false);
  const [savingLedger, setSavingLedger] = useState(false);
  const [carryingOver, setCarryingOver] = useState(false);
  const [importingExcel, setImportingExcel] = useState(false);

  const [statusMessage, setStatusMessage] = useState<string | null>(null);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [syncSummary, setSyncSummary] = useState<AccountingSyncSummary | null>(null);

  const [searchQuery, setSearchQuery] = useState('');
  const [paymentFilter, setPaymentFilter] = useState<PaymentFilter>('all');
  const [ledgerSortMode, setLedgerSortMode] = useState<LedgerSortMode>('class');
  const [attendedSortMode, setAttendedSortMode] = useState<AttendedBillingSortMode>('class');
  const [selectedMathClassId, setSelectedMathClassId] = useState<string>('all');
  const [mathClassRosters, setMathClassRosters] = useState<Record<string, ClassRoster>>({});
  /** Students billed in another grade's ledger, as found by the last load of this branch/month/grade */
  const [otherGradeStudents, setOtherGradeStudents] = useState<{
    scope: string;
    byId: Map<string, TuitionClassStay>;
    /** Classes of other grades the students billed here were also seen in */
    classIdsById: Map<string, Set<string>>;
  }>({ scope: '', byId: new Map(), classIdsById: new Map() });
  const [stoppedInfoByStudent, setStoppedInfoByStudent] = useState<Record<string, StudentStoppedInfo>>(
    {},
  );
  /** Authoritative student admission dates ("Ngày nhập học" / firstStartedOn), NEVER class transfer dates */
  const [admissionDateByStudent, setAdmissionDateByStudent] = useState<Record<string, string>>({});
  /** Full per-class join / transfer history extracted from GET /api/students/:id */
  const [classJoinHistoryByStudent, setClassJoinHistoryByStudent] = useState<
    Record<
      string,
      { byClassId: Record<string, StudentClassJoinInfo>; allJoins: StudentClassJoinInfo[] }
    >
  >({});
  /** Class-level start date fallback from enrollments/monthly-attendance (strictly for "Vào lớp", NEVER for "Ngày nhập học") */
  const [classStartFallbackByClass, setClassStartFallbackByClass] = useState<
    Record<string, Record<string, string>>
  >({});
  /** Tracks students whose Ngày nhập học cell was manually edited in this session */
  const [manuallyEditedJoinKeys, setManuallyEditedJoinKeys] = useState<Set<string>>(
    () => new Set(),
  );
  const [loadingMathRosters, setLoadingMathRosters] = useState(false);

  const [accountingTask, setAccountingTask] = useState<AccountingTaskMode>('schedule_ledger');
  const [countingAttendance, setCountingAttendance] = useState(false);
  const [attendanceCutoffDate, setAttendanceCutoffDate] = useState<string>(() =>
    getTodayVietnamDate(),
  );
  const [attendanceIncludeMakeup, setAttendanceIncludeMakeup] = useState(true);
  const [attendanceIncludeSupplementary, setAttendanceIncludeSupplementary] = useState(false);
  const [attendanceIncludeOldDebt, setAttendanceIncludeOldDebt] = useState(false);
  const [attendanceOnlyWithSessions, setAttendanceOnlyWithSessions] = useState(false);
  const [attendanceNoteOverrides, setAttendanceNoteOverrides] = useState<Record<string, string>>(
    {},
  );
  const [serverPhoneMap, setServerPhoneMap] = useState<
    Map<string, { fatherPhone: string; motherPhone: string }>
  >(() => new Map());
  const [rawAttendanceCache, setRawAttendanceCache] = useState<{
    branchId: string;
    yearMonth: string;
    gradeLevel: string;
    classResults: Array<{
      classId: string;
      subjectKey: AccountingSubjectKey;
      data: ServerMonthlyAttendanceResponse;
    }>;
  } | null>(null);

  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const loadSeqRef = useRef(0);
  const rosterSeqRef = useRef(0);
  const autoFetchedAttendanceKeyRef = useRef<string>('');
  const phoneLoadedBranchRef = useRef<string>('');
  const fetchedDetailIdsByBranchRef = useRef<Map<string, Set<string>>>(new Map());
  const admissionCacheByBranchRef = useRef<Map<string, Record<string, string>>>(new Map());
  const stoppedCacheByBranchRef = useRef<Map<string, Record<string, StudentStoppedInfo>>>(new Map());
  const classHistoryCacheByBranchRef = useRef<
    Map<
      string,
      Record<
        string,
        { byClassId: Record<string, StudentClassJoinInfo>; allJoins: StudentClassJoinInfo[] }
      >
    >
  >(new Map());

  const selectedBranch = useMemo(
    () => branches.find((b) => b.id === selectedBranchId) ?? null,
    [branches, selectedBranchId],
  );

  // Auto-discover exact grade levels strictly from the branch's active classes list (GET /api/classes)
  useEffect(() => {
    if (!selectedBranchId) {
      setBranchActiveClasses([]);
      setBranchSubjects([]);
      setGradeOptions(DEFAULT_GRADE_OPTIONS);
      setGradeClassCounts({});
      setGradeStudentCounts({});
      setClassesLoadError(null);
      setGradesLoading(false);
      return;
    }
    let active = true;
    setGradesLoading(true);
    setClassesLoadError(null);

    (async () => {
      try {
        const [classesRes, facetsRes, subjectsRes] = await Promise.allSettled([
          fetchActiveBranchClasses(selectedBranchId),
          fetchStudentFacets(selectedBranchId, 'studying'),
          fetchSubjects(selectedBranchId),
        ]);
        if (!active) return;

        if (classesRes.status === 'rejected') {
          const reason = classesRes.reason;
          if (reason instanceof ApiError && reason.status === 401) return;
          setClassesLoadError(
            reason instanceof Error
              ? `Không thể tải danh sách lớp của cơ sở: ${reason.message}`
              : 'Không thể tải danh sách lớp của cơ sở.',
          );
        }

        const activeClasses = classesRes.status === 'fulfilled' ? classesRes.value : [];
        const facets = facetsRes.status === 'fulfilled' ? facetsRes.value : null;
        const subjectsList = subjectsRes.status === 'fulfilled' ? subjectsRes.value : [];

        const classCounts: Record<string, number> = {};
        const studentCounts: Record<string, number> = {};
        const gradeSetFromClasses = new Set<string>();

        for (const cls of activeClasses) {
          const g = normalizeGradeLevel(cls.gradeLevel);
          if (!g) continue;
          gradeSetFromClasses.add(g);
          classCounts[g] = (classCounts[g] ?? 0) + 1;
        }

        if (facets?.gradeCounts && typeof facets.gradeCounts === 'object') {
          for (const [rawGrade, rawCount] of Object.entries(facets.gradeCounts)) {
            const g = normalizeGradeLevel(rawGrade);
            const cnt = Number(rawCount);
            if (!g || !Number.isFinite(cnt) || cnt <= 0) continue;
            studentCounts[g] = cnt;
          }
        }

        // Prefer grades that actually exist in the branch's active class list
        const effectiveGradeSet = new Set<string>(gradeSetFromClasses);
        if (effectiveGradeSet.size === 0) {
          for (const g of Object.keys(studentCounts)) {
            if ((studentCounts[g] ?? 0) > 0) effectiveGradeSet.add(g);
          }
        }

        const sortedActiveGrades =
          effectiveGradeSet.size > 0
            ? Array.from(effectiveGradeSet).sort((a, b) =>
                b.localeCompare(a, 'vi', { numeric: true }),
              )
            : DEFAULT_GRADE_OPTIONS;

        setBranchActiveClasses(activeClasses);
        setBranchSubjects(subjectsList);
        setGradeClassCounts(classCounts);
        setGradeStudentCounts(studentCounts);
        setGradeOptions(sortedActiveGrades);
        setGradeLevel((prev) => {
          if (sortedActiveGrades.includes(prev)) return prev;
          return sortedActiveGrades[0] ?? prev;
        });
      } finally {
        if (active) setGradesLoading(false);
      }
    })();

    return () => {
      active = false;
    };
  }, [selectedBranchId]);

  const branchSubjectsById = useMemo(() => {
    const map = new Map<string, ServerSubject>();
    for (const s of branchSubjects) {
      const id = toIdKey(s.id);
      if (id) map.set(id, s);
    }
    return map;
  }, [branchSubjects]);

  const selectedGradeClasses = useMemo(() => {
    const targetGrade = normalizeGradeLevel(gradeLevel);
    return branchActiveClasses
      .filter((cls) => normalizeGradeLevel(cls.gradeLevel) === targetGrade)
      .sort((a, b) => {
        const aMain = a.type === 'CATCHUP' ? 1 : 0;
        const bMain = b.type === 'CATCHUP' ? 1 : 0;
        if (aMain !== bMain) return aMain - bMain;
        return a.name.localeCompare(b.name, 'vi', { numeric: true });
      });
  }, [branchActiveClasses, gradeLevel]);

  // Root anchor classes = Toán OR Kỹ năng sống (KNS).
  // Students in any root class have ALL their other subjects merged into that root class's table.
  // Other subject classes only appear as separate lists for students NOT in any Toán / Kỹ năng sống class.
  const anchorRootClassesForGrade = useMemo(
    () => selectedGradeClasses.filter((cls) => isRootAccountingClass(cls, branchSubjectsById)),
    [selectedGradeClasses, branchSubjectsById],
  );

  const hasAnchorRootMode = anchorRootClassesForGrade.length > 0;

  const hasMathInRoot = useMemo(
    () => anchorRootClassesForGrade.some((cls) => isMathServerClass(cls, branchSubjectsById)),
    [anchorRootClassesForGrade, branchSubjectsById],
  );

  const hasKnsInRoot = useMemo(
    () => anchorRootClassesForGrade.some((cls) => isLifeSkillsServerClass(cls, branchSubjectsById)),
    [anchorRootClassesForGrade, branchSubjectsById],
  );

  const rootAnchorGroupLabel = useMemo(() => {
    if (hasMathInRoot && hasKnsInRoot) return 'Lớp Toán / Kỹ năng sống (gốc)';
    if (hasKnsInRoot) return 'Lớp Kỹ năng sống (gốc)';
    if (hasMathInRoot) return 'Lớp Toán (gốc)';
    return 'Chọn lớp';
  }, [hasMathInRoot, hasKnsInRoot]);

  const rootClassesForGrade = useMemo(
    () => (hasAnchorRootMode ? anchorRootClassesForGrade : selectedGradeClasses),
    [hasAnchorRootMode, anchorRootClassesForGrade, selectedGradeClasses],
  );

  const supplementaryClassesForGrade = useMemo(
    () =>
      hasAnchorRootMode
        ? selectedGradeClasses.filter((cls) => !isRootAccountingClass(cls, branchSubjectsById))
        : [],
    [hasAnchorRootMode, selectedGradeClasses, branchSubjectsById],
  );

  const supplementaryClassIdSet = useMemo(
    () =>
      new Set(
        supplementaryClassesForGrade
          .map((cls) => toIdKey(cls.id))
          .filter((id): id is string => Boolean(id)),
      ),
    [supplementaryClassesForGrade],
  );

  const isSelectedSupplementaryClass =
    hasAnchorRootMode &&
    selectedMathClassId !== 'all' &&
    selectedMathClassId !== '__non_math__' &&
    supplementaryClassIdSet.has(selectedMathClassId);

  const selectedClass = useMemo(
    () =>
      selectedMathClassId !== 'all' && selectedMathClassId !== '__non_math__'
        ? selectedGradeClasses.find((cls) => toIdKey(cls.id) === selectedMathClassId) ?? null
        : null,
    [selectedGradeClasses, selectedMathClassId],
  );

  const activeClassFilterLabel = useMemo(() => {
    if (selectedClass) {
      return isSelectedSupplementaryClass
        ? `${selectedClass.name} (HS ngoài Toán/KNS)`
        : selectedClass.name;
    }
    if (selectedMathClassId === '__non_math__') return `Khối ${gradeLevel} (Ngoài Toán/KNS)`;
    return undefined;
  }, [selectedClass, isSelectedSupplementaryClass, selectedMathClassId, gradeLevel]);

  // Reset class filter whenever branch or grade changes
  useEffect(() => {
    setSelectedMathClassId('all');
  }, [selectedBranchId, gradeLevel]);

  // Reset attendance cache whenever branch, month, or grade changes
  useEffect(() => {
    setRawAttendanceCache(null);
    setAttendanceNoteOverrides({});
    setAttendanceCutoffDate(getTodayVietnamDate());
    setClassStartFallbackByClass({});
    setManuallyEditedJoinKeys(new Set());
    autoFetchedAttendanceKeyRef.current = '';
  }, [selectedBranchId, yearMonth, gradeLevel]);

  // Reset branch-wide server caches when branch changes
  useEffect(() => {
    setServerPhoneMap(new Map());
    phoneLoadedBranchRef.current = '';
    setAdmissionDateByStudent(admissionCacheByBranchRef.current.get(selectedBranchId) ?? {});
    setStoppedInfoByStudent(stoppedCacheByBranchRef.current.get(selectedBranchId) ?? {});
    setClassJoinHistoryByStudent(classHistoryCacheByBranchRef.current.get(selectedBranchId) ?? {});
  }, [selectedBranchId]);

  // Fetches authoritative student admission dates (`firstStartedOn` / `studyPeriods`)
  // and full class-transfer history (`enrollments` with `endReason === 'TRANSFER'`)
  // from GET /api/students/:id, cached per branch.
  const loadStudentAdmissionDetails = useCallback(
    async (
      branchId: string,
      candidateIds: string[],
      options?: { refresh?: boolean },
    ): Promise<{
      failedIds?: string[];
      /** Current grade per student, only for students read from the server by this call */
      gradeByStudent?: Map<string, string>;
      admissionByStudent: Record<string, string>;
      historyByStudent: Record<
        string,
        { byClassId: Record<string, StudentClassJoinInfo>; allJoins: StudentClassJoinInfo[] }
      >;
    }> => {
      if (!branchId || candidateIds.length === 0) {
        return {
          admissionByStudent: admissionCacheByBranchRef.current.get(branchId) ?? {},
          historyByStudent: classHistoryCacheByBranchRef.current.get(branchId) ?? {},
        };
      }

      let fetchedSet = fetchedDetailIdsByBranchRef.current.get(branchId);
      if (!fetchedSet) {
        fetchedSet = new Set<string>();
        fetchedDetailIdsByBranchRef.current.set(branchId, fetchedSet);
      }

      const missingIds = Array.from(
        new Set(
          candidateIds
            .map((id) => id.trim())
            .filter(
              (id) =>
                /^[a-zA-Z0-9_-]{1,64}$/.test(id) &&
                !id.startsWith('imp_') &&
                !id.startsWith('hoc_sinh_') &&
                (options?.refresh || !fetchedSet!.has(id)),
            ),
        ),
      );

      if (missingIds.length === 0) {
        return {
          admissionByStudent: admissionCacheByBranchRef.current.get(branchId) ?? {},
          historyByStudent: classHistoryCacheByBranchRef.current.get(branchId) ?? {},
        };
      }

      for (const id of missingIds) fetchedSet.add(id);

      try {
        const detailMap = await fetchStudentDetailsBatch(branchId, missingIds, 8);
        const branchStopped = { ...(stoppedCacheByBranchRef.current.get(branchId) ?? {}) };
        const branchAdmissions = { ...(admissionCacheByBranchRef.current.get(branchId) ?? {}) };
        const branchHistory = { ...(classHistoryCacheByBranchRef.current.get(branchId) ?? {}) };

        for (const [stId, detail] of detailMap.entries()) {
          const admIso = extractStudentAdmissionDateIso(detail, { isFullDetail: true });
          if (admIso) {
            branchAdmissions[stId] = admIso;
          }
          const stopped = extractStudentStoppedInfo(detail);
          if (stopped) branchStopped[stId] = stopped;
          else delete branchStopped[stId];
          const hist = extractStudentClassJoinHistory(detail);
          if (hist.allJoins.length > 0) {
            branchHistory[stId] = hist;
          } else {
            delete branchHistory[stId];
          }
        }

        admissionCacheByBranchRef.current.set(branchId, branchAdmissions);
        classHistoryCacheByBranchRef.current.set(branchId, branchHistory);
        stoppedCacheByBranchRef.current.set(branchId, branchStopped);
        setStoppedInfoByStudent(branchStopped);
        setAdmissionDateByStudent(branchAdmissions);
        setClassJoinHistoryByStudent(branchHistory);

        return {
          failedIds: missingIds.filter((id) => !detailMap.has(id)),
          gradeByStudent: new Map(
            Array.from(detailMap, ([id, d]) => [id, normalizeGradeLevel(d.gradeLevel)]),
          ),
          admissionByStudent: branchAdmissions,
          historyByStudent: branchHistory,
        };
      } catch (err) {
        // Release fetched markers if aborted/errored so subsequent attempts can retry
        for (const id of missingIds) fetchedSet.delete(id);
        throw err;
      }
    },
    [],
  );

  const attendanceSnapshot = useMemo(() => {
    if (
      !rawAttendanceCache ||
      rawAttendanceCache.branchId !== selectedBranchId ||
      rawAttendanceCache.yearMonth !== yearMonth ||
      rawAttendanceCache.gradeLevel !== gradeLevel
    ) {
      return null;
    }
    return aggregateMonthlyAttendanceToDate({
      yearMonth: rawAttendanceCache.yearMonth,
      gradeLevel: rawAttendanceCache.gradeLevel,
      cutoffDate: attendanceCutoffDate,
      classResults: rawAttendanceCache.classResults,
    });
  }, [rawAttendanceCache, selectedBranchId, yearMonth, gradeLevel, attendanceCutoffDate]);

  const gradeClassesKey = useMemo(
    () => selectedGradeClasses.map((c) => toIdKey(c.id) || '').filter(Boolean).join(','),
    [selectedGradeClasses],
  );

  // Load student rosters of ALL classes in the selected grade by combining:
  // 1) current enrollments overlapping yearMonth
  // 2) monthly-attendance students (which ALSO retains students who withdrew/transferred mid-month!)
  useEffect(() => {
    const classIds = gradeClassesKey ? gradeClassesKey.split(',') : [];
    if (!selectedBranchId || classIds.length === 0) {
      setMathClassRosters({});
      setLoadingMathRosters(false);
      return;
    }

    const reqId = ++rosterSeqRef.current;
    setLoadingMathRosters(true);
    const { from, to } = getMonthDateBounds(yearMonth);

    (async () => {
      try {
        const nextRosters: Record<string, ClassRoster> = {};
        const nextClassStartsByClass: Record<string, Record<string, string>> = {};
        const rosterStudentIdSet = new Set<string>();

        await Promise.all(
          classIds.map(async (clsKey) => {
            try {
              const [enrollRes, monthlyAttRes] = await Promise.allSettled([
                fetchClassEnrollments(selectedBranchId, clsKey, 'current'),
                fetchClassMonthlyAttendance(selectedBranchId, clsKey, yearMonth),
              ]);

              if (
                (enrollRes.status === 'rejected' &&
                  enrollRes.reason instanceof ApiError &&
                  enrollRes.reason.status === 401) ||
                (monthlyAttRes.status === 'rejected' &&
                  monthlyAttRes.reason instanceof ApiError &&
                  monthlyAttRes.reason.status === 401)
              ) {
                throw new ApiError('Phiên đăng nhập đã hết hạn.', 401);
              }

              const idSet = new Set<string>();
              const nameSet = new Set<string>();
              const currentIds = new Set<string>();
              const nameById: Record<string, string> = {};
              const classStartDates: Record<string, string> = {};

              if (enrollRes.status === 'fulfilled') {
                for (const enr of enrollRes.value) {
                  if (!enr) continue;
                  const start = enr.startsOn ? String(enr.startsOn).slice(0, 10) : '';
                  const end = enr.endedOn ? String(enr.endedOn).slice(0, 10) : '';
                  if (start && start > to) continue;
                  if (end && end < from) continue;
                  const stId = toIdKey(enr.studentId ?? enr.student?.id);
                  if (stId) {
                    idSet.add(stId);
                    if (!end || end > to) currentIds.add(stId);
                    rosterStudentIdSet.add(stId);
                    const startIso = parseJoinDateToIso(enr.startsOn);
                    if (startIso) {
                      classStartDates[stId] = pickLaterIsoDate(classStartDates[stId], startIso);
                    }
                  }
                  const fullName = (
                    enr.fullName ||
                    enr.studentName ||
                    enr.student?.fullName ||
                    ''
                  ).trim();
                  if (fullName) {
                    nameSet.add(normalizeNameKey(fullName));
                    if (stId) nameById[stId] = normalizeNameKey(fullName);
                  }
                }
              }

              if (monthlyAttRes.status === 'fulfilled' && monthlyAttRes.value) {
                const { sessions, students } = monthlyAttRes.value;
                for (const st of students) {
                  if (!st || !isMonthlyAttendanceStudentInMonth(st, sessions, from, to)) continue;
                  const stId = toIdKey(st.studentId);
                  if (stId) {
                    idSet.add(stId);
                    rosterStudentIdSet.add(stId);
                    const joinIso = parseJoinDateToIso(st.classJoin?.startsOn);
                    if (joinIso) {
                      classStartDates[stId] = pickLaterIsoDate(classStartDates[stId], joinIso);
                    }
                  }
                  const fullName = (st.fullName || '').trim();
                  if (fullName) {
                    nameSet.add(normalizeNameKey(fullName));
                    if (stId) nameById[stId] = normalizeNameKey(fullName);
                  }
                }
              }

              nextRosters[clsKey] = {
                studentIds: Array.from(idSet),
                normNames: Array.from(nameSet),
                currentIds: Array.from(currentIds),
                nameById,
              };
              if (Object.keys(classStartDates).length > 0) {
                nextClassStartsByClass[clsKey] = classStartDates;
              }
            } catch (err) {
              if (err instanceof ApiError && err.status === 401) throw err;
            }
          }),
        );
        if (reqId !== rosterSeqRef.current) return;
        setMathClassRosters(nextRosters);
        if (Object.keys(nextClassStartsByClass).length > 0) {
          setClassStartFallbackByClass((prev) => ({ ...prev, ...nextClassStartsByClass }));
        }
        if (rosterStudentIdSet.size > 0) {
          void loadStudentAdmissionDetails(selectedBranchId, Array.from(rosterStudentIdSet)).catch(
            () => {},
          );
        }
      } catch {
        // Handled globally for 401 or ignored silently for non-fatal roster load issues
      } finally {
        if (reqId === rosterSeqRef.current) {
          setLoadingMathRosters(false);
        }
      }
    })();
  }, [selectedBranchId, yearMonth, gradeClassesKey, loadStudentAdmissionDetails]);

  // Also hydrate authoritative admission dates (`firstStartedOn`) in background for rows loaded from Firebase
  const rowServerIdsKey = useMemo(
    () =>
      rows
        .map((r) => r.studentKey)
        .filter((k) => /^[a-zA-Z0-9_-]{1,64}$/.test(k) && !k.startsWith('imp_') && !k.startsWith('hoc_sinh_'))
        .join(','),
    [rows],
  );

  useEffect(() => {
    if (!selectedBranchId || !rowServerIdsKey) return;
    void loadStudentAdmissionDetails(selectedBranchId, rowServerIdsKey.split(',')).catch(() => {});
  }, [selectedBranchId, rowServerIdsKey, loadStudentAdmissionDetails]);

  const availableSubjectOptions = useMemo(() => {
    const map = new Map<string, { id: string; name: string }>();
    for (const s of branchSubjects) {
      const id = toIdKey(s.id);
      const name = (s.name || '').trim();
      if (id && name) map.set(id, { id, name });
    }
    for (const cls of selectedGradeClasses) {
      const id = toIdKey(cls.subjectId);
      const name = (cls.subjectName || '').trim();
      if (id && name && !map.has(id)) {
        map.set(id, { id, name });
      }
    }
    return Array.from(map.values()).sort((a, b) => a.name.localeCompare(b.name, 'vi'));
  }, [branchSubjects, selectedGradeClasses]);

  // Auto-resolve subject column names from active grade classes whenever no custom layout was saved for this grade
  useEffect(() => {
    if (hasSavedLayout || layoutDirty || selectedGradeClasses.length === 0) return;
    const { slots } = autoResolveGradeSubjectSlots({
      gradeClasses: selectedGradeClasses,
      subjects: branchSubjects,
      hasSavedLayout: false,
    });
    setSubjectSlots(slots);
  }, [selectedGradeClasses, branchSubjects, hasSavedLayout, layoutDirty]);

  // Load saved branch config + grade subject layout + reusable student profiles + monthly ledger from Firebase
  const loadFromFirebase = useCallback(async () => {
    if (!selectedBranchId || !yearMonth || !gradeLevel) {
      setRows([]);
      setRemovedKeys([]);
      setHasUnsavedChanges(false);
      setHasSavedLayout(false);
      setLayoutDirty(false);
      return;
    }

    const reqId = ++loadSeqRef.current;
    setLoadingLedger(true);
    setErrorMessage(null);
    setStatusMessage(null);

    try {
      const [savedConfig, savedLayout, savedProfiles, savedEntries] = await Promise.all([
        getAccountingBranchConfig(selectedBranchId),
        getAccountingGradeLayout(selectedBranchId, gradeLevel),
        listAccountingStudentProfiles(selectedBranchId),
        listAccountingLedgerEntries(selectedBranchId, yearMonth, gradeLevel),
      ]);
      if (reqId !== loadSeqRef.current) return;

      if (savedConfig) {
        setConfig(savedConfig);
      } else {
        setConfig(createDefaultBranchConfig(selectedBranchId, 100));
      }

      if (savedLayout) {
        setSubjectSlots(savedLayout.slots);
        setHasSavedLayout(true);
      } else {
        setSubjectSlots(createDefaultSubjectSlots());
        setHasSavedLayout(false);
      }
      setLayoutDirty(false);

      const nextProfileMap = new Map<string, AccountingStudentProfile>();
      for (const p of savedProfiles) {
        nextProfileMap.set(p.studentKey, p);
      }
      setProfilesMap(nextProfileMap);
      setRows(savedEntries);
      setRemovedKeys([]);
      setHasUnsavedChanges(false);
    } catch (err) {
      if (reqId !== loadSeqRef.current) return;
      setErrorMessage(
        err instanceof Error ? err.message : 'Không thể tải dữ liệu sổ kế toán từ Firebase.',
      );
    } finally {
      if (reqId === loadSeqRef.current) {
        setLoadingLedger(false);
      }
    }
  }, [selectedBranchId, yearMonth, gradeLevel]);

  useEffect(() => {
    void loadFromFirebase();
  }, [loadFromFirebase]);

  const subjectLabels = useMemo(() => extractSubjectLabels(subjectSlots), [subjectSlots]);

  // Every student is billed in exactly ONE class list (see pickTuitionHomeStay), whatever the number
  // of classes they studied or attended this month.
  const homeClassLookup = useMemo(() => {
    const staysById = new Map<string, TuitionClassStay[]>();
    const staysByName = new Map<string, TuitionClassStay[]>();
    const idsByName = new Map<string, string>();
    for (const cls of selectedGradeClasses) {
      const clsKey = toIdKey(cls.id);
      const roster = clsKey ? mathClassRosters[clsKey] : undefined;
      if (!clsKey || !roster) continue;
      const currentIds = new Set(roster.currentIds ?? []);
      for (const id of roster.studentIds) {
        const stay = buildTuitionClassStay(cls, branchSubjectsById, {
          isCurrent: currentIds.has(id),
          startsOn: classStartFallbackByClass[clsKey]?.[id],
        });
        staysById.set(id, [...(staysById.get(id) ?? []), stay]);
        const name = roster.nameById?.[id];
        if (name && !idsByName.has(name)) idsByName.set(name, id);
      }
      const nameStay = buildTuitionClassStay(cls, branchSubjectsById, { isCurrent: false });
      for (const name of roster.normNames) {
        staysByName.set(name, [...(staysByName.get(name) ?? []), nameStay]);
      }
    }

    const homeById = new Map<string, string>();
    for (const [id, stays] of staysById) homeById.set(id, pickTuitionHomeStay(stays)!.classId);
    // Rows without a server id (Excel import) follow the student of the same name
    const homeByName = new Map<string, string>();
    for (const [name, stays] of staysByName) {
      const id = idsByName.get(name);
      homeByName.set(name, (id && homeById.get(id)) || pickTuitionHomeStay(stays)!.classId);
    }
    return { staysById, homeById, homeByName, idsByName };
  }, [mathClassRosters, selectedGradeClasses, branchSubjectsById, classStartFallbackByClass]);

  const homeClassOf = useCallback(
    (studentKey: string, fullName: string): string | null =>
      homeClassLookup.homeById.get(studentKey) ??
      homeClassLookup.homeByName.get(normalizeNameKey(fullName)) ??
      null,
    [homeClassLookup],
  );

  const anchorRootClassIdSet = useMemo(
    () => new Set(anchorRootClassesForGrade.map((cls) => toIdKey(cls.id) || '')),
    [anchorRootClassesForGrade],
  );

  const isInSelectedClassList = useCallback(
    (studentKey: string, fullName: string): boolean => {
      if (selectedMathClassId === 'all') return true;
      const home = homeClassOf(studentKey, fullName);
      if (selectedMathClassId === '__non_math__') return !home || !anchorRootClassIdSet.has(home);
      return home === selectedMathClassId;
    },
    [selectedMathClassId, homeClassOf, anchorRootClassIdSet],
  );

  const ledgerScope = `${selectedBranchId}|${yearMonth}|${gradeLevel}`;

  const homeClassKeys = useMemo(
    () =>
      rows.length > 0
        ? rows.map((r) => homeClassOf(r.studentKey, r.fullName))
        : Array.from(homeClassLookup.homeById)
            .filter(
              ([id]) => otherGradeStudents.scope !== ledgerScope || !otherGradeStudents.byId.has(id),
            )
            .map(([, home]) => home),
    [rows, homeClassOf, homeClassLookup, otherGradeStudents, ledgerScope],
  );

  const mathClassRowCounts = useMemo(() => {
    const counts: Record<string, number> = {};
    for (const cls of selectedGradeClasses) {
      const clsKey = toIdKey(cls.id);
      if (!clsKey) continue;
      const assigned = typeof cls.assignedStudentCount === 'number' ? cls.assignedStudentCount : 0;
      counts[clsKey] =
        mathClassRosters[clsKey] || supplementaryClassIdSet.has(clsKey) ? 0 : assigned;
    }
    for (const home of homeClassKeys) {
      if (home && mathClassRosters[home]) counts[home] = (counts[home] ?? 0) + 1;
    }
    return counts;
  }, [selectedGradeClasses, mathClassRosters, supplementaryClassIdSet, homeClassKeys]);

  // Only expose non-root classes as separate lists when they actually contain students
  // who do NOT study Toán or Kỹ năng sống (students who study Toán/KNS are merged into their root class table).
  const standaloneSupplementaryClasses = useMemo(
    () =>
      supplementaryClassesForGrade.filter((cls) => {
        const clsKey = toIdKey(cls.id) || '';
        return (mathClassRowCounts[clsKey] ?? 0) > 0 || selectedMathClassId === clsKey;
      }),
    [supplementaryClassesForGrade, mathClassRowCounts, selectedMathClassId],
  );

  const mergedSupplementaryClasses = useMemo(
    () =>
      supplementaryClassesForGrade.filter((cls) => {
        const clsKey = toIdKey(cls.id) || '';
        return (mathClassRowCounts[clsKey] ?? 0) === 0 && selectedMathClassId !== clsKey;
      }),
    [supplementaryClassesForGrade, mathClassRowCounts, selectedMathClassId],
  );

  const nonMathRowCount = useMemo(
    () =>
      hasAnchorRootMode
        ? homeClassKeys.filter((home) => !home || !anchorRootClassIdSet.has(home)).length
        : 0,
    [hasAnchorRootMode, homeClassKeys, anchorRootClassIdSet],
  );

  // For the selected class: who was merged in from a parallel class, and who is billed elsewhere
  const parallelStudentNotes = useMemo(() => {
    const mergedIn: string[] = [];
    const billedElsewhere: string[] = [];
    if (!selectedClass) return { mergedIn, billedElsewhere };
    const classByKey = new Map(selectedGradeClasses.map((cls) => [toIdKey(cls.id) || '', cls]));
    for (const row of rows) {
      const stays = homeClassLookup.staysById.get(row.studentKey) ?? [];
      const home = homeClassLookup.homeById.get(row.studentKey);
      const homeClass = home ? classByKey.get(home) : undefined;
      if (stays.length < 2 || !homeClass) continue;
      if (home === selectedMathClassId) {
        const others = stays.filter((s) => {
          const cls = classByKey.get(s.classId);
          return s.classId !== home && cls && isSameSubjectClass(cls, selectedClass);
        });
        if (others.length > 0) {
          mergedIn.push(`${row.fullName} (từ ${others.map((s) => s.className).join(', ')})`);
        }
      } else if (
        stays.some((s) => s.classId === selectedMathClassId) &&
        (anchorRootClassIdSet.has(selectedMathClassId) || isSameSubjectClass(homeClass, selectedClass))
      ) {
        billedElsewhere.push(`${row.fullName} (${homeClass.name})`);
      }
    }
    return { mergedIn, billedElsewhere };
  }, [
    rows,
    selectedClass,
    selectedMathClassId,
    selectedGradeClasses,
    homeClassLookup,
    anchorRootClassIdSet,
  ]);

  const activeClassById = useMemo(
    () => new Map(branchActiveClasses.map((cls) => [toIdKey(cls.id) || '', cls])),
    [branchActiveClasses],
  );

  const parallelClassesOf = useCallback(
    (studentKey: string, fullName: string): ParallelClass[] => {
      const id = homeClassLookup.staysById.has(studentKey)
        ? studentKey
        : homeClassLookup.idsByName.get(normalizeNameKey(fullName)) ?? studentKey;
      const { from, to } = getMonthDateBounds(yearMonth);
      const seenIn: Array<{ cls: ServerClass; isCurrent: boolean }> = [];
      for (const stay of homeClassLookup.staysById.get(id) ?? []) {
        const cls = activeClassById.get(stay.classId);
        if (cls) seenIn.push({ cls, isCurrent: stay.isCurrent });
      }
      if (otherGradeStudents.scope === ledgerScope) {
        for (const classId of otherGradeStudents.classIdsById.get(id) ?? []) {
          const cls = activeClassById.get(classId);
          if (cls) seenIn.push({ cls, isCurrent: false });
        }
      }
      return listParallelClasses({
        joins: classJoinHistoryByStudent[id]?.allJoins,
        seenIn,
        classById: activeClassById,
        monthFrom: from,
        monthTo: to,
      });
    },
    [
      homeClassLookup,
      yearMonth,
      activeClassById,
      otherGradeStudents,
      ledgerScope,
      classJoinHistoryByStudent,
    ],
  );

  const scopedFallbackClassStarts = useMemo(() => {
    if (selectedMathClassId !== 'all' && selectedMathClassId !== '__non_math__') {
      return classStartFallbackByClass[selectedMathClassId] ?? null;
    }
    return null;
  }, [selectedMathClassId, classStartFallbackByClass]);

  const latestFallbackClassStartByStudent = useMemo(() => {
    const map: Record<string, string> = {};
    for (const perClass of Object.values(classStartFallbackByClass)) {
      for (const [stId, iso] of Object.entries(perClass)) {
        map[stId] = pickLaterIsoDate(map[stId], iso);
      }
    }
    return map;
  }, [classStartFallbackByClass]);

  // Resolves a student's TRUE admission date ("Ngày nhập học" / firstStartedOn).
  // Authoritative server `firstStartedOn` takes priority over stale saved values unless manually edited.
  const resolveRowJoinDate = useCallback(
    (row: AccountingLedgerRow): string => {
      if (manuallyEditedJoinKeys.has(row.studentKey)) {
        return formatJoinDateDisplay(row.joinDate);
      }
      const authoritativeAdmission = admissionDateByStudent[row.studentKey];
      if (authoritativeAdmission) {
        return formatJoinDateDisplay(authoritativeAdmission);
      }
      const explicit = row.joinDate?.trim();
      if (explicit) return formatJoinDateDisplay(explicit);
      const fromProfile = profilesMap.get(row.studentKey)?.joinDate;
      if (fromProfile) return formatJoinDateDisplay(fromProfile);
      return '';
    },
    [manuallyEditedJoinKeys, admissionDateByStudent, profilesMap],
  );

  // Resolves separate class-level start / transfer info ("Chuyển lớp" / "Vào lớp")
  const resolveStudentClassJoinInfo = useCallback(
    (studentKey: string, admissionDisplay?: string): StudentClassJoinInfo | null => {
      const history = classJoinHistoryByStudent[studentKey];
      const fallbackStart =
        scopedFallbackClassStarts?.[studentKey] ??
        latestFallbackClassStartByStudent[studentKey] ??
        null;
      return pickRelevantClassJoinInfo({
        selectedClassId: selectedMathClassId,
        byClassId: history?.byClassId ?? null,
        allJoins: history?.allJoins ?? null,
        fallbackClassStartIso: fallbackStart,
        admissionIso: admissionDisplay ?? admissionDateByStudent[studentKey] ?? null,
        yearMonth,
      });
    },
    [
      classJoinHistoryByStudent,
      scopedFallbackClassStarts,
      latestFallbackClassStartByStudent,
      selectedMathClassId,
      admissionDateByStudent,
      yearMonth,
    ],
  );

  // Scope rows to the selected class:
  // - Root class (Toán / Kỹ năng sống): all students in that class, with ALL their subjects merged in the same row.
  // - Non-root class (separate class): ONLY students in that class who do NOT study Toán or Kỹ năng sống.
  const classScopedRows = useMemo(
    () => rows.filter((r) => isInSelectedClassList(r.studentKey, r.fullName)),
    [rows, isInSelectedClassList],
  );

  // Whole-grade lists follow the class order: Toán classes, then KNS, then the other subjects' classes
  const classOrder = useMemo(() => {
    const ordered = [
      ...rootClassesForGrade.filter((cls) => isMathServerClass(cls, branchSubjectsById)),
      ...rootClassesForGrade.filter((cls) => !isMathServerClass(cls, branchSubjectsById)),
      ...supplementaryClassesForGrade,
    ];
    const order = new Map<string, number>();
    for (const cls of ordered) {
      const clsKey = toIdKey(cls.id);
      if (clsKey && !order.has(clsKey)) order.set(clsKey, order.size);
    }
    return order;
  }, [rootClassesForGrade, supplementaryClassesForGrade, branchSubjectsById]);

  // Keeps the given order inside each class; students without a class come last
  const orderByClass = useCallback(
    <T extends { studentKey: string; fullName: string }>(list: T[]): T[] => {
      const orderOf = (r: T) =>
        classOrder.get(homeClassOf(r.studentKey, r.fullName) ?? '') ?? classOrder.size;
      return [...list].sort((a, b) => orderOf(a) - orderOf(b));
    },
    [classOrder, homeClassOf],
  );

  // Class shown in the "Lớp" column. The subject is added only when two classes share a name.
  const classNameOf = useCallback(
    (studentKey: string, fullName: string): string => {
      if (homeClassLookup.homeById.size === 0) return '';
      const home = homeClassOf(studentKey, fullName);
      const cls = home ? activeClassById.get(home) : undefined;
      if (!cls) return 'Chưa xếp lớp';
      const subjectName =
        branchSubjectsById.get(toIdKey(cls.subjectId) || '')?.name || cls.subjectName;
      const isSharedName = selectedGradeClasses.some(
        (other) => toIdKey(other.id) !== home && other.name.trim() === cls.name.trim(),
      );
      return isSharedName && subjectName ? `${cls.name} (${subjectName})` : cls.name;
    },
    [homeClassLookup, homeClassOf, activeClassById, branchSubjectsById, selectedGradeClasses],
  );

  const sortedClassScopedRows = useMemo(() => {
    const withResolvedJoin = classScopedRows.map((row) => {
      const resolved = resolveRowJoinDate(row);
      if (resolved && resolved !== (row.joinDate ?? '')) {
        return { ...row, joinDate: resolved };
      }
      return row;
    });
    if (ledgerSortMode === 'join_newest') {
      return sortLedgerRowsByJoinDate(withResolvedJoin, 'newest', (r) => r.joinDate ?? '');
    }
    if (ledgerSortMode === 'join_oldest') {
      return sortLedgerRowsByJoinDate(withResolvedJoin, 'oldest', (r) => r.joinDate ?? '');
    }
    if (ledgerSortMode === 'class_join_newest') {
      return sortLedgerRowsByJoinDate(
        withResolvedJoin,
        'newest',
        (r) => resolveStudentClassJoinInfo(r.studentKey, r.joinDate)?.startsOn ?? '',
      );
    }
    if (ledgerSortMode === 'name_asc') {
      return sortLedgerRowsByName(withResolvedJoin);
    }
    return ledgerSortMode === 'class' ? orderByClass(withResolvedJoin) : withResolvedJoin;
  }, [
    classScopedRows,
    ledgerSortMode,
    resolveRowJoinDate,
    resolveStudentClassJoinInfo,
    orderByClass,
  ]);

  const newThisMonthCount = useMemo(
    () =>
      classScopedRows.filter((row) => isJoinedInYearMonth(resolveRowJoinDate(row), yearMonth))
        .length,
    [classScopedRows, resolveRowJoinDate, yearMonth],
  );

  const classJoinInfoMapForScope = useMemo(() => {
    const result: Record<string, StudentClassJoinInfo | null> = {};
    const keys = new Set<string>([
      ...Object.keys(classJoinHistoryByStudent),
      ...Object.keys(latestFallbackClassStartByStudent),
    ]);
    for (const stKey of keys) {
      result[stKey] = resolveStudentClassJoinInfo(stKey);
    }
    return result;
  }, [classJoinHistoryByStudent, latestFallbackClassStartByStudent, resolveStudentClassJoinInfo]);

  const attendedBillingRows = useMemo(() => {
    if (!attendanceSnapshot) return [];
    const isBilledElsewhere = (studentKey: string) =>
      otherGradeStudents.scope === ledgerScope && otherGradeStudents.byId.has(studentKey);
    const billingRows = buildAttendedBillingRows({
      snapshot: attendanceSnapshot,
      config,
      scopedLedgerRows: classScopedRows.filter((r) => !isBilledElsewhere(r.studentKey)),
      profilesMap,
      serverPhoneMap,
      noteOverrides: attendanceNoteOverrides,
      includeMakeup: attendanceIncludeMakeup,
      includeSupplementary: attendanceIncludeSupplementary,
      includeOldDebt: attendanceIncludeOldDebt,
      isStudentInScope: isInSelectedClassList,
      stoppedInfoByStudent,
      admissionDateByStudent,
      manuallyEditedJoinKeys,
      classJoinInfoByStudent: classJoinInfoMapForScope,
      sortMode: attendedSortMode,
    });
    return attendedSortMode === 'class' ? orderByClass(billingRows) : billingRows;
  }, [
    attendanceSnapshot,
    isInSelectedClassList,
    otherGradeStudents,
    ledgerScope,
    config,
    classScopedRows,
    profilesMap,
    serverPhoneMap,
    attendanceNoteOverrides,
    attendanceIncludeMakeup,
    attendanceIncludeSupplementary,
    attendanceIncludeOldDebt,
    stoppedInfoByStudent,
    admissionDateByStudent,
    manuallyEditedJoinKeys,
    classJoinInfoMapForScope,
    attendedSortMode,
    orderByClass,
  ]);

  // Sync export data up to App header CTA (respects active task, class filter & active sort order)
  const exportPayload = useMemo<AccountingExportInput | null>(() => {
    if (!selectedBranchId) return null;
    const describeParallelClasses = (list: Array<{ studentKey: string; fullName: string }>) =>
      Object.fromEntries(
        list.map((r) => [
          r.studentKey,
          formatParallelClasses(parallelClassesOf(r.studentKey, r.fullName)),
        ]),
      );
    const listClassNames = (list: Array<{ studentKey: string; fullName: string }>) =>
      Object.fromEntries(list.map((r) => [r.studentKey, classNameOf(r.studentKey, r.fullName)]));

    if (accountingTask === 'attended_billing') {
      const targetBillingRows = attendanceOnlyWithSessions
        ? attendedBillingRows.filter((r) => r.totalAttended > 0)
        : attendedBillingRows;
      if (targetBillingRows.length === 0) return null;
      return {
        branchName: selectedBranch?.name ?? '',
        gradeLevel,
        yearMonth,
        rows: convertAttendedBillingToLedgerRows(targetBillingRows, attendanceIncludeOldDebt),
        highlightMissingPhone: config.highlightMissingPhone,
        subjectLabels,
        classFilterLabel: activeClassFilterLabel,
        parallelClassesByStudent: describeParallelClasses(targetBillingRows),
        classNameByStudent: listClassNames(targetBillingRows),
        headingSuffix: `TÍNH THEO BUỔI ĐÃ HỌC ĐẾN ${formatDisplayDate(attendanceCutoffDate)}`,
        filenamePrefix: 'Ke_toan_Da_hoc',
      };
    }

    if (sortedClassScopedRows.length === 0) return null;
    return {
      branchName: selectedBranch?.name ?? '',
      gradeLevel,
      yearMonth,
      rows: sortedClassScopedRows,
      highlightMissingPhone: config.highlightMissingPhone,
      subjectLabels,
      classFilterLabel: activeClassFilterLabel,
      parallelClassesByStudent: describeParallelClasses(sortedClassScopedRows),
      classNameByStudent: listClassNames(sortedClassScopedRows),
    };
  }, [
    selectedBranchId,
    accountingTask,
    attendanceOnlyWithSessions,
    attendedBillingRows,
    attendanceIncludeOldDebt,
    attendanceCutoffDate,
    selectedBranch,
    gradeLevel,
    yearMonth,
    sortedClassScopedRows,
    config.highlightMissingPhone,
    subjectLabels,
    activeClassFilterLabel,
    parallelClassesOf,
    classNameOf,
  ]);

  useEffect(() => {
    onExportDataChange(exportPayload);
    return () => onExportDataChange(null);
  }, [exportPayload, onExportDataChange]);

  // Extract data directly from Việt Bắc server (students, subjects, classes, exact schedules, catchup, not-taught, tuition)
  const handleSyncFromServer = async () => {
    if (!selectedBranchId || syncingServer) return;
    setSyncingServer(true);
    setErrorMessage(null);
    setStatusMessage(null);

    try {
      const { from, to } = getMonthDateBounds(yearMonth);

      const [subjectsRes, classesRes, studentsRes, facetsRes] = await Promise.allSettled([
        fetchSubjects(selectedBranchId),
        fetchActiveBranchClasses(selectedBranchId),
        fetchStudentsAllPages(selectedBranchId),
        fetchStudentFacets(selectedBranchId, 'studying'),
      ]);

      // Surface 401 session expiration immediately
      for (const res of [subjectsRes, classesRes, studentsRes]) {
        if (res.status === 'rejected' && res.reason instanceof ApiError && res.reason.status === 401) {
          throw res.reason;
        }
      }

      // Without the class list no timetable can be read: abort so existing sessions are never zeroed
      if (classesRes.status === 'rejected') {
        throw new Error(
          'Không tải được danh sách lớp từ máy chủ Việt Bắc. Sổ được giữ nguyên, hãy thử lại.',
        );
      }

      const subjects = subjectsRes.status === 'fulfilled' ? subjectsRes.value : [];
      const allClasses = classesRes.value;
      const allStudents = studentsRes.status === 'fulfilled' ? studentsRes.value : [];
      const facets = facetsRes.status === 'fulfilled' ? facetsRes.value : null;

      if (allStudents.length > 0) {
        const nextPhones = new Map<string, { fatherPhone: string; motherPhone: string }>();
        for (const st of allStudents) {
          const stKey = toIdKey(st.id);
          if (!stKey) continue;
          const fPhone = formatPhoneClean(st.fatherPhone);
          const mPhone = formatPhoneClean(st.motherPhone);
          if (fPhone || mPhone) {
            nextPhones.set(stKey, { fatherPhone: fPhone, motherPhone: mPhone });
          }
        }
        setServerPhoneMap(nextPhones);
        phoneLoadedBranchRef.current = selectedBranchId;
      }

      const [settingsRes, noticesRes, debtsRes, vouchersRes, cancelledRes] = await Promise.allSettled([
        fetchTuitionSettings(selectedBranchId),
        fetchTuitionNotices(selectedBranchId, yearMonth),
        fetchTuitionDebts(selectedBranchId),
        fetchTuitionVouchers(selectedBranchId, yearMonth),
        fetchCancelledTuitionSessions(selectedBranchId, yearMonth),
      ]);

      const serverTuitionSettings = settingsRes.status === 'fulfilled' ? settingsRes.value : null;
      const rawTuitionNotices = noticesRes.status === 'fulfilled' ? noticesRes.value : [];
      const tuitionDebts = debtsRes.status === 'fulfilled' ? debtsRes.value : [];
      const tuitionVouchers = vouchersRes.status === 'fulfilled' ? vouchersRes.value : [];
      const cancelledTuitionSessions = cancelledRes.status === 'fulfilled' ? cancelledRes.value : [];

      // Update available grade options strictly from active branch classes
      const classCounts: Record<string, number> = {};
      const studentCounts: Record<string, number> = {};
      const gradeSetFromClasses = new Set<string>();

      for (const c of allClasses) {
        const g = normalizeGradeLevel(c.gradeLevel);
        if (!g) continue;
        gradeSetFromClasses.add(g);
        classCounts[g] = (classCounts[g] ?? 0) + 1;
      }

      if (facets?.gradeCounts && typeof facets.gradeCounts === 'object') {
        for (const [rawGrade, rawCount] of Object.entries(facets.gradeCounts)) {
          const g = normalizeGradeLevel(rawGrade);
          const cnt = Number(rawCount);
          if (!g || !Number.isFinite(cnt) || cnt <= 0) continue;
          studentCounts[g] = cnt;
        }
      } else {
        for (const s of allStudents) {
          const isStopped = s.status?.toLowerCase() === 'stopped';
          if (isStopped) continue;
          const g = normalizeGradeLevel(s.gradeLevel);
          if (!g) continue;
          studentCounts[g] = (studentCounts[g] ?? 0) + 1;
        }
      }

      const effectiveGradeSet = new Set<string>(gradeSetFromClasses);
      if (effectiveGradeSet.size === 0) {
        for (const g of Object.keys(studentCounts)) {
          if ((studentCounts[g] ?? 0) > 0) effectiveGradeSet.add(g);
        }
      }

      const sortedGrades =
        effectiveGradeSet.size > 0
          ? Array.from(effectiveGradeSet).sort((a, b) => b.localeCompare(a, 'vi', { numeric: true }))
          : DEFAULT_GRADE_OPTIONS;

      setBranchActiveClasses(allClasses);
      setBranchSubjects(subjects);
      setGradeStudentCounts(studentCounts);
      setGradeClassCounts(classCounts);
      setGradeOptions(sortedGrades);

      const subjectsById = new Map<string, ServerSubject>();
      for (const s of subjects) {
        const idKey = toIdKey(s.id);
        if (idKey) subjectsById.set(idKey, s);
      }

      const classById = new Map<string, ServerClass>();
      for (const cls of allClasses) {
        const cKey = toIdKey(cls.id);
        if (cKey) classById.set(cKey, cls);
      }

      const targetGrade = normalizeGradeLevel(gradeLevel);

      // Deduplicate tuition notices per student: skip VOID, prefer ISSUED over DRAFT
      const activeNoticeByStudent = new Map<string, (typeof rawTuitionNotices)[number]>();
      for (const notice of rawTuitionNotices) {
        if (!notice) continue;
        const st = String(notice.status ?? '').toUpperCase();
        if (st === 'VOID') continue;
        const studentKey = toIdKey(notice.studentId ?? notice.student?.id);
        if (!studentKey) continue;
        const existing = activeNoticeByStudent.get(studentKey);
        if (!existing) {
          activeNoticeByStudent.set(studentKey, notice);
        } else {
          const existingStatus = String(existing.status ?? '').toUpperCase();
          if (st === 'ISSUED' && existingStatus !== 'ISSUED') {
            activeNoticeByStudent.set(studentKey, notice);
          }
        }
      }

      // Collect ALL active classes for the selected grade
      const allGradeClasses = allClasses.filter(
        (cls) => normalizeGradeLevel(cls.gradeLevel) === targetGrade,
      );

      // Also inspect subjects mentioned in notices of students belonging to targetGrade
      const gradeStudentIdsByProfile = new Set<string>();
      for (const st of allStudents) {
        const idKey = toIdKey(st.id);
        if (idKey && normalizeGradeLevel(st.gradeLevel) === targetGrade) {
          gradeStudentIdsByProfile.add(idKey);
        }
      }
      const extraNoticeSubjects: Array<{
        subjectId?: string | number | null;
        subjectName?: string | null;
        weight?: number;
      }> = [];
      for (const [stKey, notice] of activeNoticeByStudent.entries()) {
        const nGrade = normalizeGradeLevel(notice.gradeLevel ?? notice.student?.gradeLevel);
        if (nGrade !== targetGrade && !gradeStudentIdsByProfile.has(stKey)) continue;
        const lines = Array.isArray(notice.lines)
          ? notice.lines
          : Array.isArray(notice.items)
            ? notice.items
            : [];
        for (const line of lines) {
          if (line.subjectId || line.subjectName) {
            extraNoticeSubjects.push({
              subjectId: line.subjectId,
              subjectName: line.subjectName,
              weight: 1,
            });
          }
        }
      }

      // Dynamically map all subjects taught in this grade into the 4 accounting columns
      // (auto-renaming unused default slots to Ngữ Văn, KHTN, Sinh học, Tiếng Việt, etc.)
      const { slots: effectiveSlots, overflowSubjects } = autoResolveGradeSubjectSlots({
        gradeClasses: allGradeClasses,
        subjects,
        extraSubjects: extraNoticeSubjects,
        existingSlots: subjectSlots,
        hasSavedLayout: hasSavedLayout || layoutDirty,
      });

      const slotsChanged = SLOT_KEYS.some(
        (k) =>
          effectiveSlots[k].label !== subjectSlots[k].label ||
          effectiveSlots[k].subjectId !== subjectSlots[k].subjectId,
      );
      if (slotsChanged) {
        setSubjectSlots(effectiveSlots);
        setLayoutDirty(true);
      }

      const resolveClassSubject = (cls: ServerClass): AccountingSubjectKey | null =>
        resolveSubjectToSlot(
          {
            subjectId: cls.subjectId,
            subjectName: cls.subjectName,
            subjectCode: cls.subjectCode,
            className: cls.name,
          },
          effectiveSlots,
          subjectsById,
          { fallbackToPrimarySlot: true },
        );

      const gradeClasses = allGradeClasses.filter((cls) => resolveClassSubject(cls) !== null);

      // Apply detected server unit price if user hasn't saved custom config yet
      const detectedPrice = extractServerUnitPriceThousand(serverTuitionSettings);
      let effectiveConfig = config;
      if (detectedPrice && !config.updatedBy && config.defaultUnitPrice === 100) {
        effectiveConfig = {
          ...config,
          defaultUnitPrice: detectedPrice,
          mathPrice: detectedPrice,
          chemistryPrice: detectedPrice,
          physicsPrice: detectedPrice,
          englishPrice: detectedPrice,
        };
        setConfig(effectiveConfig);
      }

      // Fetch detail calendar + not-taught sessions for exact monthly session subtraction
      const allGradeClassIds = allGradeClasses.map((c) => c.id);
      const [calendarRes, notTaughtRes] =
        allGradeClassIds.length > 0
          ? await Promise.allSettled([
              fetchMonthlyCalendar(selectedBranchId, from, to, allGradeClassIds, 'detail'),
              fetchNotTaughtSessions(selectedBranchId, from, to, allGradeClassIds),
            ])
          : [
              { status: 'fulfilled' as const, value: null },
              { status: 'fulfilled' as const, value: [] },
            ];

      const { excludedByClass, movedInDatesByClass, calendarMainSessionsByClass } =
        parseMonthlyCalendarAndExclusions({
          calendarDetail: calendarRes.status === 'fulfilled' ? calendarRes.value : null,
          notTaughtSessions: notTaughtRes.status === 'fulfilled' ? notTaughtRes.value : [],
          cancelledTuitionSessions,
          monthFrom: from,
          monthTo: to,
        });

      // Fetch schedules, current enrollments, AND monthly attendance for ALL classes of this grade
      // so mid-month withdrawn/transferred students who had sessions in this month are NEVER lost!
      const classDefaultSessionCounts = new Map<string, number>();
      // Classes whose timetable/roster could not be loaded: affected students keep their previous sessions
      const failedClassIds = new Set<string>();
      const failedClassNames = new Set<string>();
      const noTimetableClassNames = new Set<string>();
      const timetableGaps: string[] = [];
      const failedSubjectsByStudent = new Map<string, Set<AccountingSubjectKey>>();
      const failedRosterSubjects = new Set<AccountingSubjectKey>();
      const markStudentSubjectFailed = (studentKey: string, subjectKey: AccountingSubjectKey) => {
        const set = failedSubjectsByStudent.get(studentKey) ?? new Set<AccountingSubjectKey>();
        set.add(subjectKey);
        failedSubjectsByStudent.set(studentKey, set);
      };
      const classSchedulesById = new Map<string, ReturnType<typeof Array.prototype.slice>>();
      const enrolledStudentSubjects = new Map<string, Set<AccountingSubjectKey>>();
      const enrolledStudentClassSessions = new Map<string, Partial<Record<AccountingSubjectKey, number>>>();
      const enrolledNameFallback = new Map<string, string>();
      const enrolledAnyGradeStudentIds = new Set<string>();
      const syncedClassRosters: Record<string, ClassRoster> = {};
      const gradeStays = new Map<string, Array<{ stay: TuitionClassStay; isMember: boolean }>>();
      // Catch-up stays already counted below (by enrollment id and by start date), and those that ended
      const countedCatchupStays = new Set<string>();
      const leftCatchupStays: Array<{ studentKey: string; clsKey: string; className: string }> = [];
      const catchupWithoutTimetable: string[] = [];
      const syncedClassStartByClass: Record<string, Record<string, string>> = {};

      // Stay already counted per student + class, used to add earlier stays in the same class
      const countedStays = new Map<
        string,
        {
          studentKey: string;
          clsKey: string;
          className: string;
          subjectKey: AccountingSubjectKey;
          startIso: string;
          mathParts: string[] | null;
        }
      >();
      const attendedDatesByStay = new Map<string, string[]>();
      const recordCountedStay = (
        studentKey: string,
        clsKey: string,
        className: string,
        subjectKey: AccountingSubjectKey,
        startIso: string,
        mathParts: string[] | null,
      ) => {
        const stayKey = `${studentKey}|${clsKey}`;
        const prev = countedStays.get(stayKey);
        // An empty start means the whole month up to the end date was already counted
        const earliest = prev && (!prev.startIso || !startIso || prev.startIso <= startIso);
        countedStays.set(stayKey, {
          studentKey,
          clsKey,
          className,
          subjectKey,
          startIso: earliest ? (startIso ? prev.startIso : '') : startIso,
          mathParts: prev?.mathParts ?? mathParts,
        });
      };

      const isEnrollmentActiveInMonth = (enr: ServerClassEnrollment): boolean => {
        const start = enr.startsOn ? String(enr.startsOn).slice(0, 10) : '';
        const end = enr.endedOn ? String(enr.endedOn).slice(0, 10) : '';
        if (start && start > to) return false;
        if (end && end < from) return false;
        return true;
      };

      await Promise.all(
        allGradeClasses.map(async (cls) => {
          const clsKey = toIdKey(cls.id);
          if (!clsKey) return;
          const subjectKey = resolveClassSubject(cls);
          const isCatchupClass = String(cls.type ?? '').toUpperCase() === 'CATCHUP';

          const [schedRes, enrollRes, monthlyAttRes] = await Promise.allSettled([
            subjectKey && !isCatchupClass
              ? fetchClassSchedules(selectedBranchId, cls.id)
              : Promise.resolve([]),
            fetchClassEnrollments(selectedBranchId, cls.id, 'current'),
            fetchClassMonthlyAttendance(selectedBranchId, cls.id, yearMonth),
          ]);

          for (const res of [schedRes, enrollRes, monthlyAttRes]) {
            if (
              res.status === 'rejected' &&
              res.reason instanceof ApiError &&
              res.reason.status === 401
            ) {
              throw res.reason;
            }
          }

          const rosterFailed =
            enrollRes.status === 'rejected' || monthlyAttRes.status === 'rejected';
          const classFailed = schedRes.status === 'rejected' || enrollRes.status === 'rejected';
          if (subjectKey && (classFailed || rosterFailed)) {
            failedClassNames.add(cls.name);
            if (classFailed) failedClassIds.add(clsKey);
            if (rosterFailed) failedRosterSubjects.add(subjectKey);
          }

          const classSchedules =
            schedRes.status === 'fulfilled' && schedRes.value.length > 0
              ? schedRes.value
              : Array.isArray(cls.mainSchedule)
                ? cls.mainSchedule
                : [];
          classSchedulesById.set(clsKey, classSchedules);

          const excludedForClass = excludedByClass.get(clsKey) ?? null;
          const movedInForClass = movedInDatesByClass.get(clsKey) ?? null;
          const fallbackCalForClass = calendarMainSessionsByClass.get(clsKey) ?? null;

          if (subjectKey && !isCatchupClass && !classFailed) {
            if (classSchedules.length === 0 && !fallbackCalForClass?.length) {
              noTimetableClassNames.add(cls.name);
            }
            const defaultCount = countSessionsForEnrollmentInMonth({
              schedules: classSchedules,
              yearMonth,
              excludedKeys: excludedForClass,
              movedInDates: movedInForClass,
              fallbackCalendarSessions: fallbackCalForClass,
            });
            classDefaultSessionCounts.set(clsKey, defaultCount);

            const gap =
              monthlyAttRes.status === 'fulfilled' && monthlyAttRes.value
                ? findMissingSessionsBeforeTimetableChange({
                    schedules: classSchedules,
                    yearMonth,
                    attendanceSessions: monthlyAttRes.value.sessions,
                    excludedKeys: excludedForClass,
                    movedInDates: movedInForClass,
                    fallbackCalendarSessions: fallbackCalForClass,
                  })
                : null;
            if (gap) {
              const [, mm, dd] = gap.changedOn.split('-');
              timetableGaps.push(
                `${cls.name}: trước ${dd}/${mm} đã dạy ${gap.taught} buổi, TKB chỉ có ${gap.counted}`,
              );
            }
          }

          const activeEnrollments =
            enrollRes.status === 'fulfilled'
              ? enrollRes.value.filter((enr) => enr && isEnrollmentActiveInMonth(enr))
              : [];

          // For CATCHUP classes, each enrollment has its own individual timetable
          const catchupSchedulesByEnrollmentId = new Map<string, typeof classSchedules>();
          if (subjectKey && isCatchupClass && activeEnrollments.length > 0) {
            await Promise.all(
              activeEnrollments.map(async (enr) => {
                const enrIdKey = toIdKey(enr.id);
                if (!enrIdKey || !enr.id) return;
                try {
                  const cs = await fetchEnrollmentCatchupSchedules(selectedBranchId, enr.id);
                  catchupSchedulesByEnrollmentId.set(enrIdKey, cs);
                } catch (err) {
                  if (err instanceof ApiError && err.status === 401) throw err;
                  failedClassNames.add(cls.name);
                  const failedKey = toIdKey(enr.studentId ?? enr.student?.id);
                  if (failedKey) markStudentSubjectFailed(failedKey, subjectKey);
                }
              }),
            );
          }

          const classRosterIds = new Set<string>();
          const classRosterNames = new Set<string>();
          const classCurrentIds = new Set<string>();
          const classMemberIds = new Set<string>();
          const classStartDates: Record<string, string> = {};
          const handledInCurrentEnrollments = new Set<string>();

          for (const enr of activeEnrollments) {
            const studentKey = toIdKey(enr.studentId ?? enr.student?.id);
            if (!studentKey) continue;

            handledInCurrentEnrollments.add(studentKey);
            enrolledAnyGradeStudentIds.add(studentKey);
            classRosterIds.add(studentKey);
            classMemberIds.add(studentKey);
            const endIso = parseJoinDateToIso(enr.endedOn);
            if (!endIso || endIso > to) classCurrentIds.add(studentKey);

            const startIso = parseJoinDateToIso(enr.startsOn);
            if (startIso) {
              classStartDates[studentKey] = pickLaterIsoDate(
                classStartDates[studentKey],
                startIso,
              );
            }

            const name = (enr.fullName || enr.studentName || enr.student?.fullName || '').trim();
            if (name) {
              enrolledNameFallback.set(studentKey, name);
              classRosterNames.add(normalizeNameKey(name));
            }

            if (subjectKey) {
              const set = enrolledStudentSubjects.get(studentKey) ?? new Set<AccountingSubjectKey>();
              set.add(subjectKey);
              enrolledStudentSubjects.set(studentKey, set);

              if (classFailed) {
                markStudentSubjectFailed(studentKey, subjectKey);
                continue;
              }

              const enrIdKey = toIdKey(enr.id);
              const schedulesForStudent = isCatchupClass
                ? (enrIdKey ? catchupSchedulesByEnrollmentId.get(enrIdKey) ?? [] : [])
                : classSchedules;
              if (isCatchupClass) {
                if (enrIdKey) countedCatchupStays.add(`enrollment|${enrIdKey}`);
                countedCatchupStays.add(`${studentKey}|${clsKey}|${startIso}`);
                if (
                  schedulesForStudent.length === 0 &&
                  !failedSubjectsByStudent.get(studentKey)?.has(subjectKey)
                ) {
                  catchupWithoutTimetable.push(`${name || studentKey} (${cls.name})`);
                }
              }

              const studentSessions = countSessionsForEnrollmentInMonth({
                schedules: schedulesForStudent,
                yearMonth,
                enrollment: enr,
                excludedKeys: excludedForClass,
                movedInDates: movedInForClass,
                fallbackCalendarSessions: isCatchupClass ? null : fallbackCalForClass,
              });
              if (!isCatchupClass) {
                recordCountedStay(
                  studentKey,
                  clsKey,
                  cls.name,
                  subjectKey,
                  startIso,
                  enr.mathParts ?? null,
                );
              }

              const perSub = enrolledStudentClassSessions.get(studentKey) ?? {};
              perSub[subjectKey] = (perSub[subjectKey] ?? 0) + studentSessions;
              enrolledStudentClassSessions.set(studentKey, perSub);
            }
          }

          // Merge students from monthly-attendance who exited/transferred mid-month
          // (no longer in enrollments?status=current, yet had sessions or attendance in yearMonth)
          if (monthlyAttRes.status === 'fulfilled' && monthlyAttRes.value) {
            const { sessions: attSessions, students: attStudents } = monthlyAttRes.value;
            for (const st of attStudents) {
              if (!st || !isMonthlyAttendanceStudentInMonth(st, attSessions, from, to)) continue;
              const studentKey = toIdKey(st.studentId);
              if (!studentKey) continue;

              const attJoinIso = parseJoinDateToIso(st.classJoin?.startsOn);
              if (attJoinIso) {
                classStartDates[studentKey] = pickLaterIsoDate(
                  classStartDates[studentKey],
                  attJoinIso,
                );
              }

              classRosterIds.add(studentKey);
              if (attJoinIso) classMemberIds.add(studentKey);
              const name = (st.fullName || '').trim();
              if (name) {
                classRosterNames.add(normalizeNameKey(name));
                if (!enrolledNameFallback.has(studentKey)) {
                  enrolledNameFallback.set(studentKey, name);
                }
              }

              attendedDatesByStay.set(
                `${studentKey}|${clsKey}`,
                listAttendedSessionDatesInMonth(st, attSessions, from, to),
              );

              if (handledInCurrentEnrollments.has(studentKey)) continue;

              enrolledAnyGradeStudentIds.add(studentKey);

              if (subjectKey) {
                const set = enrolledStudentSubjects.get(studentKey) ?? new Set<AccountingSubjectKey>();
                set.add(subjectKey);
                enrolledStudentSubjects.set(studentKey, set);

                if (classFailed) {
                  markStudentSubjectFailed(studentKey, subjectKey);
                  continue;
                }

                const effectiveEnd = resolveClassExitEffectiveEndDate(st.classExit);
                const studentSessions = isCatchupClass
                  ? 0
                  : countSessionsForEnrollmentInMonth({
                      schedules: classSchedules,
                      yearMonth,
                      enrollment: {
                        startsOn: st.classJoin?.startsOn ?? null,
                        endedOn: effectiveEnd || null,
                      },
                      excludedKeys: excludedForClass,
                      movedInDates: movedInForClass,
                      fallbackCalendarSessions: fallbackCalForClass,
                    });
                if (!isCatchupClass) {
                  recordCountedStay(studentKey, clsKey, cls.name, subjectKey, attJoinIso, null);
                } else if (attJoinIso) {
                  leftCatchupStays.push({ studentKey, clsKey, className: cls.name });
                }

                const perSub = enrolledStudentClassSessions.get(studentKey) ?? {};
                perSub[subjectKey] = (perSub[subjectKey] ?? 0) + studentSessions;
                enrolledStudentClassSessions.set(studentKey, perSub);
              }
            }
          }

          const nameById: Record<string, string> = {};
          for (const id of classRosterIds) {
            const name = enrolledNameFallback.get(id);
            if (name) nameById[id] = normalizeNameKey(name);
            gradeStays.set(id, [
              ...(gradeStays.get(id) ?? []),
              {
                stay: buildTuitionClassStay(cls, subjectsById, {
                  isCurrent: classCurrentIds.has(id),
                  startsOn: classStartDates[id],
                }),
                isMember: classMemberIds.has(id),
              },
            ]);
          }
          syncedClassRosters[clsKey] = {
            studentIds: Array.from(classRosterIds),
            normNames: Array.from(classRosterNames),
            currentIds: Array.from(classCurrentIds),
            nameById,
          };
          if (Object.keys(classStartDates).length > 0) {
            syncedClassStartByClass[clsKey] = classStartDates;
          }
        }),
      );

      setMathClassRosters(syncedClassRosters);
      if (Object.keys(syncedClassStartByClass).length > 0) {
        setClassStartFallbackByClass((prev) => ({ ...prev, ...syncedClassStartByClass }));
      }

      // Tuition notices only supply the previous balance and grade membership here.
      // Session counts of this ledger always come from the class timetable, never from notices.
      const noticeStudentKeys = new Set<string>();
      const noticePreviousBalanceByStudent = new Map<string, number>();

      for (const [studentKey, notice] of activeNoticeByStudent.entries()) {
        if (typeof notice.previousBalance === 'number' && notice.previousBalance > 0) {
          noticePreviousBalanceByStudent.set(studentKey, toThousandVnd(notice.previousBalance));
        }
        if (notice.lines?.length || notice.items?.length || notice.classes?.length) {
          noticeStudentKeys.add(studentKey);
        }
      }

      // Index debts from server mapped to dynamic subject slots
      const debtByStudent = new Map<
        string,
        { total: number; bySubject: Partial<Record<AccountingSubjectKey, number>> }
      >();
      for (const debt of tuitionDebts) {
        if (!debt) continue;
        const studentKey = toIdKey(debt.studentId ?? debt.student?.id);
        if (!studentKey) continue;
        const entry = debtByStudent.get(studentKey) ?? { total: 0, bySubject: {} };
        const rawTotal = debt.debt ?? debt.totalDebt ?? debt.overdue ?? 0;
        entry.total += toThousandVnd(rawTotal);

        if (Array.isArray(debt.bySubject)) {
          for (const sub of debt.bySubject) {
            const subKey = resolveSubjectToSlot(
              { subjectId: sub.subjectId, subjectName: sub.subjectName },
              effectiveSlots,
              subjectsById,
            );
            if (!subKey) continue;
            entry.bySubject[subKey] =
              (entry.bySubject[subKey] ?? 0) + toThousandVnd(sub.debt ?? sub.amount ?? 0);
          }
        } else if (debt.subjectId || debt.subjectName) {
          const subKey = resolveSubjectToSlot(
            { subjectId: debt.subjectId, subjectName: debt.subjectName },
            effectiveSlots,
            subjectsById,
          );
          if (subKey) {
            entry.bySubject[subKey] = (entry.bySubject[subKey] ?? 0) + toThousandVnd(rawTotal);
          }
        }
        debtByStudent.set(studentKey, entry);
      }

      // Index vouchers (payments recorded in this month)
      const voucherByStudent = new Map<
        string,
        { paidDate: string; collector: string; payer: string; amount: number }
      >();
      for (const v of tuitionVouchers) {
        if (!v) continue;
        const studentKey = toIdKey(v.studentId ?? v.student?.id);
        if (!studentKey) continue;
        if (v.status && v.status.toLowerCase() === 'void') continue;
        const prev = voucherByStudent.get(studentKey);
        const amt = toThousandVnd(v.amount ?? 0);
        voucherByStudent.set(studentKey, {
          paidDate: formatShortDateFromIso(v.occurredOn || v.paidAt) || prev?.paidDate || '',
          collector: (v.collectorName || v.createdByName || prev?.collector || '').trim(),
          payer: (v.payerName || prev?.payer || '').trim(),
          amount: (prev?.amount ?? 0) + amt,
        });
      }

      // Collect all students belonging to the selected gradeLevel (or enrolled/attended in any class of this grade,
      // or having a non-VOID monthly tuition notice in this grade — even if student status is now "stopped")
      const serverStudentsById = new Map<string, ServerStudentRecord>();
      for (const st of allStudents) {
        const studentKey = toIdKey(st.id);
        if (!studentKey) continue;
        const stGrade = normalizeGradeLevel(st.gradeLevel);
        const isStopped = st.status?.toLowerCase() === 'stopped';
        const isInGradeClass =
          enrolledAnyGradeStudentIds.has(studentKey) || enrolledStudentSubjects.has(studentKey);
        const hasGradeNotice = stGrade === targetGrade && noticeStudentKeys.has(studentKey);
        if ((stGrade === targetGrade && !isStopped) || isInGradeClass || hasGradeNotice) {
          serverStudentsById.set(studentKey, st);
        }
      }

      // Also inspect inline enrollments/classes on student records if class enrollments endpoint returned empty
      for (const [studentKey, st] of serverStudentsById.entries()) {
        if (enrolledStudentClassSessions.has(studentKey)) continue;
        const perSub: Partial<Record<AccountingSubjectKey, number>> = {};
        const inlineList = [...(st.enrollments || []), ...(st.classes || [])];
        for (const item of inlineList) {
          const endStr = 'endedOn' in item && item.endedOn ? String(item.endedOn).slice(0, 10) : '';
          const startStr = 'startsOn' in item && item.startsOn ? String(item.startsOn).slice(0, 10) : '';
          if (endStr && endStr < from) continue;
          if (startStr && startStr > to) continue;

          const cKey = toIdKey(item.classId ?? ('id' in item ? item.id : undefined));
          const cls = cKey ? classById.get(cKey) : undefined;
          // Classes of other grades are added once, from the enrollment history, further below
          if (cls && normalizeGradeLevel(cls.gradeLevel) !== targetGrade) continue;
          const subKey = resolveSubjectToSlot(
            {
              subjectId: item.subjectId ?? cls?.subjectId,
              subjectName: item.subjectName ?? cls?.subjectName,
              subjectCode: cls?.subjectCode,
            },
            effectiveSlots,
            subjectsById,
          );
          if (!subKey) continue;
          if (cKey && failedClassIds.has(cKey)) {
            markStudentSubjectFailed(studentKey, subKey);
            continue;
          }
          let sess = cKey ? classDefaultSessionCounts.get(cKey) ?? 0 : 0;
          if (sess === 0 && cls) {
            const scheds = (cKey ? classSchedulesById.get(cKey) : null) ?? cls.mainSchedule ?? [];
            sess = countSessionsForEnrollmentInMonth({
              schedules: scheds,
              yearMonth,
              enrollment: { startsOn: startStr || null, endedOn: endStr || null },
              excludedKeys: cKey ? excludedByClass.get(cKey) : null,
              movedInDates: cKey ? movedInDatesByClass.get(cKey) : null,
              fallbackCalendarSessions: cKey ? calendarMainSessionsByClass.get(cKey) : null,
            });
          }
          perSub[subKey] = (perSub[subKey] ?? 0) + sess;
        }
        if (Object.keys(perSub).length > 0) {
          enrolledStudentClassSessions.set(studentKey, perSub);
        }
      }

      // Merge with existing rows (preserve manual edits & imported rows)
      const existingByKey = new Map<string, AccountingLedgerRow>();
      const existingByNormName = new Map<string, AccountingLedgerRow>();
      for (const r of rows) {
        existingByKey.set(r.studentKey, r);
        existingByNormName.set(normalizeNameKey(r.fullName), r);
      }

      // Index Firebase reusable profiles by key and normalized name
      const profileByNormName = new Map<string, AccountingStudentProfile>();
      for (const p of profilesMap.values()) {
        profileByNormName.set(normalizeNameKey(p.fullName), p);
      }

      const mergedByKey = new Map<string, AccountingLedgerRow>();
      for (const r of rows) {
        mergedByKey.set(r.studentKey, r);
      }

      const allTargetStudentIds = new Set<string>([
        ...serverStudentsById.keys(),
        ...enrolledAnyGradeStudentIds,
        ...enrolledStudentSubjects.keys(),
      ]);

      // Rows already in this ledger are checked too: their student may now belong to another grade
      const candidateStudentIds = new Set(allTargetStudentIds);
      const branchStudentById = new Map<string, ServerStudentRecord>();
      for (const st of allStudents) {
        const idKey = toIdKey(st.id);
        if (idKey) branchStudentById.set(idKey, st);
      }
      for (const r of rows) {
        if (branchStudentById.has(r.studentKey)) candidateStudentIds.add(r.studentKey);
      }

      // Read admission dates and enrollment history (`GET /api/students/:id`) of all target students.
      // Always refreshed so corrections made on Việt Bắc are picked up.
      const [
        {
          admissionByStudent: syncedAdmissionByStudent,
          historyByStudent,
          gradeByStudent = new Map<string, string>(),
          failedIds: failedHistoryIds = [],
        },
        otherGradeAttendance,
      ] = await Promise.all([
        loadStudentAdmissionDetails(selectedBranchId, Array.from(candidateStudentIds), {
          refresh: true,
        }),
        loadOtherGradeAttendance(
          selectedBranchId,
          allClasses.filter((cls) => normalizeGradeLevel(cls.gradeLevel) !== targetGrade),
          yearMonth,
        ),
      ]);

      const { awayById, otherGradeClassIdsByStudent } = resolveTuitionPlacements({
        studentIds: candidateStudentIds,
        gradeStays,
        otherGradeResults: otherGradeAttendance.results,
        classById,
        subjectsById,
        historyByStudent,
        gradeByStudent,
        targetGrade,
        monthFrom: from,
        monthTo: to,
      });
      setOtherGradeStudents({
        scope: ledgerScope,
        byId: awayById,
        classIdsById: otherGradeClassIdsByStudent,
      });

      // Students whose counted stay starts after the 1st may have an earlier stay in the same class
      const midMonthStays = Array.from(countedStays.values()).filter((s) => s.startIso > from);
      const failedHistorySet = new Set(failedHistoryIds);
      const describeStudent = (studentKey: string, className: string) =>
        `${enrolledNameFallback.get(studentKey) || serverStudentsById.get(studentKey)?.fullName || studentKey} (${className})`;
      const attendedBeforeJoin: string[] = [];
      const historyUnavailable: string[] = [];

      for (const stay of midMonthStays) {
        if (awayById.has(stay.studentKey)) continue;
        const { sessions: earlierSessions, stays: earlierStays } = countEarlierStaySessionsInMonth({
          classId: stay.clsKey,
          joins: failedHistorySet.has(stay.studentKey)
            ? null
            : historyByStudent[stay.studentKey]?.allJoins,
          countedStartIso: stay.startIso,
          mathParts: stay.mathParts,
          schedules: classSchedulesById.get(stay.clsKey) ?? [],
          yearMonth,
          excludedKeys: excludedByClass.get(stay.clsKey) ?? null,
          movedInDates: movedInDatesByClass.get(stay.clsKey) ?? null,
          fallbackCalendarSessions: calendarMainSessionsByClass.get(stay.clsKey) ?? null,
        });
        if (earlierSessions > 0) {
          const perSub = enrolledStudentClassSessions.get(stay.studentKey) ?? {};
          perSub[stay.subjectKey] = (perSub[stay.subjectKey] ?? 0) + earlierSessions;
          enrolledStudentClassSessions.set(stay.studentKey, perSub);
        }

        const label = describeStudent(stay.studentKey, stay.className);
        if (failedHistorySet.has(stay.studentKey)) historyUnavailable.push(label);
        const uncounted = (attendedDatesByStay.get(`${stay.studentKey}|${stay.clsKey}`) ?? []).filter(
          (d) => d < stay.startIso && !earlierStays.some((s) => d >= s.from && d <= s.to),
        ).length;
        if (uncounted > 0) {
          const [, mm, dd] = stay.startIso.split('-');
          attendedBeforeJoin.push(`${label}: ${uncounted} buổi trước ${dd}/${mm} chưa được tính`);
        }
      }

      // Add stays the class-by-class step above cannot count: classes closed since then, classes of
      // another grade, and catch-up classes already left. Each student is billed in one ledger only.
      const activeClassIds = new Set(classById.keys());
      type ExtraStayKind = 'closed' | 'other_grade' | 'left_catchup';
      const closedStays = new Map<
        string,
        {
          cls: ServerClass;
          kind: ExtraStayKind;
          subjectKey: AccountingSubjectKey | null;
          studentKeys: Set<string>;
        }
      >();
      const isUncountedCatchupStay = (studentKey: string, stay: StudentClassJoinInfo) =>
        !(
          (stay.enrollmentId && countedCatchupStays.has(`enrollment|${stay.enrollmentId}`)) ||
          countedCatchupStays.has(`${studentKey}|${stay.classId}|${stay.startsOn}`)
        );
      for (const studentKey of allTargetStudentIds) {
        if (awayById.has(studentKey)) continue;
        const otherGradeIds = otherGradeClassIdsByStudent.get(studentKey);
        if (failedHistorySet.has(studentKey)) {
          if (otherGradeIds) {
            historyUnavailable.push(
              describeStudent(
                studentKey,
                Array.from(otherGradeIds, (id) => classById.get(id)?.name ?? id).join(', '),
              ),
            );
          }
          continue;
        }
        for (const stay of listStaysInMonth(historyByStudent[studentKey]?.allJoins, from, to)) {
          const cls = classById.get(stay.classId!);
          if (!cls) continue;
          const isOtherGrade = Boolean(otherGradeIds?.has(stay.classId!));
          const isLeftCatchup =
            !isOtherGrade &&
            String(cls.type ?? '').toUpperCase() === 'CATCHUP' &&
            !failedClassIds.has(stay.classId!) &&
            isUncountedCatchupStay(studentKey, stay);
          if (!isOtherGrade && !isLeftCatchup) continue;
          const entry = closedStays.get(stay.classId!) ?? {
            cls,
            kind: isOtherGrade ? ('other_grade' as const) : ('left_catchup' as const),
            subjectKey: resolveClassSubject(cls),
            studentKeys: new Set<string>(),
          };
          entry.studentKeys.add(studentKey);
          closedStays.set(stay.classId!, entry);
        }
        for (const stay of listClosedClassStays(
          historyByStudent[studentKey]?.allJoins,
          activeClassIds,
          from,
          to,
        )) {
          const cls: ServerClass = {
            id: stay.classId!,
            name: stay.className || stay.classId!,
            subjectId: stay.subjectId,
            subjectName: stay.subjectName,
          };
          const entry = closedStays.get(stay.classId!) ?? {
            cls,
            kind: 'closed' as const,
            subjectKey: resolveClassSubject(cls),
            studentKeys: new Set<string>(),
          };
          entry.studentKeys.add(studentKey);
          closedStays.set(stay.classId!, entry);
        }
      }

      const closedClassAdded: string[] = [];
      const otherGradeAdded: string[] = [];
      const otherGradesTouched = new Set<string>();
      const closedClassUnavailable: string[] = [];
      for (const left of leftCatchupStays) {
        if (awayById.has(left.studentKey)) continue;
        const known = listStaysInMonth(historyByStudent[left.studentKey]?.allJoins, from, to).some(
          (stay) => stay.classId === left.clsKey,
        );
        if (!known || failedHistorySet.has(left.studentKey)) {
          closedClassUnavailable.push(describeStudent(left.studentKey, left.className));
        }
      }
      let closedCalendarFailed = false;
      const billableClosed = Array.from(closedStays.values()).filter((c) => c.subjectKey !== null);
      if (billableClosed.length > 0) {
        const closedIds = billableClosed.map((c) => c.cls.id);
        const [closedCalRes, closedNotTaughtRes, ...closedSchedRes] = await Promise.allSettled([
          fetchMonthlyCalendar(selectedBranchId, from, to, closedIds, 'detail'),
          fetchNotTaughtSessions(selectedBranchId, from, to, closedIds),
          ...billableClosed.map(({ cls }) =>
            String(cls.type ?? '').toUpperCase() === 'CATCHUP'
              ? Promise.resolve([])
              : fetchClassSchedules(selectedBranchId, cls.id),
          ),
        ] as const);
        for (const res of [closedCalRes, closedNotTaughtRes, ...closedSchedRes]) {
          if (
            res.status === 'rejected' &&
            res.reason instanceof ApiError &&
            res.reason.status === 401
          ) {
            throw res.reason;
          }
        }
        closedCalendarFailed =
          closedCalRes.status === 'rejected' || closedNotTaughtRes.status === 'rejected';
        const closedCal = parseMonthlyCalendarAndExclusions({
          calendarDetail: closedCalRes.status === 'fulfilled' ? closedCalRes.value : null,
          notTaughtSessions:
            closedNotTaughtRes.status === 'fulfilled' ? closedNotTaughtRes.value : [],
          cancelledTuitionSessions,
          monthFrom: from,
          monthTo: to,
        });

        // Catch-up classes have no class timetable: read the personal one of each enrollment
        const personalSchedules = new Map<string, ServerClassSchedule[] | null>();
        const listCatchupStays = (studentKey: string, clsKey: string) =>
          listStaysInMonth(historyByStudent[studentKey]?.allJoins, from, to).filter(
            (stay) => stay.classId === clsKey && isUncountedCatchupStay(studentKey, stay),
          );
        await Promise.all(
          billableClosed
            .filter(({ cls }) => String(cls.type ?? '').toUpperCase() === 'CATCHUP')
            .flatMap(({ cls, studentKeys }) =>
              Array.from(studentKeys).flatMap((key) => listCatchupStays(key, String(cls.id))),
            )
            .map(async ({ enrollmentId }) => {
              if (!enrollmentId) return;
              try {
                personalSchedules.set(
                  enrollmentId,
                  await fetchEnrollmentCatchupSchedules(selectedBranchId, enrollmentId),
                );
              } catch (err) {
                if (err instanceof ApiError && err.status === 401) throw err;
                personalSchedules.set(enrollmentId, null);
              }
            }),
        );

        const addExtraSessions = (
          studentKey: string,
          cls: ServerClass,
          kind: ExtraStayKind,
          subjectKey: AccountingSubjectKey,
          sessions: number,
        ) => {
          if (sessions === 0) return;
          const perSub = enrolledStudentClassSessions.get(studentKey) ?? {};
          perSub[subjectKey] = (perSub[subjectKey] ?? 0) + sessions;
          enrolledStudentClassSessions.set(studentKey, perSub);
          const text = `${describeStudent(studentKey, cls.name)} ${sessions} buổi`;
          if (kind === 'closed') closedClassAdded.push(text);
          if (kind === 'other_grade') {
            otherGradeAdded.push(text);
            const grade = normalizeGradeLevel(cls.gradeLevel);
            if (grade) otherGradesTouched.add(grade);
          }
        };

        billableClosed.forEach(({ cls, kind, subjectKey, studentKeys }, idx) => {
          if (!subjectKey) return;
          const clsKey = String(cls.id);
          if (String(cls.type ?? '').toUpperCase() === 'CATCHUP') {
            for (const studentKey of studentKeys) {
              for (const stay of listCatchupStays(studentKey, clsKey)) {
                const schedules = stay.enrollmentId
                  ? personalSchedules.get(stay.enrollmentId)
                  : undefined;
                if (schedules === null) {
                  failedClassNames.add(cls.name);
                  markStudentSubjectFailed(studentKey, subjectKey);
                  continue;
                }
                if (!schedules?.length) {
                  closedClassUnavailable.push(describeStudent(studentKey, cls.name));
                  continue;
                }
                addExtraSessions(
                  studentKey,
                  cls,
                  kind,
                  subjectKey,
                  countSessionsForEnrollmentInMonth({
                    schedules,
                    yearMonth,
                    enrollment: {
                      startsOn: stay.startsOn,
                      endedOn:
                        resolveClassExitEffectiveEndDate({
                          endedOn: stay.endedOn,
                          reason: stay.endReason,
                        }) || null,
                      mathParts: stay.mathParts,
                    },
                    excludedKeys: closedCal.excludedByClass.get(clsKey) ?? null,
                    movedInDates: closedCal.movedInDatesByClass.get(clsKey) ?? null,
                  }),
                );
              }
            }
            return;
          }
          const schedRes = closedSchedRes[idx];
          if (schedRes.status === 'rejected') {
            // 400/403/404 never succeed on retry (e.g. a class of another branch): only warn.
            // Temporary errors keep the previous sessions, like any other class.
            const permanent =
              schedRes.reason instanceof ApiError &&
              [400, 403, 404].includes(schedRes.reason.status);
            if (!permanent) failedClassNames.add(cls.name);
            for (const studentKey of studentKeys) {
              if (permanent) closedClassUnavailable.push(describeStudent(studentKey, cls.name));
              else markStudentSubjectFailed(studentKey, subjectKey);
            }
            return;
          }
          const calendarSessions = closedCal.calendarMainSessionsByClass.get(clsKey) ?? null;
          if (schedRes.value.length === 0 && !calendarSessions?.length) {
            noTimetableClassNames.add(kind === 'closed' ? `${cls.name} (đã đóng)` : cls.name);
          }
          for (const studentKey of studentKeys) {
            const { sessions } = countEarlierStaySessionsInMonth({
              classId: clsKey,
              joins: historyByStudent[studentKey]?.allJoins,
              countedStartIso: '9999-12-31',
              schedules: schedRes.value,
              yearMonth,
              excludedKeys: closedCal.excludedByClass.get(clsKey) ?? null,
              movedInDates: closedCal.movedInDatesByClass.get(clsKey) ?? null,
              fallbackCalendarSessions: calendarSessions,
              includeOpenStays: kind === 'other_grade',
            });
            addExtraSessions(studentKey, cls, kind, subjectKey, sessions);
          }
        });
      }

      // A row without a server id (Excel import, added by hand) may be adopted by the student of the
      // same name; a row of another server student never is.
      const replacedRowKeys: string[] = [];
      const takeRowByName = (normName: string): AccountingLedgerRow | undefined => {
        const row = existingByNormName.get(normName);
        if (!row || branchStudentById.has(row.studentKey) || candidateStudentIds.has(row.studentKey)) {
          return undefined;
        }
        existingByNormName.delete(normName);
        replacedRowKeys.push(row.studentKey);
        return row;
      };

      // Students billed in another grade's ledger leave this one
      const movedToOtherGrade: string[] = [];
      const movedRowsWithMoney: string[] = [];
      for (const [studentKey, home] of awayById) {
        const fullName = (
          branchStudentById.get(studentKey)?.fullName ||
          enrolledNameFallback.get(studentKey) ||
          existingByKey.get(studentKey)?.fullName ||
          ''
        ).trim();
        const row = existingByKey.get(studentKey) ?? takeRowByName(normalizeNameKey(fullName));
        const label = `${fullName || studentKey} (${home.className}, khối ${home.gradeLevel})`;
        movedToOtherGrade.push(label);
        if (!row) continue;
        mergedByKey.delete(row.studentKey);
        if (row.studentKey === studentKey) replacedRowKeys.push(studentKey);
        const debt =
          row.mathOldDebt + row.chemistryOldDebt + row.physicsOldDebt + row.englishOldDebt;
        const money = [
          debt !== 0 ? `nợ cũ ${formatNumberDisplay(debt)}` : '',
          row.paidDate.trim() ? `đã thu ngày ${row.paidDate.trim()}` : '',
        ].filter(Boolean);
        if (money.length > 0) movedRowsWithMoney.push(`${label}: ${money.join(', ')}`);
      }

      for (const studentKey of allTargetStudentIds) {
        if (awayById.has(studentKey)) continue;
        const st = serverStudentsById.get(studentKey);
        const fullName = (st?.fullName || enrolledNameFallback.get(studentKey) || '').trim();
        if (!fullName) continue;

        const key = studentKey;
        const normName = normalizeNameKey(fullName);

        const existingRow = existingByKey.get(key) ?? takeRowByName(normName);
        const savedProfile = profilesMap.get(key) ?? profileByNormName.get(normName);

        if (existingRow && existingRow.studentKey !== key) {
          mergedByKey.delete(existingRow.studentKey);
        }

        const base = existingRow
          ? { ...existingRow, studentKey: key, fullName }
          : createBlankLedgerRow(key, mergedByKey.size + 1, fullName, 'server');

        base.fatherPhone =
          formatPhoneClean(st?.fatherPhone) ||
          base.fatherPhone ||
          savedProfile?.fatherPhone ||
          '';
        base.motherPhone =
          formatPhoneClean(st?.motherPhone) ||
          base.motherPhone ||
          savedProfile?.motherPhone ||
          '';
        const authoritativeAdmissionIso =
          syncedAdmissionByStudent[studentKey] ||
          extractStudentAdmissionDateIso(st, { isFullDetail: false });
        const resolvedJoinRaw =
          authoritativeAdmissionIso ||
          base.joinDate?.trim() ||
          savedProfile?.joinDate ||
          '';
        base.joinDate = formatJoinDateDisplay(resolvedJoinRaw);
        base.note = base.note || savedProfile?.defaultNote || '';

        const classInfo = enrolledStudentClassSessions.get(studentKey);
        const hasAuthoritativeServerData =
          noticeStudentKeys.has(studentKey) ||
          Boolean(classInfo) ||
          enrolledAnyGradeStudentIds.has(studentKey);

        const resolveSubjectValues = (
          subKey: AccountingSubjectKey,
          currentSessions: number,
          currentAmount: number,
          price: number,
        ): { sessions: number; amount: number } => {
          // Timetable could not be loaded: keep what the ledger already had
          if (failedSubjectsByStudent.get(studentKey)?.has(subKey)) {
            return { sessions: currentSessions, amount: currentAmount };
          }
          const fromSchedule = classInfo?.[subKey] ?? 0;
          if (fromSchedule > 0) {
            return {
              sessions: fromSchedule,
              amount: computeSubjectAmount(fromSchedule, price, base.note),
            };
          }
          if (hasAuthoritativeServerData && !failedRosterSubjects.has(subKey)) {
            return { sessions: 0, amount: 0 };
          }
          return { sessions: currentSessions, amount: currentAmount };
        };

        const mathVal = resolveSubjectValues(
          'math',
          base.mathSessions,
          base.mathAmount,
          effectiveConfig.mathPrice,
        );
        const chemVal = resolveSubjectValues(
          'chemistry',
          base.chemistrySessions,
          base.chemistryAmount,
          effectiveConfig.chemistryPrice,
        );
        const physVal = resolveSubjectValues(
          'physics',
          base.physicsSessions,
          base.physicsAmount,
          effectiveConfig.physicsPrice,
        );
        const engVal = resolveSubjectValues(
          'english',
          base.englishSessions,
          base.englishAmount,
          effectiveConfig.englishPrice,
        );

        base.mathSessions = mathVal.sessions;
        base.mathAmount = mathVal.amount;
        base.chemistrySessions = chemVal.sessions;
        base.chemistryAmount = chemVal.amount;
        base.physicsSessions = physVal.sessions;
        base.physicsAmount = physVal.amount;
        base.englishSessions = engVal.sessions;
        base.englishAmount = engVal.amount;

        // Fill old debts from server if not already manually entered
        const serverDebt = debtByStudent.get(studentKey);
        const fallbackPrevBalance = noticePreviousBalanceByStudent.get(studentKey) ?? 0;
        const effectiveDebtTotal = serverDebt ? serverDebt.total : fallbackPrevBalance;

        if (serverDebt) {
          if (base.mathOldDebt === 0 && serverDebt.bySubject.math) {
            base.mathOldDebt = serverDebt.bySubject.math;
          }
          if (base.chemistryOldDebt === 0 && serverDebt.bySubject.chemistry) {
            base.chemistryOldDebt = serverDebt.bySubject.chemistry;
          }
          if (base.physicsOldDebt === 0 && serverDebt.bySubject.physics) {
            base.physicsOldDebt = serverDebt.bySubject.physics;
          }
          if (base.englishOldDebt === 0 && serverDebt.bySubject.english) {
            base.englishOldDebt = serverDebt.bySubject.english;
          }
        }

        const hasSplit = serverDebt
          ? Object.values(serverDebt.bySubject).some((v) => (v ?? 0) !== 0)
          : false;
        const hasAnyDebtNow =
          base.mathOldDebt !== 0 ||
          base.chemistryOldDebt !== 0 ||
          base.physicsOldDebt !== 0 ||
          base.englishOldDebt !== 0;
        if (!hasSplit && !hasAnyDebtNow && effectiveDebtTotal !== 0) {
          if (base.mathSessions > 0) base.mathOldDebt = effectiveDebtTotal;
          else if (base.chemistrySessions > 0) base.chemistryOldDebt = effectiveDebtTotal;
          else if (base.physicsSessions > 0) base.physicsOldDebt = effectiveDebtTotal;
          else if (base.englishSessions > 0) base.englishOldDebt = effectiveDebtTotal;
          else base.mathOldDebt = effectiveDebtTotal;
        }

        // Fill payment voucher info if not yet manually filled
        const voucher = voucherByStudent.get(studentKey);
        if (voucher) {
          if (!base.paidDate && voucher.paidDate) base.paidDate = voucher.paidDate;
          if (!base.collector && voucher.collector) base.collector = voucher.collector;
          if (!base.payer && voucher.payer) base.payer = voucher.payer;
        }

        mergedByKey.set(key, base);
      }

      const finalRows = sortLedgerRowsByName(Array.from(mergedByKey.values()));
      setRows(finalRows);
      const finalKeys = new Set(finalRows.map((r) => r.studentKey));
      setRemovedKeys((prev) =>
        Array.from(new Set([...prev, ...replacedRowKeys])).filter((key) => !finalKeys.has(key)),
      );
      setHasUnsavedChanges(finalRows.length > 0 || replacedRowKeys.length > 0);
      setSyncSummary({
        studentsFromServer: allTargetStudentIds.size - movedToOtherGrade.length,
        classesMatched: gradeClasses.length,
        usedTuitionNotices: noticeStudentKeys.size > 0,
        usedServerDebts: debtByStudent.size > 0 || noticePreviousBalanceByStudent.size > 0,
        serverUnitPriceDetected: detectedPrice,
        overflowSubjects,
      });

      const syncWarnings: string[] = [];
      if (failedClassNames.size > 0) {
        syncWarnings.push(
          `Không tải được đủ TKB / danh sách lớp: ${Array.from(failedClassNames).join(', ')}. Học sinh bị ảnh hưởng giữ nguyên số buổi cũ (chưa có số cũ thì để trống), hãy thử lấy lại.`,
        );
      }
      if (noTimetableClassNames.size > 0) {
        syncWarnings.push(`Lớp chưa có TKB: ${Array.from(noTimetableClassNames).join(', ')}.`);
      }
      if (
        calendarRes.status === 'rejected' ||
        notTaughtRes.status === 'rejected' ||
        closedCalendarFailed ||
        cancelledRes.status === 'rejected'
      ) {
        syncWarnings.push(
          'Không tải được đủ buổi nghỉ dạy / đổi lịch, số buổi dự kiến có thể bị lệch.',
        );
      }
      if (attendedBeforeJoin.length > 0) {
        syncWarnings.push(
          `Có điểm danh trước ngày vào lớp nên số buổi dự kiến có thể bị thiếu, hãy kiểm tra ngày vào lớp trên Việt Bắc: ${summarizeNames(attendedBeforeJoin)}.`,
        );
      }
      if (historyUnavailable.length > 0) {
        syncWarnings.push(
          `Không tải được lịch sử lớp, chưa kiểm tra được các đợt học trước: ${summarizeNames(historyUnavailable)}.`,
        );
      }
      if (timetableGaps.length > 0) {
        syncWarnings.push(
          `TKB đổi giữa tháng nhưng máy chủ không trả đủ lịch cũ, số buổi dự kiến có thể bị thiếu: ${timetableGaps.join('; ')}.`,
        );
      }
      if (closedClassUnavailable.length > 0) {
        syncWarnings.push(
          `Không xem được TKB lớp cũ nên chưa tính các buổi ở đó: ${summarizeNames(closedClassUnavailable)}.`,
        );
      }
      if (catchupWithoutTimetable.length > 0) {
        syncWarnings.push(
          `Chưa có lịch học riêng ở lớp đuổi nên số buổi dự kiến ở đó là 0: ${summarizeNames(catchupWithoutTimetable)}.`,
        );
      }
      if (movedRowsWithMoney.length > 0) {
        syncWarnings.push(
          `Các em được chuyển sang sổ khối khác đang có tiền ghi trong sổ này, hãy chép sang trước khi lưu: ${movedRowsWithMoney.join('; ')}.`,
        );
      }
      if (otherGradeAttendance.failedNames.length > 0) {
        syncWarnings.push(
          `Không tải được điểm danh lớp khối khác nên có thể sót em học hai khối: ${summarizeNames(otherGradeAttendance.failedNames)}.`,
        );
      }
      const unmappedWarning = describeUnmappedClasses(
        [
          ...allGradeClasses.filter((cls) => resolveClassSubject(cls) === null),
          ...Array.from(closedStays.values())
            .filter((c) => c.subjectKey === null)
            .map((c) => c.cls),
        ],
        subjectsById,
      );
      if (unmappedWarning) syncWarnings.push(unmappedWarning);

      // Students in several classes of one subject, now listed in a single class
      const mergedParallel: string[] = [];
      for (const [studentKey, entries] of gradeStays) {
        if (awayById.has(studentKey) || entries.length < 2) continue;
        const home = pickTuitionHomeStay(entries.map((e) => e.stay))!;
        const homeClass = classById.get(home.classId);
        const others = entries.filter(({ stay }) => {
          const cls = classById.get(stay.classId);
          return stay.classId !== home.classId && homeClass && cls && isSameSubjectClass(cls, homeClass);
        });
        if (others.length === 0) continue;
        mergedParallel.push(
          `${enrolledNameFallback.get(studentKey) || studentKey} (${others.map((o) => o.stay.className).join(', ')} → ${home.className})`,
        );
      }

      const slotNamesSummary = SLOT_KEYS.map((k) => effectiveSlots[k].label).join(', ');
      if (allTargetStudentIds.size === 0) {
        const activeGradesList = sortedGrades
          .filter((g) => (studentCounts[g] ?? 0) > 0 || (classCounts[g] ?? 0) > 0)
          .map((g) => `Lớp ${g} (${studentCounts[g] ?? 0} HS)`);
        setErrorMessage(
          activeGradesList.length > 0
            ? `Không tìm thấy học sinh nào thuộc Khối ${gradeLevel} tại cơ sở này. Các khối hiện có dữ liệu: ${activeGradesList.join(', ')}.`
            : `Máy chủ trả về 0 học sinh ở cơ sở này (tổng ${allStudents.length} HS, ${allClasses.length} lớp). Hãy kiểm tra lại quyền truy cập hoặc chọn đúng cơ sở.`,
        );
      } else {
        setStatusMessage(
          `${failedClassNames.size > 0 ? 'Đã đồng bộ một phần:' : 'Đã đồng bộ'} ${allTargetStudentIds.size} học sinh khối ${gradeLevel} từ ${gradeClasses.length}/${allGradeClasses.length} lớp (${slotNamesSummary}).${
            activeClassFilterLabel
              ? ` Đang lọc theo lớp gốc ${activeClassFilterLabel} (các môn phụ tự bổ sung vào bảng).`
              : ''
          }${
            closedClassAdded.length > 0
              ? ` Đã cộng buổi ở lớp cũ đã đóng: ${summarizeNames(closedClassAdded)}.`
              : ''
          }${
            mergedParallel.length > 0
              ? ` Học nhiều lớp cùng môn, đã gộp về một lớp: ${summarizeNames(mergedParallel)}.`
              : ''
          }${
            otherGradeAdded.length > 0
              ? ` Đã cộng buổi ở lớp khối khác: ${summarizeNames(otherGradeAdded)}. Hãy lấy lại và lưu cả sổ khối ${Array.from(otherGradesTouched).join(', ')} để các em không còn ở đó.`
              : ''
          }${
            movedToOtherGrade.length > 0
              ? ` Tính ở sổ khối khác, không nằm trong sổ này: ${summarizeNames(movedToOtherGrade)}.`
              : ''
          }`,
        );
        if (syncWarnings.length > 0) setErrorMessage(syncWarnings.join(' '));
      }
    } catch (err) {
      if (err instanceof ApiError && err.status === 401) return;
      setErrorMessage(
        err instanceof Error
          ? err.message
          : 'Không thể đồng bộ dữ liệu học sinh và lịch học từ máy chủ.',
      );
    } finally {
      setSyncingServer(false);
    }
  };

  // Carry over students + unpaid balances from previous month saved in Firebase
  const handleCarryOverPrevMonth = async () => {
    if (!selectedBranchId || carryingOver) return;
    setCarryingOver(true);
    setErrorMessage(null);
    setStatusMessage(null);

    try {
      const prevMonth = getPreviousYearMonth(yearMonth);
      const prevEntries = await listAccountingLedgerEntries(selectedBranchId, prevMonth, gradeLevel);

      if (prevEntries.length === 0) {
        setErrorMessage(
          `Chưa có sổ kế toán ${formatMonthHeading(prevMonth)} của khối ${gradeLevel} được lưu trên Firebase.`,
        );
        return;
      }

      const existingByKey = new Map<string, AccountingLedgerRow>();
      const existingByNorm = new Map<string, AccountingLedgerRow>();
      for (const r of rows) {
        existingByKey.set(r.studentKey, r);
        existingByNorm.set(normalizeNameKey(r.fullName), r);
      }

      const nextMap = new Map<string, AccountingLedgerRow>();
      for (const r of rows) {
        nextMap.set(r.studentKey, { ...r });
      }

      let carriedDebtCount = 0;
      let addedStudentsCount = 0;
      const billedElsewhere: string[] = [];

      for (const prev of prevEntries) {
        if (otherGradeStudents.scope === ledgerScope && otherGradeStudents.byId.has(prev.studentKey)) {
          billedElsewhere.push(prev.fullName);
          continue;
        }
        const unpaid = !prev.paidDate.trim();
        const match = existingByKey.get(prev.studentKey) ?? existingByNorm.get(normalizeNameKey(prev.fullName));
        const target = match
          ? { ...match }
          : createBlankLedgerRow(prev.studentKey, nextMap.size + 1, prev.fullName, 'firebase');

        if (!match) addedStudentsCount += 1;

        if (!target.fatherPhone && prev.fatherPhone) target.fatherPhone = prev.fatherPhone;
        if (!target.motherPhone && prev.motherPhone) target.motherPhone = prev.motherPhone;
        if (!target.joinDate && prev.joinDate) target.joinDate = prev.joinDate;
        if (!target.note && prev.note) target.note = prev.note;

        if (unpaid) {
          const prevMathTotal = (prev.mathAmount || 0) + (prev.mathOldDebt || 0);
          const prevChemTotal = (prev.chemistryAmount || 0) + (prev.chemistryOldDebt || 0);
          const prevPhysTotal = (prev.physicsAmount || 0) + (prev.physicsOldDebt || 0);
          const prevEngTotal = (prev.englishAmount || 0) + (prev.englishOldDebt || 0);

          if (prevMathTotal !== 0) target.mathOldDebt = prevMathTotal;
          if (prevChemTotal !== 0) target.chemistryOldDebt = prevChemTotal;
          if (prevPhysTotal !== 0) target.physicsOldDebt = prevPhysTotal;
          if (prevEngTotal !== 0) target.englishOldDebt = prevEngTotal;

          if (prevMathTotal + prevChemTotal + prevPhysTotal + prevEngTotal !== 0) {
            carriedDebtCount += 1;
          }
        }

        nextMap.set(target.studentKey, target);
      }

      setRows(sortLedgerRowsByName(Array.from(nextMap.values())));
      setHasUnsavedChanges(true);
      setStatusMessage(
        `Đã tái sử dụng ${prevEntries.length - billedElsewhere.length} học sinh từ ${formatMonthHeading(prevMonth)} (thêm mới ${addedStudentsCount} HS, chuyển nợ cũ ${carriedDebtCount} HS chưa thu).`,
      );
      if (billedElsewhere.length > 0) {
        setErrorMessage(
          `Không đưa vào sổ này vì tháng này tính ở khối khác, hãy kiểm tra nợ cũ của: ${billedElsewhere.join(', ')}.`,
        );
      }
    } catch (err) {
      setErrorMessage(
        err instanceof Error ? err.message : 'Không thể tải dữ liệu tháng trước từ Firebase.',
      );
    } finally {
      setCarryingOver(false);
    }
  };

  // Import students / phones / debts / notes from external Excel file
  const handleExcelFileSelected = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    event.target.value = '';
    if (!file) return;

    setImportingExcel(true);
    setErrorMessage(null);
    setStatusMessage(null);

    try {
      const { rows: imported, subjectLabels: importedLabels } = await importAccountingFromExcel(
        file,
        config,
      );
      if (importedLabels) {
        setSubjectSlots((prev) => ({
          math: { ...prev.math, label: importedLabels.math || prev.math.label },
          chemistry: { ...prev.chemistry, label: importedLabels.chemistry || prev.chemistry.label },
          physics: { ...prev.physics, label: importedLabels.physics || prev.physics.label },
          english: { ...prev.english, label: importedLabels.english || prev.english.label },
        }));
        setLayoutDirty(true);
      }

      const nextMap = new Map<string, AccountingLedgerRow>();
      const keyByNormName = new Map<string, string>();
      for (const r of rows) {
        nextMap.set(r.studentKey, { ...r });
        keyByNormName.set(normalizeNameKey(r.fullName), r.studentKey);
      }

      let updatedCount = 0;
      let addedCount = 0;

      for (const imp of imported) {
        const norm = normalizeNameKey(imp.fullName);
        const existingKey = keyByNormName.get(norm);
        if (existingKey && nextMap.has(existingKey)) {
          const cur = nextMap.get(existingKey)!;
          nextMap.set(existingKey, {
            ...cur,
            fatherPhone: imp.fatherPhone || cur.fatherPhone,
            motherPhone: imp.motherPhone || cur.motherPhone,
            joinDate: imp.joinDate || cur.joinDate || '',
            mathSessions: imp.mathSessions || cur.mathSessions,
            mathAmount: imp.mathAmount || cur.mathAmount,
            mathOldDebt: imp.mathOldDebt || cur.mathOldDebt,
            chemistrySessions: imp.chemistrySessions || cur.chemistrySessions,
            chemistryAmount: imp.chemistryAmount || cur.chemistryAmount,
            chemistryOldDebt: imp.chemistryOldDebt || cur.chemistryOldDebt,
            physicsSessions: imp.physicsSessions || cur.physicsSessions,
            physicsAmount: imp.physicsAmount || cur.physicsAmount,
            physicsOldDebt: imp.physicsOldDebt || cur.physicsOldDebt,
            englishSessions: imp.englishSessions || cur.englishSessions,
            englishAmount: imp.englishAmount || cur.englishAmount,
            englishOldDebt: imp.englishOldDebt || cur.englishOldDebt,
            paidDate: imp.paidDate || cur.paidDate,
            collector: imp.collector || cur.collector,
            payer: imp.payer || cur.payer,
            note: imp.note || cur.note,
          });
          updatedCount += 1;
        } else {
          nextMap.set(imp.studentKey, { ...imp, sortOrder: nextMap.size + 1 });
          keyByNormName.set(norm, imp.studentKey);
          addedCount += 1;
        }
      }

      setRows(Array.from(nextMap.values()).map((r, idx) => ({ ...r, sortOrder: idx + 1 })));
      setHasUnsavedChanges(true);
      setStatusMessage(
        `Đã nhập từ file Excel "${file.name}": thêm mới ${addedCount} HS, cập nhật ${updatedCount} HS. Bấm "Lưu sổ lên Firebase" để lưu tái sử dụng cho các tháng sau.`,
      );
    } catch (err) {
      setErrorMessage(
        err instanceof Error ? err.message : 'Không thể đọc file Excel. Hãy kiểm tra định dạng .xlsx.',
      );
    } finally {
      setImportingExcel(false);
    }
  };

  // Save current branch tuition config + grade subject column mapping to Firebase
  const handleSaveConfig = async () => {
    if (!selectedBranchId || savingConfig) return;
    setSavingConfig(true);
    setErrorMessage(null);
    setStatusMessage(null);
    try {
      const updatedBy = user.fullName || user.username || '';
      const payload: AccountingBranchConfig = {
        ...config,
        branchId: selectedBranchId,
        updatedBy,
      };
      await Promise.all([
        saveAccountingBranchConfig(payload),
        gradeLevel
          ? saveAccountingGradeLayout({
              branchId: selectedBranchId,
              gradeLevel,
              slots: subjectSlots,
              updatedBy,
            })
          : Promise.resolve(),
      ]);
      setConfig(payload);
      setHasSavedLayout(true);
      setLayoutDirty(false);
      setStatusMessage(
        `Đã lưu đơn giá cơ sở và cấu hình 4 cột môn học cho Khối ${gradeLevel} lên Firebase.`,
      );
    } catch (err) {
      setErrorMessage(
        err instanceof Error ? err.message : 'Không thể lưu cài đặt đơn giá & môn học lên Firebase.',
      );
    } finally {
      setSavingConfig(false);
    }
  };

  const handleAutoDetectSubjects = () => {
    const { slots, overflowSubjects } = autoResolveGradeSubjectSlots({
      gradeClasses: selectedGradeClasses,
      subjects: branchSubjects,
      hasSavedLayout: false,
    });
    setSubjectSlots(slots);
    setLayoutDirty(true);
    setHasUnsavedChanges(true);
    const names = SLOT_KEYS.map((k) => slots[k].label).join(', ');
    setStatusMessage(
      `Đã tự nhận diện 4 cột môn của Khối ${gradeLevel}: ${names}.${
        overflowSubjects.length > 0
          ? ` (Các môn khác: ${overflowSubjects.join(', ')})`
          : ''
      } Hãy bấm "Lấy từ máy chủ Việt Bắc" để tính lại số buổi theo môn mới.`,
    );
  };

  const handleUpdateSlotLabel = (slotKey: AccountingSubjectKey, nextLabel: string) => {
    setSubjectSlots((prev) => ({
      ...prev,
      [slotKey]: { ...prev[slotKey], label: nextLabel },
    }));
    setLayoutDirty(true);
    setHasUnsavedChanges(true);
  };

  const handleSelectSlotSubject = (slotKey: AccountingSubjectKey, nextSubjectId: string) => {
    const found = availableSubjectOptions.find((s) => s.id === nextSubjectId);
    setSubjectSlots((prev) => ({
      ...prev,
      [slotKey]: {
        ...prev[slotKey],
        subjectId: nextSubjectId,
        label: found ? found.name : prev[slotKey].label,
      },
    }));
    setLayoutDirty(true);
    setHasUnsavedChanges(true);
  };

  const handleRecalculateAllAmounts = () => {
    setRows((prev) => prev.map((r) => recalculateRowAmounts(r, config)));
    setHasUnsavedChanges(true);
    setStatusMessage('Đã tính lại cột Số tiền cho toàn bộ học sinh theo đơn giá cơ sở hiện tại.');
  };

  // Count actual attended sessions up to current date directly from Việt Bắc monthly attendance registers
  const handleCountAttendedSessions = useCallback(async () => {
    if (!selectedBranchId || countingAttendance) return;
    setCountingAttendance(true);
    setErrorMessage(null);
    setStatusMessage(null);

    try {
      const targetGrade = normalizeGradeLevel(gradeLevel);

      let classesToUse = selectedGradeClasses;
      let subjectsToUse = branchSubjects;
      let activeClasses = branchActiveClasses;
      const shouldLoadPhones = phoneLoadedBranchRef.current !== selectedBranchId;

      if (classesToUse.length === 0 || subjectsToUse.length === 0 || shouldLoadPhones) {
        const [classesRes, subjectsRes, studentsRes] = await Promise.allSettled([
          classesToUse.length === 0
            ? fetchActiveBranchClasses(selectedBranchId)
            : Promise.resolve(branchActiveClasses),
          subjectsToUse.length === 0
            ? fetchSubjects(selectedBranchId)
            : Promise.resolve(subjectsToUse),
          shouldLoadPhones ? fetchStudentsAllPages(selectedBranchId) : Promise.resolve(null),
        ]);
        for (const res of [classesRes, subjectsRes, studentsRes]) {
          if (
            res.status === 'rejected' &&
            res.reason instanceof ApiError &&
            res.reason.status === 401
          ) {
            throw res.reason;
          }
        }
        if (classesToUse.length === 0 && classesRes.status === 'fulfilled') {
          setBranchActiveClasses(classesRes.value);
          activeClasses = classesRes.value;
          classesToUse = classesRes.value.filter(
            (cls) => normalizeGradeLevel(cls.gradeLevel) === targetGrade,
          );
        }
        if (subjectsToUse.length === 0 && subjectsRes.status === 'fulfilled') {
          setBranchSubjects(subjectsRes.value);
          subjectsToUse = subjectsRes.value;
        }
        if (shouldLoadPhones && studentsRes.status === 'fulfilled' && studentsRes.value) {
          const nextPhones = new Map<string, { fatherPhone: string; motherPhone: string }>();
          const studentRecordAdmissions: Record<string, string> = {};
          for (const st of studentsRes.value) {
            const stKey = toIdKey(st.id);
            if (!stKey) continue;
            const fPhone = formatPhoneClean(st.fatherPhone);
            const mPhone = formatPhoneClean(st.motherPhone);
            if (fPhone || mPhone) {
              nextPhones.set(stKey, { fatherPhone: fPhone, motherPhone: mPhone });
            }
            const admIso = extractStudentAdmissionDateIso(st, { isFullDetail: false });
            if (admIso) {
              studentRecordAdmissions[stKey] = admIso;
            }
          }
          setServerPhoneMap(nextPhones);
          if (Object.keys(studentRecordAdmissions).length > 0) {
            setAdmissionDateByStudent((prev) => ({ ...studentRecordAdmissions, ...prev }));
          }
          phoneLoadedBranchRef.current = selectedBranchId;
        }
      }

      if (classesToUse.length === 0) {
        setErrorMessage(`Không tìm thấy lớp nào thuộc Khối ${gradeLevel} để tính buổi đã học.`);
        return;
      }

      const subjectsMap = new Map<string, ServerSubject>();
      for (const s of subjectsToUse) {
        const id = toIdKey(s.id);
        if (id) subjectsMap.set(id, s);
      }

      const { slots: effectiveSlots } = autoResolveGradeSubjectSlots({
        gradeClasses: classesToUse,
        subjects: subjectsToUse,
        existingSlots: subjectSlots,
        hasSavedLayout: hasSavedLayout || layoutDirty,
      });

      const slotsChanged = SLOT_KEYS.some(
        (k) =>
          effectiveSlots[k].label !== subjectSlots[k].label ||
          effectiveSlots[k].subjectId !== subjectSlots[k].subjectId,
      );
      if (slotsChanged) {
        setSubjectSlots(effectiveSlots);
        setLayoutDirty(true);
      }

      const mappedClasses: Array<{ cls: ServerClass; classId: string; subjectKey: AccountingSubjectKey }> = [];
      for (const cls of classesToUse) {
        const clsKey = toIdKey(cls.id);
        if (!clsKey) continue;
        const subjectKey = resolveSubjectToSlot(
          {
            subjectId: cls.subjectId,
            subjectName: cls.subjectName,
            subjectCode: cls.subjectCode,
            className: cls.name,
          },
          effectiveSlots,
          subjectsMap,
          { fallbackToPrimarySlot: true },
        );
        if (subjectKey) {
          mappedClasses.push({ cls, classId: clsKey, subjectKey });
        }
      }

      if (mappedClasses.length === 0) {
        setErrorMessage(
          `Các lớp thuộc Khối ${gradeLevel} chưa khớp với 4 cột môn hiện tại. Hãy kiểm tra lại mục "Môn học & Đơn giá".`,
        );
        return;
      }

      const classResults: Array<{
        classId: string;
        subjectKey: AccountingSubjectKey;
        data: ServerMonthlyAttendanceResponse;
      }> = [];
      const unavailableClassNames: string[] = [];

      const enrollmentsByClass = new Map<string, ServerClassEnrollment[]>();
      const rosterUnavailable: string[] = [];
      const [otherGradeAttendance] = await Promise.all([
        loadOtherGradeAttendance(
          selectedBranchId,
          activeClasses.filter((cls) => normalizeGradeLevel(cls.gradeLevel) !== targetGrade),
          yearMonth,
        ),
        ...mappedClasses.map(async ({ cls, classId, subjectKey }) => {
          const data = await fetchClassMonthlyAttendance(selectedBranchId, cls.id, yearMonth);
          if (data) {
            classResults.push({ classId, subjectKey, data });
          } else {
            unavailableClassNames.push(cls.name);
          }
        }),
        ...classesToUse.map(async (cls) => {
          try {
            enrollmentsByClass.set(
              toIdKey(cls.id) ?? '',
              await fetchClassEnrollments(selectedBranchId, cls.id, 'current'),
            );
          } catch (err) {
            if (err instanceof ApiError && err.status === 401) throw err;
            rosterUnavailable.push(cls.name);
          }
        }),
      ]);

      // Keep class rosters, class-start fallbacks & exit metadata in sync with fetched monthly attendance
      const { from: monthFrom, to: monthTo } = getMonthDateBounds(yearMonth);
      const attendedClassStartUpdates: Record<string, Record<string, string>> = {};
      const attendedStudentIds = new Set<string>();
      for (const item of classResults) {
        for (const st of item.data.students || []) {
          if (!st || !isMonthlyAttendanceStudentInMonth(st, item.data.sessions, monthFrom, monthTo)) {
            continue;
          }
          const stId = toIdKey(st.studentId);
          if (stId) attendedStudentIds.add(stId);
        }
      }

      // Classes of this grade per student: enrolled, or only attended
      const gradeStays = new Map<string, Array<{ stay: TuitionClassStay; isMember: boolean }>>();
      const addGradeStay = (
        stId: string,
        cls: ServerClass,
        stay: { isCurrent: boolean; startsOn: string },
        isMember: boolean,
      ) => {
        gradeStays.set(stId, [
          ...(gradeStays.get(stId) ?? []),
          { stay: buildTuitionClassStay(cls, subjectsMap, stay), isMember },
        ]);
      };
      for (const cls of classesToUse) {
        const clsKey = toIdKey(cls.id) ?? '';
        for (const enr of enrollmentsByClass.get(clsKey) ?? []) {
          const stId = toIdKey(enr?.studentId ?? enr?.student?.id);
          const startsOn = parseJoinDateToIso(enr?.startsOn);
          const endedOn = parseJoinDateToIso(enr?.endedOn);
          if (!stId || startsOn > monthTo || (endedOn && endedOn < monthFrom)) continue;
          attendedStudentIds.add(stId);
          addGradeStay(stId, cls, { isCurrent: !endedOn || endedOn > monthTo, startsOn }, true);
        }
        const data = classResults.find((item) => item.classId === clsKey)?.data;
        for (const st of data?.students ?? []) {
          const stId = toIdKey(st?.studentId);
          if (!stId || !isMonthlyAttendanceStudentInMonth(st, data!.sessions, monthFrom, monthTo)) {
            continue;
          }
          const startsOn = parseJoinDateToIso(st.classJoin?.startsOn);
          addGradeStay(stId, cls, { isCurrent: false, startsOn }, Boolean(startsOn));
        }
      }
      setMathClassRosters((prev) => {
        const next = { ...prev };
        for (const item of classResults) {
          const cur = next[item.classId];
          const idSet = new Set<string>(cur?.studentIds ?? []);
          const nameSet = new Set<string>(cur?.normNames ?? []);
          const nameById: Record<string, string> = { ...cur?.nameById };
          const classStarts: Record<string, string> = {};
          for (const st of item.data.students || []) {
            if (!st || !isMonthlyAttendanceStudentInMonth(st, item.data.sessions, monthFrom, monthTo)) {
              continue;
            }
            const stId = toIdKey(st.studentId);
            if (stId) {
              idSet.add(stId);
              const joinIso = parseJoinDateToIso(st.classJoin?.startsOn);
              if (joinIso) {
                classStarts[stId] = pickLaterIsoDate(classStarts[stId], joinIso);
              }
            }
            const nm = (st.fullName || '').trim();
            if (nm) {
              nameSet.add(normalizeNameKey(nm));
              if (stId) nameById[stId] = normalizeNameKey(nm);
            }
          }
          next[item.classId] = {
            ...cur,
            nameById,
            studentIds: Array.from(idSet),
            normNames: Array.from(nameSet),
          };
          if (Object.keys(classStarts).length > 0) {
            attendedClassStartUpdates[item.classId] = classStarts;
          }
        }
        return next;
      });
      if (Object.keys(attendedClassStartUpdates).length > 0) {
        setClassStartFallbackByClass((prev) => ({ ...prev, ...attendedClassStartUpdates }));
      }

      // Attendance marked in classes closed since then, for these students and their own grade only
      const {
        historyByStudent,
        gradeByStudent = new Map<string, string>(),
        failedIds: failedHistoryIds = [],
      } = await loadStudentAdmissionDetails(selectedBranchId, Array.from(attendedStudentIds), {
        refresh: true,
      });
      const activeClassById = new Map(activeClasses.map((c) => [toIdKey(c.id) ?? '', c]));
      const activeClassIds = new Set(activeClassById.keys());
      const { awayById, otherGradeClassIdsByStudent } = resolveTuitionPlacements({
        studentIds: attendedStudentIds,
        gradeStays,
        otherGradeResults: otherGradeAttendance.results,
        classById: activeClassById,
        subjectsById: subjectsMap,
        historyByStudent,
        gradeByStudent,
        targetGrade,
        monthFrom,
        monthTo,
      });
      setOtherGradeStudents({
        scope: ledgerScope,
        byId: awayById,
        classIdsById: otherGradeClassIdsByStudent,
      });
      const closedClasses = new Map<string, { cls: ServerClass; studentIds: Set<string> }>();
      for (const stId of attendedStudentIds) {
        if (failedHistoryIds.includes(stId) || awayById.has(stId)) continue;
        for (const stay of listClosedClassStays(
          historyByStudent[stId]?.allJoins,
          activeClassIds,
          monthFrom,
          monthTo,
        )) {
          const entry = closedClasses.get(stay.classId!) ?? {
            cls: {
              id: stay.classId!,
              name: stay.className || stay.classId!,
              subjectId: stay.subjectId,
              subjectName: stay.subjectName,
            },
            studentIds: new Set<string>(),
          };
          entry.studentIds.add(stId);
          closedClasses.set(stay.classId!, entry);
        }
      }
      const unmappedClosedClasses: ServerClass[] = [];
      // Students billed in another grade's ledger are left out here and counted there
      const allResults = classResults.map((item) => ({
        ...item,
        data: {
          ...item.data,
          students: item.data.students.filter((st) => !awayById.has(toIdKey(st?.studentId) ?? '')),
        },
      }));
      // ...and sessions attended in another grade's class are added to the students billed here
      const unmappedOtherGradeClasses: ServerClass[] = [];
      for (const { cls, data } of otherGradeAttendance.results) {
        const classId = toIdKey(cls.id) ?? '';
        const students = data.students.filter((st) =>
          otherGradeClassIdsByStudent.get(toIdKey(st?.studentId) ?? '')?.has(classId),
        );
        if (students.length === 0) continue;
        const subjectKey = resolveSubjectToSlot(
          {
            subjectId: cls.subjectId,
            subjectName: cls.subjectName,
            subjectCode: cls.subjectCode,
            className: cls.name,
          },
          effectiveSlots,
          subjectsMap,
          { fallbackToPrimarySlot: true },
        );
        if (!subjectKey) {
          unmappedOtherGradeClasses.push(cls);
          continue;
        }
        const markedSessionIds = new Set(
          students.flatMap((st) => (st.attendances ?? []).map((m) => toIdKey(m?.sessionId))),
        );
        allResults.push({
          classId,
          subjectKey,
          data: {
            sessions: data.sessions.filter((sess) => markedSessionIds.has(toIdKey(sess?.id))),
            students: students.map((st) => ({ ...st, classJoin: null, classExit: null })),
          },
        });
      }
      await Promise.all(
        Array.from(closedClasses, async ([classId, { cls, studentIds }]) => {
          const subjectKey = resolveSubjectToSlot(
            { subjectId: cls.subjectId, subjectName: cls.subjectName, className: cls.name },
            effectiveSlots,
            subjectsMap,
            { fallbackToPrimarySlot: true },
          );
          if (!subjectKey) {
            unmappedClosedClasses.push(cls);
            return;
          }
          const data = await fetchClassMonthlyAttendance(selectedBranchId, cls.id, yearMonth);
          if (!data) {
            unavailableClassNames.push(cls.name);
            return;
          }
          allResults.push({
            classId,
            subjectKey,
            data: {
              sessions: data.sessions,
              // Join/exit dates of the old class must not replace those of the current class
              students: data.students
                .filter((st) => studentIds.has(toIdKey(st?.studentId) ?? ''))
                .map((st) => ({ ...st, classJoin: null, classExit: null })),
            },
          });
        }),
      );

      const cutoff = attendanceCutoffDate || getTodayVietnamDate();
      const snapshotPreview = aggregateMonthlyAttendanceToDate({
        yearMonth,
        gradeLevel,
        cutoffDate: cutoff,
        classResults: allResults,
      });

      setRawAttendanceCache({
        branchId: selectedBranchId,
        yearMonth,
        gradeLevel,
        classResults: allResults,
      });

      // Hydrate true admission dates (`firstStartedOn`) & transfer history for the remaining students
      const allAttIds = Object.keys(snapshotPreview.byStudentId);
      if (allAttIds.length > 0) {
        void loadStudentAdmissionDetails(selectedBranchId, allAttIds).catch(() => {});
      }

      const totalStudentsFound = Object.keys(snapshotPreview.byStudentId).length;
      setStatusMessage(
        `Đã tổng hợp điểm danh và tính học phí đến ${formatDisplayDate(cutoff)} từ ${allResults.length} lớp (${snapshotPreview.sessionsCounted} buổi, ${totalStudentsFound} học sinh).${
          awayById.size > 0
            ? ` Tính ở sổ khối khác: ${summarizeNames(
                Array.from(awayById, ([stId, home]) => {
                  const name = otherGradeAttendance.results
                    .concat(classResults.map((c) => ({ cls: activeClassById.get(c.classId)!, data: c.data })))
                    .flatMap((c) => c.data.students)
                    .find((st) => toIdKey(st?.studentId) === stId)?.fullName;
                  return `${name || stId} (${home.className}, khối ${home.gradeLevel})`;
                }),
              )}.`
            : ''
        }`,
      );

      const mappedClassIds = new Set(mappedClasses.map((m) => m.classId));
      const attendedWarnings = [
        unavailableClassNames.length > 0
          ? `Không tải được điểm danh lớp: ${unavailableClassNames.join(', ')}, chưa tính các lớp này.`
          : '',
        describeUnmappedClasses(
          [
            ...classesToUse.filter((cls) => !mappedClassIds.has(toIdKey(cls.id) ?? '')),
            ...unmappedClosedClasses,
            ...unmappedOtherGradeClasses,
          ],
          subjectsMap,
        ),
        rosterUnavailable.length > 0 || otherGradeAttendance.failedNames.length > 0
          ? `Không tải được danh sách một số lớp nên có thể sót em học nhiều lớp: ${summarizeNames([...rosterUnavailable, ...otherGradeAttendance.failedNames])}.`
          : '',
      ].filter(Boolean);
      if (attendedWarnings.length > 0) setErrorMessage(attendedWarnings.join(' '));
    } catch (err) {
      if (err instanceof ApiError && err.status === 401) return;
      setErrorMessage(
        err instanceof Error
          ? err.message
          : 'Không thể tải dữ liệu điểm danh từ máy chủ Việt Bắc.',
      );
    } finally {
      setCountingAttendance(false);
    }
  }, [
    selectedBranchId,
    countingAttendance,
    gradeLevel,
    selectedGradeClasses,
    branchSubjects,
    branchActiveClasses,
    subjectSlots,
    hasSavedLayout,
    layoutDirty,
    yearMonth,
    ledgerScope,
    attendanceCutoffDate,
    loadStudentAdmissionDetails,
  ]);

  // Automatically load attendance & calculate tuition when switching to the Attended Billing task
  useEffect(() => {
    if (accountingTask !== 'attended_billing') return;
    if (!selectedBranchId || gradesLoading || countingAttendance || attendanceSnapshot) return;
    if (selectedGradeClasses.length === 0) return;

    const scopeKey = `${selectedBranchId}_${yearMonth}_${gradeLevel}`;
    if (autoFetchedAttendanceKeyRef.current === scopeKey) return;
    autoFetchedAttendanceKeyRef.current = scopeKey;
    void handleCountAttendedSessions();
  }, [
    accountingTask,
    selectedBranchId,
    gradesLoading,
    countingAttendance,
    attendanceSnapshot,
    selectedGradeClasses.length,
    yearMonth,
    gradeLevel,
    handleCountAttendedSessions,
  ]);

  // Save full monthly ledger + grade subject layout + reusable student profiles to Firebase
  const handleSaveLedger = async () => {
    if (!selectedBranchId || savingLedger) return;
    setSavingLedger(true);
    setErrorMessage(null);
    setStatusMessage(null);

    try {
      const updatedBy = user.fullName || user.username || '';
      const rowsToSave = rows.map((row) => {
        const resolvedJoin = resolveRowJoinDate(row);
        return resolvedJoin && resolvedJoin !== (row.joinDate ?? '')
          ? { ...row, joinDate: resolvedJoin }
          : row;
      });
      const [result] = await Promise.all([
        saveAccountingLedgerToFirebase({
          branchId: selectedBranchId,
          yearMonth,
          gradeLevel,
          rows: rowsToSave,
          removedStudentKeys: removedKeys,
          existingProfileMap: profilesMap,
          alsoSaveProfiles: true,
        }),
        saveAccountingGradeLayout({
          branchId: selectedBranchId,
          gradeLevel,
          slots: subjectSlots,
          updatedBy,
        }),
      ]);

      const refreshedProfiles = await listAccountingStudentProfiles(selectedBranchId);
      const nextMap = new Map<string, AccountingStudentProfile>();
      for (const p of refreshedProfiles) {
        nextMap.set(p.studentKey, p);
      }
      setProfilesMap(nextMap);
      setRows(rowsToSave.map((r) => ({ ...r, persistedInDb: true })));
      setRemovedKeys([]);
      setHasSavedLayout(true);
      setLayoutDirty(false);
      setHasUnsavedChanges(false);
      setStatusMessage(
        `Đã lưu sổ ${formatMonthHeading(yearMonth)} (Khối ${gradeLevel}) lên Firebase: ${result.savedEntries} học sinh${result.savedProfiles > 0 ? `, cập nhật ${result.savedProfiles} hồ sơ SĐT/ghi chú tái sử dụng` : ''}.`,
      );
    } catch (err) {
      setErrorMessage(
        err instanceof Error ? err.message : 'Không thể lưu sổ kế toán lên Firebase.',
      );
    } finally {
      setSavingLedger(false);
    }
  };

  const handleAddStudentRow = () => {
    const uniqueKey = buildImportedStudentKey(`hoc_sinh_${Date.now()}`, rows.length + 1);
    const newRow = createBlankLedgerRow(uniqueKey, rows.length + 1, 'Học sinh mới', 'manual');
    setRows((prev) => [...prev, newRow]);
    if (selectedMathClassId !== 'all' && selectedMathClassId !== '__non_math__') {
      setMathClassRosters((prev) => {
        const cur = prev[selectedMathClassId] ?? { studentIds: [], normNames: [] };
        return {
          ...prev,
          [selectedMathClassId]: {
            ...cur,
            studentIds: [...cur.studentIds, uniqueKey],
            normNames: cur.normNames,
          },
        };
      });
    }
    setHasUnsavedChanges(true);
  };

  const handleDeleteRow = (studentKey: string) => {
    setRows((prev) =>
      prev
        .filter((r) => r.studentKey !== studentKey)
        .map((r, idx) => ({ ...r, sortOrder: idx + 1 })),
    );
    setRemovedKeys((prev) => (prev.includes(studentKey) ? prev : [...prev, studentKey]));
    setHasUnsavedChanges(true);
  };

  const updateRow = (
    studentKey: string,
    updater: (row: AccountingLedgerRow) => AccountingLedgerRow,
  ) => {
    setRows((prev) =>
      prev.map((row) => (row.studentKey === studentKey ? updater(row) : row)),
    );
    setHasUnsavedChanges(true);
  };

  const handleSessionInputChange = (
    studentKey: string,
    subject: AccountingSubjectKey,
    rawVal: string,
  ) => {
    const parsed = rawVal.trim() === '' ? 0 : Math.max(0, Math.min(100, Number(rawVal) || 0));
    const price =
      subject === 'math'
        ? config.mathPrice
        : subject === 'chemistry'
          ? config.chemistryPrice
          : subject === 'physics'
            ? config.physicsPrice
            : config.englishPrice;

    updateRow(studentKey, (row) => {
      const autoAmount = computeSubjectAmount(parsed, price, row.note);
      if (subject === 'math') return { ...row, mathSessions: parsed, mathAmount: autoAmount };
      if (subject === 'chemistry') {
        return { ...row, chemistrySessions: parsed, chemistryAmount: autoAmount };
      }
      if (subject === 'physics') {
        return { ...row, physicsSessions: parsed, physicsAmount: autoAmount };
      }
      return { ...row, englishSessions: parsed, englishAmount: autoAmount };
    });
  };

  const handleNumericFieldChange = (
    studentKey: string,
    field:
      | 'mathAmount'
      | 'mathOldDebt'
      | 'chemistryAmount'
      | 'chemistryOldDebt'
      | 'physicsAmount'
      | 'physicsOldDebt'
      | 'englishAmount'
      | 'englishOldDebt',
    rawVal: string,
  ) => {
    const parsed = rawVal.trim() === '' ? 0 : Number(rawVal);
    if (!Number.isFinite(parsed)) return;
    updateRow(studentKey, (row) => ({ ...row, [field]: parsed }));
  };

  const handleNoteChange = (studentKey: string, nextNote: string) => {
    updateRow(studentKey, (row) => {
      const updated = { ...row, note: nextNote };
      return recalculateRowAmounts(updated, config);
    });
  };

  const handleQuickMarkPaid = (studentKey: string) => {
    const todayDisplay = formatDisplayDate(getTodayVietnamDate());
    const collectorName = user.fullName || user.username || '';
    updateRow(studentKey, (row) => ({
      ...row,
      paidDate: row.paidDate || todayDisplay,
      collector: row.collector || collectorName,
    }));
  };

  const handleSortByName = () => {
    setLedgerSortMode('name_asc');
    setRows((prev) => sortLedgerRowsByName(prev));
    setHasUnsavedChanges(true);
  };

  const handleToggleSortNewestJoin = () => {
    setLedgerSortMode((prev) => (prev === 'join_newest' ? 'class' : 'join_newest'));
  };

  const handleDirectExportExcel = async () => {
    if (!exportPayload) return;
    setErrorMessage(null);
    setStatusMessage(null);
    try {
      const filename = await exportAccountingToExcel(exportPayload);
      setStatusMessage(`Đã xuất file Excel kế toán: ${filename}`);
    } catch (err) {
      setErrorMessage(
        err instanceof Error ? err.message : 'Xuất file Excel kế toán thất bại.',
      );
    }
  };

  // Filtered view for display (scoped to selected class & active sort first, then payment & search)
  const visibleRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return sortedClassScopedRows.filter((row) => {
      const hasDebt =
        row.mathOldDebt !== 0 ||
        row.chemistryOldDebt !== 0 ||
        row.physicsOldDebt !== 0 ||
        row.englishOldDebt !== 0;
      const isPaid = Boolean(row.paidDate.trim());
      const missingPhone = !row.fatherPhone.trim() && !row.motherPhone.trim();
      const rowJoinDate = row.joinDate ?? '';
      const isNewThisMonth = isJoinedInYearMonth(rowJoinDate, yearMonth);

      if (paymentFilter === 'unpaid' && isPaid) return false;
      if (paymentFilter === 'paid' && !isPaid) return false;
      if (paymentFilter === 'has_debt' && !hasDebt) return false;
      if (paymentFilter === 'missing_phone' && !missingPhone) return false;
      if (paymentFilter === 'new_this_month' && !isNewThisMonth) return false;

      if (q) {
        const hay = `${row.fullName} ${row.fatherPhone} ${row.motherPhone} ${rowJoinDate} ${row.note} ${row.collector} ${row.payer}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [sortedClassScopedRows, searchQuery, paymentFilter, yearMonth]);

  const totals = useMemo(() => {
    let totalDue = 0;
    let totalCollected = 0;
    let totalOldDebt = 0;
    let paidCount = 0;

    for (const row of classScopedRows) {
      const rowTotal = getRowDisplayTotal(row);
      const rowDebt =
        (row.mathOldDebt || 0) +
        (row.chemistryOldDebt || 0) +
        (row.physicsOldDebt || 0) +
        (row.englishOldDebt || 0);
      totalDue += rowTotal;
      totalOldDebt += rowDebt;
      if (row.paidDate.trim()) {
        totalCollected += rowTotal;
        paidCount += 1;
      }
    }

    return {
      totalDue,
      totalCollected,
      remaining: totalDue - totalCollected,
      totalOldDebt,
      paidCount,
    };
  }, [classScopedRows]);

  const monthHeading = formatMonthHeading(yearMonth);

  return (
    <div className="flex-1 flex flex-col gap-4 min-w-0">
      {/* Control Header */}
      <div className="bg-white border border-slate-200 rounded-xl p-5 flex flex-col gap-4">
        {/* Accounting Task Mode Switcher */}
        <div className="flex flex-wrap items-center justify-between gap-3 pb-3 border-b border-slate-100">
          <div
            role="tablist"
            aria-label="Chọn tác vụ kế toán"
            className="inline-flex items-center gap-1 p-1 bg-slate-100 rounded-lg"
          >
            <button
              type="button"
              role="tab"
              aria-selected={accountingTask === 'schedule_ledger'}
              onClick={() => setAccountingTask('schedule_ledger')}
              className={`h-8 inline-flex items-center gap-1.5 px-3 rounded-md text-xs font-semibold transition-colors whitespace-nowrap shrink-0 ${
                accountingTask === 'schedule_ledger'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <CalendarDays className="w-3.5 h-3.5" aria-hidden="true" />
              Sổ theo lịch tháng (TKB)
            </button>
            <button
              type="button"
              role="tab"
              aria-selected={accountingTask === 'attended_billing'}
              onClick={() => setAccountingTask('attended_billing')}
              className={`h-8 inline-flex items-center gap-1.5 px-3 rounded-md text-xs font-semibold transition-colors whitespace-nowrap shrink-0 ${
                accountingTask === 'attended_billing'
                  ? 'bg-white text-teal-800 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <Calculator className="w-3.5 h-3.5" aria-hidden="true" />
              Tính tiền theo buổi đã học
            </button>
          </div>

          <p className="text-xs text-slate-500">
            {accountingTask === 'schedule_ledger'
              ? 'Lập sổ học phí cả tháng dựa trên thời khóa biểu của các lớp và lưu trữ lên Firebase.'
              : 'Đếm số buổi thực tế học sinh đã đi học từ điểm danh máy chủ đến ngày chọn và tính học phí tương ứng.'}
          </p>
        </div>

        <div className="flex flex-wrap items-end justify-between gap-4">
          <div className="flex flex-wrap items-end gap-3">
            {/* Branch selector */}
            <div className="min-w-[200px]">
              <label
                htmlFor="acc-branch"
                className="block text-xs font-semibold text-slate-600 mb-1"
              >
                Cơ sở
              </label>
              <select
                id="acc-branch"
                value={selectedBranchId}
                onChange={(e) => onBranchChange(e.target.value)}
                disabled={branchesLoading}
                className="w-full h-9 rounded-lg border border-slate-300 bg-white px-2.5 text-sm font-medium text-slate-900 focus:outline-none focus:ring-2 focus:ring-teal-600"
              >
                <option value="">-- Chọn cơ sở --</option>
                {branches.map((b) => (
                  <option key={b.id} value={b.id}>
                    {b.name}
                  </option>
                ))}
              </select>
            </div>

            {/* Month selector */}
            <div>
              <label
                htmlFor="acc-month"
                className="block text-xs font-semibold text-slate-600 mb-1"
              >
                Tháng kế toán
              </label>
              <input
                id="acc-month"
                type="month"
                value={yearMonth}
                onChange={(e) => setYearMonth(e.target.value)}
                className="h-9 rounded-lg border border-slate-300 bg-white px-2.5 text-sm font-mono-tabular text-slate-900 focus:outline-none focus:ring-2 focus:ring-teal-600"
              />
            </div>

            {/* Grade selector — strictly derived from branch's active classes */}
            <div>
              <label
                htmlFor="acc-grade"
                className="block text-xs font-semibold text-slate-600 mb-1"
              >
                Khối lớp {gradesLoading ? '(đang tải lớp...)' : ''}
              </label>
              <select
                id="acc-grade"
                value={gradeLevel}
                onChange={(e) => setGradeLevel(e.target.value)}
                disabled={gradesLoading}
                className="h-9 rounded-lg border border-slate-300 bg-white px-3 text-sm font-semibold text-slate-900 focus:outline-none focus:ring-2 focus:ring-teal-600 disabled:opacity-60"
              >
                {gradeOptions.map((g) => {
                  const cls = gradeClassCounts[g] ?? 0;
                  const hs = gradeStudentCounts[g] ?? 0;
                  const parts: string[] = [];
                  if (cls > 0) parts.push(`${cls} lớp`);
                  if (hs > 0) parts.push(`${hs} HS`);
                  return (
                    <option key={g} value={g}>
                      {parts.length > 0 ? `Khối ${g} (${parts.join(' · ')})` : `Khối ${g}`}
                    </option>
                  );
                })}
              </select>
            </div>

            {/* Root class filter — Toán & Kỹ năng sống as root; other classes only shown separately for standalone students */}
            <div className="min-w-[220px]">
              <label
                htmlFor="acc-math-class"
                className="block text-xs font-semibold text-slate-600 mb-1"
              >
                {rootAnchorGroupLabel} {loadingMathRosters ? '(đang tải...)' : ''}
              </label>
              <select
                id="acc-math-class"
                value={selectedMathClassId}
                onChange={(e) => setSelectedMathClassId(e.target.value)}
                disabled={!selectedBranchId || gradesLoading}
                title={
                  hasAnchorRootMode
                    ? 'Toán và Kỹ năng sống là lớp gốc (gộp tất cả môn khác vào cùng bảng); các lớp môn khác chỉ tách riêng cho học sinh không học Toán/KNS'
                    : 'Chọn lớp cụ thể để lọc danh sách học sinh trong khối'
                }
                className={`w-full h-9 rounded-lg border px-2.5 text-sm font-semibold focus:outline-none focus:ring-2 focus:ring-teal-600 disabled:opacity-60 ${
                  selectedMathClassId !== 'all'
                    ? 'border-teal-600 bg-teal-50/70 text-teal-900'
                    : 'border-slate-300 bg-white text-slate-900'
                }`}
              >
                <option value="all">
                  {rows.length > 0
                    ? `Tất cả Khối ${gradeLevel} (${rows.length} HS)`
                    : `Tất cả Khối ${gradeLevel}`}
                </option>
                {rootClassesForGrade.map((cls) => {
                  const clsKey = toIdKey(cls.id) || '';
                  const cnt = mathClassRowCounts[clsKey] ?? 0;
                  return (
                    <option key={clsKey} value={clsKey}>
                      {cls.name} ({cnt} HS)
                    </option>
                  );
                })}
                {hasAnchorRootMode && standaloneSupplementaryClasses.length > 0 && (
                  <optgroup label="Lớp riêng (HS không học Toán / KNS)">
                    {standaloneSupplementaryClasses.map((cls) => {
                      const clsKey = toIdKey(cls.id) || '';
                      const cnt = mathClassRowCounts[clsKey] ?? 0;
                      return (
                        <option key={clsKey} value={clsKey}>
                          {cls.name}
                          {cls.subjectName ? ` · ${cls.subjectName}` : ''} ({cnt} HS riêng)
                        </option>
                      );
                    })}
                  </optgroup>
                )}
                {hasAnchorRootMode &&
                  (nonMathRowCount > 0 || selectedMathClassId === '__non_math__') && (
                    <option value="__non_math__">
                      Tất cả HS không học Toán / KNS ({nonMathRowCount} HS)
                    </option>
                  )}
              </select>
            </div>

            {/* Price & Subject column settings toggle */}
            <button
              type="button"
              onClick={() => setShowPricePanel((prev) => !prev)}
              disabled={!selectedBranchId}
              className={`h-9 inline-flex items-center gap-1.5 rounded-lg border px-3 text-xs font-semibold transition-colors whitespace-nowrap ${
                showPricePanel
                  ? 'border-teal-600 bg-teal-50 text-teal-800'
                  : 'border-slate-300 bg-white text-slate-700 hover:bg-slate-50'
              } disabled:opacity-50`}
            >
              <Settings2 className="w-3.5 h-3.5" aria-hidden="true" />
              Môn học & Đơn giá ({config.defaultUnitPrice}k/buổi)
            </button>
          </div>

          {/* Primary actions for Monthly Schedule Ledger */}
          {accountingTask === 'schedule_ledger' && (
            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={() => void handleSyncFromServer()}
                disabled={!selectedBranchId || syncingServer}
                title="Trích xuất danh sách học sinh, SĐT Bố/Mẹ, môn học, số buổi theo lịch tháng và công nợ từ máy chủ Việt Bắc"
                className="h-9 inline-flex items-center gap-1.5 rounded-lg border border-teal-600 bg-teal-50 px-3 text-xs font-semibold text-teal-800 hover:bg-teal-100 transition-colors disabled:opacity-50 whitespace-nowrap"
              >
                <CloudDownload className="w-3.5 h-3.5" aria-hidden="true" />
                {syncingServer ? 'Đang lấy dữ liệu...' : 'Lấy từ máy chủ Việt Bắc'}
              </button>

              <button
                type="button"
                onClick={() => void handleCarryOverPrevMonth()}
                disabled={!selectedBranchId || carryingOver}
                title="Tải lại danh sách học sinh, SĐT, ghi chú và tự chuyển học phí chưa đóng tháng trước sang Nợ cũ"
                className="h-9 inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 text-xs font-semibold text-slate-700 hover:bg-slate-50 transition-colors disabled:opacity-50 whitespace-nowrap"
              >
                <History className="w-3.5 h-3.5" aria-hidden="true" />
                {carryingOver ? 'Đang chuyển...' : 'Chuyển nợ tháng trước'}
              </button>

              <input
                ref={fileInputRef}
                type="file"
                accept=".xlsx"
                onChange={(e) => void handleExcelFileSelected(e)}
                className="hidden"
              />
              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                disabled={!selectedBranchId || importingExcel}
                title="Nhập danh sách học sinh, SĐT Bố/Mẹ, nợ cũ hoặc sổ kế toán từ file Excel (.xlsx) bên ngoài"
                className="h-9 inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 text-xs font-semibold text-slate-700 hover:bg-slate-50 transition-colors disabled:opacity-50 whitespace-nowrap"
              >
                <Upload className="w-3.5 h-3.5" aria-hidden="true" />
                {importingExcel ? 'Đang nhập...' : 'Nhập Excel'}
              </button>

              <button
                type="button"
                onClick={() => void handleSaveLedger()}
                disabled={
                  !selectedBranchId || savingLedger || (rows.length === 0 && removedKeys.length === 0)
                }
                className={`h-9 inline-flex items-center gap-1.5 rounded-lg px-3.5 text-xs font-semibold transition-colors whitespace-nowrap disabled:opacity-50 ${
                  hasUnsavedChanges
                    ? 'bg-amber-600 text-white hover:bg-amber-700'
                    : 'bg-slate-900 text-white hover:bg-slate-800'
                }`}
              >
                <Save className="w-3.5 h-3.5" aria-hidden="true" />
                {savingLedger
                  ? 'Đang lưu...'
                  : hasUnsavedChanges
                    ? 'Lưu sổ lên Firebase*'
                    : 'Lưu sổ lên Firebase'}
              </button>

              <button
                type="button"
                onClick={() => {
                  if (onRequestExport) {
                    onRequestExport();
                  } else {
                    void handleDirectExportExcel();
                  }
                }}
                disabled={!exportPayload || exporting}
                className="h-9 inline-flex items-center gap-1.5 rounded-lg bg-teal-700 px-3.5 text-xs font-semibold text-white hover:bg-teal-800 transition-colors disabled:bg-slate-200 disabled:text-slate-500 whitespace-nowrap"
              >
                <Download className="w-3.5 h-3.5" aria-hidden="true" />
                {exporting ? 'Đang tạo Excel...' : 'Xuất Excel kế toán'}
              </button>
            </div>
          )}
        </div>

        {/* Active classes of selected grade: Toán / Kỹ năng sống as root + separate non-root classes only for standalone students */}
        {selectedBranchId && (classesLoadError || selectedGradeClasses.length > 0) && (
          <div className="pt-3 border-t border-slate-100 flex flex-col gap-2 text-xs">
            {classesLoadError ? (
              <span className="text-red-700 font-medium">{classesLoadError}</span>
            ) : (
              <>
                {rootClassesForGrade.length > 0 && (
                  <div className="flex flex-wrap items-center gap-x-1.5 gap-y-1.5">
                    <span className="font-semibold text-slate-600 whitespace-nowrap mr-0.5">
                      {hasAnchorRootMode
                        ? `${rootAnchorGroupLabel} (${rootClassesForGrade.length}):`
                        : `Danh sách lớp Khối ${gradeLevel} (${rootClassesForGrade.length}):`}
                    </span>
                    <button
                      type="button"
                      onClick={() => setSelectedMathClassId('all')}
                      className={`inline-flex items-center gap-1 rounded border px-2 py-0.5 text-[11px] font-semibold transition-colors ${
                        selectedMathClassId === 'all'
                          ? 'border-teal-700 bg-teal-700 text-white'
                          : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                      }`}
                    >
                      Tất cả Khối {gradeLevel}
                    </button>
                    {rootClassesForGrade.map((cls) => {
                      const clsKey = toIdKey(cls.id) || '';
                      const isSelected = selectedMathClassId === clsKey;
                      const cnt = mathClassRowCounts[clsKey] ?? 0;
                      return (
                        <button
                          key={clsKey}
                          type="button"
                          onClick={() =>
                            setSelectedMathClassId((prev) => (prev === clsKey ? 'all' : clsKey))
                          }
                          title={`Lọc danh sách gốc theo lớp ${cls.name} (tự động gộp tất cả các môn khác của học sinh vào cùng bảng)`}
                          className={`inline-flex items-center gap-1 rounded border px-2 py-0.5 text-[11px] font-medium transition-colors ${
                            isSelected
                              ? 'border-teal-700 bg-teal-700 text-white'
                              : cls.type === 'CATCHUP'
                                ? 'border-amber-200 bg-amber-50 text-amber-900 hover:bg-amber-100'
                                : 'border-teal-200 bg-teal-50/70 text-teal-900 hover:bg-teal-100'
                          }`}
                        >
                          <span>{cls.name}</span>
                          {((hasMathInRoot && hasKnsInRoot) || !hasAnchorRootMode) && cls.subjectName && (
                            <span className={isSelected ? 'text-teal-100' : 'text-slate-500'}>
                              · {cls.subjectName}
                            </span>
                          )}
                          <span
                            className={`font-mono-tabular ${
                              isSelected ? 'text-teal-100' : 'text-teal-700'
                            }`}
                          >
                            ({cnt} HS)
                          </span>
                        </button>
                      );
                    })}
                    {hasAnchorRootMode && nonMathRowCount > 0 && (
                      <button
                        type="button"
                        onClick={() =>
                          setSelectedMathClassId((prev) =>
                            prev === '__non_math__' ? 'all' : '__non_math__',
                          )
                        }
                        title="Xem toàn bộ học sinh chỉ học các môn khác (không học Toán và không học Kỹ năng sống)"
                        className={`inline-flex items-center gap-1 rounded border px-2 py-0.5 text-[11px] font-medium transition-colors ${
                          selectedMathClassId === '__non_math__'
                            ? 'border-slate-800 bg-slate-800 text-white'
                            : 'border-slate-200 bg-slate-50 text-slate-600 hover:bg-slate-100'
                        }`}
                      >
                        Ngoài Toán/KNS ({nonMathRowCount} HS)
                      </button>
                    )}
                  </div>
                )}

                {standaloneSupplementaryClasses.length > 0 && (
                  <div className="flex flex-wrap items-center gap-x-1.5 gap-y-1">
                    <span className="font-semibold text-slate-500 whitespace-nowrap mr-0.5">
                      Lớp riêng (HS không học Toán/KNS):
                    </span>
                    {standaloneSupplementaryClasses.map((cls) => {
                      const clsKey = toIdKey(cls.id) || '';
                      const isSelected = selectedMathClassId === clsKey;
                      const cnt = mathClassRowCounts[clsKey] ?? 0;
                      return (
                        <button
                          key={clsKey}
                          type="button"
                          onClick={() =>
                            setSelectedMathClassId((prev) => (prev === clsKey ? 'all' : clsKey))
                          }
                          title={`Chỉ hiển thị ${cnt} học sinh của lớp ${cls.name} không học lớp Toán hoặc Kỹ năng sống nào (HS học kèm Toán/KNS đã gộp vào lớp gốc)`}
                          className={`inline-flex items-center gap-1 rounded border px-2 py-0.5 text-[11px] font-medium transition-colors ${
                            isSelected
                              ? 'border-slate-800 bg-slate-800 text-white'
                              : cls.type === 'CATCHUP'
                                ? 'border-amber-200 bg-amber-50 text-amber-800 hover:bg-amber-100'
                                : 'border-slate-200 bg-slate-50 text-slate-700 hover:bg-slate-100'
                          }`}
                        >
                          <span>{cls.name}</span>
                          {cls.subjectName && (
                            <span className={isSelected ? 'text-slate-300' : 'text-slate-400'}>
                              · {cls.subjectName}
                            </span>
                          )}
                          <span
                            className={`font-mono-tabular ${
                              isSelected ? 'text-slate-200' : 'text-slate-500'
                            }`}
                          >
                            ({cnt} HS riêng)
                          </span>
                        </button>
                      );
                    })}
                  </div>
                )}

                {parallelStudentNotes.mergedIn.length > 0 && (
                  <div className="text-[11px] text-slate-600 leading-snug">
                    <span className="font-medium text-slate-700">
                      Đã gộp buổi từ lớp khác cùng môn ({parallelStudentNotes.mergedIn.length}):
                    </span>{' '}
                    {summarizeNames(parallelStudentNotes.mergedIn)}
                  </div>
                )}
                {parallelStudentNotes.billedElsewhere.length > 0 && (
                  <div className="text-[11px] text-slate-600 leading-snug">
                    <span className="font-medium text-slate-700">
                      Có học lớp này nhưng tính học phí ở lớp khác (
                      {parallelStudentNotes.billedElsewhere.length}):
                    </span>{' '}
                    {summarizeNames(parallelStudentNotes.billedElsewhere)}
                  </div>
                )}

                {mergedSupplementaryClasses.length > 0 && (
                  <div className="text-[11px] text-slate-500 leading-snug">
                    <span className="font-medium text-slate-600">
                      Lớp môn phụ đã gộp hết vào bảng lớp gốc ({mergedSupplementaryClasses.length}):
                    </span>{' '}
                    {mergedSupplementaryClasses
                      .map((cls) => (cls.subjectName ? `${cls.name} (${cls.subjectName})` : cls.name))
                      .join(', ')}
                  </div>
                )}
              </>
            )}
          </div>
        )}

        {/* Collapsible Branch Unit Price & 4-Subject Column Mapping Settings */}
        {showPricePanel && selectedBranchId && (
          <div className="pt-3.5 border-t border-slate-200 bg-slate-50/70 -mx-5 px-5 py-3.5 flex flex-col gap-3.5">
            {/* 4 Subject Columns Config */}
            <div className="flex flex-col gap-2">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <span className="text-xs font-semibold text-slate-700">
                  4 cột môn học của Khối {gradeLevel} (dùng cho bảng & tiêu đề xuất Excel):
                </span>
                <button
                  type="button"
                  onClick={handleAutoDetectSubjects}
                  disabled={selectedGradeClasses.length === 0}
                  className="h-7 px-2.5 rounded-md border border-teal-300 bg-white text-[11px] font-semibold text-teal-800 hover:bg-teal-50 disabled:opacity-50"
                >
                  Tự nhận diện môn của Khối {gradeLevel}
                </button>
              </div>
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-2.5">
                {(
                  [
                    { slotKey: 'math', priceKey: 'mathPrice', colTitle: 'Cột môn 1' },
                    { slotKey: 'chemistry', priceKey: 'chemistryPrice', colTitle: 'Cột môn 2' },
                    { slotKey: 'physics', priceKey: 'physicsPrice', colTitle: 'Cột môn 3' },
                    { slotKey: 'english', priceKey: 'englishPrice', colTitle: 'Cột môn 4' },
                  ] as const
                ).map((item) => {
                  const slot = subjectSlots[item.slotKey];
                  return (
                    <div
                      key={item.slotKey}
                      className="rounded-lg border border-slate-200 bg-white p-2.5 flex flex-col gap-2"
                    >
                      <div className="flex items-center justify-between gap-2">
                        <span className="text-[11px] font-semibold text-slate-500">
                          {item.colTitle}
                        </span>
                        <div className="flex items-center gap-1">
                          <input
                            type="number"
                            min={0}
                            max={100000}
                            step={5}
                            value={config[item.priceKey]}
                            onChange={(e) =>
                              setConfig((prev) => ({
                                ...prev,
                                [item.priceKey]: Math.max(0, Number(e.target.value) || 0),
                              }))
                            }
                            aria-label={`Đơn giá ${slot.label}`}
                            className="w-16 h-7 rounded border border-slate-300 bg-white px-1.5 text-right text-xs font-mono-tabular text-slate-900 focus:outline-none focus:ring-1 focus:ring-teal-600"
                          />
                          <span className="text-[11px] text-slate-500">k/b</span>
                        </div>
                      </div>

                      <select
                        value={slot.subjectId}
                        onChange={(e) => handleSelectSlotSubject(item.slotKey, e.target.value)}
                        aria-label={`Chọn môn máy chủ cho ${item.colTitle}`}
                        className="w-full h-7 rounded border border-slate-300 bg-slate-50/70 px-2 text-xs text-slate-800 focus:bg-white focus:outline-none focus:ring-1 focus:ring-teal-600"
                      >
                        <option value="">-- Tự ghép theo tên môn --</option>
                        {availableSubjectOptions.map((s) => (
                          <option key={s.id} value={s.id}>
                            {s.name}
                          </option>
                        ))}
                      </select>

                      <input
                        type="text"
                        value={slot.label}
                        maxLength={64}
                        onChange={(e) => handleUpdateSlotLabel(item.slotKey, e.target.value)}
                        placeholder="Tên hiển thị trên Excel"
                        aria-label={`Tên hiển thị ${item.colTitle}`}
                        className="w-full h-7 rounded border border-slate-300 bg-white px-2 text-xs font-semibold text-slate-900 focus:outline-none focus:ring-1 focus:ring-teal-600"
                      />
                    </div>
                  );
                })}
              </div>
            </div>

            {/* Branch default unit price & save actions */}
            <div className="flex flex-wrap items-end gap-3 pt-2 border-t border-slate-200/80">
              <div className="w-36">
                <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                  Đơn giá chung (nghìn)
                </label>
                <input
                  type="number"
                  min={0}
                  max={100000}
                  step={5}
                  value={config.defaultUnitPrice}
                  onChange={(e) => {
                    const val = Math.max(0, Number(e.target.value) || 0);
                    setConfig((prev) => ({
                      ...prev,
                      defaultUnitPrice: val,
                      mathPrice: val,
                      chemistryPrice: val,
                      physicsPrice: val,
                      englishPrice: val,
                    }));
                  }}
                  className="w-full h-8 rounded-lg border border-slate-300 bg-white px-2 text-xs font-mono-tabular text-slate-900 focus:outline-none focus:ring-2 focus:ring-teal-600"
                />
              </div>

              <label className="inline-flex items-center gap-2 h-8 px-2 text-xs text-slate-700 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={config.highlightMissingPhone}
                  onChange={(e) =>
                    setConfig((prev) => ({ ...prev, highlightMissingPhone: e.target.checked }))
                  }
                  className="h-4 w-4 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
                />
                Tự tô vàng ô thiếu cả 2 SĐT
              </label>

              <div className="flex items-center gap-2 ml-auto">
                <button
                  type="button"
                  onClick={handleRecalculateAllAmounts}
                  disabled={rows.length === 0}
                  className="h-8 px-3 rounded-lg border border-slate-300 bg-white text-xs font-semibold text-slate-700 hover:bg-slate-100 disabled:opacity-50 whitespace-nowrap"
                >
                  Tính lại tiền cả bảng
                </button>
                <button
                  type="button"
                  onClick={() => void handleSaveConfig()}
                  disabled={savingConfig}
                  className="h-8 px-3 rounded-lg bg-teal-700 text-xs font-semibold text-white hover:bg-teal-800 disabled:opacity-50 whitespace-nowrap"
                >
                  {savingConfig ? 'Đang lưu...' : 'Lưu đơn giá & môn học'}
                </button>
              </div>
            </div>
          </div>
        )}

        {/* Alerts & Sync feedback */}
        {statusMessage && (
          <div
            role="status"
            className="flex items-center justify-between gap-3 rounded-lg border border-teal-200 bg-teal-50 px-3.5 py-2 text-xs text-teal-900"
          >
            <div className="flex items-center gap-2">
              <CheckCircle2 className="w-4 h-4 text-teal-700 shrink-0" aria-hidden="true" />
              <span>{statusMessage}</span>
            </div>
            <button
              type="button"
              onClick={() => setStatusMessage(null)}
              aria-label="Đóng thông báo"
              className="text-teal-700 hover:text-teal-900 p-0.5"
            >
              <X className="w-3.5 h-3.5" />
            </button>
          </div>
        )}

        {errorMessage && (
          <div
            role="alert"
            className="flex items-center justify-between gap-3 rounded-lg border border-red-200 bg-red-50 px-3.5 py-2 text-xs text-red-800"
          >
            <div className="flex items-center gap-2">
              <AlertTriangle className="w-4 h-4 text-red-600 shrink-0" aria-hidden="true" />
              <span>{errorMessage}</span>
            </div>
            <button
              type="button"
              onClick={() => setErrorMessage(null)}
              aria-label="Đóng cảnh báo"
              className="text-red-700 hover:text-red-900 p-0.5"
            >
              <X className="w-3.5 h-3.5" />
            </button>
          </div>
        )}

        {/* Filter & Summary Row (Monthly Schedule Ledger only) */}
        {accountingTask === 'schedule_ledger' && (
          <div className="pt-3 border-t border-slate-100 flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-2">
              <div className="relative min-w-[210px]">
                <Search
                  className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none"
                  aria-hidden="true"
                />
                <input
                  type="text"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  placeholder="Tìm tên HS, SĐT, ghi chú..."
                  className="w-full h-8 pl-8 pr-7 rounded-lg border border-slate-300 bg-slate-50/50 text-xs text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-teal-600"
                />
                {searchQuery && (
                  <button
                    type="button"
                    onClick={() => setSearchQuery('')}
                    aria-label="Xóa tìm kiếm"
                    className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700"
                  >
                    <X className="w-3.5 h-3.5" />
                  </button>
                )}
              </div>

              <select
                value={paymentFilter}
                onChange={(e) => setPaymentFilter(e.target.value as PaymentFilter)}
                aria-label="Lọc trạng thái thu học phí"
                className="h-8 rounded-lg border border-slate-300 bg-white px-2.5 text-xs font-medium text-slate-800 focus:outline-none focus:ring-2 focus:ring-teal-600"
              >
                <option value="all">Tất cả ({classScopedRows.length} HS)</option>
                <option value="unpaid">Chưa thu ({classScopedRows.length - totals.paidCount})</option>
                <option value="paid">Đã thu ({totals.paidCount})</option>
                <option value="new_this_month">
                  Mới nhập học tháng này ({newThisMonthCount})
                </option>
                <option value="has_debt">Có nợ cũ</option>
                <option value="missing_phone">Thiếu cả 2 SĐT</option>
              </select>

              <select
                value={ledgerSortMode}
                onChange={(e) => setLedgerSortMode(e.target.value as LedgerSortMode)}
                aria-label="Sắp xếp danh sách học sinh"
                className={`h-8 rounded-lg border px-2.5 text-xs font-medium focus:outline-none focus:ring-2 focus:ring-teal-600 ${
                  ledgerSortMode === 'join_newest' ||
                  ledgerSortMode === 'join_oldest' ||
                  ledgerSortMode === 'class_join_newest'
                    ? 'border-teal-600 bg-teal-50/70 text-teal-900 font-semibold'
                    : 'border-slate-300 bg-white text-slate-800'
                }`}
              >
                <option value="class">Sắp xếp: Theo lớp (Toán/KNS trước)</option>
                <option value="default">Sắp xếp: Thứ tự sổ</option>
                <option value="join_newest">Sắp xếp: Mới nhập học trước</option>
                <option value="join_oldest">Sắp xếp: Nhập học cũ nhất</option>
                <option value="class_join_newest">Sắp xếp: Mới vào/chuyển lớp</option>
                <option value="name_asc">Sắp xếp: Tên A-Z</option>
              </select>

              <button
                type="button"
                onClick={handleToggleSortNewestJoin}
                disabled={classScopedRows.length < 2}
                title="Đưa học sinh mới nhập học nhất lên đầu bảng"
                className={`h-8 inline-flex items-center gap-1 rounded-lg border px-2.5 text-xs font-medium transition-colors disabled:opacity-50 whitespace-nowrap ${
                  ledgerSortMode === 'join_newest'
                    ? 'border-teal-600 bg-teal-50 text-teal-800 font-semibold'
                    : 'border-slate-300 bg-white text-slate-700 hover:bg-slate-50'
                }`}
              >
                <ArrowDownUp className="w-3.5 h-3.5" aria-hidden="true" />
                Mới nhập học
              </button>

              <button
                type="button"
                onClick={handleAddStudentRow}
                disabled={!selectedBranchId}
                className="h-8 inline-flex items-center gap-1 rounded-lg border border-slate-300 bg-white px-2.5 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap"
              >
                <UserPlus className="w-3.5 h-3.5" aria-hidden="true" />
                Thêm dòng
              </button>

              <button
                type="button"
                onClick={handleSortByName}
                disabled={rows.length < 2}
                className="h-8 inline-flex items-center gap-1 rounded-lg border border-slate-300 bg-white px-2.5 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-50 whitespace-nowrap"
              >
                <ArrowDownUp className="w-3.5 h-3.5" aria-hidden="true" />
                Xếp tên A-Z
              </button>
            </div>

            <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-xs font-mono-tabular text-slate-600">
              {activeClassFilterLabel && (
                <>
                  <span className="font-sans font-semibold text-teal-800">
                    Lớp gốc: {activeClassFilterLabel}
                  </span>
                  <span aria-hidden="true">·</span>
                </>
              )}
              <span>
                Tổng phải thu:{' '}
                <strong className="text-slate-900">{formatNumberDisplay(totals.totalDue) || '0'}k</strong>
              </span>
              <span aria-hidden="true">·</span>
              <span>
                Đã thu:{' '}
                <strong className="text-teal-700">
                  {formatNumberDisplay(totals.totalCollected) || '0'}k
                </strong>{' '}
                ({totals.paidCount}/{classScopedRows.length})
              </span>
              <span aria-hidden="true">·</span>
              <span>
                Còn lại:{' '}
                <strong className={totals.remaining > 0 ? 'text-red-700' : 'text-slate-900'}>
                  {formatNumberDisplay(totals.remaining) || '0'}k
                </strong>
              </span>
              {syncSummary && syncSummary.serverUnitPriceDetected && (
                <>
                  <span aria-hidden="true">·</span>
                  <span className="text-slate-500">
                    Giá máy chủ: {syncSummary.serverUnitPriceDetected}k/buổi
                  </span>
                </>
              )}
            </div>
          </div>
        )}
      </div>

      {/* Task 2: Dedicated Attended-Sessions Tuition Billing Workspace */}
      {accountingTask === 'attended_billing' ? (
        <AccountingAttendancePanel
          branchSelected={Boolean(selectedBranchId)}
          branchName={selectedBranch?.name ?? ''}
          gradeLevel={gradeLevel}
          yearMonth={yearMonth}
          classFilterLabel={activeClassFilterLabel}
          subjectLabels={subjectLabels}
          config={config}
          snapshot={attendanceSnapshot}
          billingRows={attendedBillingRows}
          parallelClassesOf={parallelClassesOf}
          classNameOf={classNameOf}
          cutoffDate={attendanceCutoffDate}
          onCutoffDateChange={setAttendanceCutoffDate}
          includeMakeup={attendanceIncludeMakeup}
          onIncludeMakeupChange={setAttendanceIncludeMakeup}
          includeSupplementary={attendanceIncludeSupplementary}
          onIncludeSupplementaryChange={setAttendanceIncludeSupplementary}
          includeOldDebt={attendanceIncludeOldDebt}
          onIncludeOldDebtChange={setAttendanceIncludeOldDebt}
          onlyWithAttendance={attendanceOnlyWithSessions}
          onOnlyWithAttendanceChange={setAttendanceOnlyWithSessions}
          sortMode={attendedSortMode}
          onSortModeChange={setAttendedSortMode}
          onNoteOverrideChange={(studentKey, nextNote) =>
            setAttendanceNoteOverrides((prev) => ({ ...prev, [studentKey]: nextNote }))
          }
          loading={countingAttendance}
          onRefresh={() => void handleCountAttendedSessions()}
          onExportLedgerTemplate={() => {
            if (onRequestExport) {
              onRequestExport();
            } else {
              void handleDirectExportExcel();
            }
          }}
          exportingTemplate={exporting}
        />
      ) : (
      /* Task 1: Main Monthly Schedule Spreadsheet matching the PDF template */
      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden flex-1 flex flex-col">
        {!selectedBranchId ? (
          <div className="py-16 px-6 text-center text-sm text-slate-500">
            Vui lòng chọn <strong>Cơ sở</strong> ở phía trên để mở hoặc tạo sổ kế toán.
          </div>
        ) : loadingLedger ? (
          <div className="p-6 space-y-3">
            <div className="h-8 w-1/2 bg-slate-100 rounded animate-pulse" />
            {Array.from({ length: 6 }).map((_, idx) => (
              <div key={idx} className="h-12 w-full bg-slate-100 rounded animate-pulse" />
            ))}
          </div>
        ) : rows.length === 0 ? (
          <div className="py-16 px-6 text-center space-y-3">
            <p className="text-sm font-medium text-slate-700">
              Chưa có dữ liệu sổ kế toán {monthHeading} cho Khối {gradeLevel}.
            </p>
            <p className="text-xs text-slate-500 max-w-lg mx-auto">
              Bạn có thể bấm <strong>Lấy từ máy chủ Việt Bắc</strong> để tự điền học sinh, SĐT Bố/Mẹ, số buổi theo môn, hoặc bấm <strong>Chuyển nợ tháng trước</strong> / <strong>Nhập Excel</strong> để khởi tạo nhanh.
            </p>
            <div className="pt-2 flex flex-wrap items-center justify-center gap-2">
              <button
                type="button"
                onClick={() => void handleSyncFromServer()}
                disabled={syncingServer}
                className="h-9 inline-flex items-center gap-1.5 rounded-lg bg-teal-700 px-4 text-xs font-semibold text-white hover:bg-teal-800"
              >
                <CloudDownload className="w-3.5 h-3.5" aria-hidden="true" />
                {syncingServer ? 'Đang lấy dữ liệu...' : 'Lấy từ máy chủ Việt Bắc'}
              </button>
              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                className="h-9 inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-4 text-xs font-semibold text-slate-700 hover:bg-slate-50"
              >
                <Upload className="w-3.5 h-3.5" aria-hidden="true" />
                Nhập từ Excel (.xlsx)
              </button>
            </div>
          </div>
        ) : (
          <div className="overflow-x-auto p-4 bg-slate-50/40">
            <div className="inline-block min-w-full align-middle bg-white border border-slate-500">
              <table className="min-w-full border-collapse font-sheet text-[13px] text-slate-900">
                <thead>
                  {/* Row 1 */}
                  <tr>
                    <th
                      colSpan={7}
                      rowSpan={2}
                      className="border-r border-b border-slate-500 px-3 py-2 text-center font-bold text-sm bg-white whitespace-nowrap"
                    >
                      {formatAccountingListHeading(gradeLevel, activeClassFilterLabel)}
                    </th>
                    <th
                      colSpan={17}
                      className="border-b border-slate-500 px-3 py-1.5 text-center font-bold text-sm bg-white"
                    >
                      {monthHeading}
                    </th>
                    <th
                      rowSpan={5}
                      className="border-l border-b border-slate-500 px-2 py-1 text-center font-sans text-[11px] font-semibold text-slate-500 bg-slate-50 w-16"
                    >
                      Thao tác
                    </th>
                  </tr>

                  {/* Row 2 */}
                  <tr>
                    <th
                      colSpan={12}
                      className="border-r border-b border-slate-500 px-2 py-1 text-center font-bold bg-white"
                    >
                      Môn
                    </th>
                    <th
                      colSpan={5}
                      className="border-b border-slate-500 px-2 py-1 text-center font-bold bg-white whitespace-nowrap"
                    >
                      Đơn vị tính: Nghìn đồng
                    </th>
                  </tr>

                  {/* Row 3 */}
                  <tr>
                    <th
                      rowSpan={3}
                      className="border-r border-b border-slate-500 px-2 py-1 text-center font-bold w-10"
                    >
                      STT
                    </th>
                    <th
                      rowSpan={3}
                      className="border-r border-b border-slate-500 px-2 py-1 text-center font-bold min-w-[170px]"
                    >
                      HỌ TÊN
                    </th>
                    <th
                      rowSpan={3}
                      className="border-r border-b border-slate-500 px-1.5 py-1 text-center font-bold min-w-[72px]"
                    >
                      LỚP
                    </th>
                    <th
                      colSpan={2}
                      rowSpan={3}
                      className="border-r border-b border-slate-500 px-2 py-1 text-center font-bold min-w-[148px]"
                    >
                      SĐT
                    </th>
                    <th
                      rowSpan={3}
                      className="border-r border-b border-slate-500 px-1.5 py-1 text-center font-bold min-w-[96px]"
                    >
                      Ngày nhập học
                    </th>
                    <th
                      rowSpan={3}
                      className="border-r border-b border-slate-500 px-1.5 py-1 text-center font-bold min-w-[104px]"
                    >
                      Lớp học song song
                    </th>
                    {SLOT_KEYS.map((slotKey) => (
                      <th
                        key={slotKey}
                        colSpan={3}
                        className="border-r border-b border-slate-500 px-1 py-0.5 text-center font-bold whitespace-nowrap"
                      >
                        <input
                          type="text"
                          value={subjectSlots[slotKey].label}
                          maxLength={64}
                          onChange={(e) => handleUpdateSlotLabel(slotKey, e.target.value)}
                          title="Bấm để đổi tên môn học hiển thị trên bảng và file Excel"
                          aria-label={`Tên cột môn ${subjectSlots[slotKey].label}`}
                          className="w-full min-w-[110px] h-7 px-1 rounded bg-transparent text-center font-sheet text-[13px] font-bold text-slate-900 hover:bg-teal-50/70 focus:bg-white focus:outline-none focus:ring-1 focus:ring-teal-600"
                        />
                      </th>
                    ))}
                    <th
                      rowSpan={3}
                      className="border-r border-b border-slate-500 px-2 py-1 text-center font-bold min-w-[74px]"
                    >
                      Số tiền
                    </th>
                    <th
                      rowSpan={3}
                      className="border-r border-b border-slate-500 px-2 py-1 text-center font-bold min-w-[96px]"
                    >
                      Ngày thu
                    </th>
                    <th
                      rowSpan={3}
                      className="border-r border-b border-slate-500 px-2 py-1 text-center font-bold min-w-[108px]"
                    >
                      Người thu
                    </th>
                    <th
                      rowSpan={3}
                      className="border-r border-b border-slate-500 px-2 py-1 text-center font-bold min-w-[104px]"
                    >
                      Người nộp
                    </th>
                    <th
                      rowSpan={3}
                      className="border-b border-slate-500 px-2 py-1 text-center font-bold min-w-[82px]"
                    >
                      Ghi chú
                    </th>
                  </tr>

                  {/* Row 4 */}
                  <tr className="text-[11px]">
                    {SLOT_KEYS.map((slotKey) => (
                      <Fragment key={slotKey}>
                        <th
                          colSpan={2}
                          className="border-r border-b border-slate-500 px-1 py-1 text-center font-bold whitespace-nowrap"
                        >
                          {monthHeading}
                        </th>
                        <th
                          rowSpan={2}
                          className="border-r border-b border-slate-500 px-1.5 py-1 text-center font-bold bg-[#ECECE2] min-w-[60px]"
                        >
                          Nợ cũ
                        </th>
                      </Fragment>
                    ))}
                  </tr>

                  {/* Row 5 */}
                  <tr className="text-[11px]">
                    {SLOT_KEYS.map((slotKey) => (
                      <Fragment key={slotKey}>
                        <th className="border-r border-b border-slate-500 px-1 py-1 text-center font-bold min-w-[52px]">
                          Số buổi
                        </th>
                        <th className="border-r border-b border-slate-500 px-1 py-1 text-center font-bold min-w-[62px]">
                          Số tiền
                        </th>
                      </Fragment>
                    ))}
                  </tr>
                </thead>

                <tbody>
                  {visibleRows.length === 0 ? (
                    <tr>
                      <td
                        colSpan={25}
                        className="px-4 py-10 text-center font-sans text-xs text-slate-500 bg-slate-50/40"
                      >
                        <div className="flex flex-col items-center gap-2">
                          <span>
                            {loadingMathRosters
                              ? 'Đang tải danh sách học sinh của lớp...'
                              : activeClassFilterLabel
                                ? `Không có học sinh nào khớp bộ lọc trong ${activeClassFilterLabel}.`
                                : 'Không có học sinh nào khớp từ khóa hoặc bộ lọc hiện tại.'}
                          </span>
                          <div className="flex items-center gap-2">
                            {selectedMathClassId !== 'all' && (
                              <button
                                type="button"
                                onClick={() => setSelectedMathClassId('all')}
                                className="h-7 px-3 rounded-md border border-slate-300 bg-white text-xs font-semibold text-slate-700 hover:bg-slate-50"
                              >
                                Xem tất cả Khối {gradeLevel}
                              </button>
                            )}
                            {(searchQuery || paymentFilter !== 'all') && (
                              <button
                                type="button"
                                onClick={() => {
                                  setSearchQuery('');
                                  setPaymentFilter('all');
                                }}
                                className="h-7 px-3 rounded-md border border-slate-300 bg-white text-xs font-semibold text-slate-700 hover:bg-slate-50"
                              >
                                Xóa bộ lọc tìm kiếm
                              </button>
                            )}
                          </div>
                        </div>
                      </td>
                    </tr>
                  ) : null}
                  {visibleRows.map((row, idx) => {
                    const autoTotal = computeRowAutoTotal(row);
                    const displayTotal = row.paidAmount >= 0 ? row.paidAmount : autoTotal;
                    const yellowFather =
                      row.highlightFatherPhone ||
                      (config.highlightMissingPhone &&
                        !row.fatherPhone.trim() &&
                        !row.motherPhone.trim());
                    const yellowMother =
                      row.highlightMotherPhone ||
                      (config.highlightMissingPhone &&
                        !row.motherPhone.trim() &&
                        !row.fatherPhone.trim());

                    return (
                      <Fragment key={row.studentKey}>
                        {/* First row of student pair (Bố) */}
                        <tr className="hover:bg-slate-50/70">
                          <td
                            rowSpan={2}
                            className="border-r border-b border-slate-400 px-1.5 py-1 text-center align-middle font-mono-tabular"
                          >
                            {idx + 1}
                          </td>

                          <td
                            rowSpan={2}
                            className={`border-r border-b border-slate-400 px-1 py-1 align-middle group/name relative ${
                              row.highlightName ? 'bg-[#FFFF00]' : ''
                            }`}
                          >
                            <div className="flex items-center gap-0.5">
                              <input
                                type="text"
                                value={row.fullName}
                                onChange={(e) =>
                                  updateRow(row.studentKey, (r) => ({
                                    ...r,
                                    fullName: e.target.value,
                                  }))
                                }
                                aria-label="Họ tên học sinh"
                                className="w-full min-w-[144px] h-7 px-1.5 rounded bg-transparent font-sheet text-[13px] font-bold text-slate-900 focus:bg-white focus:outline-none focus:ring-1 focus:ring-teal-600"
                              />
                              <button
                                type="button"
                                onClick={() =>
                                  updateRow(row.studentKey, (r) => ({
                                    ...r,
                                    highlightName: !r.highlightName,
                                  }))
                                }
                                title="Bật/tắt tô vàng ô Họ tên"
                                className={`opacity-0 group-hover/name:opacity-100 focus:opacity-100 p-1 rounded ${
                                  row.highlightName
                                    ? 'opacity-100 text-amber-800'
                                    : 'text-slate-400 hover:text-amber-700'
                                }`}
                              >
                                <Highlighter className="w-3 h-3" />
                              </button>
                            </div>
                            {(() => {
                              const badge = formatStoppedBadge(stoppedInfoByStudent[row.studentKey]);
                              return badge ? (
                                <div className="px-1.5 mt-0.5">
                                  <span className="inline-block rounded bg-amber-100/90 px-1.5 py-0.5 font-sans text-[10px] font-semibold text-amber-900 leading-none">
                                    {badge}
                                  </span>
                                </div>
                              ) : null;
                            })()}
                          </td>

                          <td
                            rowSpan={2}
                            className="border-r border-b border-slate-400 px-1.5 py-1 text-center align-middle font-bold"
                          >
                            {classNameOf(row.studentKey, row.fullName)}
                          </td>

                          {/* Father phone row */}
                          <td className="border-r border-b border-slate-300 px-1.5 py-0.5 text-center w-9 text-[12px]">
                            Bố
                          </td>
                          <td
                            className={`border-r border-b border-slate-300 px-1 py-0.5 group/fphone ${
                              yellowFather ? 'bg-[#FFFF00]' : ''
                            }`}
                          >
                            <div className="flex items-center">
                              <input
                                type="text"
                                value={row.fatherPhone}
                                onChange={(e) =>
                                  updateRow(row.studentKey, (r) => ({
                                    ...r,
                                    fatherPhone: e.target.value,
                                  }))
                                }
                                aria-label={`SĐT Bố của ${row.fullName}`}
                                className="w-full min-w-[98px] h-6 px-1 rounded bg-transparent font-mono-tabular text-[12px] text-slate-900 focus:bg-white focus:outline-none focus:ring-1 focus:ring-teal-600"
                              />
                              <button
                                type="button"
                                onClick={() =>
                                  updateRow(row.studentKey, (r) => ({
                                    ...r,
                                    highlightFatherPhone: !r.highlightFatherPhone,
                                  }))
                                }
                                title="Tô vàng ô SĐT Bố"
                                className="opacity-0 group-hover/fphone:opacity-100 focus:opacity-100 p-0.5 text-slate-400 hover:text-amber-700"
                              >
                                <Highlighter className="w-3 h-3" />
                              </button>
                            </div>
                          </td>

                          {/* Ngày nhập học (firstStartedOn) + phân biệt rõ Chuyển lớp / Vào lớp */}
                          {(() => {
                            const joinDisplay = row.joinDate ?? '';
                            const isNewJoin = isJoinedInYearMonth(joinDisplay, yearMonth);
                            const classJoinInfo = resolveStudentClassJoinInfo(
                              row.studentKey,
                              joinDisplay,
                            );
                            const classJoinBadge = formatClassJoinBadge(
                              classJoinInfo,
                              joinDisplay,
                              yearMonth,
                            );
                            return (
                              <td
                                rowSpan={2}
                                className={`border-r border-b border-slate-400 px-1 py-0.5 align-middle ${
                                  isNewJoin ? 'bg-teal-50/70' : ''
                                }`}
                              >
                                <input
                                  type="text"
                                  value={joinDisplay}
                                  onChange={(e) => {
                                    const nextVal = e.target.value;
                                    setManuallyEditedJoinKeys((prev) => {
                                      if (prev.has(row.studentKey)) return prev;
                                      const next = new Set(prev);
                                      next.add(row.studentKey);
                                      return next;
                                    });
                                    updateRow(row.studentKey, (r) => ({
                                      ...r,
                                      joinDate: nextVal,
                                    }));
                                  }}
                                  placeholder="dd/mm/yyyy"
                                  aria-label={`Ngày nhập học của ${row.fullName}`}
                                  className={`w-full h-7 px-1 rounded bg-transparent text-center font-mono-tabular text-[12px] placeholder:text-slate-300 focus:bg-white focus:outline-none focus:ring-1 focus:ring-teal-600 ${
                                    isNewJoin ? 'font-semibold text-teal-800' : 'text-slate-800'
                                  }`}
                                />
                                {isNewJoin && (
                                  <div className="text-center font-sans text-[10px] font-semibold text-teal-700 leading-none pb-0.5">
                                    Mới nhập học
                                  </div>
                                )}
                                {classJoinBadge && (
                                  <div className="text-center pb-0.5">
                                    <span
                                      title={classJoinBadge.title}
                                      className={`inline-block rounded px-1 py-0.5 font-sans text-[9.5px] font-medium leading-none ${
                                        classJoinBadge.isTransfer
                                          ? 'bg-sky-100/90 text-sky-900'
                                          : 'bg-slate-100 text-slate-600'
                                      }`}
                                    >
                                      {classJoinBadge.text}
                                    </span>
                                  </div>
                                )}
                              </td>
                            );
                          })()}

                          <td
                            rowSpan={2}
                            className="border-r border-b border-slate-400 px-1.5 py-0.5 text-center align-middle"
                          >
                            <ParallelClassList
                              classes={parallelClassesOf(row.studentKey, row.fullName)}
                            />
                          </td>

                          {/* 4 Subjects: Toán, Hoá học, Vật Lý, Tiếng Anh */}
                          {(
                            [
                              {
                                key: 'math',
                                sessions: row.mathSessions,
                                amount: row.mathAmount,
                                debt: row.mathOldDebt,
                                amountField: 'mathAmount',
                                debtField: 'mathOldDebt',
                              },
                              {
                                key: 'chemistry',
                                sessions: row.chemistrySessions,
                                amount: row.chemistryAmount,
                                debt: row.chemistryOldDebt,
                                amountField: 'chemistryAmount',
                                debtField: 'chemistryOldDebt',
                              },
                              {
                                key: 'physics',
                                sessions: row.physicsSessions,
                                amount: row.physicsAmount,
                                debt: row.physicsOldDebt,
                                amountField: 'physicsAmount',
                                debtField: 'physicsOldDebt',
                              },
                              {
                                key: 'english',
                                sessions: row.englishSessions,
                                amount: row.englishAmount,
                                debt: row.englishOldDebt,
                                amountField: 'englishAmount',
                                debtField: 'englishOldDebt',
                              },
                            ] as const
                          ).map((sub) => {
                            const studentTally = attendanceSnapshot
                              ? attendanceSnapshot.byStudentId[row.studentKey] ??
                                attendanceSnapshot.byNormName[normalizeNameKey(row.fullName)]
                              : undefined;
                            const subBreakdown = studentTally?.bySubject[sub.key];
                            const attendedCount = computeEffectiveAttendedCount(subBreakdown, {
                              includeMakeup: attendanceIncludeMakeup,
                              includeSupplementary: attendanceIncludeSupplementary,
                            });
                            const showAttendedHint =
                              Boolean(attendanceSnapshot) &&
                              (attendedCount > 0 || sub.sessions > 0);

                            return (
                            <Fragment key={sub.key}>
                              <td
                                rowSpan={2}
                                className="border-r border-b border-slate-400 px-0.5 py-0.5 align-middle"
                              >
                                <input
                                  type="number"
                                  min={0}
                                  max={100}
                                  step={1}
                                  value={sub.sessions === 0 ? '' : sub.sessions}
                                  onChange={(e) =>
                                    handleSessionInputChange(row.studentKey, sub.key, e.target.value)
                                  }
                                  aria-label={`Số buổi ${sub.key} của ${row.fullName}`}
                                  className="w-full h-7 px-1 rounded bg-transparent text-center font-mono-tabular text-[12px] text-slate-900 focus:bg-white focus:outline-none focus:ring-1 focus:ring-teal-600"
                                />
                                {showAttendedHint && (
                                  <div
                                    title={`Điểm danh đến ${formatDisplayDate(attendanceCutoffDate)}: Đi học ${subBreakdown?.present ?? 0}, Bù ${subBreakdown?.makeup ?? 0}, Tăng cường ${subBreakdown?.supplementary ?? 0}, Nghỉ P ${subBreakdown?.excused ?? 0}, Nghỉ K ${subBreakdown?.unreachable ?? 0}`}
                                    className="text-[10px] leading-tight text-center font-sans font-medium text-teal-700"
                                  >
                                    Đã học: {attendedCount}
                                  </div>
                                )}
                              </td>
                              <td
                                rowSpan={2}
                                className="border-r border-b border-slate-400 px-0.5 py-0.5 align-middle"
                              >
                                <input
                                  type="number"
                                  min={0}
                                  step={10}
                                  value={sub.amount === 0 ? '' : sub.amount}
                                  onChange={(e) =>
                                    handleNumericFieldChange(
                                      row.studentKey,
                                      sub.amountField,
                                      e.target.value,
                                    )
                                  }
                                  aria-label={`Số tiền ${sub.key} của ${row.fullName}`}
                                  className="w-full h-8 px-1 rounded bg-transparent text-center font-mono-tabular text-[12px] text-slate-900 focus:bg-white focus:outline-none focus:ring-1 focus:ring-teal-600"
                                />
                              </td>
                              <td
                                rowSpan={2}
                                className="border-r border-b border-slate-400 px-0.5 py-0.5 align-middle bg-[#ECECE2]"
                              >
                                <input
                                  type="number"
                                  step={10}
                                  value={sub.debt === 0 ? '' : sub.debt}
                                  onChange={(e) =>
                                    handleNumericFieldChange(
                                      row.studentKey,
                                      sub.debtField,
                                      e.target.value,
                                    )
                                  }
                                  aria-label={`Nợ cũ ${sub.key} của ${row.fullName}`}
                                  className="w-full h-8 px-1 rounded bg-transparent text-center font-mono-tabular text-[12px] text-slate-900 focus:bg-white focus:outline-none focus:ring-1 focus:ring-teal-600"
                                />
                              </td>
                            </Fragment>
                            );
                          })}

                          {/* Total Số tiền */}
                          <td
                            rowSpan={2}
                            className="border-r border-b border-slate-400 px-1 py-0.5 align-middle text-center font-mono-tabular font-bold"
                          >
                            <input
                              type="number"
                              min={0}
                              step={10}
                              value={displayTotal === 0 ? '' : displayTotal}
                              onChange={(e) => {
                                const raw = e.target.value.trim();
                                updateRow(row.studentKey, (r) => ({
                                  ...r,
                                  paidAmount: raw === '' ? -1 : Math.max(0, Number(raw) || 0),
                                }));
                              }}
                              title={
                                row.paidAmount >= 0
                                  ? `Đã sửa tay (tự tính: ${autoTotal}k). Xóa trắng để quay về tự tính.`
                                  : 'Tự động cộng tổng các môn + nợ cũ'
                              }
                              aria-label={`Tổng số tiền của ${row.fullName}`}
                              className={`w-full h-8 px-1 rounded text-center font-mono-tabular text-[12px] font-bold focus:bg-white focus:outline-none focus:ring-1 focus:ring-teal-600 ${
                                row.paidAmount >= 0
                                  ? 'bg-amber-50 text-amber-900'
                                  : 'bg-transparent text-slate-900'
                              }`}
                            />
                          </td>

                          {/* Ngày thu */}
                          <td
                            rowSpan={2}
                            className="border-r border-b border-slate-400 px-1 py-0.5 align-middle"
                          >
                            <input
                              type="text"
                              value={row.paidDate}
                              onChange={(e) =>
                                updateRow(row.studentKey, (r) => ({
                                  ...r,
                                  paidDate: e.target.value,
                                }))
                              }
                              placeholder="dd/mm/yyyy"
                              aria-label={`Ngày thu của ${row.fullName}`}
                              className="w-full h-8 px-1 rounded bg-transparent text-center font-mono-tabular text-[12px] text-slate-900 placeholder:text-slate-300 focus:bg-white focus:outline-none focus:ring-1 focus:ring-teal-600"
                            />
                          </td>

                          {/* Người thu */}
                          <td
                            rowSpan={2}
                            className="border-r border-b border-slate-400 px-1 py-0.5 align-middle"
                          >
                            <input
                              type="text"
                              value={row.collector}
                              onChange={(e) =>
                                updateRow(row.studentKey, (r) => ({
                                  ...r,
                                  collector: e.target.value,
                                }))
                              }
                              aria-label={`Người thu của ${row.fullName}`}
                              className="w-full h-8 px-1 rounded bg-transparent text-center text-[12px] text-slate-900 focus:bg-white focus:outline-none focus:ring-1 focus:ring-teal-600"
                            />
                          </td>

                          {/* Người nộp */}
                          <td
                            rowSpan={2}
                            className="border-r border-b border-slate-400 px-1 py-0.5 align-middle"
                          >
                            <input
                              type="text"
                              value={row.payer}
                              onChange={(e) =>
                                updateRow(row.studentKey, (r) => ({
                                  ...r,
                                  payer: e.target.value,
                                }))
                              }
                              aria-label={`Người nộp của ${row.fullName}`}
                              className="w-full h-8 px-1 rounded bg-transparent text-center text-[12px] text-slate-900 focus:bg-white focus:outline-none focus:ring-1 focus:ring-teal-600"
                            />
                          </td>

                          {/* Ghi chú (e.g. 70%) */}
                          <td
                            rowSpan={2}
                            className="border-b border-slate-400 px-1 py-0.5 align-middle"
                          >
                            <input
                              type="text"
                              value={row.note}
                              onChange={(e) => handleNoteChange(row.studentKey, e.target.value)}
                              placeholder="VD: 70%"
                              title="Nhập phần trăm (ví dụ 70%) để tự tính lại học phí"
                              aria-label={`Ghi chú của ${row.fullName}`}
                              className="w-full h-8 px-1 rounded bg-transparent text-center text-[12px] text-slate-900 placeholder:text-slate-300 focus:bg-white focus:outline-none focus:ring-1 focus:ring-teal-600"
                            />
                          </td>

                          {/* Quick actions (not exported) */}
                          <td
                            rowSpan={2}
                            className="border-l border-b border-slate-400 px-1 py-0.5 align-middle text-center bg-slate-50/70"
                          >
                            <div className="inline-flex items-center gap-0.5">
                              <button
                                type="button"
                                onClick={() => handleQuickMarkPaid(row.studentKey)}
                                title="Điền nhanh ngày thu hôm nay & người thu hiện tại"
                                className={`p-1 rounded transition-colors ${
                                  row.paidDate.trim()
                                    ? 'text-teal-700 bg-teal-50 hover:bg-teal-100'
                                    : 'text-slate-400 hover:text-teal-700 hover:bg-teal-50'
                                }`}
                              >
                                <Check className="w-3.5 h-3.5" />
                              </button>
                              <button
                                type="button"
                                onClick={() => handleDeleteRow(row.studentKey)}
                                title="Xóa dòng học sinh này khỏi sổ"
                                className="p-1 rounded text-slate-400 hover:text-red-600 hover:bg-red-50 transition-colors"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            </div>
                          </td>
                        </tr>

                        {/* Second row of student pair (Mẹ) */}
                        <tr className="hover:bg-slate-50/70">
                          <td className="border-r border-b border-slate-400 px-1.5 py-0.5 text-center w-9 text-[12px]">
                            Mẹ
                          </td>
                          <td
                            className={`border-r border-b border-slate-400 px-1 py-0.5 group/mphone ${
                              yellowMother ? 'bg-[#FFFF00]' : ''
                            }`}
                          >
                            <div className="flex items-center">
                              <input
                                type="text"
                                value={row.motherPhone}
                                onChange={(e) =>
                                  updateRow(row.studentKey, (r) => ({
                                    ...r,
                                    motherPhone: e.target.value,
                                  }))
                                }
                                aria-label={`SĐT Mẹ của ${row.fullName}`}
                                className="w-full min-w-[98px] h-6 px-1 rounded bg-transparent font-mono-tabular text-[12px] text-slate-900 focus:bg-white focus:outline-none focus:ring-1 focus:ring-teal-600"
                              />
                              <button
                                type="button"
                                onClick={() =>
                                  updateRow(row.studentKey, (r) => ({
                                    ...r,
                                    highlightMotherPhone: !r.highlightMotherPhone,
                                  }))
                                }
                                title="Tô vàng ô SĐT Mẹ"
                                className="opacity-0 group-hover/mphone:opacity-100 focus:opacity-100 p-0.5 text-slate-400 hover:text-amber-700"
                              >
                                <Highlighter className="w-3 h-3" />
                              </button>
                            </div>
                          </td>
                        </tr>
                      </Fragment>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
        )}
      </div>
      )}
    </div>
  );
}
