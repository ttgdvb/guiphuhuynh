import { Fragment, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowDownUp,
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
  fetchAcademicYears,
  fetchClassEnrollments,
  fetchClassSchedules,
  fetchClasses,
  fetchMonthlyCalendar,
  fetchStudentFacets,
  fetchStudentsAllPages,
  fetchSubjects,
  fetchTuitionDebts,
  fetchTuitionNotices,
  fetchTuitionSettings,
  fetchTuitionVouchers,
  toIdKey,
  type ServerClass,
  type ServerStudentRecord,
} from '../lib/api';
import {
  exportAccountingToExcel,
  importAccountingFromExcel,
  type AccountingExportInput,
} from '../lib/accountingExcel';
import {
  ACCOUNTING_SUBJECTS,
  DEFAULT_GRADE_OPTIONS,
  buildImportedStudentKey,
  buildSubjectKeyById,
  computeRowAutoTotal,
  computeSubjectAmount,
  countCalendarSessionsByClass,
  countScheduledSessionsInMonth,
  createBlankLedgerRow,
  createDefaultBranchConfig,
  extractServerUnitPriceThousand,
  formatMonthHeading,
  formatNumberDisplay,
  formatPhoneClean,
  getCurrentYearMonthVietnam,
  getMonthDateBounds,
  getPreviousYearMonth,
  getRowDisplayTotal,
  normalizeGradeLevel,
  normalizeNameKey,
  recalculateRowAmounts,
  resolveAccountingSubjectKey,
  sortLedgerRowsByName,
  toThousandVnd,
} from '../lib/accountingLogic';
import {
  getAccountingBranchConfig,
  listAccountingLedgerEntries,
  listAccountingStudentProfiles,
  saveAccountingBranchConfig,
  saveAccountingLedgerToFirebase,
} from '../lib/accountingService';
import { formatDisplayDate, getTodayVietnamDate } from '../lib/reportLogic';
import type {
  AccountingBranchConfig,
  AccountingLedgerRow,
  AccountingStudentProfile,
  AccountingSubjectKey,
  AccountingSyncSummary,
} from '../types/accounting';
import type { AuthUser, Branch } from '../types/report';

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

type PaymentFilter = 'all' | 'unpaid' | 'paid' | 'has_debt' | 'missing_phone';

function formatShortDateFromIso(raw: string | null | undefined): string {
  if (!raw) return '';
  const match = /^(\d{4})-(\d{2})-(\d{2})/.exec(raw.trim());
  if (match) return `${match[3]}/${match[2]}/${match[1]}`;
  return raw.trim().slice(0, 32);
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
  const [gradeOptions, setGradeOptions] = useState<string[]>(DEFAULT_GRADE_OPTIONS);
  const [gradeClassCounts, setGradeClassCounts] = useState<Record<string, number>>({});
  const [gradeStudentCounts, setGradeStudentCounts] = useState<Record<string, number>>({});
  const [gradesLoading, setGradesLoading] = useState(false);
  const [classesLoadError, setClassesLoadError] = useState<string | null>(null);

  const [config, setConfig] = useState<AccountingBranchConfig>(() =>
    createDefaultBranchConfig(selectedBranchId || '1', 100),
  );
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

  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const loadSeqRef = useRef(0);

  const selectedBranch = useMemo(
    () => branches.find((b) => b.id === selectedBranchId) ?? null,
    [branches, selectedBranchId],
  );

  const fetchActiveBranchClasses = useCallback(async (branchId: string): Promise<ServerClass[]> => {
    const [allClassesRes, yearsRes] = await Promise.allSettled([
      fetchClasses(branchId),
      fetchAcademicYears(branchId),
    ]);

    if (allClassesRes.status === 'rejected') {
      throw allClassesRes.reason;
    }

    let classes = allClassesRes.value;
    const years = yearsRes.status === 'fulfilled' ? yearsRes.value : [];
    const openYear = years.find((y) => !y.endedOn && !y.lockedAt) ?? null;

    // Filter to currently active classes (open academic year)
    const openByFlag = classes.filter((c) => c.academicYearOpen !== false);
    if (openByFlag.length > 0) {
      classes = openByFlag;
    }

    if (openYear) {
      const openYearKey = toIdKey(openYear.id);
      if (openYearKey) {
        const inOpenYear = classes.filter((c) => toIdKey(c.academicYearId) === openYearKey);
        if (inOpenYear.length > 0) {
          classes = inOpenYear;
        }
      }
    }

    return classes;
  }, []);

  // Auto-discover exact grade levels strictly from the branch's active classes list (GET /api/classes)
  useEffect(() => {
    if (!selectedBranchId) {
      setBranchActiveClasses([]);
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
        const [classesRes, facetsRes] = await Promise.allSettled([
          fetchActiveBranchClasses(selectedBranchId),
          fetchStudentFacets(selectedBranchId, 'studying'),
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
  }, [selectedBranchId, fetchActiveBranchClasses]);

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

  // Load saved branch config + reusable student profiles + monthly ledger from Firebase
  const loadFromFirebase = useCallback(async () => {
    if (!selectedBranchId || !yearMonth || !gradeLevel) {
      setRows([]);
      setRemovedKeys([]);
      setHasUnsavedChanges(false);
      return;
    }

    const reqId = ++loadSeqRef.current;
    setLoadingLedger(true);
    setErrorMessage(null);
    setStatusMessage(null);

    try {
      const [savedConfig, savedProfiles, savedEntries] = await Promise.all([
        getAccountingBranchConfig(selectedBranchId),
        listAccountingStudentProfiles(selectedBranchId),
        listAccountingLedgerEntries(selectedBranchId, yearMonth, gradeLevel),
      ]);
      if (reqId !== loadSeqRef.current) return;

      if (savedConfig) {
        setConfig(savedConfig);
      } else {
        setConfig(createDefaultBranchConfig(selectedBranchId, 100));
      }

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

  // Sync export data up to App header CTA
  const exportPayload = useMemo<AccountingExportInput | null>(() => {
    if (!selectedBranchId || rows.length === 0) return null;
    return {
      branchName: selectedBranch?.name ?? '',
      gradeLevel,
      yearMonth,
      rows,
      highlightMissingPhone: config.highlightMissingPhone,
    };
  }, [selectedBranchId, selectedBranch, gradeLevel, yearMonth, rows, config.highlightMissingPhone]);

  useEffect(() => {
    onExportDataChange(exportPayload);
    return () => onExportDataChange(null);
  }, [exportPayload, onExportDataChange]);

  // Extract data directly from Việt Bắc server (students, subjects, classes, schedules, tuition)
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

      if (classesRes.status === 'rejected' && studentsRes.status === 'rejected') {
        throw studentsRes.reason instanceof Error
          ? studentsRes.reason
          : new Error('Không thể tải danh sách học sinh và lớp học từ máy chủ Việt Bắc.');
      }

      const subjects = subjectsRes.status === 'fulfilled' ? subjectsRes.value : [];
      const allClasses = classesRes.status === 'fulfilled' ? classesRes.value : [];
      const allStudents = studentsRes.status === 'fulfilled' ? studentsRes.value : [];
      const facets = facetsRes.status === 'fulfilled' ? facetsRes.value : null;

      const [settingsRes, noticesRes, debtsRes, vouchersRes] = await Promise.allSettled([
        fetchTuitionSettings(selectedBranchId),
        fetchTuitionNotices(selectedBranchId, yearMonth),
        fetchTuitionDebts(selectedBranchId),
        fetchTuitionVouchers(selectedBranchId, yearMonth),
      ]);

      const serverTuitionSettings = settingsRes.status === 'fulfilled' ? settingsRes.value : null;
      const tuitionNotices = noticesRes.status === 'fulfilled' ? noticesRes.value : [];
      const tuitionDebts = debtsRes.status === 'fulfilled' ? debtsRes.value : [];
      const tuitionVouchers = vouchersRes.status === 'fulfilled' ? vouchersRes.value : [];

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
      setGradeStudentCounts(studentCounts);
      setGradeClassCounts(classCounts);
      setGradeOptions(sortedGrades);

      // Map subject IDs strictly using server subject catalog (string-normalized keys)
      const subjectKeyById = buildSubjectKeyById(subjects);

      const resolveClassSubject = (cls: ServerClass): AccountingSubjectKey | null => {
        const subjIdKey = toIdKey(cls.subjectId);
        if (subjIdKey && subjectKeyById.has(subjIdKey)) {
          return subjectKeyById.get(subjIdKey) ?? null;
        }
        return resolveAccountingSubjectKey(cls.subjectName, cls.subjectCode);
      };

      const targetGrade = normalizeGradeLevel(gradeLevel);

      // Collect ALL active classes for the selected grade (for full enrollment discovery)
      const allGradeClasses = allClasses.filter(
        (cls) => normalizeGradeLevel(cls.gradeLevel) === targetGrade,
      );
      const gradeClasses = allGradeClasses.filter((cls) => resolveClassSubject(cls) !== null);

      const classById = new Map<string, ServerClass>();
      for (const cls of allClasses) {
        const cKey = toIdKey(cls.id);
        if (cKey) classById.set(cKey, cls);
      }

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

      // Count monthly scheduled sessions per class via calendar + class schedules + mainSchedule fallback
      const classIds = gradeClasses.map((c) => c.id);
      let calendarCounts = new Map<string, number>();
      if (classIds.length > 0) {
        try {
          const cal = await fetchMonthlyCalendar(selectedBranchId, from, to, classIds);
          calendarCounts = countCalendarSessionsByClass(cal);
        } catch {
          // Fallback to weekly schedules below
        }
      }

      // Fetch schedules & current enrollments for all classes of this grade in parallel
      const classSessionCounts = new Map<string, number>();
      const enrolledStudentSubjects = new Map<string, Set<AccountingSubjectKey>>();
      const enrolledStudentClassSessions = new Map<string, Partial<Record<AccountingSubjectKey, number>>>();
      const enrolledNameFallback = new Map<string, string>();
      const enrolledAnyGradeStudentIds = new Set<string>();

      await Promise.all(
        allGradeClasses.map(async (cls) => {
          const clsKey = toIdKey(cls.id);
          if (!clsKey) return;
          const subjectKey = resolveClassSubject(cls);

          const [schedRes, enrollRes] = await Promise.allSettled([
            subjectKey ? fetchClassSchedules(selectedBranchId, cls.id) : Promise.resolve([]),
            fetchClassEnrollments(selectedBranchId, cls.id, 'current'),
          ]);

          let sessionsCount = 0;
          if (subjectKey) {
            sessionsCount = calendarCounts.get(clsKey) ?? 0;
            if (sessionsCount === 0 && schedRes.status === 'fulfilled') {
              sessionsCount = countScheduledSessionsInMonth(schedRes.value, yearMonth);
            }
            if (sessionsCount === 0 && Array.isArray(cls.mainSchedule) && cls.mainSchedule.length > 0) {
              sessionsCount = countScheduledSessionsInMonth(cls.mainSchedule, yearMonth);
            }
            classSessionCounts.set(clsKey, sessionsCount);
          }

          if (enrollRes.status === 'fulfilled') {
            for (const enr of enrollRes.value) {
              if (!enr) continue;
              const studentKey = toIdKey(enr.studentId ?? enr.student?.id);
              if (!studentKey) continue;
              if (enr.endedOn) continue;

              enrolledAnyGradeStudentIds.add(studentKey);

              if (subjectKey) {
                const set = enrolledStudentSubjects.get(studentKey) ?? new Set<AccountingSubjectKey>();
                set.add(subjectKey);
                enrolledStudentSubjects.set(studentKey, set);

                const perSub = enrolledStudentClassSessions.get(studentKey) ?? {};
                perSub[subjectKey] = (perSub[subjectKey] ?? 0) + sessionsCount;
                enrolledStudentClassSessions.set(studentKey, perSub);
              }

              const name = (enr.fullName || enr.studentName || enr.student?.fullName || '').trim();
              if (name) {
                enrolledNameFallback.set(studentKey, name);
              }
            }
          }
        }),
      );

      // Index tuition notices (planned sessions per student per subject + previousBalance)
      const noticeSessionsByStudent = new Map<
        string,
        Partial<Record<AccountingSubjectKey, { sessions: number; amount: number }>>
      >();
      const noticePreviousBalanceByStudent = new Map<string, number>();

      for (const notice of tuitionNotices) {
        if (!notice) continue;
        const studentKey = toIdKey(notice.studentId ?? notice.student?.id);
        if (!studentKey) continue;

        if (typeof notice.previousBalance === 'number' && notice.previousBalance > 0) {
          noticePreviousBalanceByStudent.set(studentKey, toThousandVnd(notice.previousBalance));
        }

        const lines = Array.isArray(notice.lines)
          ? notice.lines
          : Array.isArray(notice.items)
            ? notice.items
            : [];
        const mapForStudent = noticeSessionsByStudent.get(studentKey) ?? {};

        for (const line of lines) {
          const lineSubId = toIdKey(line.subjectId);
          const lineClassId = toIdKey(line.classId);
          const lineClass = lineClassId ? classById.get(lineClassId) : undefined;
          const subjectKey =
            (lineSubId ? subjectKeyById.get(lineSubId) : null) ??
            resolveAccountingSubjectKey(line.subjectName) ??
            (lineClass ? resolveClassSubject(lineClass) : null);
          if (!subjectKey) continue;

          const sess =
            typeof line.plannedSessions === 'number'
              ? line.plannedSessions
              : typeof line.sessions === 'number'
                ? line.sessions
                : typeof line.sessionCount === 'number'
                  ? line.sessionCount
                  : 0;
          const rawAmt =
            typeof line.amount === 'number'
              ? line.amount
              : typeof line.recordedAmount === 'number'
                ? line.recordedAmount
                : 0;
          const prev = mapForStudent[subjectKey] ?? { sessions: 0, amount: 0 };
          mapForStudent[subjectKey] = {
            sessions: prev.sessions + sess,
            amount: prev.amount + toThousandVnd(rawAmt),
          };
        }

        if (Object.keys(mapForStudent).length === 0 && Array.isArray(notice.classes)) {
          for (const nc of notice.classes) {
            const ncClassId = toIdKey(nc.classId);
            const ncSubId = toIdKey(nc.subjectId);
            const cls = ncClassId ? classById.get(ncClassId) : undefined;
            const subjectKey =
              (ncSubId ? subjectKeyById.get(ncSubId) : null) ??
              resolveAccountingSubjectKey(nc.subjectName) ??
              (cls ? resolveClassSubject(cls) : null);
            if (!subjectKey) continue;
            const sess = typeof nc.sessions === 'number' ? nc.sessions : 0;
            if (sess > 0) {
              const prev = mapForStudent[subjectKey] ?? { sessions: 0, amount: 0 };
              mapForStudent[subjectKey] = { sessions: prev.sessions + sess, amount: prev.amount };
            }
          }
        }

        if (Object.keys(mapForStudent).length > 0) {
          noticeSessionsByStudent.set(studentKey, mapForStudent);
        }
      }

      // Index debts from server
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
            const subIdKey = toIdKey(sub.subjectId);
            const subKey =
              (subIdKey ? subjectKeyById.get(subIdKey) : null) ??
              resolveAccountingSubjectKey(sub.subjectName);
            if (!subKey) continue;
            entry.bySubject[subKey] =
              (entry.bySubject[subKey] ?? 0) + toThousandVnd(sub.debt ?? sub.amount ?? 0);
          }
        } else if (debt.subjectId || debt.subjectName) {
          const subIdKey = toIdKey(debt.subjectId);
          const subKey =
            (subIdKey ? subjectKeyById.get(subIdKey) : null) ??
            resolveAccountingSubjectKey(debt.subjectName);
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

      // Collect all students belonging to the selected gradeLevel (or enrolled in any class of this grade)
      const serverStudentsById = new Map<string, ServerStudentRecord>();
      for (const st of allStudents) {
        const studentKey = toIdKey(st.id);
        if (!studentKey) continue;
        const stGrade = normalizeGradeLevel(st.gradeLevel);
        const isStopped = st.status?.toLowerCase() === 'stopped';
        const isInGradeClass =
          enrolledAnyGradeStudentIds.has(studentKey) || enrolledStudentSubjects.has(studentKey);
        if ((stGrade === targetGrade && !isStopped) || isInGradeClass) {
          serverStudentsById.set(studentKey, st);
        }
      }

      // Also inspect inline enrollments/classes on student records if class enrollments endpoint returned empty
      for (const [studentKey, st] of serverStudentsById.entries()) {
        if (enrolledStudentClassSessions.has(studentKey)) continue;
        const perSub: Partial<Record<AccountingSubjectKey, number>> = {};
        const inlineList = [...(st.enrollments || []), ...(st.classes || [])];
        for (const item of inlineList) {
          if ('endedOn' in item && item.endedOn) continue;
          const cKey = toIdKey(item.classId ?? ('id' in item ? item.id : undefined));
          const subIdKey = toIdKey(item.subjectId);
          const cls = cKey ? classById.get(cKey) : undefined;
          const subKey =
            (subIdKey ? subjectKeyById.get(subIdKey) : null) ??
            resolveAccountingSubjectKey(item.subjectName) ??
            (cls ? resolveClassSubject(cls) : null);
          if (!subKey) continue;
          let sess = cKey ? classSessionCounts.get(cKey) ?? 0 : 0;
          if (sess === 0 && cls && Array.isArray(cls.mainSchedule) && cls.mainSchedule.length > 0) {
            sess = countScheduledSessionsInMonth(cls.mainSchedule, yearMonth);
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
      // Keep existing manual/imported rows first
      for (const r of rows) {
        mergedByKey.set(r.studentKey, r);
      }

      const allTargetStudentIds = new Set<string>([
        ...serverStudentsById.keys(),
        ...enrolledAnyGradeStudentIds,
        ...enrolledStudentSubjects.keys(),
      ]);

      for (const studentKey of allTargetStudentIds) {
        const st = serverStudentsById.get(studentKey);
        const fullName = (st?.fullName || enrolledNameFallback.get(studentKey) || '').trim();
        if (!fullName) continue;

        const key = studentKey;
        const normName = normalizeNameKey(fullName);

        // If an imported row with the same name already exists, upgrade it in place
        const existingRow = existingByKey.get(key) ?? existingByNormName.get(normName);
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
        base.note = base.note || savedProfile?.defaultNote || '';

        const noticeInfo = noticeSessionsByStudent.get(studentKey);
        const classInfo = enrolledStudentClassSessions.get(studentKey);

        const resolveSubjectValues = (
          subKey: AccountingSubjectKey,
          currentSessions: number,
          currentAmount: number,
          price: number,
        ): { sessions: number; amount: number } => {
          const fromNotice = noticeInfo?.[subKey];
          if (fromNotice && (fromNotice.sessions > 0 || fromNotice.amount > 0)) {
            const sessions = fromNotice.sessions;
            const amount =
              fromNotice.amount > 0
                ? fromNotice.amount
                : computeSubjectAmount(sessions, price, base.note);
            return { sessions, amount };
          }
          const fromSchedule = classInfo?.[subKey] ?? 0;
          if (fromSchedule > 0) {
            return {
              sessions: fromSchedule,
              amount: computeSubjectAmount(fromSchedule, price, base.note),
            };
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
      setHasUnsavedChanges(finalRows.length > 0);
      setSyncSummary({
        studentsFromServer: allTargetStudentIds.size,
        classesMatched: gradeClasses.length,
        usedTuitionNotices: noticeSessionsByStudent.size > 0,
        usedServerDebts: debtByStudent.size > 0 || noticePreviousBalanceByStudent.size > 0,
        serverUnitPriceDetected: detectedPrice,
      });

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
          `Đã đồng bộ ${allTargetStudentIds.size} học sinh khối ${gradeLevel} từ ${gradeClasses.length} lớp trên máy chủ Việt Bắc. Hãy kiểm tra lại và bấm "Lưu sổ lên Firebase".`,
        );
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

      for (const prev of prevEntries) {
        const unpaid = !prev.paidDate.trim();
        const match = existingByKey.get(prev.studentKey) ?? existingByNorm.get(normalizeNameKey(prev.fullName));
        const target = match
          ? { ...match }
          : createBlankLedgerRow(prev.studentKey, nextMap.size + 1, prev.fullName, 'firebase');

        if (!match) addedStudentsCount += 1;

        if (!target.fatherPhone && prev.fatherPhone) target.fatherPhone = prev.fatherPhone;
        if (!target.motherPhone && prev.motherPhone) target.motherPhone = prev.motherPhone;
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
        `Đã tái sử dụng ${prevEntries.length} học sinh từ ${formatMonthHeading(prevMonth)} (thêm mới ${addedStudentsCount} HS, chuyển nợ cũ ${carriedDebtCount} HS chưa thu).`,
      );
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
      const imported = await importAccountingFromExcel(file, config);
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

  // Save current branch tuition config to Firebase
  const handleSaveConfig = async () => {
    if (!selectedBranchId || savingConfig) return;
    setSavingConfig(true);
    setErrorMessage(null);
    setStatusMessage(null);
    try {
      const payload: AccountingBranchConfig = {
        ...config,
        branchId: selectedBranchId,
        updatedBy: user.fullName || user.username || '',
      };
      await saveAccountingBranchConfig(payload);
      setConfig(payload);
      setStatusMessage('Đã lưu cài đặt đơn giá học phí của cơ sở lên Firebase.');
    } catch (err) {
      setErrorMessage(
        err instanceof Error ? err.message : 'Không thể lưu cài đặt đơn giá lên Firebase.',
      );
    } finally {
      setSavingConfig(false);
    }
  };

  const handleRecalculateAllAmounts = () => {
    setRows((prev) => prev.map((r) => recalculateRowAmounts(r, config)));
    setHasUnsavedChanges(true);
    setStatusMessage('Đã tính lại cột Số tiền cho toàn bộ học sinh theo đơn giá cơ sở hiện tại.');
  };

  // Save full monthly ledger + reusable student profiles to Firebase
  const handleSaveLedger = async () => {
    if (!selectedBranchId || savingLedger) return;
    setSavingLedger(true);
    setErrorMessage(null);
    setStatusMessage(null);

    try {
      const result = await saveAccountingLedgerToFirebase({
        branchId: selectedBranchId,
        yearMonth,
        gradeLevel,
        rows,
        removedStudentKeys: removedKeys,
        existingProfileMap: profilesMap,
        alsoSaveProfiles: true,
      });

      const refreshedProfiles = await listAccountingStudentProfiles(selectedBranchId);
      const nextMap = new Map<string, AccountingStudentProfile>();
      for (const p of refreshedProfiles) {
        nextMap.set(p.studentKey, p);
      }
      setProfilesMap(nextMap);
      setRows((prev) => prev.map((r) => ({ ...r, persistedInDb: true })));
      setRemovedKeys([]);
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
    setRows((prev) => sortLedgerRowsByName(prev));
    setHasUnsavedChanges(true);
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

  // Filtered view for display
  const visibleRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return rows.filter((row) => {
      const hasDebt =
        row.mathOldDebt !== 0 ||
        row.chemistryOldDebt !== 0 ||
        row.physicsOldDebt !== 0 ||
        row.englishOldDebt !== 0;
      const isPaid = Boolean(row.paidDate.trim());
      const missingPhone = !row.fatherPhone.trim() && !row.motherPhone.trim();

      if (paymentFilter === 'unpaid' && isPaid) return false;
      if (paymentFilter === 'paid' && !isPaid) return false;
      if (paymentFilter === 'has_debt' && !hasDebt) return false;
      if (paymentFilter === 'missing_phone' && !missingPhone) return false;

      if (q) {
        const hay = `${row.fullName} ${row.fatherPhone} ${row.motherPhone} ${row.note} ${row.collector} ${row.payer}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [rows, searchQuery, paymentFilter]);

  const totals = useMemo(() => {
    let totalDue = 0;
    let totalCollected = 0;
    let totalOldDebt = 0;
    let paidCount = 0;

    for (const row of rows) {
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
  }, [rows]);

  const monthHeading = formatMonthHeading(yearMonth);

  return (
    <div className="flex-1 flex flex-col gap-4 min-w-0">
      {/* Control Header */}
      <div className="bg-white border border-slate-200 rounded-xl p-5 flex flex-col gap-4">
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

            {/* Price settings toggle */}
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
              Đơn giá cơ sở ({config.defaultUnitPrice}k/buổi)
            </button>
          </div>

          {/* Primary actions */}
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
              disabled={!selectedBranchId || savingLedger || (rows.length === 0 && removedKeys.length === 0)}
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
        </div>

        {/* Active classes of selected grade from branch class list */}
        {selectedBranchId && (classesLoadError || selectedGradeClasses.length > 0) && (
          <div className="pt-3 border-t border-slate-100 flex flex-wrap items-center gap-x-2 gap-y-1.5 text-xs">
            {classesLoadError ? (
              <span className="text-red-700 font-medium">{classesLoadError}</span>
            ) : (
              <>
                <span className="font-semibold text-slate-600 whitespace-nowrap">
                  Các lớp đang có của Khối {gradeLevel} ({selectedGradeClasses.length} lớp):
                </span>
                {selectedGradeClasses.map((cls) => (
                  <span
                    key={String(cls.id)}
                    className={`inline-flex items-center gap-1 rounded border px-2 py-0.5 text-[11px] font-medium ${
                      cls.type === 'CATCHUP'
                        ? 'border-amber-200 bg-amber-50 text-amber-800'
                        : 'border-slate-200 bg-slate-50 text-slate-700'
                    }`}
                  >
                    <span>{cls.name}</span>
                    {cls.subjectName && (
                      <span className="text-slate-500">· {cls.subjectName}</span>
                    )}
                    {typeof cls.assignedStudentCount === 'number' && (
                      <span className="font-mono-tabular text-teal-700">
                        ({cls.assignedStudentCount} HS)
                      </span>
                    )}
                  </span>
                ))}
              </>
            )}
          </div>
        )}

        {/* Collapsible Branch Unit Price Settings */}
        {showPricePanel && selectedBranchId && (
          <div className="pt-3.5 border-t border-slate-200 bg-slate-50/70 -mx-5 px-5 py-3.5 flex flex-wrap items-end gap-3">
            <div className="w-28">
              <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                Mặc định (nghìn)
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

            {(
              [
                { key: 'mathPrice', label: 'Toán' },
                { key: 'chemistryPrice', label: 'Hoá học' },
                { key: 'physicsPrice', label: 'Vật Lý' },
                { key: 'englishPrice', label: 'Tiếng Anh' },
              ] as const
            ).map((item) => (
              <div key={item.key} className="w-24">
                <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                  {item.label}
                </label>
                <input
                  type="number"
                  min={0}
                  max={100000}
                  step={5}
                  value={config[item.key]}
                  onChange={(e) =>
                    setConfig((prev) => ({
                      ...prev,
                      [item.key]: Math.max(0, Number(e.target.value) || 0),
                    }))
                  }
                  className="w-full h-8 rounded-lg border border-slate-300 bg-white px-2 text-xs font-mono-tabular text-slate-900 focus:outline-none focus:ring-2 focus:ring-teal-600"
                />
              </div>
            ))}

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
                {savingConfig ? 'Đang lưu...' : 'Lưu đơn giá cơ sở'}
              </button>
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

        {/* Filter & Summary Row */}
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
              <option value="all">Tất cả ({rows.length} HS)</option>
              <option value="unpaid">Chưa thu ({rows.length - totals.paidCount})</option>
              <option value="paid">Đã thu ({totals.paidCount})</option>
              <option value="has_debt">Có nợ cũ</option>
              <option value="missing_phone">Thiếu cả 2 SĐT</option>
            </select>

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
              ({totals.paidCount}/{rows.length})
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
      </div>

      {/* Main Spreadsheet Table matching the PDF template */}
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
                      colSpan={4}
                      rowSpan={2}
                      className="border-r border-b border-slate-500 px-3 py-2 text-center font-bold text-sm bg-white whitespace-nowrap"
                    >
                      DANH SÁCH HỌC SINH LỚP {gradeLevel.toUpperCase()}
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
                      colSpan={2}
                      rowSpan={3}
                      className="border-r border-b border-slate-500 px-2 py-1 text-center font-bold min-w-[148px]"
                    >
                      SĐT
                    </th>
                    {ACCOUNTING_SUBJECTS.map((sub) => (
                      <th
                        key={sub.key}
                        colSpan={3}
                        className="border-r border-b border-slate-500 px-2 py-1 text-center font-bold whitespace-nowrap"
                      >
                        {sub.label}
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
                    {ACCOUNTING_SUBJECTS.map((sub) => (
                      <Fragment key={sub.key}>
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
                    {ACCOUNTING_SUBJECTS.map((sub) => (
                      <Fragment key={sub.key}>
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
                          ).map((sub) => (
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
                                  className="w-full h-8 px-1 rounded bg-transparent text-center font-mono-tabular text-[12px] text-slate-900 focus:bg-white focus:outline-none focus:ring-1 focus:ring-teal-600"
                                />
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
                          ))}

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
    </div>
  );
}
