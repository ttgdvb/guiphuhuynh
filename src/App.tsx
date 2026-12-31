import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { CheckCircle2, Download, Images, LogOut } from 'lucide-react';
import { AccountingView } from './components/AccountingView';
import { CheckoutImagesModal } from './components/CheckoutImagesModal';
import { ErrorBoundary } from './components/ErrorBoundary';
import { LoginForm } from './components/LoginForm';
import { MonthlyScoreView } from './components/MonthlyScoreView';
import { ReportPreviewSheet } from './components/ReportPreviewSheet';
import { ReportSidebar } from './components/ReportSidebar';
import { StaffCheckoutView } from './components/StaffCheckoutView';
import {
  exportAccountingToExcel,
  type AccountingExportInput,
} from './lib/accountingExcel';
import {
  ApiError,
  fetchBranches,
  fetchClassSessions,
  fetchMe,
  fetchSessionAttendance,
  logout,
  setOnUnauthorized,
} from './lib/api';
import {
  downloadAllCheckoutImages,
  type GeneratedCheckoutImage,
} from './lib/checkoutImageExport';
import {
  exportMonthlyScoresToExcel,
  exportReportToExcel,
  exportStaffCheckoutsToExcel,
  type MonthlyScoresExportInput,
  type StaffCheckoutsExportInput,
} from './lib/excelExport';
import { exportReportToImages } from './lib/reportImageExport';
import {
  buildReportRows,
  computeFollowUpSchedule,
  filterAndSortReportRows,
  filterValidSessions,
  getDefaultStudentFilter,
  getReportFilterCounts,
  getTodayVietnamDate,
  mergeSameDayClassAttendances,
  sortSessionsForSelect,
  type SessionAttendancePair,
} from './lib/reportLogic';
import type {
  AttendanceResponse,
  AuthUser,
  Branch,
  ClassSession,
  DailyReportFilterState,
  MainTab,
  ReinforcementRule,
  StudentFilterMode,
  StudentScheduleOverride,
} from './types/report';

function createDefaultFilter(groupFilter: StudentFilterMode = 'all'): DailyReportFilterState {
  return {
    groupFilter,
    scoreFilter: 'all',
    minScore: '',
    maxScore: '',
    searchQuery: '',
    sortMode: 'default',
  };
}

function getDefaultCombineSameDay(
  session: ClassSession | null,
  allSessions: ClassSession[],
): boolean {
  if (!session) return false;
  const siblings = allSessions.filter((s) => s.classId === session.classId);
  if (siblings.length <= 1) return false;
  const isMakeupOnlyShift = Boolean(
    session.isExtra || session.isCatchup || (session.makeupCount ?? 0) > 0,
  );
  return !isMakeupOnlyShift;
}

export default function App() {
  const [authChecking, setAuthChecking] = useState(true);
  const [user, setUser] = useState<AuthUser | null>(null);
  const [sessionExpiredMessage, setSessionExpiredMessage] = useState<string | null>(null);
  const [activeTab, setActiveTab] = useState<MainTab>('daily_report');
  const [reportTab, setReportTab] = useState<'daily' | 'monthly'>('daily');
  // Kept mounted once opened, because building the monthly table reads every session of the month
  const [monthlyOpened, setMonthlyOpened] = useState(false);

  const [selectedDate, setSelectedDate] = useState<string>(() => getTodayVietnamDate());
  const [branches, setBranches] = useState<Branch[]>([]);
  const [branchesLoading, setBranchesLoading] = useState(false);
  const [branchesError, setBranchesError] = useState<string | null>(null);
  const [selectedBranchId, setSelectedBranchId] = useState<string>('');

  const [sessions, setSessions] = useState<ClassSession[]>([]);
  const [sessionsLoading, setSessionsLoading] = useState(false);
  const [sessionsError, setSessionsError] = useState<string | null>(null);
  const [selectedSession, setSelectedSession] = useState<ClassSession | null>(null);

  const [attendance, setAttendance] = useState<AttendanceResponse | null>(null);
  const [attendanceLoading, setAttendanceLoading] = useState(false);
  const [attendanceError, setAttendanceError] = useState<string | null>(null);
  const [combineSameDayClass, setCombineSameDayClass] = useState(false);

  const [rule, setRule] = useState<ReinforcementRule>({
    enabled: true,
    scoreThreshold: 5,
    includeNullScore: false,
  });
  const [reportFilter, setReportFilter] = useState<DailyReportFilterState>(() =>
    createDefaultFilter('all'),
  );
  const [excludedStudentIds, setExcludedStudentIds] = useState<Set<number>>(() => new Set());
  const [customFollowUpText, setCustomFollowUpText] = useState<string | null>(null);
  const [manualOverrides, setManualOverrides] = useState<Record<number, StudentScheduleOverride>>(
    {},
  );
  const [exporting, setExporting] = useState(false);
  const [exportingReportImages, setExportingReportImages] = useState(false);
  const [reportImagePageSize, setReportImagePageSize] = useState<number>(20);
  const [generatedReportImages, setGeneratedReportImages] =
    useState<GeneratedCheckoutImage[] | null>(null);
  const [generatedReportImagesTitle, setGeneratedReportImagesTitle] = useState('');
  const [exportSuccessFile, setExportSuccessFile] = useState<string | null>(null);
  const [exportError, setExportError] = useState<string | null>(null);
  const [staffCheckoutExportData, setStaffCheckoutExportData] =
    useState<StaffCheckoutsExportInput | null>(null);
  const [accountingExportData, setAccountingExportData] =
    useState<AccountingExportInput | null>(null);

  const [monthlyScoreExportData, setMonthlyScoreExportData] =
    useState<MonthlyScoresExportInput | null>(null);

  const sessionsReqSeq = useRef(0);
  const attendanceReqSeq = useRef(0);

  const resetSessionAndAttendance = useCallback(() => {
    attendanceReqSeq.current += 1;
    setSessions([]);
    setSelectedSession(null);
    setCombineSameDayClass(false);
    setAttendance(null);
    setAttendanceLoading(false);
    setAttendanceError(null);
    setReportFilter(createDefaultFilter('all'));
    setExcludedStudentIds(new Set());
    setManualOverrides({});
    setExportSuccessFile(null);
    setExportError(null);
  }, []);

  const handleUnauthorized = useCallback(() => {
    setUser(null);
    setBranches([]);
    setSelectedBranchId('');
    setActiveTab('daily_report');
    setReportTab('daily');
    setMonthlyOpened(false);
    resetSessionAndAttendance();
    setSessionExpiredMessage('Phiên đăng nhập đã hết hạn. Vui lòng đăng nhập lại.');
  }, [resetSessionAndAttendance]);

  useEffect(() => {
    setOnUnauthorized(handleUnauthorized);
    return () => setOnUnauthorized(null);
  }, [handleUnauthorized]);

  // Verify existing session on startup
  useEffect(() => {
    let active = true;
    (async () => {
      try {
        const me = await fetchMe();
        if (active) {
          setUser(me);
          setSessionExpiredMessage(null);
        }
      } catch {
        if (active) {
          setUser(null);
        }
      } finally {
        if (active) {
          setAuthChecking(false);
        }
      }
    })();
    return () => {
      active = false;
    };
  }, []);

  // Load branches once authenticated
  useEffect(() => {
    if (!user) return;
    let active = true;
    setBranchesLoading(true);
    setBranchesError(null);

    (async () => {
      try {
        const items = await fetchBranches();
        if (!active) return;
        setBranches(items);
        if (items.length === 1) {
          setSelectedBranchId(items[0].id);
        } else if (user.branchId != null) {
          const matched = items.find((b) => b.id === String(user.branchId));
          setSelectedBranchId(matched ? matched.id : '');
        } else {
          setSelectedBranchId('');
        }
      } catch (err) {
        if (!active) return;
        if (err instanceof ApiError && err.status === 401) return;
        setBranchesError(
          err instanceof Error ? err.message : 'Không thể tải danh sách cơ sở.',
        );
      } finally {
        if (active) {
          setBranchesLoading(false);
        }
      }
    })();

    return () => {
      active = false;
    };
  }, [user]);

  const loadAttendanceForSession = useCallback(
    async (
      branchId: string,
      session: ClassSession,
      siblingSessions: ClassSession[] = [session],
      shouldCombine = false,
    ) => {
      const reqId = ++attendanceReqSeq.current;
      setAttendance(null);
      setManualOverrides({});
      setAttendanceLoading(true);
      setAttendanceError(null);
      setExportSuccessFile(null);
      setExportError(null);

      try {
        const targets =
          shouldCombine && siblingSessions.length > 1 ? siblingSessions : [session];

        if (targets.length === 1) {
          const data = await fetchSessionAttendance(
            branchId,
            session.classId,
            session.shiftId,
            session.date || selectedDate,
            Boolean(session.isExtra),
          );
          if (reqId !== attendanceReqSeq.current) return;
          setAttendance(data);
          setManualOverrides({});
        } else {
          const settled = await Promise.allSettled(
            targets.map(async (target): Promise<SessionAttendancePair> => {
              const data = await fetchSessionAttendance(
                branchId,
                target.classId,
                target.shiftId,
                target.date || selectedDate,
                Boolean(target.isExtra),
              );
              return { session: target, attendance: data };
            }),
          );
          if (reqId !== attendanceReqSeq.current) return;

          for (const res of settled) {
            if (res.status === 'rejected' && res.reason instanceof ApiError && res.reason.status === 401) {
              return;
            }
          }

          const fulfilledPairs = settled
            .filter(
              (res): res is PromiseFulfilledResult<SessionAttendancePair> =>
                res.status === 'fulfilled',
            )
            .map((res) => res.value);

          if (fulfilledPairs.length === 0) {
            const firstErr = settled.find((res) => res.status === 'rejected') as
              | PromiseRejectedResult
              | undefined;
            throw firstErr?.reason ?? new Error('Không thể tải danh sách học sinh của các ca học.');
          }

          const merged = mergeSameDayClassAttendances(fulfilledPairs, session);
          setAttendance(merged);
          setManualOverrides({});
        }
      } catch (err) {
        if (reqId !== attendanceReqSeq.current) return;
        if (err instanceof ApiError && err.status === 401) return;
        setAttendance(null);
        setAttendanceError(
          err instanceof Error ? err.message : 'Không thể tải danh sách học sinh của ca học.',
        );
      } finally {
        if (reqId === attendanceReqSeq.current) {
          setAttendanceLoading(false);
        }
      }
    },
    [selectedDate],
  );

  const loadSessions = useCallback(
    async (branchId: string, date: string) => {
      if (!user || !branchId || !date) return;
      const reqId = ++sessionsReqSeq.current;
      setSessionsLoading(true);
      setSessionsError(null);

      try {
        const rawItems = await fetchClassSessions(branchId, date);
        if (reqId !== sessionsReqSeq.current) return;
        const valid = sortSessionsForSelect(filterValidSessions(rawItems));
        setSessions(valid);
        if (valid.length === 1) {
          const onlySession = valid[0];
          setSelectedSession(onlySession);
          setCombineSameDayClass(false);
          setReportFilter(createDefaultFilter(getDefaultStudentFilter(onlySession)));
          setExcludedStudentIds(new Set());
          void loadAttendanceForSession(branchId, onlySession, [onlySession], false);
        }
      } catch (err) {
        if (reqId !== sessionsReqSeq.current) return;
        if (err instanceof ApiError && err.status === 401) return;
        setSessions([]);
        setSessionsError(
          err instanceof Error ? err.message : 'Không thể tải danh sách lớp và ca học.',
        );
      } finally {
        if (reqId === sessionsReqSeq.current) {
          setSessionsLoading(false);
        }
      }
    },
    [user, loadAttendanceForSession],
  );

  // Reload sessions whenever branch or date changes
  useEffect(() => {
    resetSessionAndAttendance();
    if (!user || !selectedBranchId || !selectedDate) return;
    void loadSessions(selectedBranchId, selectedDate);
  }, [user, selectedBranchId, selectedDate, loadSessions, resetSessionAndAttendance]);

  const handleDateChange = (nextDate: string) => {
    if (nextDate === selectedDate) return;
    setSelectedDate(nextDate);
    setCustomFollowUpText(null);
  };

  const handleBranchChange = (nextBranchId: string) => {
    if (nextBranchId === selectedBranchId) return;
    setSelectedBranchId(nextBranchId);
    setExportSuccessFile(null);
    setExportError(null);
  };

  const handleSessionChange = (session: ClassSession | null) => {
    setSelectedSession(session);
    const shouldCombine = getDefaultCombineSameDay(session, sessions);
    setCombineSameDayClass(shouldCombine);
    setReportFilter(createDefaultFilter(getDefaultStudentFilter(session)));
    setExcludedStudentIds(new Set());
    if (!session) {
      attendanceReqSeq.current += 1;
      setAttendance(null);
      setAttendanceLoading(false);
      setAttendanceError(null);
      setManualOverrides({});
      setExportSuccessFile(null);
      return;
    }
    if (selectedBranchId) {
      const siblings = sessions.filter((s) => s.classId === session.classId);
      void loadAttendanceForSession(selectedBranchId, session, siblings, shouldCombine);
    }
  };

  const sameClassSessions = useMemo(() => {
    if (!selectedSession) return [];
    return sessions.filter((s) => s.classId === selectedSession.classId);
  }, [sessions, selectedSession]);

  const mergedSessionsLabel = useMemo(() => {
    if (sameClassSessions.length <= 1) return '';
    return sameClassSessions
      .map((s) => `${s.shiftName}${s.isExtra || (s.makeupCount ?? 0) > 0 ? ' (Bù)' : ''}`)
      .join(' + ');
  }, [sameClassSessions]);

  const handleToggleCombineSameDayClass = (next: boolean) => {
    setCombineSameDayClass(next);
    setExcludedStudentIds(new Set());
    setExportSuccessFile(null);
    if (next && reportFilter.groupFilter === 'makeup_only') {
      setReportFilter((prev) => ({
        ...prev,
        groupFilter: 'present_makeup_and_unmade_absent',
      }));
    }
    if (selectedBranchId && selectedSession) {
      void loadAttendanceForSession(selectedBranchId, selectedSession, sameClassSessions, next);
    }
  };

  const selectedBranch = useMemo(
    () => branches.find((b) => b.id === selectedBranchId) ?? null,
    [branches, selectedBranchId],
  );

  const effectiveSessionDate = attendance?.date || selectedSession?.date || selectedDate;
  const effectiveFollowUpText = useMemo(
    () =>
      customFollowUpText !== null
        ? customFollowUpText
        : computeFollowUpSchedule(effectiveSessionDate),
    [customFollowUpText, effectiveSessionDate],
  );

  const allReportRows = useMemo(() => {
    if (!attendance?.students) return [];
    return buildReportRows(
      attendance.students,
      effectiveSessionDate,
      rule,
      manualOverrides,
      'all',
      effectiveFollowUpText,
    );
  }, [attendance, effectiveSessionDate, rule, manualOverrides, effectiveFollowUpText]);

  const reportFilterCounts = useMemo(
    () => getReportFilterCounts(allReportRows),
    [allReportRows],
  );

  const filteredReportRows = useMemo(
    () => filterAndSortReportRows(allReportRows, reportFilter, rule.scoreThreshold),
    [allReportRows, reportFilter, rule.scoreThreshold],
  );

  const exportReportRows = useMemo(() => {
    return filteredReportRows
      .filter((row) => !excludedStudentIds.has(row.studentId))
      .map((row, idx) => ({ ...row, stt: idx + 1 }));
  }, [filteredReportRows, excludedStudentIds]);

  const manualOverrideCount = useMemo(() => {
    return allReportRows.filter((row) => row.isManuallyOverridden).length;
  }, [allReportRows]);

  const handleToggleExcludeStudent = (studentId: number) => {
    setExcludedStudentIds((prev) => {
      const next = new Set(prev);
      if (next.has(studentId)) {
        next.delete(studentId);
      } else {
        next.add(studentId);
      }
      return next;
    });
    setExportSuccessFile(null);
  };

  const handleToggleSelectAllVisible = (selectAll: boolean) => {
    setExcludedStudentIds((prev) => {
      const next = new Set(prev);
      for (const row of filteredReportRows) {
        if (selectAll) {
          next.delete(row.studentId);
        } else {
          next.add(row.studentId);
        }
      }
      return next;
    });
    setExportSuccessFile(null);
  };

  const handleResetReportFilters = () => {
    setReportFilter(createDefaultFilter('all'));
    setExcludedStudentIds(new Set());
    setExportSuccessFile(null);
  };

  const handleUpdateSchedule = (
    studentId: number,
    field: 'makeupSchedule' | 'reinforcementSchedule',
    value: string,
  ) => {
    setManualOverrides((prev) => ({
      ...prev,
      [studentId]: {
        ...prev[studentId],
        [field]: value,
      },
    }));
    setExportSuccessFile(null);
  };

  const handleExportExcel = async () => {
    if (!attendance || !selectedSession || exporting || exportReportRows.length === 0) return;
    setExporting(true);
    setExportError(null);
    setExportSuccessFile(null);

    try {
      const filename = await exportReportToExcel({
        branchName: selectedBranch?.name ?? '',
        className: attendance.className || selectedSession.className,
        sessionDate: attendance.date || selectedSession.date || selectedDate,
        startTime: selectedSession.startTime,
        rows: exportReportRows,
      });
      setExportSuccessFile(filename);
    } catch (err) {
      setExportError(
        err instanceof Error ? err.message : 'Xuất file Excel thất bại. Vui lòng thử lại.',
      );
    } finally {
      setExporting(false);
    }
  };

  const handleExportReportImages = async (
    pageSizeOverride?: number,
    shouldAutoDownload = true,
  ) => {
    if (!attendance || !selectedSession || exportingReportImages || exportReportRows.length === 0) {
      return;
    }
    const targetPageSize = pageSizeOverride ?? reportImagePageSize;
    setExportingReportImages(true);
    setExportError(null);
    setExportSuccessFile(null);

    try {
      const className = attendance.className || selectedSession.className;
      const images = await exportReportToImages(
        {
          branchName: selectedBranch?.name ?? '',
          className,
          sessionDate: attendance.date || selectedSession.date || selectedDate,
          startTime: selectedSession.startTime,
          rows: exportReportRows,
        },
        targetPageSize,
      );
      setGeneratedReportImagesTitle(`Xuất ảnh kết quả học · Lớp ${className}`);
      setGeneratedReportImages(images);
      if (shouldAutoDownload) {
        void downloadAllCheckoutImages(images);
      }
    } catch (err) {
      setExportError(
        err instanceof Error ? err.message : 'Xuất file ảnh thất bại. Vui lòng thử lại.',
      );
    } finally {
      setExportingReportImages(false);
    }
  };

  const handleReportImagePageSizeChange = (nextSize: number) => {
    setReportImagePageSize(nextSize);
    if (generatedReportImages) {
      void handleExportReportImages(nextSize, false);
    }
  };

  const handleExportCheckoutsExcel = useCallback(async () => {
    if (!staffCheckoutExportData || exporting || staffCheckoutExportData.rows.length === 0) return;
    setExporting(true);
    setExportError(null);
    setExportSuccessFile(null);

    try {
      const filename = await exportStaffCheckoutsToExcel(staffCheckoutExportData);
      setExportSuccessFile(filename);
    } catch (err) {
      setExportError(
        err instanceof Error ? err.message : 'Xuất file Excel thất bại. Vui lòng thử lại.',
      );
    } finally {
      setExporting(false);
    }
  }, [staffCheckoutExportData, exporting]);

  const handleExportAccountingExcel = useCallback(async () => {
    if (!accountingExportData || exporting || accountingExportData.rows.length === 0) return;
    setExporting(true);
    setExportError(null);
    setExportSuccessFile(null);

    try {
      const filename = await exportAccountingToExcel(accountingExportData);
      setExportSuccessFile(filename);
    } catch (err) {
      setExportError(
        err instanceof Error ? err.message : 'Xuất file Excel kế toán thất bại. Vui lòng thử lại.',
      );
    } finally {
      setExporting(false);
    }
  }, [accountingExportData, exporting]);

  const handleExportMonthlyScores = async () => {
    if (!monthlyScoreExportData || exporting) return;
    setExporting(true);
    setExportError(null);
    setExportSuccessFile(null);

    try {
      setExportSuccessFile(await exportMonthlyScoresToExcel(monthlyScoreExportData));
    } catch (err) {
      setExportError(
        err instanceof Error ? err.message : 'Xuất file Excel điểm tháng thất bại. Vui lòng thử lại.',
      );
    } finally {
      setExporting(false);
    }
  };

  const handleReportTabChange = (tab: 'daily' | 'monthly') => {
    setReportTab(tab);
    if (tab === 'monthly') setMonthlyOpened(true);
    setExportSuccessFile(null);
    setExportError(null);
  };

  const handleTabChange = (tab: MainTab) => {
    setActiveTab(tab);
    setExportSuccessFile(null);
    setExportError(null);
  };

  const handleLogout = async () => {
    await logout();
    setUser(null);
    setBranches([]);
    setSelectedBranchId('');
    setActiveTab('daily_report');
    setReportTab('daily');
    setMonthlyOpened(false);
    setSessionExpiredMessage(null);
    resetSessionAndAttendance();
  };

  if (authChecking) {
    return (
      <div className="min-h-screen bg-slate-50 flex items-center justify-center p-6">
        <div className="text-sm text-slate-500">Đang kiểm tra phiên đăng nhập...</div>
      </div>
    );
  }

  if (!user) {
    return (
      <LoginForm
        sessionExpiredMessage={sessionExpiredMessage}
        onSuccess={(loggedInUser) => {
          setSessionExpiredMessage(null);
          setUser(loggedInUser);
        }}
      />
    );
  }

  const canExportDaily = Boolean(
    attendance &&
      selectedSession &&
      !attendanceLoading &&
      !exporting &&
      exportReportRows.length > 0,
  );

  const canExportDailyImages = Boolean(
    attendance &&
      selectedSession &&
      !attendanceLoading &&
      !exportingReportImages &&
      exportReportRows.length > 0,
  );

  const canExportCheckouts = Boolean(
    staffCheckoutExportData && !exporting && staffCheckoutExportData.rows.length > 0,
  );

  const canExportAccounting = Boolean(
    accountingExportData && !exporting && accountingExportData.rows.length > 0,
  );

  return (
    <ErrorBoundary>
      <div className="min-h-screen bg-slate-50 flex flex-col">
        {/* Top Bar Contract: 3 zones separated by gap-8 */}
        <header className="bg-white border-b border-slate-200 px-6 py-3.5">
          <div className="max-w-[1440px] mx-auto flex items-center justify-between gap-8">
            {/* Zone 1: Brand wordmark */}
            <span className="text-lg font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0">
              Trung tâm giáo dục Việt Bắc
            </span>

            {/* Zone 2: Quiet text navigation & account info */}
            <nav
              aria-label="Chức năng chính"
              className="hidden md:flex items-center gap-6 text-sm text-slate-600 min-w-0"
            >
              <button
                type="button"
                onClick={() => handleTabChange('daily_report')}
                className={`whitespace-nowrap shrink-0 transition-colors ${
                  activeTab === 'daily_report'
                    ? 'font-semibold text-teal-700'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Báo cáo học tập
              </button>

              <button
                type="button"
                onClick={() => handleTabChange('staff_checkouts')}
                className={`whitespace-nowrap shrink-0 transition-colors ${
                  activeTab === 'staff_checkouts'
                    ? 'font-semibold text-teal-700'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Báo giờ về
              </button>

              <button
                type="button"
                onClick={() => handleTabChange('accounting')}
                className={`whitespace-nowrap shrink-0 transition-colors ${
                  activeTab === 'accounting'
                    ? 'font-semibold text-teal-700'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Kế toán
              </button>

              <span className="text-slate-300 shrink-0" aria-hidden="true">
                /
              </span>
              <span className="truncate max-w-[180px] text-slate-700">
                {user.fullName || user.username}
              </span>
              <button
                type="button"
                onClick={handleLogout}
                className="inline-flex items-center gap-1.5 text-slate-600 hover:text-slate-900 hover:underline transition-colors whitespace-nowrap shrink-0"
              >
                <LogOut className="w-3.5 h-3.5" aria-hidden="true" />
                Đăng xuất
              </button>
            </nav>

            {/* Zone 3: 1 primary CTA */}
            <div className="flex items-center gap-3 shrink-0">
              <button
                type="button"
                onClick={handleLogout}
                className="md:hidden text-xs font-medium text-slate-600 hover:text-slate-900 whitespace-nowrap shrink-0"
              >
                Đăng xuất
              </button>

              {activeTab === 'daily_report' && reportTab === 'daily' && (
                <>
                  <button
                    type="button"
                    onClick={() => void handleExportReportImages()}
                    disabled={!canExportDailyImages}
                    title={`Xuất bảng kết quả học thành nhiều ảnh PNG (tối đa ${reportImagePageSize} học sinh mỗi ảnh)`}
                    className="hidden sm:inline-flex h-10 items-center gap-2 rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm font-semibold text-slate-700 hover:bg-slate-50 transition-colors focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-700 disabled:bg-slate-100 disabled:text-slate-400 disabled:border-slate-200 disabled:cursor-not-allowed whitespace-nowrap shrink-0"
                  >
                    <Images className="w-4 h-4" aria-hidden="true" />
                    {exportingReportImages ? 'Đang tạo ảnh...' : `Xuất ảnh (${reportImagePageSize})`}
                  </button>
                  <button
                    type="button"
                    onClick={handleExportExcel}
                    disabled={!canExportDaily}
                    className="h-10 inline-flex items-center gap-2 rounded-lg bg-teal-700 px-4 py-2 text-sm font-semibold text-white hover:bg-teal-800 transition-colors focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-700 disabled:bg-slate-200 disabled:text-slate-500 disabled:cursor-not-allowed whitespace-nowrap shrink-0"
                  >
                    <Download className="w-4 h-4" aria-hidden="true" />
                    {exporting ? 'Đang tạo Excel...' : 'Xuất Excel'}
                  </button>
                </>
              )}

              {activeTab === 'daily_report' && reportTab === 'monthly' && (
                <button
                  type="button"
                  onClick={() => void handleExportMonthlyScores()}
                  disabled={!monthlyScoreExportData || exporting}
                  className="h-10 inline-flex items-center gap-2 rounded-lg bg-teal-700 px-4 py-2 text-sm font-semibold text-white hover:bg-teal-800 transition-colors focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-700 disabled:bg-slate-200 disabled:text-slate-500 disabled:cursor-not-allowed whitespace-nowrap shrink-0"
                >
                  <Download className="w-4 h-4" aria-hidden="true" />
                  {exporting ? 'Đang tạo Excel...' : 'Xuất Excel'}
                </button>
              )}

              {activeTab === 'staff_checkouts' && (
                <button
                  type="button"
                  onClick={() => void handleExportCheckoutsExcel()}
                  disabled={!canExportCheckouts}
                  className="h-10 inline-flex items-center gap-2 rounded-lg bg-teal-700 px-4 py-2 text-sm font-semibold text-white hover:bg-teal-800 transition-colors focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-700 disabled:bg-slate-200 disabled:text-slate-500 disabled:cursor-not-allowed whitespace-nowrap shrink-0"
                >
                  <Download className="w-4 h-4" aria-hidden="true" />
                  {exporting ? 'Đang tạo Excel...' : 'Xuất Excel'}
                </button>
              )}

              {activeTab === 'accounting' && (
                <button
                  type="button"
                  onClick={() => void handleExportAccountingExcel()}
                  disabled={!canExportAccounting}
                  className="h-10 inline-flex items-center gap-2 rounded-lg bg-teal-700 px-4 py-2 text-sm font-semibold text-white hover:bg-teal-800 transition-colors focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-700 disabled:bg-slate-200 disabled:text-slate-500 disabled:cursor-not-allowed whitespace-nowrap shrink-0"
                >
                  <Download className="w-4 h-4" aria-hidden="true" />
                  {exporting ? 'Đang tạo Excel...' : 'Xuất Excel'}
                </button>
              )}
            </div>
          </div>

          {/* Mobile navigation row */}
          <nav
            aria-label="Điều hướng di động"
            className="mt-3 pt-2.5 border-t border-slate-100 flex md:hidden items-center gap-4 overflow-x-auto text-xs"
          >
            <button
              type="button"
              onClick={() => handleTabChange('daily_report')}
              className={`whitespace-nowrap shrink-0 pb-1 ${
                activeTab === 'daily_report'
                  ? 'font-semibold text-teal-700 border-b-2 border-teal-700'
                  : 'text-slate-600'
              }`}
            >
              Báo cáo học tập
            </button>
            <button
              type="button"
              onClick={() => handleTabChange('staff_checkouts')}
              className={`whitespace-nowrap shrink-0 pb-1 ${
                activeTab === 'staff_checkouts'
                  ? 'font-semibold text-teal-700 border-b-2 border-teal-700'
                  : 'text-slate-600'
              }`}
            >
              Báo giờ về
            </button>
            <button
              type="button"
              onClick={() => handleTabChange('accounting')}
              className={`whitespace-nowrap shrink-0 pb-1 ${
                activeTab === 'accounting'
                  ? 'font-semibold text-teal-700 border-b-2 border-teal-700'
                  : 'text-slate-600'
              }`}
            >
              Kế toán
            </button>
          </nav>
        </header>

        <main className="flex-1 w-full max-w-[1440px] mx-auto px-4 sm:px-6 py-6 flex flex-col gap-4">
          {exportSuccessFile && (
            <div
              role="status"
              className="flex items-center gap-2.5 rounded-lg border border-teal-200 bg-teal-50 px-4 py-2.5 text-sm text-teal-900"
            >
              <CheckCircle2 className="w-4 h-4 text-teal-700 shrink-0" aria-hidden="true" />
              <span>
                Đã tải xuống file Excel:{' '}
                <strong className="font-mono-tabular">{exportSuccessFile}</strong>
              </span>
            </div>
          )}

          {exportError && (
            <div
              role="alert"
              className="rounded-lg border border-red-200 bg-red-50 px-4 py-2.5 text-sm text-red-800"
            >
              {exportError}
            </div>
          )}

          {activeTab === 'daily_report' && (
            <div
              role="tablist"
              aria-label="Chọn loại báo cáo học tập"
              className="self-start inline-flex items-center gap-1 p-1 bg-slate-200/70 rounded-lg"
            >
              {(
                [
                  ['daily', 'Báo cáo theo ngày'],
                  ['monthly', 'Tổng hợp điểm cuối tháng'],
                ] as const
              ).map(([tab, label]) => (
                <button
                  key={tab}
                  type="button"
                  role="tab"
                  aria-selected={reportTab === tab}
                  onClick={() => handleReportTabChange(tab)}
                  className={`h-9 px-4 rounded-md text-sm font-semibold transition-colors whitespace-nowrap ${
                    reportTab === tab
                      ? 'bg-white text-teal-800 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  {label}
                </button>
              ))}
            </div>
          )}

          {monthlyOpened && (
            <div hidden={activeTab !== 'daily_report' || reportTab !== 'monthly'}>
              <MonthlyScoreView
                branches={branches}
                branchesLoading={branchesLoading}
                selectedBranchId={selectedBranchId}
                onBranchChange={handleBranchChange}
                onExportDataChange={setMonthlyScoreExportData}
              />
            </div>
          )}

          {activeTab === 'daily_report' && reportTab === 'daily' && (
            <div className="flex flex-col lg:flex-row items-start gap-6 flex-1">
              <ReportSidebar
                selectedDate={selectedDate}
                onDateChange={handleDateChange}
                branches={branches}
                branchesLoading={branchesLoading}
                branchesError={branchesError}
                selectedBranchId={selectedBranchId}
                onBranchChange={handleBranchChange}
                sessions={sessions}
                sessionsLoading={sessionsLoading}
                sessionsError={sessionsError}
                selectedSession={selectedSession}
                onSessionChange={handleSessionChange}
                rule={rule}
                onRuleChange={(next) => {
                  setRule(next);
                  setExportSuccessFile(null);
                }}
                followUpText={effectiveFollowUpText}
                onFollowUpTextChange={(next) => {
                  setCustomFollowUpText(next);
                  setExportSuccessFile(null);
                }}
                manualOverrideCount={manualOverrideCount}
                onClearOverrides={() => {
                  setManualOverrides({});
                  setExportSuccessFile(null);
                }}
                onRetrySessions={() => {
                  if (selectedBranchId && selectedDate) {
                    void loadSessions(selectedBranchId, selectedDate);
                  }
                }}
              />

              <ReportPreviewSheet
                branch={selectedBranch}
                session={selectedSession}
                attendance={attendance}
                attendanceLoading={attendanceLoading}
                attendanceError={attendanceError}
                rows={filteredReportRows}
                exportCount={exportReportRows.length}
                defaultFollowUpText={effectiveFollowUpText}
                scoreThreshold={rule.scoreThreshold}
                filter={reportFilter}
                filterCounts={reportFilterCounts}
                onFilterChange={(next) => {
                  setReportFilter(next);
                  setExportSuccessFile(null);
                }}
                onResetFilters={handleResetReportFilters}
                excludedStudentIds={excludedStudentIds}
                onToggleExcludeStudent={handleToggleExcludeStudent}
                onToggleSelectAllVisible={handleToggleSelectAllVisible}
                onUpdateSchedule={handleUpdateSchedule}
                onRetryAttendance={() => {
                  if (selectedBranchId && selectedSession) {
                    void loadAttendanceForSession(
                      selectedBranchId,
                      selectedSession,
                      sameClassSessions,
                      combineSameDayClass,
                    );
                  }
                }}
                onRequestExportImages={() => void handleExportReportImages()}
                exportingImages={exportingReportImages}
                imagePageSize={reportImagePageSize}
                onImagePageSizeChange={setReportImagePageSize}
                sameClassSessionCount={sameClassSessions.length}
                combineSameDayClass={combineSameDayClass}
                onToggleCombineSameDayClass={handleToggleCombineSameDayClass}
                mergedSessionsLabel={mergedSessionsLabel}
              />
            </div>
          )}

          {activeTab === 'staff_checkouts' && (
            <StaffCheckoutView
              user={user}
              branches={branches}
              branchesLoading={branchesLoading}
              selectedBranchId={selectedBranchId}
              onBranchChange={handleBranchChange}
              onExportDataChange={setStaffCheckoutExportData}
              onRequestExport={() => void handleExportCheckoutsExcel()}
              exporting={exporting}
            />
          )}

          {activeTab === 'accounting' && (
            <AccountingView
              user={user}
              branches={branches}
              branchesLoading={branchesLoading}
              selectedBranchId={selectedBranchId}
              onBranchChange={handleBranchChange}
              onExportDataChange={setAccountingExportData}
              onRequestExport={() => void handleExportAccountingExcel()}
              exporting={exporting}
            />
          )}
        </main>

        {generatedReportImages && (
          <CheckoutImagesModal
            images={generatedReportImages}
            title={generatedReportImagesTitle}
            itemUnitLabel="học sinh"
            wide
            pageSize={reportImagePageSize}
            onPageSizeChange={handleReportImagePageSizeChange}
            regenerating={exportingReportImages}
            onClose={() => setGeneratedReportImages(null)}
          />
        )}
      </div>
    </ErrorBoundary>
  );
}
