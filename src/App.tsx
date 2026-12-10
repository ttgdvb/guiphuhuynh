import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { CheckCircle2, Download, LogOut } from 'lucide-react';
import { LoginForm } from './components/LoginForm';
import { ReportPreviewSheet } from './components/ReportPreviewSheet';
import { ReportSidebar } from './components/ReportSidebar';
import {
  ApiError,
  fetchBranches,
  fetchClassSessions,
  fetchMe,
  fetchSessionAttendance,
  logout,
  setOnUnauthorized,
} from './lib/api';
import { exportReportToExcel } from './lib/excelExport';
import {
  buildReportRows,
  filterValidSessions,
  getTodayVietnamDate,
  groupSessionsByClass,
} from './lib/reportLogic';
import type {
  AttendanceResponse,
  AuthUser,
  Branch,
  ClassSession,
  ReinforcementRule,
} from './types/report';

export default function App() {
  const [authChecking, setAuthChecking] = useState(true);
  const [user, setUser] = useState<AuthUser | null>(null);
  const [sessionExpiredMessage, setSessionExpiredMessage] = useState<string | null>(null);

  const [selectedDate, setSelectedDate] = useState<string>(() => getTodayVietnamDate());
  const [branches, setBranches] = useState<Branch[]>([]);
  const [branchesLoading, setBranchesLoading] = useState(false);
  const [branchesError, setBranchesError] = useState<string | null>(null);
  const [selectedBranchId, setSelectedBranchId] = useState<string>('');

  const [sessions, setSessions] = useState<ClassSession[]>([]);
  const [sessionsLoading, setSessionsLoading] = useState(false);
  const [sessionsError, setSessionsError] = useState<string | null>(null);
  const [selectedClassId, setSelectedClassId] = useState<number | null>(null);
  const [selectedSession, setSelectedSession] = useState<ClassSession | null>(null);

  const [attendance, setAttendance] = useState<AttendanceResponse | null>(null);
  const [attendanceLoading, setAttendanceLoading] = useState(false);
  const [attendanceError, setAttendanceError] = useState<string | null>(null);

  const [rule, setRule] = useState<ReinforcementRule>({
    enabled: true,
    scoreThreshold: 5,
    includeNullScore: false,
  });
  const [manualOverrides, setManualOverrides] = useState<Record<number, boolean>>({});
  const [exporting, setExporting] = useState(false);
  const [exportSuccessFile, setExportSuccessFile] = useState<string | null>(null);
  const [exportError, setExportError] = useState<string | null>(null);

  const sessionsReqSeq = useRef(0);
  const attendanceReqSeq = useRef(0);

  const resetSessionAndAttendance = useCallback(() => {
    setSessions([]);
    setSelectedClassId(null);
    setSelectedSession(null);
    setAttendance(null);
    setAttendanceError(null);
    setManualOverrides({});
    setExportSuccessFile(null);
    setExportError(null);
  }, []);

  const handleUnauthorized = useCallback(() => {
    setUser(null);
    setBranches([]);
    setSelectedBranchId('');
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

  const loadSessions = useCallback(
    async (branchId: string, date: string) => {
      if (!user || !branchId || !date) return;
      const reqId = ++sessionsReqSeq.current;
      setSessionsLoading(true);
      setSessionsError(null);

      try {
        const rawItems = await fetchClassSessions(branchId, date);
        if (reqId !== sessionsReqSeq.current) return;
        const valid = filterValidSessions(rawItems);
        setSessions(valid);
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
    [user],
  );

  // Reload sessions whenever branch or date changes
  useEffect(() => {
    resetSessionAndAttendance();
    if (!user || !selectedBranchId || !selectedDate) return;
    void loadSessions(selectedBranchId, selectedDate);
  }, [user, selectedBranchId, selectedDate, loadSessions, resetSessionAndAttendance]);

  const classGroups = useMemo(() => groupSessionsByClass(sessions), [sessions]);

  const loadAttendanceForSession = useCallback(
    async (branchId: string, session: ClassSession) => {
      const reqId = ++attendanceReqSeq.current;
      setAttendanceLoading(true);
      setAttendanceError(null);
      setExportSuccessFile(null);
      setExportError(null);

      try {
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

  const handleDateChange = (nextDate: string) => {
    if (nextDate === selectedDate) return;
    setSelectedDate(nextDate);
  };

  const handleBranchChange = (nextBranchId: string) => {
    if (nextBranchId === selectedBranchId) return;
    setSelectedBranchId(nextBranchId);
  };

  const handleClassChange = (nextClassId: number) => {
    setSelectedClassId(nextClassId);
    const group = classGroups.find((g) => g.classId === nextClassId);
    if (!group || group.sessions.length === 0) {
      setSelectedSession(null);
      setAttendance(null);
      return;
    }

    if (group.sessions.length === 1) {
      const onlySession = group.sessions[0];
      setSelectedSession(onlySession);
      if (selectedBranchId) {
        void loadAttendanceForSession(selectedBranchId, onlySession);
      }
    } else {
      setSelectedSession(null);
      setAttendance(null);
      setAttendanceError(null);
      setManualOverrides({});
    }
  };

  const handleSessionChange = (session: ClassSession) => {
    setSelectedSession(session);
    if (selectedBranchId) {
      void loadAttendanceForSession(selectedBranchId, session);
    }
  };

  const selectedBranch = useMemo(
    () => branches.find((b) => b.id === selectedBranchId) ?? null,
    [branches, selectedBranchId],
  );

  const reportRows = useMemo(() => {
    if (!attendance?.students) return [];
    const sessionDate = attendance.date || selectedSession?.date || selectedDate;
    return buildReportRows(attendance.students, sessionDate, rule, manualOverrides);
  }, [attendance, selectedSession, selectedDate, rule, manualOverrides]);

  const manualOverrideCount = useMemo(() => {
    return reportRows.filter((row) => row.isManuallyOverridden).length;
  }, [reportRows]);

  const handleToggleReinforcement = (studentId: number, currentValue: boolean) => {
    setManualOverrides((prev) => ({
      ...prev,
      [studentId]: !currentValue,
    }));
    setExportSuccessFile(null);
  };

  const handleExportExcel = async () => {
    if (!attendance || !selectedSession || exporting) return;
    setExporting(true);
    setExportError(null);
    setExportSuccessFile(null);

    try {
      const filename = await exportReportToExcel({
        branchName: selectedBranch?.name ?? '',
        className: attendance.className || selectedSession.className,
        sessionDate: attendance.date || selectedSession.date || selectedDate,
        startTime: selectedSession.startTime,
        rows: reportRows,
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

  const handleLogout = async () => {
    await logout();
    setUser(null);
    setBranches([]);
    setSelectedBranchId('');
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

  const canExport = Boolean(attendance && selectedSession && !attendanceLoading && !exporting);

  return (
    <div className="min-h-screen bg-slate-50 flex flex-col">
      {/* Top Bar Contract: 3 zones separated by gap-8 */}
      <header className="bg-white border-b border-slate-200 px-6 py-3.5">
        <div className="max-w-[1440px] mx-auto flex items-center justify-between gap-8">
          {/* Zone 1: Brand wordmark */}
          <span className="text-lg font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0">
            Trung tâm giáo dục Việt Bắc
          </span>

          {/* Zone 2: Quiet text navigation & account info */}
          <nav className="hidden md:flex items-center gap-6 text-sm text-slate-600 min-w-0">
            <span className="font-medium text-slate-900 whitespace-nowrap shrink-0">
              Báo cáo cuối ngày
            </span>
            <span className="text-slate-300" aria-hidden="true">
              /
            </span>
            <span className="truncate max-w-[220px]">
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
            <button
              type="button"
              onClick={handleExportExcel}
              disabled={!canExport}
              className="h-10 inline-flex items-center gap-2 rounded-lg bg-teal-700 px-4 py-2 text-sm font-semibold text-white hover:bg-teal-800 transition-colors focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-700 disabled:bg-slate-200 disabled:text-slate-500 disabled:cursor-not-allowed whitespace-nowrap shrink-0"
            >
              <Download className="w-4 h-4" aria-hidden="true" />
              {exporting ? 'Đang tạo Excel...' : 'Xuất Excel'}
            </button>
          </div>
        </div>
      </header>

      <main className="flex-1 w-full max-w-[1440px] mx-auto px-4 sm:px-6 py-6 flex flex-col gap-4">
        {exportSuccessFile && (
          <div
            role="status"
            className="flex items-center gap-2.5 rounded-lg border border-teal-200 bg-teal-50 px-4 py-2.5 text-sm text-teal-900"
          >
            <CheckCircle2 className="w-4 h-4 text-teal-700 shrink-0" aria-hidden="true" />
            <span>
              Đã tải xuống file Excel: <strong className="font-mono-tabular">{exportSuccessFile}</strong>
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

        <div className="flex flex-col lg:flex-row items-start gap-6 flex-1">
          <ReportSidebar
            selectedDate={selectedDate}
            onDateChange={handleDateChange}
            branches={branches}
            branchesLoading={branchesLoading}
            branchesError={branchesError}
            selectedBranchId={selectedBranchId}
            onBranchChange={handleBranchChange}
            classGroups={classGroups}
            sessionsLoading={sessionsLoading}
            sessionsError={sessionsError}
            selectedClassId={selectedClassId}
            onClassChange={handleClassChange}
            selectedSession={selectedSession}
            onSessionChange={handleSessionChange}
            rule={rule}
            onRuleChange={(next) => {
              setRule(next);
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
            rows={reportRows}
            onToggleReinforcement={handleToggleReinforcement}
            onRetryAttendance={() => {
              if (selectedBranchId && selectedSession) {
                void loadAttendanceForSession(selectedBranchId, selectedSession);
              }
            }}
          />
        </div>
      </main>
    </div>
  );
}
