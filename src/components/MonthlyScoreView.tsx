import { useEffect, useMemo, useRef, useState } from 'react';
import { ClipboardList } from 'lucide-react';
import {
  ApiError,
  fetchActiveBranchClasses,
  fetchClassMonthlyAttendance,
  fetchSessionAttendance,
  fetchSubjects,
  toIdKey,
  type ServerClass,
  type ServerSubject,
} from '../lib/api';
import {
  getCurrentYearMonthVietnam,
  getMonthDateBounds,
  normalizeGradeLevel,
} from '../lib/accountingLogic';
import type { MonthlyScoresExportInput } from '../lib/excelExport';
import {
  ABSENCES_PER_RANK_DROP,
  SCORE_RANKS,
  buildMonthlySubjectTables,
  type MonthlyClassInput,
  type MonthlyScoreSubject,
  type MonthlySubjectTable,
} from '../lib/monthlyScoreLogic';
import { formatDisplayDate, getTodayVietnamDate } from '../lib/reportLogic';
import type { Branch } from '../types/report';

interface MonthlyScoreViewProps {
  branches: Branch[];
  branchesLoading: boolean;
  selectedBranchId: string;
  onBranchChange: (branchId: string) => void;
  onExportDataChange: (data: MonthlyScoresExportInput | null) => void;
}

interface MonthlyScoreReport {
  tables: MonthlySubjectTable[];
  to: string;
  warnings: string[];
}

const CONCURRENCY = 8;
const RANK_CLASS = [
  'text-teal-800',
  'text-sky-800',
  'text-slate-800',
  'text-amber-800',
  'text-red-700',
];
const FIELD_CLASS =
  'h-10 px-3 rounded-lg border border-slate-300 bg-white text-sm text-slate-900 focus:outline-none focus:ring-2 focus:ring-teal-600 focus:border-teal-600 disabled:bg-slate-100';

async function runPool<T>(items: T[], worker: (item: T) => Promise<void>): Promise<void> {
  let cursor = 0;
  await Promise.all(
    Array.from({ length: Math.min(CONCURRENCY, items.length) }, async () => {
      while (cursor < items.length) {
        await worker(items[cursor++]);
      }
    }),
  );
}

/** Retries once, except when the login session has expired */
async function withRetry<T>(task: () => Promise<T>): Promise<T> {
  try {
    return await task();
  } catch (err) {
    if (err instanceof ApiError && err.status === 401) throw err;
    return task();
  }
}

function resolveClassSubject(cls: ServerClass, subjects: ServerSubject[]): MonthlyScoreSubject {
  const id = toIdKey(cls.subjectId);
  const name = (
    subjects.find((s) => id !== null && toIdKey(s.id) === id)?.name ||
    cls.subjectName ||
    ''
  ).trim();
  if (!name) return { key: 'unknown', name: 'Chưa rõ môn' };
  return { key: name.toLocaleLowerCase('vi'), name };
}

export function MonthlyScoreView({
  branches,
  branchesLoading,
  selectedBranchId,
  onBranchChange,
  onExportDataChange,
}: MonthlyScoreViewProps) {
  const [yearMonth, setYearMonth] = useState(getCurrentYearMonthVietnam);
  const [classes, setClasses] = useState<ServerClass[]>([]);
  const [subjects, setSubjects] = useState<ServerSubject[]>([]);
  const [classesLoading, setClassesLoading] = useState(false);
  const [gradeLevel, setGradeLevel] = useState('');
  const [classId, setClassId] = useState('all');
  const [subjectKey, setSubjectKey] = useState('');
  const [report, setReport] = useState<MonthlyScoreReport | null>(null);
  const [progress, setProgress] = useState<string | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [classReloadSeq, setClassReloadSeq] = useState(0);
  const runSeq = useRef(0);

  // A result only belongs to the branch, month and grade it was built for
  useEffect(() => {
    runSeq.current += 1;
    setReport(null);
    setProgress(null);
    setError(null);
    setClassId('all');
  }, [selectedBranchId, yearMonth, gradeLevel]);

  useEffect(() => {
    setClasses([]);
    setSubjects([]);
    setGradeLevel('');
    if (!selectedBranchId) return;
    let active = true;
    setClassesLoading(true);
    (async () => {
      try {
        const [nextClasses, nextSubjects] = await Promise.all([
          fetchActiveBranchClasses(selectedBranchId),
          fetchSubjects(selectedBranchId),
        ]);
        if (!active) return;
        setClasses(nextClasses);
        setSubjects(nextSubjects);
      } catch (err) {
        if (!active || (err instanceof ApiError && err.status === 401)) return;
        setError(err instanceof Error ? err.message : 'Không thể tải danh sách lớp.');
      } finally {
        if (active) setClassesLoading(false);
      }
    })();
    return () => {
      active = false;
    };
  }, [selectedBranchId, classReloadSeq]);

  const gradeOptions = useMemo(
    () =>
      Array.from(new Set(classes.map((c) => normalizeGradeLevel(c.gradeLevel)).filter(Boolean))).sort(
        (a, b) => b.localeCompare(a, 'vi', { numeric: true }),
      ),
    [classes],
  );

  const gradeClasses = useMemo(
    () =>
      classes
        .filter((c) => gradeLevel && normalizeGradeLevel(c.gradeLevel) === gradeLevel)
        .sort((a, b) => a.name.localeCompare(b.name, 'vi', { numeric: true })),
    [classes, gradeLevel],
  );

  const handleBuild = async () => {
    if (!selectedBranchId || gradeClasses.length === 0 || progress) return;
    const runId = ++runSeq.current;
    const isCurrent = () => runId === runSeq.current;
    setReport(null);
    setError(null);
    setProgress(`Đang đọc điểm danh ${gradeClasses.length} lớp...`);

    try {
      const bounds = getMonthDateBounds(yearMonth);
      const today = getTodayVietnamDate();
      const to = today < bounds.to ? today : bounds.to;
      const failedClasses: string[] = [];
      const failedSessions: string[] = [];
      const inputs: MonthlyClassInput[] = [];
      const usedSubjects = new Map<string, MonthlyScoreSubject>();

      await runPool(gradeClasses, async (cls) => {
        if (!isCurrent()) return;
        const subject = resolveClassSubject(cls, subjects);
        usedSubjects.set(subject.key, subject);
        try {
          const monthly = await withRetry(() =>
            fetchClassMonthlyAttendance(selectedBranchId, cls.id, yearMonth),
          );
          if (!monthly) {
            failedClasses.push(cls.name);
            return;
          }
          inputs.push({
            classId: String(cls.id),
            className: cls.name,
            subjectKey: subject.key,
            monthly,
            registers: [],
          });
        } catch (err) {
          if (err instanceof ApiError && err.status === 401) throw err;
          failedClasses.push(cls.name);
        }
      });
      if (!isCurrent()) return;

      // Scores are only returned session by session: read every session that has attendance marks
      const targets = inputs.flatMap((input) => {
        const marked = new Set(
          input.monthly.students.flatMap((st) =>
            (st.attendances ?? [])
              .filter((m) => m && m.status !== null && m.status !== undefined)
              .map((m) => toIdKey(m.sessionId)),
          ),
        );
        return input.monthly.sessions
          .map((s) => ({ input, session: s, date: String(s.date ?? '').slice(0, 10) }))
          .filter(
            (t) => t.date >= bounds.from && t.date <= to && marked.has(toIdKey(t.session.id)),
          );
      });

      let done = 0;
      setProgress(`Đang đọc điểm 0/${targets.length} buổi...`);
      await runPool(targets, async ({ input, session, date }) => {
        if (!isCurrent()) return;
        const sessionId = toIdKey(session.id);
        const shiftId = session.shiftId;
        try {
          if (!sessionId || shiftId === null || shiftId === undefined) {
            throw new Error('Buổi học thiếu mã ca.');
          }
          const register = await withRetry(() =>
            fetchSessionAttendance(
              selectedBranchId,
              input.classId,
              shiftId,
              date,
              Boolean(session.isExtra),
            ),
          );
          input.registers.push({ sessionId, students: register.students ?? [] });
        } catch (err) {
          if (err instanceof ApiError && err.status === 401) throw err;
          failedSessions.push(`${input.className} ngày ${formatDisplayDate(date)}`);
        }
        done += 1;
        if (isCurrent()) setProgress(`Đang đọc điểm ${done}/${targets.length} buổi...`);
      });
      if (!isCurrent()) return;

      const subjectOrder = subjects.map((s) => s.name.trim().toLocaleLowerCase('vi'));
      const orderOf = (key: string) => {
        const idx = subjectOrder.indexOf(key);
        return idx < 0 ? subjectOrder.length : idx;
      };
      const subjectList = Array.from(usedSubjects.values()).sort(
        (a, b) => orderOf(a.key) - orderOf(b.key) || a.name.localeCompare(b.name, 'vi'),
      );

      const warnings: string[] = [];
      if (failedClasses.length > 0) {
        warnings.push(`Không tải được điểm danh lớp ${failedClasses.join(', ')}, bảng chưa có các lớp này.`);
      }
      if (failedSessions.length > 0) {
        const shown = failedSessions.slice(0, 8).join(', ');
        const rest = failedSessions.length > 8 ? ` và ${failedSessions.length - 8} buổi khác` : '';
        warnings.push(`Không tải được điểm của ${shown}${rest}. Điểm trung bình có thể bị lệch, hãy tổng hợp lại.`);
      }

      setReport({
        tables: buildMonthlySubjectTables({
          classes: inputs,
          subjects: subjectList,
          from: bounds.from,
          to,
        }),
        to,
        warnings,
      });
      setProgress(null);
    } catch (err) {
      if (!isCurrent()) return;
      setProgress(null);
      if (err instanceof ApiError && err.status === 401) return;
      setError(err instanceof Error ? err.message : 'Không thể tổng hợp điểm tháng.');
    }
  };

  const visibleTables = useMemo(
    () =>
      (report?.tables ?? [])
        .map((table) => ({
          ...table,
          rows: table.rows.filter((r) => classId === 'all' || r.allClassIds.includes(classId)),
        }))
        .filter((table) => table.rows.length > 0),
    [report, classId],
  );
  const activeTable = visibleTables.find((t) => t.key === subjectKey) ?? visibleTables[0];

  const handleClassChange = (nextClassId: string) => {
    setClassId(nextClassId);
    const cls = gradeClasses.find((c) => String(c.id) === nextClassId);
    if (cls) setSubjectKey(resolveClassSubject(cls, subjects).key);
  };

  const branchName = branches.find((b) => b.id === selectedBranchId)?.name ?? '';
  const className = gradeClasses.find((c) => String(c.id) === classId)?.name ?? '';

  useEffect(() => {
    onExportDataChange(
      visibleTables.length > 0
        ? {
            branchName,
            scopeLabel: className ? `Lớp ${className}` : `Khối ${gradeLevel}`,
            yearMonth,
            tables: visibleTables,
          }
        : null,
    );
  }, [visibleTables, branchName, className, gradeLevel, yearMonth, onExportDataChange]);

  const thClass =
    'border border-slate-300 px-2 py-2 text-xs font-semibold text-slate-900 bg-emerald-50';

  return (
    <div className="flex flex-col gap-4">
      <section
        aria-label="Chọn dữ liệu tổng hợp"
        className="bg-white border border-slate-200 rounded-xl p-5 space-y-3"
      >
        <div className="flex flex-wrap items-end gap-3">
          <label className="flex flex-col gap-1.5 text-xs font-medium text-slate-700">
            Cơ sở
            <select
              value={selectedBranchId}
              onChange={(e) => onBranchChange(e.target.value)}
              disabled={branchesLoading || branches.length === 0}
              className={`${FIELD_CLASS} min-w-[180px]`}
            >
              {(branches.length !== 1 || !selectedBranchId) && (
                <option value="">-- Chọn cơ sở --</option>
              )}
              {branches.map((b) => (
                <option key={b.id} value={b.id}>
                  {b.name}
                </option>
              ))}
            </select>
          </label>
          <label className="flex flex-col gap-1.5 text-xs font-medium text-slate-700">
            Tháng
            <input
              type="month"
              value={yearMonth}
              max={getCurrentYearMonthVietnam()}
              onChange={(e) => {
                if (e.target.value) setYearMonth(e.target.value);
              }}
              className={`${FIELD_CLASS} font-mono-tabular`}
            />
          </label>
          <label className="flex flex-col gap-1.5 text-xs font-medium text-slate-700">
            Khối
            <select
              value={gradeLevel}
              onChange={(e) => setGradeLevel(e.target.value)}
              disabled={classesLoading || gradeOptions.length === 0}
              className={`${FIELD_CLASS} min-w-[140px]`}
            >
              <option value="">{classesLoading ? 'Đang tải...' : '-- Chọn khối --'}</option>
              {gradeOptions.map((g) => (
                <option key={g} value={g}>
                  Khối {g}
                </option>
              ))}
            </select>
          </label>
          <label className="flex flex-col gap-1.5 text-xs font-medium text-slate-700">
            Lớp
            <select
              value={classId}
              onChange={(e) => handleClassChange(e.target.value)}
              disabled={gradeClasses.length === 0}
              className={`${FIELD_CLASS} min-w-[160px]`}
            >
              <option value="all">Tất cả lớp</option>
              {gradeClasses.map((c) => (
                <option key={String(c.id)} value={String(c.id)}>
                  {c.name}
                </option>
              ))}
            </select>
          </label>
          <button
            type="button"
            onClick={() => void handleBuild()}
            disabled={gradeClasses.length === 0 || progress !== null}
            className="h-10 inline-flex items-center gap-2 rounded-lg bg-teal-700 px-4 text-sm font-semibold text-white hover:bg-teal-800 transition-colors focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-teal-700 disabled:bg-slate-200 disabled:text-slate-500 disabled:cursor-not-allowed whitespace-nowrap"
          >
            <ClipboardList className="w-4 h-4" aria-hidden="true" />
            Tổng hợp điểm
          </button>
        </div>
        <p className="text-xs text-slate-600 leading-relaxed">
          {SCORE_RANKS.slice(0, -1)
            .map((r) => `${r.label} từ ${r.min}`)
            .join(' · ')}{' '}
          · {SCORE_RANKS[SCORE_RANKS.length - 1].label} dưới{' '}
          {SCORE_RANKS[SCORE_RANKS.length - 2].min}. Cứ {ABSENCES_PER_RANK_DROP} buổi nghỉ chưa bù ở
          một môn thì môn đó tụt một hạng.
        </p>
      </section>

      {error && (
        <div
          role="alert"
          className="rounded-lg border border-red-200 bg-red-50 px-4 py-2.5 text-sm text-red-800"
        >
          {error}
          {classes.length === 0 && (
            <button
              type="button"
              onClick={() => {
                setError(null);
                setClassReloadSeq((n) => n + 1);
              }}
              className="ml-2 font-semibold underline"
            >
              Thử tải lại
            </button>
          )}
        </div>
      )}
      {report && report.warnings.length > 0 && (
        <div
          role="alert"
          className="rounded-lg border border-amber-300 bg-amber-50 px-4 py-2.5 text-sm text-amber-900"
        >
          {report.warnings.join(' ')}
        </div>
      )}

      <section
        aria-label="Bảng tổng hợp điểm tháng"
        className="bg-white border border-slate-200 rounded-xl overflow-hidden"
      >
        {!report ? (
          <p role="status" className="px-5 py-12 text-center text-sm text-slate-600">
            {progress ??
              (!selectedBranchId
                ? 'Chọn cơ sở để bắt đầu.'
                : !gradeLevel
                  ? 'Chọn tháng và khối, sau đó bấm "Tổng hợp điểm".'
                  : 'Bấm "Tổng hợp điểm" để đọc điểm các buổi trong tháng.')}
          </p>
        ) : !activeTable ? (
          <p role="status" className="px-5 py-12 text-center text-sm text-slate-600">
            Không có học sinh nào trong tháng này.
          </p>
        ) : (
          <>
            <div
              role="tablist"
              aria-label="Chọn môn"
              className="flex items-end gap-1 px-4 pt-3 border-b border-slate-200 overflow-x-auto"
            >
              {visibleTables.map((table) => (
                <button
                  key={table.key}
                  type="button"
                  role="tab"
                  aria-selected={table.key === activeTable.key}
                  onClick={() => setSubjectKey(table.key)}
                  className={`px-4 py-2.5 -mb-px text-sm font-semibold border-b-2 whitespace-nowrap transition-colors ${
                    table.key === activeTable.key
                      ? 'border-teal-700 text-teal-800'
                      : 'border-transparent text-slate-600 hover:text-slate-900'
                  }`}
                >
                  {table.name}
                </button>
              ))}
            </div>
            <p role="status" className="px-5 py-3 text-sm text-slate-700">
              Môn {activeTable.name}: {activeTable.rows.length} học sinh, tính đến{' '}
              {formatDisplayDate(report.to)}.
            </p>
            <div className="overflow-x-auto">
              <table className="w-full border-collapse text-sm">
                <thead>
                  <tr>
                    <th className={`${thClass} w-12`}>STT</th>
                    <th className={`${thClass} min-w-[180px] text-left`}>Họ và tên</th>
                    <th className={`${thClass} min-w-[90px] text-left`}>Lớp</th>
                    <th className={`${thClass} min-w-[80px]`}>Điểm TB</th>
                    <th className={`${thClass} min-w-[110px]`}>Xếp loại</th>
                    <th className={`${thClass} min-w-[300px] text-left`}>Ghi chú</th>
                  </tr>
                </thead>
                <tbody>
                  {activeTable.rows.map((row, idx) => (
                    <tr key={row.studentKey} className="hover:bg-slate-50">
                      <td className="border border-slate-200 px-2 py-2 text-center font-mono-tabular text-slate-600">
                        {idx + 1}
                      </td>
                      <td className="border border-slate-200 px-2 py-2 font-semibold text-slate-900">
                        {row.fullName}
                      </td>
                      <td className="border border-slate-200 px-2 py-2 text-slate-700">
                        {row.classNames.join(', ')}
                      </td>
                      <td
                        title={row.scoreCount ? `Trung bình của ${row.scoreCount} điểm` : undefined}
                        className="border border-slate-200 px-2 py-2 text-center font-mono-tabular text-slate-900"
                      >
                        {row.average === null ? '–' : row.average.toFixed(1)}
                      </td>
                      <td
                        className={`border border-slate-200 px-2 py-2 text-center ${row.rank !== row.baseRank ? 'bg-amber-50' : ''}`}
                      >
                        {row.rank === null ? (
                          <span className="text-xs text-slate-500">Chưa có điểm</span>
                        ) : (
                          <span className={`font-semibold ${RANK_CLASS[row.rank]}`}>
                            {SCORE_RANKS[row.rank].label}
                          </span>
                        )}
                      </td>
                      <td className="border border-slate-200 px-2 py-2 text-slate-700">{row.note}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </>
        )}
      </section>
    </div>
  );
}
