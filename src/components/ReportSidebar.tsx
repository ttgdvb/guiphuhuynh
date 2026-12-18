import { Calendar, RotateCcw } from 'lucide-react';
import {
  computeFollowUpSchedule,
  formatSessionSelectLabel,
  formatTimeRange,
  getSessionKey,
  getTodayVietnamDate,
  getYesterdayVietnamDate,
} from '../lib/reportLogic';
import type {
  Branch,
  ClassSession,
  ReinforcementRule,
} from '../types/report';

interface ReportSidebarProps {
  selectedDate: string;
  onDateChange: (date: string) => void;
  branches: Branch[];
  branchesLoading: boolean;
  branchesError: string | null;
  selectedBranchId: string;
  onBranchChange: (branchId: string) => void;
  sessions: ClassSession[];
  sessionsLoading: boolean;
  sessionsError: string | null;
  selectedSession: ClassSession | null;
  onSessionChange: (session: ClassSession | null) => void;
  rule: ReinforcementRule;
  onRuleChange: (next: ReinforcementRule) => void;
  followUpText: string;
  onFollowUpTextChange: (next: string) => void;
  manualOverrideCount: number;
  onClearOverrides: () => void;
  onRetrySessions: () => void;
}

const THRESHOLD_PRESETS = [5, 6, 6.5, 7];

export function ReportSidebar({
  selectedDate,
  onDateChange,
  branches,
  branchesLoading,
  branchesError,
  selectedBranchId,
  onBranchChange,
  sessions,
  sessionsLoading,
  sessionsError,
  selectedSession,
  onSessionChange,
  rule,
  onRuleChange,
  followUpText,
  onFollowUpTextChange,
  manualOverrideCount,
  onClearOverrides,
  onRetrySessions,
}: ReportSidebarProps) {
  const todayStr = getTodayVietnamDate();
  const yesterdayStr = getYesterdayVietnamDate();
  const defaultComputedFollowUp = computeFollowUpSchedule(selectedDate);
  const selectedKey = selectedSession ? getSessionKey(selectedSession) : '';

  const classTimeCounts = new Map<string, number>();
  for (const s of sessions) {
    const k = `${s.classId}:${s.startTime}`;
    classTimeCounts.set(k, (classTimeCounts.get(k) ?? 0) + 1);
  }

  return (
    <aside className="w-full lg:w-[310px] shrink-0 bg-white border border-slate-200 rounded-xl divide-y divide-slate-200">
      <div className="p-5 space-y-5">
        <div>
          <h2 className="text-sm font-semibold text-slate-900">Chọn buổi học</h2>
          <p className="mt-1 text-xs text-slate-500">
            Dữ liệu lọc theo ngày Việt Nam và cơ sở được phân quyền.
          </p>
        </div>

        {/* Date Picker */}
        <div>
          <div className="flex items-center justify-between mb-1.5">
            <label htmlFor="report-date" className="text-xs font-medium text-slate-700">
              Ngày học
            </label>
            <div className="flex items-center gap-1 bg-slate-100 p-0.5 rounded-md">
              <button
                type="button"
                onClick={() => onDateChange(todayStr)}
                className={`px-2 py-0.5 text-xs font-medium rounded transition-colors whitespace-nowrap shrink-0 ${
                  selectedDate === todayStr
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Hôm nay
              </button>
              <button
                type="button"
                onClick={() => onDateChange(yesterdayStr)}
                className={`px-2 py-0.5 text-xs font-medium rounded transition-colors whitespace-nowrap shrink-0 ${
                  selectedDate === yesterdayStr
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Hôm qua
              </button>
            </div>
          </div>
          <div className="relative">
            <Calendar
              className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none"
              aria-hidden="true"
            />
            <input
              id="report-date"
              type="date"
              value={selectedDate}
              onChange={(e) => {
                if (e.target.value) onDateChange(e.target.value);
              }}
              className="w-full h-10 pl-9 pr-3 rounded-lg border border-slate-300 bg-white text-sm text-slate-900 font-mono-tabular focus:outline-none focus:ring-2 focus:ring-teal-600 focus:border-teal-600"
            />
          </div>
        </div>

        {/* Branch Select */}
        <div>
          <label htmlFor="branch-select" className="block text-xs font-medium text-slate-700 mb-1.5">
            Cơ sở
          </label>
          {branchesLoading ? (
            <div className="h-10 rounded-lg bg-slate-100 animate-pulse" />
          ) : branchesError ? (
            <p className="text-xs text-red-700 bg-red-50 border border-red-200 rounded-lg px-3 py-2">
              {branchesError}
            </p>
          ) : (
            <select
              id="branch-select"
              value={selectedBranchId}
              onChange={(e) => onBranchChange(e.target.value)}
              disabled={branches.length === 0}
              className="w-full h-10 px-3 rounded-lg border border-slate-300 bg-white text-sm text-slate-900 focus:outline-none focus:ring-2 focus:ring-teal-600 focus:border-teal-600 disabled:bg-slate-100"
            >
              {branches.length === 0 ? (
                <option value="">Không có cơ sở khả dụng</option>
              ) : (
                <>
                  {branches.length > 1 && <option value="">-- Chọn cơ sở --</option>}
                  {branches.map((branch) => (
                    <option key={branch.id} value={branch.id}>
                      {branch.name}
                    </option>
                  ))}
                </>
              )}
            </select>
          )}
        </div>

        {/* Class & Session Select (each session listed independently, with " (Bù)" when makeupCount > 0) */}
        <div>
          <div className="flex items-center justify-between mb-1.5">
            <label htmlFor="class-select" className="text-xs font-medium text-slate-700">
              Lớp và ca học
            </label>
            {!sessionsLoading && !sessionsError && selectedBranchId && (
              <span className="text-xs text-slate-500 font-mono-tabular">
                {sessions.length} ca
              </span>
            )}
          </div>

          {!selectedBranchId ? (
            <div className="rounded-lg border border-slate-200 bg-slate-50 px-3 py-2.5 text-xs text-slate-500">
              Chọn cơ sở để tải danh sách lớp.
            </div>
          ) : sessionsLoading ? (
            <div className="h-10 rounded-lg bg-slate-100 animate-pulse" />
          ) : sessionsError ? (
            <div className="rounded-lg border border-red-200 bg-red-50 p-3 space-y-2">
              <p className="text-xs text-red-800">{sessionsError}</p>
              <button
                type="button"
                onClick={onRetrySessions}
                className="text-xs font-semibold text-red-700 hover:text-red-900 underline"
              >
                Thử tải lại
              </button>
            </div>
          ) : sessions.length === 0 ? (
            <div className="rounded-lg border border-slate-200 bg-slate-50 px-3 py-2.5 text-xs text-slate-600">
              Không có buổi học
            </div>
          ) : (
            <select
              id="class-select"
              value={selectedKey}
              onChange={(e) => {
                const key = e.target.value;
                if (!key) {
                  onSessionChange(null);
                  return;
                }
                const found = sessions.find((s) => getSessionKey(s) === key) ?? null;
                onSessionChange(found);
              }}
              className="w-full h-10 px-3 rounded-lg border border-slate-300 bg-white text-sm text-slate-900 focus:outline-none focus:ring-2 focus:ring-teal-600 focus:border-teal-600"
            >
              {sessions.length > 1 && <option value="">-- Chọn lớp và ca học --</option>}
              {sessions.map((session) => {
                const key = getSessionKey(session);
                const hasDupTime = (classTimeCounts.get(`${session.classId}:${session.startTime}`) ?? 0) > 1;
                return (
                  <option key={key} value={key}>
                    {formatSessionSelectLabel(session, hasDupTime)}
                  </option>
                );
              })}
            </select>
          )}
        </div>

        {/* Selected session summary */}
        {selectedSession && (
          <div className="rounded-lg border border-teal-200 bg-teal-50/60 px-3.5 py-2.5 space-y-1">
            <div className="flex items-center justify-between gap-2">
              <span className="text-sm font-semibold text-slate-900 truncate">
                {selectedSession.shiftName}
              </span>
              <span className="text-xs font-mono-tabular text-slate-600 shrink-0">
                {formatTimeRange(selectedSession.startTime, selectedSession.endTime)}
              </span>
            </div>
            <div className="flex flex-wrap items-center gap-x-2 gap-y-0.5 text-xs text-slate-600">
              {(selectedSession.makeupCount ?? 0) > 0 && (
                <span className="font-medium text-teal-800">
                  Có {selectedSession.makeupCount} HS học bù
                </span>
              )}
              {selectedSession.isExtra && (
                <>
                  {(selectedSession.makeupCount ?? 0) > 0 && <span aria-hidden="true">·</span>}
                  <span>Ca tăng cường / bù riêng</span>
                </>
              )}
              {Boolean(selectedSession.movedFrom) && (
                <>
                  {((selectedSession.makeupCount ?? 0) > 0 || selectedSession.isExtra) && (
                    <span aria-hidden="true">·</span>
                  )}
                  <span>Dời từ buổi khác</span>
                </>
              )}
              {!selectedSession.markedAt && (
                <>
                  {((selectedSession.makeupCount ?? 0) > 0 ||
                    selectedSession.isExtra ||
                    Boolean(selectedSession.movedFrom)) && <span aria-hidden="true">·</span>}
                  <span className="text-amber-700 font-medium">Chưa chốt điểm danh</span>
                </>
              )}
            </div>
          </div>
        )}
      </div>

      {/* Reinforcement & Makeup Schedule Rules */}
      <div className="p-5 space-y-4">
        <div className="flex items-start justify-between gap-3">
          <div>
            <h2 className="text-sm font-semibold text-slate-900">Lịch bù &amp; tăng cường</h2>
            <p className="mt-0.5 text-xs text-slate-500">
              Áp dụng mặc định cho các ô tự điền.
            </p>
          </div>
          <label className="inline-flex items-center gap-2 cursor-pointer shrink-0">
            <input
              type="checkbox"
              checked={rule.enabled}
              onChange={(e) => onRuleChange({ ...rule, enabled: e.target.checked })}
              className="h-4 w-4 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
            />
            <span className="text-xs font-medium text-slate-700">Tự điền TC</span>
          </label>
        </div>

        <div className="space-y-1.5">
          <div className="flex items-center justify-between gap-2">
            <label htmlFor="default-followup" className="text-xs font-medium text-slate-700">
              Lịch hẹn mặc định
            </label>
            {followUpText !== defaultComputedFollowUp && (
              <button
                type="button"
                onClick={() => onFollowUpTextChange(defaultComputedFollowUp)}
                className="text-[11px] font-medium text-teal-700 hover:text-teal-800 hover:underline"
              >
                Về mặc định
              </button>
            )}
          </div>
          <input
            id="default-followup"
            type="text"
            value={followUpText}
            onChange={(e) => onFollowUpTextChange(e.target.value)}
            placeholder={defaultComputedFollowUp}
            className="w-full h-9 px-3 rounded-lg border border-slate-300 bg-white text-xs font-medium text-slate-900 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-teal-600 focus:border-teal-600"
          />
        </div>

        {rule.enabled && (
          <div className="space-y-3">
            <div>
              <span className="block text-xs font-medium text-slate-700 mb-1.5">
                Học sinh có mặt có điểm nhỏ hơn
              </span>
              <div className="grid grid-cols-4 gap-1 bg-slate-100 p-1 rounded-lg">
                {THRESHOLD_PRESETS.map((preset) => (
                  <button
                    key={preset}
                    type="button"
                    onClick={() => onRuleChange({ ...rule, scoreThreshold: preset })}
                    className={`py-1.5 text-xs font-mono-tabular font-medium rounded-md transition-colors whitespace-nowrap ${
                      rule.scoreThreshold === preset
                        ? 'bg-white text-slate-900 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    &lt; {preset}
                  </button>
                ))}
              </div>
            </div>

            <div className="flex items-center justify-between gap-3">
              <label htmlFor="custom-threshold" className="text-xs text-slate-600">
                Ngưỡng tùy chỉnh (&lt;)
              </label>
              <input
                id="custom-threshold"
                type="number"
                min={0}
                max={10}
                step={0.25}
                value={rule.scoreThreshold}
                onChange={(e) => {
                  const val = Number(e.target.value);
                  if (Number.isFinite(val) && val >= 0 && val <= 10) {
                    onRuleChange({ ...rule, scoreThreshold: val });
                  }
                }}
                className="w-20 h-9 px-2.5 rounded-lg border border-slate-300 bg-white text-sm text-right font-mono-tabular text-slate-900 focus:outline-none focus:ring-2 focus:ring-teal-600"
              />
            </div>

            <label className="flex items-start gap-2.5 cursor-pointer pt-1">
              <input
                type="checkbox"
                checked={rule.includeNullScore}
                onChange={(e) =>
                  onRuleChange({ ...rule, includeNullScore: e.target.checked })
                }
                className="mt-0.5 h-4 w-4 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
              />
              <span className="text-xs text-slate-600 leading-relaxed">
                Tự điền tăng cường cả khi học sinh có mặt nhưng chưa nhập điểm
              </span>
            </label>
          </div>
        )}

        <p className="text-xs text-slate-500 leading-relaxed">
          Mẹo: Nhấp trực tiếp vào ô <strong className="font-semibold text-slate-700">HỌC BÙ</strong> hoặc{' '}
          <strong className="font-semibold text-slate-700">TĂNG CƯỜNG</strong> trên bảng để sửa giờ/ngày hoặc xóa trước khi xuất ảnh hay Excel.
        </p>

        {manualOverrideCount > 0 && (
          <button
            type="button"
            onClick={onClearOverrides}
            className="w-full h-9 inline-flex items-center justify-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3 text-xs font-medium text-slate-700 hover:bg-slate-50 transition-colors whitespace-nowrap"
          >
            <RotateCcw className="w-3.5 h-3.5" aria-hidden="true" />
            Đặt lại {manualOverrideCount} điều chỉnh tay
          </button>
        )}
      </div>
    </aside>
  );
}
