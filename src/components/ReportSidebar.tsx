import { Calendar, RotateCcw } from 'lucide-react';
import {
  computeFollowUpSchedule,
  formatTimeRange,
  getTodayVietnamDate,
  getYesterdayVietnamDate,
} from '../lib/reportLogic';
import type {
  Branch,
  ClassGroup,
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
  classGroups: ClassGroup[];
  sessionsLoading: boolean;
  sessionsError: string | null;
  selectedClassId: number | null;
  onClassChange: (classId: number) => void;
  selectedSession: ClassSession | null;
  onSessionChange: (session: ClassSession) => void;
  rule: ReinforcementRule;
  onRuleChange: (next: ReinforcementRule) => void;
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
  classGroups,
  sessionsLoading,
  sessionsError,
  selectedClassId,
  onClassChange,
  selectedSession,
  onSessionChange,
  rule,
  onRuleChange,
  manualOverrideCount,
  onClearOverrides,
  onRetrySessions,
}: ReportSidebarProps) {
  const todayStr = getTodayVietnamDate();
  const yesterdayStr = getYesterdayVietnamDate();
  const activeGroup = classGroups.find((g) => g.classId === selectedClassId) ?? null;
  const followUpText = computeFollowUpSchedule(selectedDate);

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

        {/* Class Select */}
        <div>
          <div className="flex items-center justify-between mb-1.5">
            <label htmlFor="class-select" className="text-xs font-medium text-slate-700">
              Lớp có buổi học
            </label>
            {!sessionsLoading && !sessionsError && selectedBranchId && (
              <span className="text-xs text-slate-500 font-mono-tabular">
                {classGroups.length} lớp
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
          ) : classGroups.length === 0 ? (
            <div className="rounded-lg border border-slate-200 bg-slate-50 px-3 py-2.5 text-xs text-slate-600">
              Không có buổi học
            </div>
          ) : (
            <select
              id="class-select"
              value={selectedClassId !== null ? String(selectedClassId) : ''}
              onChange={(e) => {
                const nextId = Number(e.target.value);
                if (Number.isFinite(nextId) && nextId > 0) {
                  onClassChange(nextId);
                }
              }}
              className="w-full h-10 px-3 rounded-lg border border-slate-300 bg-white text-sm text-slate-900 focus:outline-none focus:ring-2 focus:ring-teal-600 focus:border-teal-600"
            >
              <option value="">-- Chọn lớp --</option>
              {classGroups.map((group) => (
                <option key={group.classId} value={group.classId}>
                  {group.className}
                  {group.sessions.length > 1 ? ` (${group.sessions.length} ca)` : ''}
                </option>
              ))}
            </select>
          )}
        </div>

        {/* Shift selector when a class is chosen */}
        {activeGroup && (
          <div>
            <span className="block text-xs font-medium text-slate-700 mb-1.5">
              Ca học {activeGroup.sessions.length > 1 ? '(chọn ca cần xuất)' : ''}
            </span>
            <div className="space-y-2">
              {activeGroup.sessions.map((session) => {
                const isSelected =
                  selectedSession?.shiftId === session.shiftId &&
                  selectedSession?.isExtra === session.isExtra;
                const timeRange = formatTimeRange(session.startTime, session.endTime);

                return (
                  <button
                    key={`${session.classId}-${session.shiftId}-${session.isExtra}`}
                    type="button"
                    onClick={() => onSessionChange(session)}
                    className={`w-full text-left rounded-lg border px-3 py-2.5 transition-colors focus-visible:outline-2 focus-visible:outline-teal-600 ${
                      isSelected
                        ? 'border-teal-600 bg-teal-50/70 text-slate-900'
                        : 'border-slate-200 bg-white text-slate-700 hover:border-slate-300 hover:bg-slate-50'
                    }`}
                  >
                    <div className="flex items-center justify-between gap-2">
                      <span className="text-sm font-semibold truncate">{session.shiftName}</span>
                      <span className="text-xs font-mono-tabular text-slate-600 shrink-0">
                        {timeRange}
                      </span>
                    </div>
                    <div className="mt-1 flex flex-wrap items-center gap-x-2 gap-y-0.5 text-xs text-slate-500">
                      {session.isExtra && <span>Ca bù / tăng cường</span>}
                      {Boolean(session.movedFrom) && (
                        <>
                          {session.isExtra && <span aria-hidden="true">·</span>}
                          <span>Dời từ buổi khác</span>
                        </>
                      )}
                      {!session.markedAt && (
                        <>
                          {(session.isExtra || Boolean(session.movedFrom)) && (
                            <span aria-hidden="true">·</span>
                          )}
                          <span className="text-amber-700 font-medium">Chưa chốt điểm danh</span>
                        </>
                      )}
                    </div>
                  </button>
                );
              })}
            </div>
          </div>
        )}
      </div>

      {/* Reinforcement rules */}
      <div className="p-5 space-y-4">
        <div className="flex items-start justify-between gap-3">
          <div>
            <h2 className="text-sm font-semibold text-slate-900">Quy tắc tăng cường</h2>
            <p className="mt-1 text-xs text-slate-500">
              Lịch hẹn dự kiến: <span className="font-semibold text-slate-700">{followUpText}</span>
            </p>
          </div>
          <label className="inline-flex items-center gap-2 cursor-pointer shrink-0">
            <input
              type="checkbox"
              checked={rule.enabled}
              onChange={(e) => onRuleChange({ ...rule, enabled: e.target.checked })}
              className="h-4 w-4 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
            />
            <span className="text-xs font-medium text-slate-700">Tự điền</span>
          </label>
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
          Mẹo: Nhấp trực tiếp vào ô <strong className="font-semibold text-slate-700">TĂNG CƯỜNG</strong> của từng học sinh có mặt trên bảng để bật/tắt thủ công.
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
