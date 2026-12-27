import {
  AlertTriangle,
  ArrowUpDown,
  FileSpreadsheet,
  Filter,
  Images,
  Layers,
  Plus,
  RotateCcw,
  Search,
  X,
} from 'lucide-react';
import {
  buildExportFilename,
  formatDisplayDate,
  formatTimeRange,
  type ReportFilterCounts,
} from '../lib/reportLogic';
import type {
  AttendanceResponse,
  Branch,
  ClassSession,
  DailyReportFilterState,
  ReportRow,
  ReportSortMode,
  ScoreFilterMode,
  StudentFilterMode,
} from '../types/report';

interface ReportPreviewSheetProps {
  branch: Branch | null;
  session: ClassSession | null;
  attendance: AttendanceResponse | null;
  attendanceLoading: boolean;
  attendanceError: string | null;
  rows: ReportRow[];
  exportCount: number;
  defaultFollowUpText: string;
  scoreThreshold: number;
  filter: DailyReportFilterState;
  filterCounts: ReportFilterCounts;
  onFilterChange: (next: DailyReportFilterState) => void;
  onResetFilters: () => void;
  excludedStudentIds: Set<number>;
  onToggleExcludeStudent: (studentId: number) => void;
  onToggleSelectAllVisible: (selectAll: boolean) => void;
  onUpdateSchedule: (
    studentId: number,
    field: 'makeupSchedule' | 'reinforcementSchedule',
    value: string,
  ) => void;
  onRetryAttendance: () => void;
  onRequestExportImages?: () => void;
  exportingImages?: boolean;
  imagePageSize?: number;
  onImagePageSizeChange?: (size: number) => void;
  sameClassSessionCount?: number;
  combineSameDayClass?: boolean;
  onToggleCombineSameDayClass?: (next: boolean) => void;
  mergedSessionsLabel?: string;
}

const IMAGE_PAGE_SIZE_OPTIONS = [10, 20, 30];

export function ReportPreviewSheet({
  branch,
  session,
  attendance,
  attendanceLoading,
  attendanceError,
  rows,
  exportCount,
  defaultFollowUpText,
  scoreThreshold,
  filter,
  filterCounts,
  onFilterChange,
  onResetFilters,
  excludedStudentIds,
  onToggleExcludeStudent,
  onToggleSelectAllVisible,
  onUpdateSchedule,
  onRetryAttendance,
  onRequestExportImages,
  exportingImages = false,
  imagePageSize = 20,
  onImagePageSizeChange,
  sameClassSessionCount = 1,
  combineSameDayClass = false,
  onToggleCombineSameDayClass,
  mergedSessionsLabel = '',
}: ReportPreviewSheetProps) {
  if (!session) {
    return (
      <div className="flex-1 bg-white border border-slate-200 rounded-xl p-10 flex flex-col items-center justify-center text-center min-h-[480px]">
        <div className="w-12 h-12 rounded-xl bg-slate-100 text-slate-500 flex items-center justify-center mb-4">
          <FileSpreadsheet className="w-6 h-6" aria-hidden="true" />
        </div>
        <h2 className="text-base font-semibold text-slate-900">
          Chưa chọn buổi học để xem trước
        </h2>
        <p className="mt-1.5 text-sm text-slate-500 max-w-md">
          Hãy chọn ngày, cơ sở và lớp học ở cột bên trái để tải danh sách học sinh, điểm kiểm tra, nhận xét và lịch học bù/tăng cường.
        </p>
      </div>
    );
  }

  if (attendanceLoading) {
    return (
      <div className="flex-1 bg-white border border-slate-200 rounded-xl p-6 space-y-4 min-h-[480px]">
        <div className="h-6 w-2/3 bg-slate-100 rounded animate-pulse" />
        <div className="h-16 w-full bg-amber-50/70 rounded animate-pulse" />
        <div className="space-y-2 pt-2">
          {Array.from({ length: 8 }).map((_, idx) => (
            <div key={idx} className="h-10 w-full bg-slate-100 rounded animate-pulse" />
          ))}
        </div>
      </div>
    );
  }

  if (attendanceError) {
    return (
      <div className="flex-1 bg-white border border-slate-200 rounded-xl p-10 flex flex-col items-center justify-center text-center min-h-[480px]">
        <div className="w-12 h-12 rounded-xl bg-red-50 text-red-600 flex items-center justify-center mb-4">
          <AlertTriangle className="w-6 h-6" aria-hidden="true" />
        </div>
        <h2 className="text-base font-semibold text-slate-900">
          Không thể tải bảng điểm danh
        </h2>
        <p className="mt-1.5 text-sm text-red-700 max-w-md">{attendanceError}</p>
        <button
          type="button"
          onClick={onRetryAttendance}
          className="mt-4 h-10 px-4 py-2 rounded-lg bg-slate-900 text-sm font-medium text-white hover:bg-slate-800 transition-colors whitespace-nowrap"
        >
          Tải lại dữ liệu
        </button>
      </div>
    );
  }

  if (!attendance) {
    return null;
  }

  const isUnmarked = !attendance.markedAt && !session.markedAt;
  const totalSessionStudents = attendance.students.length;
  const absentCount = rows.filter((r) => r.statusCode === 'P' || r.statusCode === 'K').length;
  const makeupStudentCount = rows.filter((r) => r.statusCode === 'MAKEUP').length;
  const reinforcementCount = rows.filter((r) => Boolean(r.reinforcementSchedule.trim())).length;
  const presentCount = rows.filter((r) => r.status === 1).length;
  const exportFilename = buildExportFilename(
    branch?.name ?? '',
    attendance.className || session.className,
    attendance.date || session.date,
    session.startTime,
  );

  const visibleSelectedCount = rows.filter((r) => !excludedStudentIds.has(r.studentId)).length;
  const allVisibleSelected = rows.length > 0 && visibleSelectedCount === rows.length;
  const someVisibleSelected = visibleSelectedCount > 0 && visibleSelectedCount < rows.length;

  const hasActiveFilter =
    filter.groupFilter !== 'all' ||
    filter.scoreFilter !== 'all' ||
    filter.searchQuery.trim() !== '' ||
    filter.sortMode !== 'default' ||
    excludedStudentIds.size > 0;

  // Map studentId -> sequential export STT for checked rows
  const exportSttMap = new Map<number, number>();
  let runningStt = 0;
  for (const row of rows) {
    if (!excludedStudentIds.has(row.studentId)) {
      runningStt += 1;
      exportSttMap.set(row.studentId, runningStt);
    }
  }

  return (
    <div className="flex-1 min-w-0 bg-white border border-slate-200 rounded-xl overflow-hidden flex flex-col">
      {/* Contextual session metadata & export header */}
      <div className="px-6 py-4 border-b border-slate-200 flex flex-col gap-3">
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div className="min-w-0">
            <div className="flex flex-wrap items-center gap-x-2.5 gap-y-1 text-sm text-slate-600">
              <span className="font-semibold text-slate-900">{branch?.name || 'Cơ sở'}</span>
              <span aria-hidden="true">·</span>
              <span className="font-semibold text-slate-900">
                Lớp {attendance.className || session.className}
              </span>
              <span aria-hidden="true">·</span>
              <span className="font-mono-tabular">
                {formatDisplayDate(attendance.date || session.date)}
              </span>
              <span aria-hidden="true">·</span>
              <span>
                {combineSameDayClass && sameClassSessionCount > 1
                  ? `Gộp ${sameClassSessionCount} ca (${mergedSessionsLabel})`
                  : `${session.shiftName} (${formatTimeRange(session.startTime, session.endTime)})`}
              </span>
              {!combineSameDayClass && session.isExtra && (
                <>
                  <span aria-hidden="true">·</span>
                  <span className="text-teal-700 font-medium">Ca bù / tăng cường</span>
                </>
              )}
            </div>

            <div className="mt-1.5 flex flex-wrap items-center gap-x-2.5 gap-y-1 text-xs text-slate-500 font-mono-tabular">
              <span
                className={
                  exportCount < totalSessionStudents ? 'font-semibold text-teal-700' : ''
                }
              >
                Sẽ xuất: {exportCount}/{totalSessionStudents} HS
              </span>
              <span aria-hidden="true">·</span>
              <span>Chính đi học: {presentCount}</span>
              {makeupStudentCount > 0 && (
                <>
                  <span aria-hidden="true">·</span>
                  <span className="text-teal-700 font-medium">Học bù: {makeupStudentCount}</span>
                </>
              )}
              <span aria-hidden="true">·</span>
              <span
                className={
                  filterCounts.absent_not_made_up > 0 ? 'text-red-700 font-medium' : ''
                }
              >
                Nghỉ chưa bù: {filterCounts.absent_not_made_up}
                {absentCount !== filterCounts.absent_not_made_up
                  ? ` (tổng P/K: ${absentCount})`
                  : ''}
              </span>
              <span aria-hidden="true">·</span>
              <span>Tăng cường: {reinforcementCount}</span>
              <span aria-hidden="true">·</span>
              <span className="truncate max-w-xs sm:max-w-md" title={exportFilename}>
                Tên file: {exportFilename}
              </span>
            </div>
          </div>

          {onRequestExportImages && (
            <div className="inline-flex items-center shrink-0">
              {onImagePageSizeChange && (
                <select
                  value={imagePageSize}
                  onChange={(e) => onImagePageSizeChange(Number(e.target.value))}
                  disabled={exportingImages}
                  aria-label="Số học sinh mỗi ảnh"
                  title="Số học sinh tối đa trên mỗi ảnh"
                  className="h-9 rounded-l-lg border border-r-0 border-slate-300 bg-slate-50 px-2.5 text-xs font-semibold text-slate-700 font-mono-tabular focus:bg-white focus:outline-none focus:ring-2 focus:ring-teal-600 focus:z-10 disabled:opacity-60"
                >
                  {IMAGE_PAGE_SIZE_OPTIONS.map((size) => (
                    <option key={size} value={size}>
                      {size} HS/ảnh
                    </option>
                  ))}
                </select>
              )}
              <button
                type="button"
                onClick={onRequestExportImages}
                disabled={exportCount === 0 || exportingImages}
                title={`Xuất bảng kết quả học thành nhiều ảnh PNG (tối đa ${imagePageSize} học sinh mỗi ảnh)`}
                className={`h-9 inline-flex items-center gap-1.5 border border-slate-300 bg-white px-3 text-xs font-semibold text-slate-700 hover:bg-slate-50 transition-colors disabled:bg-slate-100 disabled:text-slate-400 disabled:border-slate-200 disabled:cursor-not-allowed whitespace-nowrap shrink-0 ${
                  onImagePageSizeChange ? 'rounded-r-lg' : 'rounded-lg'
                }`}
              >
                <Images className="w-3.5 h-3.5" aria-hidden="true" />
                {exportingImages ? 'Đang tạo ảnh...' : 'Xuất ảnh'}
              </button>
            </div>
          )}
        </div>

        {/* Quick Attendance Presets & Same-Day Class Merge */}
        <div className="pt-3 border-t border-slate-100 flex flex-wrap items-center justify-between gap-2.5">
          <div className="flex flex-wrap items-center gap-1.5" role="group" aria-label="Bộ lọc nhanh điểm danh">
            {(
              [
                {
                  id: 'all',
                  label: `Tất cả (${filterCounts.all})`,
                },
                {
                  id: 'present_and_makeup',
                  label: `Chính + Bù (${filterCounts.present_and_makeup})`,
                },
                {
                  id: 'present_makeup_and_unmade_absent',
                  label: `Chính + Bù + Nghỉ chưa bù (${filterCounts.present_makeup_and_unmade_absent})`,
                },
                {
                  id: 'absent_not_made_up',
                  label: `Nghỉ chưa bù (${filterCounts.absent_not_made_up})`,
                },
              ] as const
            ).map((preset) => {
              const active = filter.groupFilter === preset.id;
              return (
                <button
                  key={preset.id}
                  type="button"
                  onClick={() =>
                    onFilterChange({
                      ...filter,
                      groupFilter: preset.id,
                    })
                  }
                  className={`h-8 px-2.5 rounded-lg border text-xs font-medium transition-colors whitespace-nowrap font-mono-tabular ${
                    active
                      ? 'border-teal-600 bg-teal-50 text-teal-800 font-semibold'
                      : 'border-slate-200 bg-white text-slate-600 hover:bg-slate-50 hover:text-slate-900'
                  }`}
                >
                  {preset.label}
                </button>
              );
            })}
          </div>

          {sameClassSessionCount > 1 && onToggleCombineSameDayClass && (
            <button
              type="button"
              onClick={() => onToggleCombineSameDayClass(!combineSameDayClass)}
              title="Gộp toàn bộ ca chính và ca bù cùng ngày của lớp này để đối chiếu học sinh đã bù và nghỉ chưa bù"
              className={`h-8 inline-flex items-center gap-1.5 px-2.5 rounded-lg border text-xs font-semibold transition-colors whitespace-nowrap shrink-0 ${
                combineSameDayClass
                  ? 'border-teal-600 bg-teal-700 text-white hover:bg-teal-800'
                  : 'border-slate-300 bg-white text-slate-700 hover:bg-slate-50'
              }`}
            >
              <Layers className="w-3.5 h-3.5" aria-hidden="true" />
              {combineSameDayClass
                ? `Đang gộp ${sameClassSessionCount} ca cùng ngày`
                : `Gộp ${sameClassSessionCount} ca lớp ${attendance.className || session.className}`}
            </button>
          )}
        </div>

        {/* Rich Export Filter Bar */}
        <div className="flex flex-wrap items-center gap-2.5">
          <div className="inline-flex items-center gap-1.5 text-xs font-semibold text-slate-600 shrink-0">
            <Filter className="w-3.5 h-3.5 text-slate-400" aria-hidden="true" />
            <span>Bộ lọc xuất:</span>
          </div>

          {/* Group / Status Filter */}
          <select
            value={filter.groupFilter}
            onChange={(e) =>
              onFilterChange({
                ...filter,
                groupFilter: e.target.value as StudentFilterMode,
              })
            }
            aria-label="Lọc theo nhóm học sinh"
            className="h-9 rounded-lg border border-slate-300 bg-white px-2.5 text-xs font-medium text-slate-800 focus:outline-none focus:ring-2 focus:ring-teal-600 focus:border-teal-600"
          >
            <option value="all">Tất cả học sinh ({filterCounts.all})</option>
            <option value="present_and_makeup">
              Chính đi học + Bù cùng ngày ({filterCounts.present_and_makeup})
            </option>
            <option value="present_makeup_and_unmade_absent">
              Chính + Bù + Nghỉ chưa bù ({filterCounts.present_makeup_and_unmade_absent})
            </option>
            <option value="present_only">Chỉ lớp chính đi học ({filterCounts.present_only})</option>
            <option value="makeup_only">Chỉ học sinh học bù ({filterCounts.makeup_only})</option>
            <option value="absent_not_made_up">
              Nghỉ nhưng chưa bù ({filterCounts.absent_not_made_up})
            </option>
            <option value="absent_only">Tất cả nghỉ P/K ({filterCounts.absent_only})</option>
            <option value="has_makeup_schedule">
              Có lịch học bù ({filterCounts.has_makeup_schedule})
            </option>
            <option value="has_reinforcement">
              Có lịch tăng cường ({filterCounts.has_reinforcement})
            </option>
            <option value="needs_followup">
              Có lịch bù hoặc tăng cường ({filterCounts.needs_followup})
            </option>
          </select>

          {/* Score Filter */}
          <select
            value={filter.scoreFilter}
            onChange={(e) =>
              onFilterChange({
                ...filter,
                scoreFilter: e.target.value as ScoreFilterMode,
              })
            }
            aria-label="Lọc theo điểm kiểm tra"
            className="h-9 rounded-lg border border-slate-300 bg-white px-2.5 text-xs font-medium text-slate-800 focus:outline-none focus:ring-2 focus:ring-teal-600 focus:border-teal-600"
          >
            <option value="all">Mọi mức điểm</option>
            <option value="below_threshold">Điểm KT &lt; {scoreThreshold}</option>
            <option value="at_or_above_threshold">Điểm KT ≥ {scoreThreshold}</option>
            <option value="has_score">Đã nhập điểm KT</option>
            <option value="no_score">Chưa nhập điểm KT</option>
            <option value="custom_range">Khoảng điểm tùy chọn...</option>
          </select>

          {filter.scoreFilter === 'custom_range' && (
            <div className="inline-flex items-center gap-1.5 text-xs text-slate-600">
              <input
                type="number"
                min={0}
                max={10}
                step={0.25}
                value={filter.minScore}
                onChange={(e) =>
                  onFilterChange({ ...filter, minScore: e.target.value })
                }
                placeholder="Từ"
                aria-label="Điểm tối thiểu"
                className="w-16 h-9 px-2 rounded-lg border border-slate-300 bg-white text-xs text-center font-mono-tabular text-slate-900 focus:outline-none focus:ring-2 focus:ring-teal-600"
              />
              <span aria-hidden="true">–</span>
              <input
                type="number"
                min={0}
                max={10}
                step={0.25}
                value={filter.maxScore}
                onChange={(e) =>
                  onFilterChange({ ...filter, maxScore: e.target.value })
                }
                placeholder="Đến"
                aria-label="Điểm tối đa"
                className="w-16 h-9 px-2 rounded-lg border border-slate-300 bg-white text-xs text-center font-mono-tabular text-slate-900 focus:outline-none focus:ring-2 focus:ring-teal-600"
              />
            </div>
          )}

          {/* Sort Mode */}
          <div className="relative inline-flex items-center">
            <ArrowUpDown
              className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 pointer-events-none"
              aria-hidden="true"
            />
            <select
              value={filter.sortMode}
              onChange={(e) =>
                onFilterChange({
                  ...filter,
                  sortMode: e.target.value as ReportSortMode,
                })
              }
              aria-label="Sắp xếp danh sách xuất"
              className="h-9 pl-8 pr-2.5 rounded-lg border border-slate-300 bg-white text-xs font-medium text-slate-800 focus:outline-none focus:ring-2 focus:ring-teal-600 focus:border-teal-600"
            >
              <option value="default">Thứ tự gốc</option>
              <option value="score_desc">Điểm cao → thấp</option>
              <option value="score_asc">Điểm thấp → cao</option>
              <option value="name_asc">Tên A → Z</option>
            </select>
          </div>

          {/* Search Filter (filters exported list too) */}
          <div className="relative flex-1 min-w-[180px] max-w-xs">
            <Search
              className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none"
              aria-hidden="true"
            />
            <input
              type="text"
              value={filter.searchQuery}
              onChange={(e) =>
                onFilterChange({ ...filter, searchQuery: e.target.value })
              }
              placeholder="Lọc theo tên hoặc nhận xét..."
              aria-label="Lọc theo tên học sinh hoặc nhận xét"
              className="w-full h-9 pl-8 pr-7 rounded-lg border border-slate-300 bg-slate-50/50 text-xs text-slate-900 placeholder:text-slate-400 focus:bg-white focus:outline-none focus:ring-2 focus:ring-teal-600 focus:border-teal-600"
            />
            {filter.searchQuery && (
              <button
                type="button"
                onClick={() => onFilterChange({ ...filter, searchQuery: '' })}
                aria-label="Xóa từ khóa lọc"
                className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700 p-0.5"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            )}
          </div>

          {hasActiveFilter && (
            <button
              type="button"
              onClick={onResetFilters}
              className="h-9 inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-2.5 text-xs font-medium text-slate-700 hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
            >
              <RotateCcw className="w-3.5 h-3.5" aria-hidden="true" />
              Đặt lại lọc
            </button>
          )}
        </div>

        {isUnmarked && (
          <div
            role="status"
            className="flex items-start gap-2.5 rounded-lg border border-amber-200 bg-amber-50 px-3.5 py-2.5 text-xs text-amber-900"
          >
            <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" aria-hidden="true" />
            <span>
              <strong>Chưa chốt điểm danh:</strong> Ca học này hiện có trạng thái chưa chốt điểm danh trên hệ thống. Hãy kiểm tra lại số liệu trước khi xuất file Excel.
            </span>
          </div>
        )}
      </div>

      {/* Spreadsheet Preview Table */}
      <div className="overflow-x-auto p-5 bg-slate-50/40 flex-1">
        {rows.length === 0 ? (
          <div className="bg-white border border-slate-200 rounded-lg py-16 px-6 text-center space-y-3">
            <p className="text-sm text-slate-600">
              {totalSessionStudents === 0
                ? 'Ca học này chưa có học sinh nào trong danh sách điểm danh.'
                : 'Không có học sinh nào khớp với bộ lọc hiện tại.'}
            </p>
            {hasActiveFilter && totalSessionStudents > 0 && (
              <button
                type="button"
                onClick={onResetFilters}
                className="h-9 inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-3.5 text-xs font-semibold text-slate-700 hover:bg-slate-50"
              >
                <RotateCcw className="w-3.5 h-3.5" aria-hidden="true" />
                Hiện tất cả {totalSessionStudents} học sinh
              </button>
            )}
          </div>
        ) : (
          <div className="inline-block min-w-full align-middle bg-white border border-slate-400">
            <table className="min-w-full border-collapse font-sheet text-[15px] text-slate-900">
              <thead>
                {/* Merged Title Rows matching Excel template */}
                <tr>
                  <th
                    className="bg-slate-100 border-r border-b border-slate-400 w-10 px-2 text-center align-middle"
                    rowSpan={2}
                    title="Chọn/bỏ chọn học sinh khi xuất ảnh và Excel"
                  >
                    <input
                      type="checkbox"
                      checked={allVisibleSelected}
                      ref={(el) => {
                        if (el) el.indeterminate = someVisibleSelected;
                      }}
                      onChange={(e) => onToggleSelectAllVisible(e.target.checked)}
                      aria-label="Chọn hoặc bỏ chọn tất cả học sinh đang hiển thị để xuất"
                      className="h-4 w-4 rounded border-slate-400 text-teal-700 focus:ring-teal-600 cursor-pointer"
                    />
                  </th>
                  <th
                    colSpan={7}
                    className="bg-[#FEF08A] text-[#DC2626] font-bold text-center py-2.5 px-4 border-b border-slate-400 leading-snug"
                  >
                    <div className="text-base tracking-wide">
                      KẾT QUẢ HỌC LỚP {(attendance.className || session.className).toUpperCase()}
                    </div>
                    <div className="text-sm mt-0.5">
                      NGÀY {formatDisplayDate(attendance.date || session.date)}
                    </div>
                  </th>
                </tr>

                {/* Column Header Row */}
                <tr className="bg-[#C8F7DC] text-slate-900 font-bold text-[13px]">
                  <th className="border-t border-r border-b border-slate-400 px-3 py-2 text-center w-14 whitespace-nowrap">
                    STT
                  </th>
                  <th className="border-t border-r border-b border-slate-400 px-3 py-2 text-center min-w-[200px] whitespace-nowrap">
                    HỌ VÀ TÊN
                  </th>
                  <th className="border-t border-r border-b border-slate-400 px-3 py-2 text-center w-28 whitespace-nowrap">
                    ĐIỂM KT
                  </th>
                  <th className="border-t border-r border-b border-slate-400 px-3 py-2 text-center min-w-[230px] whitespace-nowrap">
                    NHẬN XÉT BÀI TẬP
                  </th>
                  <th className="border-t border-r border-b border-slate-400 px-3 py-2 text-center min-w-[165px] whitespace-nowrap">
                    HỌC BÙ
                  </th>
                  <th className="border-t border-r border-b border-slate-400 px-3 py-2 text-center min-w-[165px] whitespace-nowrap">
                    TĂNG CƯỜNG
                  </th>
                  <th className="border-t border-b border-slate-400 px-3 py-2 text-center min-w-[130px] whitespace-nowrap">
                    GHI CHÚ
                  </th>
                </tr>
              </thead>

              <tbody>
                {rows.map((row) => {
                  const isSelected = !excludedStudentIds.has(row.studentId);
                  const exportStt = exportSttMap.get(row.studentId);
                  const hasMakeup = Boolean(row.makeupSchedule.trim());
                  const hasReinforcement = Boolean(row.reinforcementSchedule.trim());
                  const isMakeupEdited = row.makeupSchedule !== row.autoMakeupSchedule;
                  const isReinforcementEdited =
                    row.reinforcementSchedule !== row.autoReinforcementSchedule;

                  return (
                    <tr
                      key={row.studentId}
                      className={`transition-colors ${
                        !isSelected
                          ? 'opacity-45 bg-slate-50/80'
                          : 'hover:bg-slate-50/90'
                      }`}
                    >
                      <td className="border-r border-b border-slate-300 px-2 py-2 text-center bg-slate-50/50">
                        <input
                          type="checkbox"
                          checked={isSelected}
                          onChange={() => onToggleExcludeStudent(row.studentId)}
                          aria-label={`${isSelected ? 'Bỏ chọn' : 'Chọn'} ${row.fullName} khi xuất`}
                          className="h-4 w-4 rounded border-slate-300 text-teal-700 focus:ring-teal-600 cursor-pointer"
                        />
                      </td>
                      <td className="border-r border-b border-slate-300 px-3 py-2 text-center tabular-nums">
                        {exportStt ?? '–'}
                      </td>
                      <td className="border-r border-b border-slate-300 px-3 py-2 text-left font-bold">
                        {row.fullName}
                      </td>
                      <td
                        className={`border-r border-b border-slate-300 px-3 py-2 text-center tabular-nums ${
                          row.scoreDisplay === 'Nghỉ' ? 'text-red-600 font-bold' : ''
                        }`}
                      >
                        {row.scoreDisplay}
                      </td>
                      <td className="border-r border-b border-slate-300 px-3 py-2 text-left whitespace-pre-wrap">
                        {row.remark}
                      </td>
                      <td
                        className={`border-r border-b border-slate-300 px-1.5 py-1 text-center ${
                          isMakeupEdited ? 'bg-amber-50/60' : ''
                        }`}
                      >
                        <div className="group/cell relative flex items-center">
                          <input
                            type="text"
                            value={row.makeupSchedule}
                            onChange={(e) =>
                              onUpdateSchedule(row.studentId, 'makeupSchedule', e.target.value)
                            }
                            aria-label={`Lịch học bù của ${row.fullName}`}
                            placeholder=""
                            className="w-full min-w-[148px] h-8 rounded px-2 pr-6 text-center font-sheet font-bold text-[15px] text-slate-900 bg-transparent hover:bg-amber-50/80 focus:bg-white focus:outline-none focus:ring-2 focus:ring-teal-600 transition-colors"
                          />
                          {hasMakeup ? (
                            <button
                              type="button"
                              onClick={() =>
                                onUpdateSchedule(row.studentId, 'makeupSchedule', '')
                              }
                              title="Xóa lịch học bù"
                              aria-label={`Xóa lịch học bù của ${row.fullName}`}
                              className="opacity-0 group-hover/cell:opacity-100 focus:opacity-100 absolute right-1 top-1/2 -translate-y-1/2 p-0.5 rounded text-slate-400 hover:text-red-600 hover:bg-red-50 transition-opacity"
                            >
                              <X className="w-3.5 h-3.5" aria-hidden="true" />
                            </button>
                          ) : (
                            defaultFollowUpText && (
                              <button
                                type="button"
                                onClick={() =>
                                  onUpdateSchedule(
                                    row.studentId,
                                    'makeupSchedule',
                                    defaultFollowUpText,
                                  )
                                }
                                title={`Điền nhanh: ${defaultFollowUpText}`}
                                aria-label={`Điền nhanh lịch học bù cho ${row.fullName}`}
                                className="opacity-0 group-hover/cell:opacity-100 focus:opacity-100 absolute right-1 top-1/2 -translate-y-1/2 p-0.5 rounded text-slate-400 hover:text-teal-700 hover:bg-teal-50 transition-opacity"
                              >
                                <Plus className="w-3.5 h-3.5" aria-hidden="true" />
                              </button>
                            )
                          )}
                        </div>
                      </td>
                      <td
                        className={`border-r border-b border-slate-300 px-1.5 py-1 text-center ${
                          isReinforcementEdited ? 'bg-amber-50/60' : ''
                        }`}
                      >
                        <div className="group/cell relative flex items-center">
                          <input
                            type="text"
                            value={row.reinforcementSchedule}
                            onChange={(e) =>
                              onUpdateSchedule(
                                row.studentId,
                                'reinforcementSchedule',
                                e.target.value,
                              )
                            }
                            aria-label={`Lịch tăng cường của ${row.fullName}`}
                            placeholder=""
                            className="w-full min-w-[148px] h-8 rounded px-2 pr-6 text-center font-sheet font-bold text-[15px] text-slate-900 bg-transparent hover:bg-amber-50/80 focus:bg-white focus:outline-none focus:ring-2 focus:ring-teal-600 transition-colors"
                          />
                          {hasReinforcement ? (
                            <button
                              type="button"
                              onClick={() =>
                                onUpdateSchedule(row.studentId, 'reinforcementSchedule', '')
                              }
                              title="Xóa lịch tăng cường"
                              aria-label={`Xóa lịch tăng cường của ${row.fullName}`}
                              className="opacity-0 group-hover/cell:opacity-100 focus:opacity-100 absolute right-1 top-1/2 -translate-y-1/2 p-0.5 rounded text-slate-400 hover:text-red-600 hover:bg-red-50 transition-opacity"
                            >
                              <X className="w-3.5 h-3.5" aria-hidden="true" />
                            </button>
                          ) : (
                            defaultFollowUpText && (
                              <button
                                type="button"
                                onClick={() =>
                                  onUpdateSchedule(
                                    row.studentId,
                                    'reinforcementSchedule',
                                    defaultFollowUpText,
                                  )
                                }
                                title={`Điền nhanh: ${defaultFollowUpText}`}
                                aria-label={`Điền nhanh lịch tăng cường cho ${row.fullName}`}
                                className="opacity-0 group-hover/cell:opacity-100 focus:opacity-100 absolute right-1 top-1/2 -translate-y-1/2 p-0.5 rounded text-slate-400 hover:text-teal-700 hover:bg-teal-50 transition-opacity"
                              >
                                <Plus className="w-3.5 h-3.5" aria-hidden="true" />
                              </button>
                            )
                          )}
                        </div>
                      </td>
                      <td className="border-b border-slate-300 px-3 py-2 text-left">
                        {row.note}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
}
