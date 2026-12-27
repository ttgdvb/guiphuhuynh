import type {
  AttendanceResponse,
  ClassGroup,
  ClassSession,
  DailyReportFilterState,
  ReinforcementRule,
  ReportRow,
  StudentAttendance,
  StudentFilterMode,
  StudentScheduleOverride,
} from '../types/report';

const VIETNAM_TZ = 'Asia/Ho_Chi_Minh';

export function getTodayVietnamDate(): string {
  return new Intl.DateTimeFormat('en-CA', {
    timeZone: VIETNAM_TZ,
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
  }).format(new Date());
}

export function getYesterdayVietnamDate(): string {
  const today = getTodayVietnamDate();
  const [y, m, d] = today.split('-').map(Number);
  const dt = new Date(Date.UTC(y, m - 1, d - 1));
  const yy = dt.getUTCFullYear();
  const mm = String(dt.getUTCMonth() + 1).padStart(2, '0');
  const dd = String(dt.getUTCDate()).padStart(2, '0');
  return `${yy}-${mm}-${dd}`;
}

export function formatDisplayDate(dateStr: string): string {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(dateStr);
  if (!match) return dateStr;
  return `${match[3]}/${match[2]}/${match[1]}`;
}

export function formatFileDate(dateStr: string): string {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(dateStr);
  if (!match) return dateStr;
  return `${match[3]}-${match[2]}-${match[1]}`;
}

export function formatShortTime(timeStr: string): string {
  const match = /^(\d{2}):(\d{2})/.exec(timeStr || '');
  if (!match) return timeStr || '';
  return `${match[1]}:${match[2]}`;
}

export function formatTimeHHmm(timeStr: string): string {
  const match = /^(\d{2}):(\d{2})/.exec(timeStr || '');
  if (!match) return '0000';
  return `${match[1]}${match[2]}`;
}

export function formatTimeRange(startTime: string, endTime: string): string {
  const start = formatShortTime(startTime);
  const end = formatShortTime(endTime);
  if (start && end) return `${start} – ${end}`;
  return start || end || '';
}

export function formatHourMinuteVi(timeStr: string): string {
  const match = /^(\d{2}):(\d{2})/.exec(timeStr || '');
  if (!match) return timeStr || '';
  return `${match[1]}h${match[2]}`;
}

export function getSessionKey(session: ClassSession): string {
  return `${session.classId}:${session.shiftId}:${session.isExtra ? 'extra' : 'main'}`;
}

export function sortSessionsForSelect(sessions: ClassSession[]): ClassSession[] {
  return [...sessions].sort((a, b) => {
    const classCmp = a.className.localeCompare(b.className, 'vi', { numeric: true });
    if (classCmp !== 0) return classCmp;
    const timeCmp = (a.startTime || '').localeCompare(b.startTime || '');
    if (timeCmp !== 0) return timeCmp;
    return Number(a.isExtra) - Number(b.isExtra);
  });
}

export function formatSessionSelectLabel(
  session: ClassSession,
  includeShiftName = false,
): string {
  const hasMakeup = (session.makeupCount ?? 0) > 0;
  const classLabel = hasMakeup ? `${session.className} (Bù)` : session.className;
  const timeLabel = formatHourMinuteVi(session.startTime);
  const base = timeLabel ? `${classLabel} · ${timeLabel}` : classLabel;
  if (includeShiftName && session.shiftName) {
    return `${base} (${session.shiftName})`;
  }
  return base;
}

/**
 * Computes "17h30 ngày dd/MM" from session date (YYYY-MM-DD, Vietnam calendar).
 * Adds 1 calendar day; if that lands on Monday, shifts to Tuesday.
 */
export function computeFollowUpSchedule(sessionDateStr: string): string {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(sessionDateStr);
  if (!match) return '';

  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);

  // Using UTC date arithmetic avoids browser-timezone shifts on pure calendar dates.
  const next = new Date(Date.UTC(year, month - 1, day + 1));
  if (next.getUTCDay() === 1) {
    next.setUTCDate(next.getUTCDate() + 1);
  }

  const dd = String(next.getUTCDate()).padStart(2, '0');
  const mm = String(next.getUTCMonth() + 1).padStart(2, '0');
  return `17h30 ngày ${dd}/${mm}`;
}

export function filterValidSessions(items: ClassSession[]): ClassSession[] {
  return items.filter((item) => {
    const hasMovedTo = item.movedTo !== null && item.movedTo !== undefined && item.movedTo !== '';
    const isNotTaught = Boolean(item.notTaught);
    return !hasMovedTo && !isNotTaught;
  });
}

export function groupSessionsByClass(sessions: ClassSession[]): ClassGroup[] {
  const map = new Map<number, ClassGroup>();
  for (const session of sessions) {
    const existing = map.get(session.classId);
    if (existing) {
      existing.sessions.push(session);
    } else {
      map.set(session.classId, {
        classId: session.classId,
        className: session.className,
        sessions: [session],
      });
    }
  }

  const groups = Array.from(map.values());
  groups.sort((a, b) => a.className.localeCompare(b.className, 'vi', { numeric: true }));
  for (const group of groups) {
    group.sessions.sort((a, b) => {
      const timeCmp = (a.startTime || '').localeCompare(b.startTime || '');
      if (timeCmp !== 0) return timeCmp;
      return Number(a.isExtra) - Number(b.isExtra);
    });
  }
  return groups;
}

export function getDefaultStudentFilter(session: ClassSession | null): StudentFilterMode {
  return session && (session.makeupCount ?? 0) > 0 ? 'makeup_only' : 'all';
}

export interface SessionAttendancePair {
  session: ClassSession;
  attendance: AttendanceResponse;
}

/**
 * Merges attendance records from all sessions of the same class on the same date
 * (main shift + extra/makeup shifts).
 * - Main shift attendees (`status === 1`) remain `PRESENT`.
 * - Students who attended a makeup/extra shift (`status === 5`, or `status === 1` in an extra/catchup shift)
 *   are marked as `status: 5` (`MAKEUP`, `markedInExtra: true`) with their makeup score/remark,
 *   superseding an earlier `P`/`K` absence from the main shift on the same day.
 * - Students absent (`3`/`4`) who did not attend any sibling shift remain absent (unmade up).
 */
export function mergeSameDayClassAttendances(
  pairs: SessionAttendancePair[],
  primarySession: ClassSession,
): AttendanceResponse | null {
  if (pairs.length === 0) return null;
  if (pairs.length === 1) return pairs[0].attendance;

  const isExplicitExtra = (s: ClassSession) => Boolean(s.isExtra || s.isCatchup);
  const hasPureMain = pairs.some(
    (p) => !isExplicitExtra(p.session) && (p.session.makeupCount ?? 0) === 0,
  );
  const isMakeupShift = (s: ClassSession) =>
    isExplicitExtra(s) || (hasPureMain && (s.makeupCount ?? 0) > 0);

  const mainPairs = pairs
    .filter((p) => !isMakeupShift(p.session))
    .sort((a, b) => (a.session.startTime || '').localeCompare(b.session.startTime || ''));
  const extraPairs = pairs
    .filter((p) => isMakeupShift(p.session))
    .sort((a, b) => (a.session.startTime || '').localeCompare(b.session.startTime || ''));

  const studentMap = new Map<number, StudentAttendance>();

  // 1. Seed from main sessions first
  for (const { attendance } of mainPairs) {
    for (const student of attendance.students || []) {
      const existing = studentMap.get(student.studentId);
      if (!existing) {
        studentMap.set(student.studentId, { ...student });
        continue;
      }

      const existingAttended = existing.status === 1 || existing.status === 5;
      const incomingAttended = student.status === 1 || student.status === 5;

      if (!existingAttended && incomingAttended) {
        studentMap.set(student.studentId, {
          ...existing,
          ...student,
          markedInExtra: Boolean(existing.markedInExtra || student.markedInExtra),
        });
      } else if (existing.status === null && student.status !== null) {
        studentMap.set(student.studentId, {
          ...existing,
          ...student,
          markedInExtra: Boolean(existing.markedInExtra || student.markedInExtra),
        });
      } else if (existingAttended && incomingAttended) {
        studentMap.set(student.studentId, {
          ...existing,
          score: existing.score ?? student.score,
          remark: existing.remark || student.remark,
          note: existing.note || student.note,
          markedInExtra: Boolean(existing.markedInExtra || student.markedInExtra),
        });
      }
    }
  }

  // 2. Reconcile extra/makeup sessions of the same class on the same day
  for (const { session, attendance } of extraPairs) {
    const shiftIsExtra = isExplicitExtra(session);
    for (const student of attendance.students || []) {
      const attendedInExtra = student.status === 5 || student.status === 1;
      const resolvedStatus = student.status === 5 || shiftIsExtra ? 5 : 1;
      const existing = studentMap.get(student.studentId);

      if (attendedInExtra) {
        if (!existing) {
          studentMap.set(student.studentId, {
            ...student,
            status: resolvedStatus,
            markedInExtra: resolvedStatus === 5 ? true : Boolean(student.markedInExtra),
          });
        } else if (existing.status === 1) {
          // Already attended main shift; keep main attendance, fill missing score/remark if any
          studentMap.set(student.studentId, {
            ...existing,
            score: existing.score ?? student.score,
            remark: existing.remark || student.remark,
            note: existing.note || student.note,
            markedInExtra: resolvedStatus === 5 ? true : Boolean(existing.markedInExtra),
          });
        } else {
          // Was absent (P/K) or unmarked in main shift and attended makeup shift same day
          studentMap.set(student.studentId, {
            ...existing,
            ...student,
            status: resolvedStatus,
            markedInExtra: resolvedStatus === 5 ? true : Boolean(existing.markedInExtra),
            score: student.score ?? existing.score,
            remark: student.remark || existing.remark,
            note: student.note || existing.note,
          });
        }
      } else if (!existing && mainPairs.length === 0) {
        // Only extra sessions exist on this day: keep all rows from those extra sessions
        studentMap.set(student.studentId, { ...student });
      }
    }
  }

  const primaryPair =
    pairs.find(
      (p) =>
        p.session.classId === primarySession.classId &&
        p.session.shiftId === primarySession.shiftId &&
        Boolean(p.session.isExtra) === Boolean(primarySession.isExtra),
    ) ??
    mainPairs[0] ??
    pairs[0];

  const anyMarkedAt = pairs.find((p) => p.attendance.markedAt)?.attendance.markedAt ?? null;

  return {
    ...primaryPair.attendance,
    markedAt: primaryPair.attendance.markedAt ?? anyMarkedAt,
    students: Array.from(studentMap.values()),
  };
}

export function buildReportRows(
  students: StudentAttendance[],
  sessionDate: string,
  rule: ReinforcementRule,
  manualOverrides: Record<number, StudentScheduleOverride>,
  filterMode: StudentFilterMode = 'all',
  customFollowUpText?: string,
): ReportRow[] {
  const followUpText =
    customFollowUpText !== undefined
      ? customFollowUpText
      : computeFollowUpSchedule(sessionDate);
  const filteredStudents =
    filterMode === 'makeup_only'
      ? students.filter((student) => student.status === 5)
      : students;

  return filteredStudents.map((student, index) => {
    const isExcused = student.status === 3;
    const isUnreachable = student.status === 4;
    const isAbsentPK = isExcused || isUnreachable;
    const madeUpSameDay = student.status === 5 || Boolean(student.markedInExtra);
    const override = manualOverrides[student.studentId];

    if (isAbsentPK) {
      const autoMakeupSchedule = madeUpSameDay ? '' : followUpText;
      const autoReinforcementSchedule = '';
      const makeupSchedule =
        override?.makeupSchedule !== undefined ? override.makeupSchedule : autoMakeupSchedule;
      const reinforcementSchedule =
        override?.reinforcementSchedule !== undefined
          ? override.reinforcementSchedule
          : autoReinforcementSchedule;

      return {
        stt: index + 1,
        studentId: student.studentId,
        fullName: student.fullName,
        status: student.status,
        statusCode: isExcused ? 'P' : 'K',
        madeUpSameDay,
        rawScore: student.score,
        scoreDisplay: 'Nghỉ',
        remark: student.remark ?? '',
        makeupSchedule,
        reinforcementSchedule,
        autoMakeupSchedule,
        autoReinforcementSchedule,
        autoReinforcement: false,
        isManuallyOverridden:
          makeupSchedule !== autoMakeupSchedule ||
          reinforcementSchedule !== autoReinforcementSchedule,
        note: '',
      };
    }

    const rawScore =
      typeof student.score === 'number' && Number.isFinite(student.score) ? student.score : null;
    const scoreDisplay = rawScore !== null ? String(rawScore) : '';

    const autoReinforcement =
      rule.enabled &&
      ((rawScore !== null && rawScore < rule.scoreThreshold) ||
        (rule.includeNullScore && rawScore === null));

    const autoMakeupSchedule = '';
    const autoReinforcementSchedule = autoReinforcement ? followUpText : '';
    const makeupSchedule =
      override?.makeupSchedule !== undefined ? override.makeupSchedule : autoMakeupSchedule;
    const reinforcementSchedule =
      override?.reinforcementSchedule !== undefined
        ? override.reinforcementSchedule
        : autoReinforcementSchedule;

    const statusCode: ReportRow['statusCode'] =
      student.status === 5 ? 'MAKEUP' : student.status === 1 ? 'PRESENT' : 'OTHER';

    return {
      stt: index + 1,
      studentId: student.studentId,
      fullName: student.fullName,
      status: student.status,
      statusCode,
      madeUpSameDay,
      rawScore,
      scoreDisplay,
      remark: student.remark ?? '',
      makeupSchedule,
      reinforcementSchedule,
      autoMakeupSchedule,
      autoReinforcementSchedule,
      autoReinforcement,
      isManuallyOverridden:
        makeupSchedule !== autoMakeupSchedule ||
        reinforcementSchedule !== autoReinforcementSchedule,
      note: '',
    };
  });
}

export interface ReportFilterCounts {
  all: number;
  present_and_makeup: number;
  present_makeup_and_unmade_absent: number;
  makeup_only: number;
  present_only: number;
  absent_not_made_up: number;
  absent_only: number;
  has_makeup_schedule: number;
  has_reinforcement: number;
  needs_followup: number;
}

export function getReportFilterCounts(allRows: ReportRow[]): ReportFilterCounts {
  const counts: ReportFilterCounts = {
    all: allRows.length,
    present_and_makeup: 0,
    present_makeup_and_unmade_absent: 0,
    makeup_only: 0,
    present_only: 0,
    absent_not_made_up: 0,
    absent_only: 0,
    has_makeup_schedule: 0,
    has_reinforcement: 0,
    needs_followup: 0,
  };

  for (const row of allRows) {
    const isPresent = row.statusCode === 'PRESENT';
    const isMakeup = row.statusCode === 'MAKEUP';
    const isAbsent = row.statusCode === 'P' || row.statusCode === 'K';
    const isAbsentNotMadeUp = isAbsent && !row.madeUpSameDay;

    if (isMakeup) counts.makeup_only += 1;
    if (isPresent) counts.present_only += 1;
    if (isPresent || isMakeup) counts.present_and_makeup += 1;
    if (isAbsentNotMadeUp) counts.absent_not_made_up += 1;
    if (isPresent || isMakeup || isAbsentNotMadeUp) {
      counts.present_makeup_and_unmade_absent += 1;
    }
    if (isAbsent) counts.absent_only += 1;
    const hasMakeup = Boolean(row.makeupSchedule.trim());
    const hasReinf = Boolean(row.reinforcementSchedule.trim());
    if (hasMakeup) counts.has_makeup_schedule += 1;
    if (hasReinf) counts.has_reinforcement += 1;
    if (hasMakeup || hasReinf) counts.needs_followup += 1;
  }

  return counts;
}

function getLastNameSortKey(fullName: string): string {
  const parts = fullName.trim().split(/\s+/);
  if (parts.length <= 1) return fullName.trim();
  const givenName = parts[parts.length - 1];
  return `${givenName} ${fullName.trim()}`;
}

export function filterAndSortReportRows(
  allRows: ReportRow[],
  filter: DailyReportFilterState,
  scoreThreshold: number,
): ReportRow[] {
  const normalizedQuery = filter.searchQuery.trim().toLowerCase();
  const parsedMin =
    filter.minScore.trim() !== '' && Number.isFinite(Number(filter.minScore))
      ? Number(filter.minScore)
      : null;
  const parsedMax =
    filter.maxScore.trim() !== '' && Number.isFinite(Number(filter.maxScore))
      ? Number(filter.maxScore)
      : null;

  const filtered = allRows.filter((row) => {
    const isPresent = row.statusCode === 'PRESENT';
    const isMakeup = row.statusCode === 'MAKEUP';
    const isAbsent = row.statusCode === 'P' || row.statusCode === 'K';
    const isAbsentNotMadeUp = isAbsent && !row.madeUpSameDay;
    const hasMakeup = Boolean(row.makeupSchedule.trim());
    const hasReinf = Boolean(row.reinforcementSchedule.trim());

    switch (filter.groupFilter) {
      case 'present_and_makeup':
        if (!isPresent && !isMakeup) return false;
        break;
      case 'present_makeup_and_unmade_absent':
        if (!isPresent && !isMakeup && !isAbsentNotMadeUp) return false;
        break;
      case 'makeup_only':
        if (!isMakeup) return false;
        break;
      case 'present_only':
        if (!isPresent) return false;
        break;
      case 'absent_not_made_up':
        if (!isAbsentNotMadeUp) return false;
        break;
      case 'absent_only':
        if (!isAbsent) return false;
        break;
      case 'has_makeup_schedule':
        if (!hasMakeup) return false;
        break;
      case 'has_reinforcement':
        if (!hasReinf) return false;
        break;
      case 'needs_followup':
        if (!hasMakeup && !hasReinf) return false;
        break;
      case 'all':
      default:
        break;
    }

    switch (filter.scoreFilter) {
      case 'below_threshold':
        if (isAbsent || row.rawScore === null || row.rawScore >= scoreThreshold) return false;
        break;
      case 'at_or_above_threshold':
        if (isAbsent || row.rawScore === null || row.rawScore < scoreThreshold) return false;
        break;
      case 'has_score':
        if (isAbsent || row.rawScore === null) return false;
        break;
      case 'no_score':
        if (isAbsent || row.rawScore !== null) return false;
        break;
      case 'custom_range':
        if (isAbsent || row.rawScore === null) return false;
        if (parsedMin !== null && row.rawScore < parsedMin) return false;
        if (parsedMax !== null && row.rawScore > parsedMax) return false;
        break;
      case 'all':
      default:
        break;
    }

    if (normalizedQuery) {
      const hay = `${row.fullName} ${row.remark} ${row.note}`.toLowerCase();
      if (!hay.includes(normalizedQuery)) return false;
    }

    return true;
  });

  const sorted = [...filtered];
  if (filter.sortMode === 'score_desc') {
    sorted.sort((a, b) => {
      const aAbsent = a.statusCode === 'P' || a.statusCode === 'K';
      const bAbsent = b.statusCode === 'P' || b.statusCode === 'K';
      const aVal = aAbsent || a.rawScore === null ? -Infinity : a.rawScore;
      const bVal = bAbsent || b.rawScore === null ? -Infinity : b.rawScore;
      if (bVal !== aVal) return bVal - aVal;
      return a.stt - b.stt;
    });
  } else if (filter.sortMode === 'score_asc') {
    sorted.sort((a, b) => {
      const aAbsent = a.statusCode === 'P' || a.statusCode === 'K';
      const bAbsent = b.statusCode === 'P' || b.statusCode === 'K';
      const aVal = aAbsent || a.rawScore === null ? Infinity : a.rawScore;
      const bVal = bAbsent || b.rawScore === null ? Infinity : b.rawScore;
      if (aVal !== bVal) return aVal - bVal;
      return a.stt - b.stt;
    });
  } else if (filter.sortMode === 'name_asc') {
    sorted.sort((a, b) =>
      getLastNameSortKey(a.fullName).localeCompare(getLastNameSortKey(b.fullName), 'vi'),
    );
  }

  return sorted.map((row, idx) => ({
    ...row,
    stt: idx + 1,
  }));
}

function sanitizeFileSegment(raw: string): string {
  return raw
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .trim()
    .replace(/[^a-zA-Z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '');
}

export function buildExportFilename(
  branchName: string,
  className: string,
  sessionDate: string,
  startTime: string,
): string {
  const safeBranch = sanitizeFileSegment(branchName) || 'Co_so';
  const safeClass = sanitizeFileSegment(className) || 'Lop';
  const datePart = formatFileDate(sessionDate);
  const timePart = formatTimeHHmm(startTime);
  return `Ket_qua_hoc_${safeBranch}_${safeClass}_${datePart}_${timePart}.xlsx`;
}
