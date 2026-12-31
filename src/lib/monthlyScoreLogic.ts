import {
  toIdKey,
  type ServerMonthlyAttendanceMark,
  type ServerMonthlyAttendanceResponse,
  type ServerMonthlyAttendanceSession,
} from './api';
import { isMonthlyAttendanceStudentInMonth } from './accountingLogic';
import type { StudentAttendance } from '../types/report';

/** Ranks from best to worst; `min` is compared with the average rounded to 1 decimal */
export const SCORE_RANKS = [
  { label: 'Giỏi', min: 8 },
  { label: 'Khá', min: 6.5 },
  { label: 'Trung bình', min: 5 },
  { label: 'Yếu', min: 3.5 },
  { label: 'Kém', min: 0 },
] as const;

/** Every this many unmade absences in a subject lower that subject by one rank */
export const ABSENCES_PER_RANK_DROP = 2;

export interface MonthlyScoreSubject {
  key: string;
  name: string;
}

export interface MonthlyClassInput {
  classId: string;
  className: string;
  subjectKey: string;
  monthly: ServerMonthlyAttendanceResponse;
  /** Registers of the taught sessions; the only place where scores are available */
  registers: Array<{ sessionId: string; students: StudentAttendance[] }>;
}

export interface MonthlySubjectResult {
  average: number | null;
  scoreCount: number;
  /** Index in SCORE_RANKS before and after the absence rule */
  baseRank: number | null;
  rank: number | null;
  unmadeDates: string[];
}

export interface MonthlyScoreRow extends MonthlySubjectResult {
  studentKey: string;
  fullName: string;
  /** Classes of this subject the student attended in the month */
  classNames: string[];
  /** Every class of the student in this grade, whatever the subject; used by the class filter */
  allClassIds: string[];
  note: string;
}

/** One table per subject */
export interface MonthlySubjectTable extends MonthlyScoreSubject {
  rows: MonthlyScoreRow[];
}

interface DatedMark {
  mark: ServerMonthlyAttendanceMark;
  session: ServerMonthlyAttendanceSession;
  classId: string;
}

export function roundAverage(scores: number[]): number | null {
  if (scores.length === 0) return null;
  const sum = scores.reduce((acc, s) => acc + s, 0);
  return Math.round((sum / scores.length + Number.EPSILON) * 10) / 10;
}

export function rankOfAverage(average: number | null): number | null {
  if (average === null) return null;
  return SCORE_RANKS.findIndex((r) => average >= r.min);
}

function shortDate(iso: string): string {
  const [, mm, dd] = iso.split('-');
  return `${dd}/${mm}`;
}

/** Reads the session id / date out of `makeupFor`, whose exact shape is not documented */
function readMakeupTarget(raw: unknown): { sessionId: string | null; date: string } {
  if (raw && typeof raw === 'object') {
    const obj = raw as Record<string, unknown>;
    return {
      sessionId: toIdKey(obj.sessionId) ?? toIdKey(obj.id),
      date: typeof obj.date === 'string' ? obj.date.slice(0, 10) : '',
    };
  }
  const key = toIdKey(raw);
  return key && /^\d{4}-\d{2}-\d{2}/.test(key)
    ? { sessionId: null, date: key.slice(0, 10) }
    : { sessionId: key, date: '' };
}

/**
 * Dates of absences (status 3 or 4) in one subject that were never made up.
 * A makeup is recognized from the absence itself (`madeUpBy`), from a makeup mark pointing to it,
 * from an extra shift attended the same day, or from a later makeup mark that points nowhere.
 */
export function findUnmadeAbsenceDates(marks: DatedMark[]): string[] {
  const isExtraShift = (m: DatedMark) => Boolean(m.session.isExtra || m.session.isCatchup);
  const byDate = (a: DatedMark, b: DatedMark) => a.session.date.localeCompare(b.session.date);

  let unmade = marks
    .filter((m) => {
      const status = Number(m.mark.status);
      return (status === 3 || status === 4) && !isExtraShift(m) && !m.mark.madeUpBy;
    })
    .sort(byDate);

  for (const m of marks) {
    if (isExtraShift(m) && Number(m.mark.status) === 1) {
      unmade = unmade.filter((a) => a.session.date !== m.session.date);
    }
  }

  const makeups = marks.filter((m) => Number(m.mark.status) === 5).sort(byDate);
  for (const m of makeups.filter((x) => x.mark.makeupFor)) {
    const target = readMakeupTarget(m.mark.makeupFor);
    unmade = unmade.filter((a) =>
      target.date
        ? a.session.date !== target.date
        : target.sessionId === null || toIdKey(a.session.id) !== target.sessionId,
    );
  }

  // Makeups already referenced by an absence must not cancel a second one
  const linkedCount = marks.filter((m) => {
    const status = Number(m.mark.status);
    return (status === 3 || status === 4) && Boolean(m.mark.madeUpBy);
  }).length;
  const pointing = makeups.filter((x) => x.mark.makeupFor).length;
  const unlinked = makeups
    .filter((x) => !x.mark.makeupFor)
    .slice(Math.max(0, linkedCount - pointing));
  for (const m of unlinked) {
    const idx = unmade.findIndex((a) => a.session.date <= m.session.date);
    if (idx >= 0) unmade = unmade.filter((_, i) => i !== idx);
  }

  return unmade.map((a) => a.session.date);
}

function buildSubjectResult(scores: number[], marks: DatedMark[]): MonthlySubjectResult {
  const average = roundAverage(scores);
  const baseRank = rankOfAverage(average);
  const unmadeDates = findUnmadeAbsenceDates(marks);
  const drop = Math.floor(unmadeDates.length / ABSENCES_PER_RANK_DROP);
  return {
    average,
    scoreCount: scores.length,
    baseRank,
    rank: baseRank === null ? null : Math.min(SCORE_RANKS.length - 1, baseRank + drop),
    unmadeDates,
  };
}

function describeDrop(r: MonthlySubjectResult): string {
  if (r.unmadeDates.length < ABSENCES_PER_RANK_DROP) return '';
  const absences = `Nghỉ ${r.unmadeDates.length} buổi chưa bù (${r.unmadeDates.map(shortDate).join(', ')})`;
  if (r.baseRank === null || r.rank === null) return `${absences}, chưa có điểm để xếp loại`;
  if (r.rank === r.baseRank) return `${absences}, đã ở hạng thấp nhất`;
  return `${absences}, hạ ${r.rank - r.baseRank} hạng từ ${SCORE_RANKS[r.baseRank].label} xuống ${SCORE_RANKS[r.rank].label}`;
}

function nameSortKey(fullName: string): string {
  // Ignore group suffixes such as "(A)" so students sort by their given name
  const words = fullName.replace(/\([^)]*\)\s*$/, '').trim().split(/\s+/);
  return `${words[words.length - 1] ?? ''} ${fullName}`;
}

/** Builds one table per subject, with one row per student of that subject */
export function buildMonthlySubjectTables(params: {
  classes: MonthlyClassInput[];
  subjects: MonthlyScoreSubject[];
  from: string;
  to: string;
}): MonthlySubjectTable[] {
  const { classes, subjects, from, to } = params;
  const students = new Map<
    string,
    {
      fullName: string;
      classes: Map<string, { name: string; subjectKey: string }>;
      marks: Map<string, DatedMark[]>;
      scores: Map<string, number[]>;
    }
  >();

  for (const cls of classes) {
    const sessionById = new Map<string, ServerMonthlyAttendanceSession>();
    for (const s of cls.monthly.sessions) {
      const key = toIdKey(s?.id);
      const date = String(s?.date ?? '').slice(0, 10);
      if (key && date >= from && date <= to) sessionById.set(key, { ...s, date });
    }

    for (const st of cls.monthly.students) {
      const studentKey = toIdKey(st?.studentId);
      const fullName = (st?.fullName || '').trim();
      if (!studentKey || !fullName) continue;
      if (!isMonthlyAttendanceStudentInMonth(st, cls.monthly.sessions, from, to)) continue;
      const entry = students.get(studentKey) ?? {
        fullName,
        classes: new Map(),
        marks: new Map(),
        scores: new Map(),
      };
      entry.classes.set(cls.classId, { name: cls.className, subjectKey: cls.subjectKey });
      const marks = entry.marks.get(cls.subjectKey) ?? [];
      const seen = new Set<string>();
      for (const mark of st.attendances ?? []) {
        const sessionKey = toIdKey(mark?.sessionId);
        const session = sessionKey ? sessionById.get(sessionKey) : undefined;
        if (!sessionKey || !session || seen.has(sessionKey)) continue;
        if (mark.status === null || mark.status === undefined) continue;
        seen.add(sessionKey);
        marks.push({ mark, session, classId: cls.classId });
      }
      entry.marks.set(cls.subjectKey, marks);
      students.set(studentKey, entry);
    }
  }

  // Scores come second: registers may list visitors from other grades, who get no row here
  for (const cls of classes) {
    for (const register of cls.registers) {
      const seen = new Set<string>();
      for (const st of register.students) {
        const studentKey = toIdKey(st?.studentId);
        const entry = studentKey ? students.get(studentKey) : undefined;
        if (!studentKey || !entry || seen.has(studentKey)) continue;
        seen.add(studentKey);
        if (st.score === null || st.score === undefined || String(st.score).trim() === '') continue;
        const score = Number(st.score);
        if (!Number.isFinite(score) || score < 0 || score > 10) continue;
        entry.scores.set(cls.subjectKey, [...(entry.scores.get(cls.subjectKey) ?? []), score]);
      }
    }
  }

  const sortedStudents = Array.from(students).sort(([, a], [, b]) =>
    nameSortKey(a.fullName).localeCompare(nameSortKey(b.fullName), 'vi', { numeric: true }),
  );

  return subjects
    .map((subject) => ({
      ...subject,
      rows: sortedStudents.flatMap(([studentKey, entry]) => {
        const marks = entry.marks.get(subject.key);
        if (!marks) return [];
        const result = buildSubjectResult(entry.scores.get(subject.key) ?? [], marks);
        return [
          {
            studentKey,
            fullName: entry.fullName,
            classNames: Array.from(entry.classes.values())
              .filter((c) => c.subjectKey === subject.key)
              .map((c) => c.name),
            allClassIds: Array.from(entry.classes.keys()),
            ...result,
            note: describeDrop(result),
          },
        ];
      }),
    }))
    .filter((table) => table.rows.length > 0);
}
