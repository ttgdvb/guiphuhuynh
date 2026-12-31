import type {
  AccountingAttendanceSnapshot,
  AccountingBranchConfig,
  AccountingLedgerRow,
  AccountingSubjectKey,
  AccountingSubjectLabels,
  AccountingSubjectSlots,
  StudentAttendanceTally,
  StudentClassJoinInfo,
  StudentStoppedInfo,
  SubjectAttendanceBreakdown,
} from '../types/accounting';
import {
  toIdKey,
  type ServerClass,
  type ServerClassEnrollment,
  type ServerClassSchedule,
  type ServerExcludedSession,
  type ServerId,
  type ServerMonthlyAttendanceResponse,
  type ServerMonthlyAttendanceSession,
  type ServerMonthlyAttendanceStudent,
  type ServerStudentRecord,
  type ServerSubject,
  type ServerTuitionSettings,
} from './api';
import { getTodayVietnamDate } from './reportLogic';

export const ACCOUNTING_SUBJECTS: ReadonlyArray<{
  key: AccountingSubjectKey;
  label: string;
}> = [
  { key: 'math', label: 'Toán' },
  { key: 'chemistry', label: 'Hoá học' },
  { key: 'physics', label: 'Vật Lý' },
  { key: 'english', label: 'Tiếng Anh' },
];

export const SLOT_KEYS: readonly AccountingSubjectKey[] = [
  'math',
  'chemistry',
  'physics',
  'english',
];

export const DEFAULT_GRADE_OPTIONS = [
  '12',
  '11',
  '10',
  '9',
  '8',
  '7',
  '6',
  '5',
  '4',
  '3',
  '2',
  '1',
];

export function createDefaultSubjectSlots(): AccountingSubjectSlots {
  return {
    math: { key: 'math', label: 'Toán', subjectId: '' },
    chemistry: { key: 'chemistry', label: 'Hoá học', subjectId: '' },
    physics: { key: 'physics', label: 'Vật Lý', subjectId: '' },
    english: { key: 'english', label: 'Tiếng Anh', subjectId: '' },
  };
}

export function extractSubjectLabels(slots: AccountingSubjectSlots): AccountingSubjectLabels {
  return {
    math: slots.math.label.trim() || 'Toán',
    chemistry: slots.chemistry.label.trim() || 'Hoá học',
    physics: slots.physics.label.trim() || 'Vật Lý',
    english: slots.english.label.trim() || 'Tiếng Anh',
  };
}

export function getCurrentYearMonthVietnam(): string {
  return getTodayVietnamDate().slice(0, 7);
}

export function getPreviousYearMonth(yearMonth: string): string {
  const match = /^(\d{4})-(\d{2})$/.exec(yearMonth);
  if (!match) return yearMonth;
  const year = Number(match[1]);
  const month = Number(match[2]);
  const prev = new Date(Date.UTC(year, month - 2, 1));
  const yy = prev.getUTCFullYear();
  const mm = String(prev.getUTCMonth() + 1).padStart(2, '0');
  return `${yy}-${mm}`;
}

export function formatMonthHeading(yearMonth: string): string {
  const match = /^(\d{4})-(\d{2})$/.exec(yearMonth);
  if (!match) return yearMonth;
  return `Tháng ${Number(match[2])} - ${match[1]}`;
}

export function getMonthDateBounds(yearMonth: string): { from: string; to: string; daysInMonth: number } {
  const match = /^(\d{4})-(\d{2})$/.exec(yearMonth);
  if (!match) {
    const fallback = getCurrentYearMonthVietnam();
    return getMonthDateBounds(fallback);
  }
  const year = Number(match[1]);
  const month = Number(match[2]);
  const lastDay = new Date(Date.UTC(year, month, 0)).getUTCDate();
  const mm = String(month).padStart(2, '0');
  const dd = String(lastDay).padStart(2, '0');
  return {
    from: `${year}-${mm}-01`,
    to: `${year}-${mm}-${dd}`,
    daysInMonth: lastDay,
  };
}

export function normalizeVietnamese(raw: string): string {
  return raw
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/\s+/g, ' ')
    .trim();
}

function canonicalSubjectToken(raw: string): string {
  const n = normalizeVietnamese(raw);
  if (!n) return '';
  if (n.includes('toan') || n.includes('math')) return 'toan';
  if (n.includes('hoa') || n.includes('chem')) return 'hoa';
  if (n.includes('vat ly') || n.includes('vat li') || n.includes('phys') || /\bly\b/.test(n)) {
    return 'vat_ly';
  }
  if (n.includes('tieng anh') || n.includes('anh') || n.includes('english') || /\beng\b/.test(n)) {
    return 'tieng_anh';
  }
  if (n.includes('ngu van') || n === 'van' || /\bvan\b/.test(n) || n.includes('lit')) return 'ngu_van';
  if (n.includes('khoa hoc tu nhien') || n.includes('khtn')) return 'khtn';
  if (n.includes('tieng viet') || n === 'tv') return 'tieng_viet';
  if (n.includes('sinh') || n.includes('bio')) return 'sinh_hoc';
  if (n.includes('lich su') || n === 'su' || /\bsu\b/.test(n) || n.includes('hist')) return 'lich_su';
  if (n.includes('dia ly') || n.includes('dia li') || n === 'dia' || /\bdia\b/.test(n) || n.includes('geo')) {
    return 'dia_ly';
  }
  if (n.includes('tin hoc') || n === 'tin' || n.includes('it') || n.includes('comp')) return 'tin_hoc';
  if (n.includes('gdcd') || n.includes('giao duc cong dan') || n.includes('ktpl')) return 'gdcd';
  if (n.includes('khoa hoc xa hoi') || n.includes('khxh')) return 'khxh';
  if (
    n.includes('ky nang song') ||
    n.includes('ki nang song') ||
    n.includes('ky nang') ||
    n.includes('ki nang') ||
    /\bkns\b/.test(n) ||
    n.includes('life skill')
  ) {
    return 'ky_nang_song';
  }
  return n;
}

/**
 * Maps a Việt Bắc subject object (name / code) to one of the 4 canonical default columns if it matches Toán/Hóa/Lý/Anh.
 */
export function resolveAccountingSubjectKey(
  subjectName?: string | null,
  subjectCode?: string | null,
): AccountingSubjectKey | null {
  const hay = `${normalizeVietnamese(subjectName || '')} ${normalizeVietnamese(subjectCode || '')}`.trim();
  if (!hay) return null;

  if (hay.includes('toan') || hay.includes('math')) return 'math';
  if (hay.includes('hoa') || hay.includes('chem')) return 'chemistry';
  if (hay.includes('vat ly') || hay.includes('vat li') || hay.includes('phys') || /\bly\b/.test(hay)) {
    return 'physics';
  }
  if (hay.includes('tieng anh') || hay.includes('anh') || hay.includes('english') || /\beng\b/.test(hay)) {
    return 'english';
  }
  return null;
}

/**
 * Checks whether a subject name/code represents Kỹ năng sống (KNS).
 */
export function isLifeSkillsSubject(
  subjectName?: string | null,
  subjectCode?: string | null,
): boolean {
  const hay = `${normalizeVietnamese(subjectName || '')} ${normalizeVietnamese(subjectCode || '')}`.trim();
  if (!hay) return false;
  return (
    hay.includes('ky nang song') ||
    hay.includes('ki nang song') ||
    hay.includes('ky nang') ||
    hay.includes('ki nang') ||
    /\bkns\b/.test(hay) ||
    hay.includes('life skill')
  );
}

/**
 * Checks whether a Việt Bắc class is configured as a Math (Toán) class using its subject catalog entry first.
 */
export function isMathServerClass(
  cls: Pick<ServerClass, 'subjectId' | 'subjectName' | 'subjectCode' | 'name'>,
  subjectsById?: Map<string, ServerSubject>,
): boolean {
  const idKey = toIdKey(cls.subjectId);
  const catalog = idKey && subjectsById ? subjectsById.get(idKey) : undefined;
  const effName = (catalog?.name || cls.subjectName || '').trim();
  const effCode = (catalog?.code || cls.subjectCode || '').trim();
  if (effName || effCode) {
    return resolveAccountingSubjectKey(effName, effCode) === 'math';
  }
  return resolveAccountingSubjectKey(cls.name) === 'math';
}

/**
 * Checks whether a Việt Bắc class is a Kỹ năng sống (KNS) class.
 */
export function isLifeSkillsServerClass(
  cls: Pick<ServerClass, 'subjectId' | 'subjectName' | 'subjectCode' | 'name'>,
  subjectsById?: Map<string, ServerSubject>,
): boolean {
  const idKey = toIdKey(cls.subjectId);
  const catalog = idKey && subjectsById ? subjectsById.get(idKey) : undefined;
  const effName = (catalog?.name || cls.subjectName || '').trim();
  const effCode = (catalog?.code || cls.subjectCode || '').trim();
  if (effName || effCode) {
    return isLifeSkillsSubject(effName, effCode);
  }
  return isLifeSkillsSubject(cls.name);
}

/**
 * Root anchor classes for Accounting: Toán OR Kỹ năng sống.
 * Students in a root class have all their other subjects merged into that root class's table.
 * Other classes only appear as separate lists for students NOT enrolled in Toán or Kỹ năng sống.
 */
export function isRootAccountingClass(
  cls: Pick<ServerClass, 'subjectId' | 'subjectName' | 'subjectCode' | 'name'>,
  subjectsById?: Map<string, ServerSubject>,
): boolean {
  return isMathServerClass(cls, subjectsById) || isLifeSkillsServerClass(cls, subjectsById);
}

/** Catch-up class ("lớp đuổi"): flagged by the server, or named so */
export function isCatchupServerClass(cls: Pick<ServerClass, 'type' | 'name'>): boolean {
  return (
    String(cls.type ?? '').toUpperCase() === 'CATCHUP' ||
    cls.name.normalize('NFC').toLowerCase().includes('đuổi')
  );
}

/** One class a student was in during the month, as seen when choosing where to bill the student */
export interface TuitionClassStay {
  classId: string;
  className: string;
  gradeLevel: string;
  isRoot: boolean;
  isMath: boolean;
  isCatchup: boolean;
  /** Still in the class at the end of the month */
  isCurrent: boolean;
  startsOn: string;
}

export function buildTuitionClassStay(
  cls: ServerClass,
  subjectsById: Map<string, ServerSubject>,
  stay: { isCurrent: boolean; startsOn?: string | null },
): TuitionClassStay {
  return {
    classId: toIdKey(cls.id) || '',
    className: cls.name,
    gradeLevel: normalizeGradeLevel(cls.gradeLevel),
    isRoot: isRootAccountingClass(cls, subjectsById),
    isMath: isMathServerClass(cls, subjectsById),
    isCatchup: isCatchupServerClass(cls),
    isCurrent: stay.isCurrent,
    startsOn: stay.startsOn || '',
  };
}

/**
 * Picks the ONE class a student is billed in, so no student is ever in two ledger lists.
 * Toán/KNS classes come first (other subjects are merged into them), then the catch-up class
 * wins over the main class, then the student's own grade, the current class and the latest one.
 */
export function pickTuitionHomeStay(
  stays: TuitionClassStay[],
  studentGrade?: string | null,
): TuitionClassStay | null {
  const flag = (a: boolean, b: boolean) => Number(b) - Number(a);
  const sorted = [...stays].sort(
    (a, b) =>
      flag(a.isRoot, b.isRoot) ||
      flag(a.isCatchup, b.isCatchup) ||
      (studentGrade
        ? flag(a.gradeLevel === studentGrade, b.gradeLevel === studentGrade)
        : 0) ||
      flag(a.isMath, b.isMath) ||
      flag(a.isCurrent, b.isCurrent) ||
      b.startsOn.localeCompare(a.startsOn) ||
      a.className.localeCompare(b.className, 'vi', { numeric: true }) ||
      a.classId.localeCompare(b.classId),
  );
  return sorted[0] ?? null;
}

/** Stays of a student's history that overlap the month */
export function listStaysInMonth(
  joins: StudentClassJoinInfo[] | null | undefined,
  monthFrom: string,
  monthTo: string,
): StudentClassJoinInfo[] {
  return (joins ?? []).filter((j) => {
    if (!j.classId || j.startsOn > monthTo) return false;
    if (!j.endedOn) return true;
    const lastDay = resolveClassExitEffectiveEndDate({ endedOn: j.endedOn, reason: j.endReason });
    return lastDay >= monthFrom && lastDay >= j.startsOn;
  });
}

/**
 * Decides, for each student, whether they belong to the ledger of `targetGrade`.
 * A student with classes in several grades belongs only to the grade of their home class.
 * Classes a student merely attended (no enrollment) never move them to another grade.
 */
export function resolveTuitionPlacements(params: {
  studentIds: Iterable<string>;
  /** Classes of the target grade per student; `isMember` is false for attendance without enrollment */
  gradeStays: Map<string, Array<{ stay: TuitionClassStay; isMember: boolean }>>;
  otherGradeResults: Array<{ cls: ServerClass; data: ServerMonthlyAttendanceResponse }>;
  classById: Map<string, ServerClass>;
  subjectsById: Map<string, ServerSubject>;
  historyByStudent: Record<string, { allJoins: StudentClassJoinInfo[] }>;
  gradeByStudent: Map<string, string>;
  targetGrade: string;
  monthFrom: string;
  monthTo: string;
}): {
  awayById: Map<string, TuitionClassStay>;
  otherGradeClassIdsByStudent: Map<string, Set<string>>;
} {
  const { subjectsById, targetGrade, monthFrom, monthTo } = params;
  const attendedElsewhere = new Map<string, Array<{ stay: TuitionClassStay; isMember: boolean }>>();
  for (const { cls, data } of params.otherGradeResults) {
    for (const st of data.students) {
      const studentKey = toIdKey(st?.studentId);
      if (!studentKey || !isMonthlyAttendanceStudentInMonth(st, data.sessions, monthFrom, monthTo)) {
        continue;
      }
      const joinIso = parseJoinDateToIso(st.classJoin?.startsOn);
      const list = attendedElsewhere.get(studentKey) ?? [];
      list.push({
        stay: buildTuitionClassStay(cls, subjectsById, {
          isCurrent: Boolean(joinIso) && !st.classExit?.endedOn,
          startsOn: joinIso,
        }),
        isMember: Boolean(joinIso),
      });
      attendedElsewhere.set(studentKey, list);
    }
  }

  const awayById = new Map<string, TuitionClassStay>();
  const otherGradeClassIdsByStudent = new Map<string, Set<string>>();
  for (const studentKey of params.studentIds) {
    const all = [
      ...(params.gradeStays.get(studentKey) ?? []),
      ...(attendedElsewhere.get(studentKey) ?? []),
    ];
    const joins = params.historyByStudent[studentKey]?.allJoins;
    for (const join of listStaysInMonth(joins, monthFrom, monthTo)) {
      const cls = params.classById.get(join.classId!);
      if (!cls) continue;
      all.push({
        stay: buildTuitionClassStay(cls, subjectsById, {
          isCurrent: !join.endedOn || join.endedOn > monthTo,
          startsOn: join.startsOn,
        }),
        isMember: true,
      });
    }

    const elsewhere = new Set(
      all.filter((s) => s.stay.gradeLevel !== targetGrade).map((s) => s.stay.classId),
    );
    if (elsewhere.size === 0) continue;

    const graded = all.filter((s) => s.stay.gradeLevel);
    const members = graded.filter((s) => s.isMember);
    const home = pickTuitionHomeStay(
      (members.length > 0 ? members : graded).map((s) => s.stay),
      params.gradeByStudent.get(studentKey),
    );
    if (home && home.gradeLevel !== targetGrade) awayById.set(studentKey, home);
    else otherGradeClassIdsByStudent.set(studentKey, elsewhere);
  }
  return { awayById, otherGradeClassIdsByStudent };
}

export interface ParallelClass {
  classId: string;
  className: string;
  isCatchup: boolean;
  /** Attended without being enrolled */
  isGuest: boolean;
}

/**
 * Lists the classes of one subject a student studied in AT THE SAME TIME during the month.
 * Moving from one class to another is not parallel study, so such a pair is left out.
 */
export function listParallelClasses(params: {
  joins: StudentClassJoinInfo[] | null | undefined;
  /** Classes whose roster or attendance register lists the student this month */
  seenIn: Array<{ cls: ServerClass; isCurrent: boolean }>;
  classById: Map<string, ServerClass>;
  monthFrom: string;
  monthTo: string;
}): ParallelClass[] {
  const { monthFrom, monthTo } = params;
  const OPEN_END = '9999-12-31';
  type Stay = ParallelClass & { subject: string; start: string; end: string };
  const toStay = (cls: ServerClass, start: string, end: string, isGuest: boolean): Stay => ({
    classId: toIdKey(cls.id) || '',
    className: cls.name,
    isCatchup: isCatchupServerClass(cls),
    isGuest,
    subject: toIdKey(cls.subjectId) || normalizeNameKey(cls.subjectName || ''),
    start,
    end,
  });

  const joins = listStaysInMonth(params.joins, monthFrom, monthTo);
  const stays = joins.map((join) =>
    toStay(
      params.classById.get(join.classId!) ?? {
        id: join.classId!,
        name: join.className || join.classId!,
        subjectId: join.subjectId,
        subjectName: join.subjectName,
      },
      join.startsOn,
      join.endedOn || OPEN_END,
      false,
    ),
  );
  const enrolledIds = new Set(stays.map((s) => s.classId));
  for (const { cls, isCurrent } of params.seenIn) {
    if (enrolledIds.has(toIdKey(cls.id) || '')) continue;
    // Without the enrollment history a past class cannot be told apart from a class change
    if (!isCurrent && joins.length === 0) continue;
    stays.push(toStay(cls, '', OPEN_END, !isCurrent));
  }

  const result = new Map<string, ParallelClass>();
  for (const a of stays) {
    const isParallel = stays.some((b) => {
      if (b.classId === a.classId || !a.subject || b.subject !== a.subject) return false;
      const start = a.start > b.start ? a.start : b.start;
      const end = a.end < b.end ? a.end : b.end;
      return start < end && start <= monthTo && end > monthFrom;
    });
    if (isParallel && !result.has(a.classId)) {
      result.set(a.classId, {
        classId: a.classId,
        className: a.className,
        isCatchup: a.isCatchup,
        isGuest: a.isGuest,
      });
    }
  }
  return Array.from(result.values()).sort(
    (a, b) =>
      Number(a.isCatchup) - Number(b.isCatchup) ||
      Number(a.isGuest) - Number(b.isGuest) ||
      a.className.localeCompare(b.className, 'vi', { numeric: true }),
  );
}

/** Short tag shown next to a parallel class name, empty for an ordinary main class */
export function getParallelClassTag(cls: ParallelClass): string {
  return [
    cls.isCatchup && !cls.className.normalize('NFC').toLowerCase().includes('đuổi') ? 'đuổi' : '',
    cls.isGuest ? 'học ghé' : '',
  ]
    .filter(Boolean)
    .join(', ');
}

export function formatParallelClasses(classes: ParallelClass[]): string {
  return classes
    .map((cls) => {
      const tag = getParallelClassTag(cls);
      return tag ? `${cls.className} (${tag})` : cls.className;
    })
    .join(' + ');
}

export function formatAccountingListHeading(
  gradeLevel: string,
  classFilterLabel?: string | null,
): string {
  const custom = (classFilterLabel || '').trim();
  if (!custom) {
    return `DANH SÁCH HỌC SINH LỚP ${gradeLevel.toUpperCase()}`;
  }
  const norm = normalizeVietnamese(custom);
  if (norm.startsWith('lop ') || norm.startsWith('khoi ')) {
    return `DANH SÁCH HỌC SINH ${custom.toUpperCase()}`;
  }
  return `DANH SÁCH HỌC SINH LỚP ${custom.toUpperCase()}`;
}

export function normalizeGradeLevel(raw: unknown): string {
  if (raw === null || raw === undefined) return '';
  const text = String(raw).trim();
  if (!text) return '';
  const match = /(?:^|[^\d])(1[0-2]|[1-9])(?=$|[^\d])/.exec(text);
  if (match) return match[1];
  return text;
}

export function buildSubjectKeyById(subjects: ServerSubject[]): Map<string, AccountingSubjectKey> {
  const map = new Map<string, AccountingSubjectKey>();
  for (const subject of subjects) {
    const idKey = toIdKey(subject?.id);
    const key = resolveAccountingSubjectKey(subject?.name, subject?.code);
    if (idKey && key) {
      map.set(idKey, key);
    }
  }
  return map;
}

export interface DetectedGradeSubject {
  subjectId: string;
  name: string;
  code: string;
  weight: number;
}

/**
 * Auto-maps all actual subjects taught in a grade into the 4 accounting columns,
 * automatically renaming unused default slots (e.g., Hoá học -> Ngữ Văn or KHTN)
 * so students studying subjects outside Toán/Hóa/Lý/Anh get accurate columns and counts.
 */
export function autoResolveGradeSubjectSlots(params: {
  gradeClasses: ServerClass[];
  subjects: ServerSubject[];
  extraSubjects?: Array<{ subjectId?: ServerId | null; subjectName?: string | null; weight?: number }>;
  existingSlots?: AccountingSubjectSlots | null;
  hasSavedLayout?: boolean;
}): {
  slots: AccountingSubjectSlots;
  detectedSubjects: DetectedGradeSubject[];
  overflowSubjects: string[];
} {
  const subjectsById = new Map<string, ServerSubject>();
  for (const s of params.subjects) {
    const idKey = toIdKey(s?.id);
    if (idKey) subjectsById.set(idKey, s);
  }

  // Deduplicate detected subjects in this grade by subjectId (or canonical token if no ID)
  const detectedMap = new Map<string, DetectedGradeSubject>();

  const registerSubject = (
    rawId: ServerId | null | undefined,
    rawName: string | null | undefined,
    rawCode: string | null | undefined,
    weightAdd: number,
  ) => {
    const idKey = toIdKey(rawId) ?? '';
    const catalog = idKey ? subjectsById.get(idKey) : undefined;
    const name = (catalog?.name || rawName || '').trim();
    const code = (catalog?.code || rawCode || '').trim();
    if (!idKey && !name) return;

    const dedupeKey = idKey ? `id:${idKey}` : `tok:${canonicalSubjectToken(name || code)}`;
    const prev = detectedMap.get(dedupeKey);
    if (prev) {
      prev.weight += weightAdd;
      if (!prev.name && name) prev.name = name;
      if (!prev.code && code) prev.code = code;
      if (!prev.subjectId && idKey) prev.subjectId = idKey;
    } else {
      detectedMap.set(dedupeKey, {
        subjectId: idKey,
        name: name || code || `Môn ${idKey}`,
        code,
        weight: weightAdd,
      });
    }
  };

  for (const cls of params.gradeClasses) {
    const studentWeight = Math.max(1, Number(cls.assignedStudentCount ?? 0) || 1);
    registerSubject(cls.subjectId, cls.subjectName, cls.subjectCode, studentWeight);
  }

  if (params.extraSubjects) {
    for (const extra of params.extraSubjects) {
      registerSubject(extra.subjectId, extra.subjectName, null, extra.weight ?? 1);
    }
  }

  const detectedSubjects = Array.from(detectedMap.values()).sort(
    (a, b) => b.weight - a.weight || a.name.localeCompare(b.name, 'vi'),
  );

  const defaults = createDefaultSubjectSlots();
  const result: AccountingSubjectSlots = params.existingSlots
    ? {
        math: { ...params.existingSlots.math },
        chemistry: { ...params.existingSlots.chemistry },
        physics: { ...params.existingSlots.physics },
        english: { ...params.existingSlots.english },
      }
    : createDefaultSubjectSlots();

  if (detectedSubjects.length === 0) {
    return { slots: result, detectedSubjects: [], overflowSubjects: [] };
  }

  // Track which slots are locked to an actively matched subject in this grade
  const claimedSlots = new Set<AccountingSubjectKey>();
  const matchedDetected = new Set<DetectedGradeSubject>();

  const matchesSlot = (subj: DetectedGradeSubject, slot: AccountingSubjectSlots[AccountingSubjectKey]): boolean => {
    if (slot.subjectId && subj.subjectId && slot.subjectId === subj.subjectId) return true;
    const slotTok = canonicalSubjectToken(slot.label);
    const subjTok = canonicalSubjectToken(subj.name || subj.code);
    return Boolean(slotTok && subjTok && slotTok === subjTok);
  };

  // Pass 1: If user has a saved custom layout, preserve slots that match detected subjects
  if (params.hasSavedLayout && params.existingSlots) {
    for (const slotKey of SLOT_KEYS) {
      const slot = result[slotKey];
      const found = detectedSubjects.find((d) => !matchedDetected.has(d) && matchesSlot(d, slot));
      if (found) {
        result[slotKey] = {
          key: slotKey,
          label: slot.label.trim() || found.name,
          subjectId: slot.subjectId || found.subjectId,
        };
        claimedSlots.add(slotKey);
        matchedDetected.add(found);
      } else if (slot.subjectId) {
        // Keep explicitly chosen server subjectId even if 0 classes right now
        claimedSlots.add(slotKey);
      }
    }
  } else {
    // Reset to clean defaults before auto-assigning when no saved layout exists
    for (const slotKey of SLOT_KEYS) {
      result[slotKey] = { ...defaults[slotKey] };
    }
  }

  // Pass 2: Place canonical default subjects (Toán, Hoá học, Vật Lý, Tiếng Anh) into their natural slots if unclaimed
  for (const subj of detectedSubjects) {
    if (matchedDetected.has(subj)) continue;
    const canonicalKey = resolveAccountingSubjectKey(subj.name, subj.code);
    if (canonicalKey && !claimedSlots.has(canonicalKey)) {
      result[canonicalKey] = {
        key: canonicalKey,
        label: subj.name || defaults[canonicalKey].label,
        subjectId: subj.subjectId,
      };
      claimedSlots.add(canonicalKey);
      matchedDetected.add(subj);
    }
  }

  // Pass 3: Place ALL remaining subjects (e.g., Ngữ Văn, KHTN, Sinh học, Tiếng Việt, Lịch sử...)
  // into any unclaimed slot AND rename that slot's header to the real subject's name!
  const overflowSubjects: string[] = [];
  for (const subj of detectedSubjects) {
    if (matchedDetected.has(subj)) continue;
    const freeSlotKey = SLOT_KEYS.find((k) => !claimedSlots.has(k));
    if (freeSlotKey) {
      result[freeSlotKey] = {
        key: freeSlotKey,
        label: subj.name,
        subjectId: subj.subjectId,
      };
      claimedSlots.add(freeSlotKey);
      matchedDetected.add(subj);
    } else {
      overflowSubjects.push(subj.name);
    }
  }

  return { slots: result, detectedSubjects, overflowSubjects };
}

/**
 * Resolves a class, notice line, or debt item to one of the 4 dynamic subject columns.
 */
export function resolveSubjectToSlot(
  input: {
    subjectId?: ServerId | null;
    subjectName?: string | null;
    subjectCode?: string | null;
    className?: string | null;
  },
  slots: AccountingSubjectSlots,
  subjectsById?: Map<string, ServerSubject>,
  options?: { fallbackToPrimarySlot?: boolean },
): AccountingSubjectKey | null {
  const idKey = toIdKey(input.subjectId) ?? '';
  const catalog = idKey && subjectsById ? subjectsById.get(idKey) : undefined;
  const effName = (catalog?.name || input.subjectName || '').trim();
  const effCode = (catalog?.code || input.subjectCode || '').trim();

  // 1. Exact subjectId match against configured slots
  if (idKey) {
    for (const slotKey of SLOT_KEYS) {
      if (slots[slotKey].subjectId && slots[slotKey].subjectId === idKey) {
        return slotKey;
      }
    }
  }

  // 2. Normalized subject token match against configured slot labels
  const subjTok = canonicalSubjectToken(effName || effCode);
  if (subjTok) {
    for (const slotKey of SLOT_KEYS) {
      const slotTok = canonicalSubjectToken(slots[slotKey].label);
      if (slotTok && slotTok === subjTok) {
        return slotKey;
      }
    }
    // Also check normalized substring match for custom renamed columns (e.g. "Văn" vs "Ngữ văn")
    const subjNorm = normalizeVietnamese(effName || effCode);
    for (const slotKey of SLOT_KEYS) {
      const slotNorm = normalizeVietnamese(slots[slotKey].label);
      if (slotNorm && subjNorm && (slotNorm === subjNorm || subjNorm.includes(slotNorm) || slotNorm.includes(subjNorm))) {
        return slotKey;
      }
    }
  }

  // 3. Canonical default fallback ONLY if that default slot hasn't been reassigned to another subject
  const canonical = resolveAccountingSubjectKey(effName, effCode);
  if (canonical) {
    const slot = slots[canonical];
    const defaults = createDefaultSubjectSlots();
    const slotTok = canonicalSubjectToken(slot.label);
    const defaultTok = canonicalSubjectToken(defaults[canonical].label);
    if (!slot.subjectId && slotTok === defaultTok) {
      return canonical;
    }
  }

  // 4. Elementary / subjectless classes (e.g. grades 1-5 without explicit subjectId/subjectName)
  if (!idKey && !effName && !effCode) {
    const inferredFromClass = resolveAccountingSubjectKey(input.className);
    if (inferredFromClass) {
      return inferredFromClass;
    }
    if (options?.fallbackToPrimarySlot) {
      return 'math';
    }
  }

  return null;
}

/**
 * Converts a monetary amount from Việt Bắc server (usually VND, e.g., 100000) to nghìn đồng (100).
 * Values <= 5000 are assumed to already be in nghìn đồng.
 */
export function toThousandVnd(rawAmount: number | null | undefined): number {
  if (typeof rawAmount !== 'number' || !Number.isFinite(rawAmount) || rawAmount === 0) return 0;
  const abs = Math.abs(rawAmount);
  if (abs >= 5000) {
    return Math.round(rawAmount / 1000);
  }
  return Math.round(rawAmount * 10) / 10;
}

export function extractServerUnitPriceThousand(settings: ServerTuitionSettings | null): number | null {
  if (!settings) return null;
  const candidates: Array<number | null | undefined> = [
    settings.currentRate?.pricePerSession,
    settings.currentRate?.unitPrice,
    settings.currentRate?.rate,
    settings.pricePerSession,
    settings.unitPrice,
  ];
  if (Array.isArray(settings.rates) && settings.rates.length > 0) {
    const sorted = [...settings.rates].sort((a, b) =>
      (b.effectiveFrom || '').localeCompare(a.effectiveFrom || ''),
    );
    for (const r of sorted) {
      candidates.push(r.pricePerSession, r.unitPrice, r.rate);
    }
  }
  for (const c of candidates) {
    if (typeof c === 'number' && Number.isFinite(c) && c > 0) {
      return toThousandVnd(c);
    }
  }
  return null;
}

function toIsoDatePrefix(raw: string | null | undefined): string {
  if (!raw) return '';
  const m = /^(\d{4}-\d{2}-\d{2})/.exec(String(raw).trim());
  return m ? m[1] : '';
}

/**
 * Normalizes a join date string (ISO YYYY-MM-DD / timestamp or Vietnamese dd/mm/yyyy)
 * into a sortable ISO date string `YYYY-MM-DD`, or `''` if unparseable.
 */
export function parseJoinDateToIso(raw: string | null | undefined): string {
  if (!raw) return '';
  const trimmed = String(raw).trim();
  if (!trimmed) return '';
  const isoMatch = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(trimmed);
  if (isoMatch) {
    const yyyy = isoMatch[1];
    const mm = isoMatch[2].padStart(2, '0');
    const dd = isoMatch[3].padStart(2, '0');
    return `${yyyy}-${mm}-${dd}`;
  }
  const vnMatch = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2,4})$/.exec(trimmed);
  if (vnMatch) {
    const dd = vnMatch[1].padStart(2, '0');
    const mm = vnMatch[2].padStart(2, '0');
    const yearRaw = vnMatch[3];
    const yyyy = yearRaw.length === 2 ? `20${yearRaw}` : yearRaw.padStart(4, '0');
    return `${yyyy}-${mm}-${dd}`;
  }
  return '';
}

/**
 * Formats an ISO or display join date string into compact Vietnamese `dd/mm/yyyy`.
 */
export function formatJoinDateDisplay(raw: string | null | undefined): string {
  if (!raw) return '';
  const trimmed = String(raw).trim();
  if (!trimmed) return '';
  const iso = parseJoinDateToIso(trimmed);
  if (iso) {
    const [yyyy, mm, dd] = iso.split('-');
    return `${dd}/${mm}/${yyyy}`;
  }
  return trimmed.slice(0, 32);
}

/**
 * Returns true if the student's join date falls within the given `YYYY-MM` accounting month.
 */
export function isJoinedInYearMonth(
  raw: string | null | undefined,
  yearMonth: string,
): boolean {
  const iso = parseJoinDateToIso(raw);
  return Boolean(iso && yearMonth && iso.startsWith(yearMonth));
}

export function pickEarlierIsoDate(
  a: string | null | undefined,
  b: string | null | undefined,
): string {
  const isoA = parseJoinDateToIso(a);
  const isoB = parseJoinDateToIso(b);
  if (!isoA) return isoB;
  if (!isoB) return isoA;
  return isoA <= isoB ? isoA : isoB;
}

export function pickLaterIsoDate(
  a: string | null | undefined,
  b: string | null | undefined,
): string {
  const isoA = parseJoinDateToIso(a);
  const isoB = parseJoinDateToIso(b);
  if (!isoA) return isoB;
  if (!isoB) return isoA;
  return isoA >= isoB ? isoA : isoB;
}

function shiftIsoDate(isoDate: string, days: number): string {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(isoDate);
  if (!m) return isoDate;
  const d = new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]) + days));
  const yy = d.getUTCFullYear();
  const mm = String(d.getUTCMonth() + 1).padStart(2, '0');
  const dd = String(d.getUTCDate()).padStart(2, '0');
  return `${yy}-${mm}-${dd}`;
}

function subtractOneDayIso(isoDate: string): string {
  return shiftIsoDate(isoDate, -1);
}

/**
 * Matches Việt Bắc's AdminAttendancePage exit semantics:
 * - TRANSFER: last billable/active day in the old class is `endedOn`
 * - Other exits (withdrawn/stopped): last active day is `endedOn - 1 day`
 */
export function resolveClassExitEffectiveEndDate(
  classExit?: { endedOn?: string | null; reason?: string | null } | null,
): string {
  const endedOn = toIsoDatePrefix(classExit?.endedOn);
  if (!endedOn) return '';
  if (String(classExit?.reason ?? '').toUpperCase() === 'TRANSFER') {
    return endedOn;
  }
  return subtractOneDayIso(endedOn);
}

/**
 * Returns info only when the student's own profile says they stopped studying at the center.
 * Leaving or changing a single class never counts as stopping.
 */
export function extractStudentStoppedInfo(
  student: ServerStudentRecord | null | undefined,
): StudentStoppedInfo | null {
  if (String(student?.status ?? '').trim().toLowerCase() !== 'stopped') return null;
  const latest = (items: Array<{ endedOn?: string | null }> | null | undefined) =>
    (items ?? []).reduce((acc, it) => pickLaterIsoDate(acc, it?.endedOn), '');
  return { endedOn: latest(student?.studyPeriods) || latest(student?.enrollments) };
}

export function formatStoppedBadge(info?: StudentStoppedInfo | null): string {
  if (!info) return '';
  return info.endedOn
    ? `Đã nghỉ hẳn ${formatJoinDateDisplay(info.endedOn).slice(0, 5)}`
    : 'Đã nghỉ hẳn';
}

function diffIsoDays(earlierIso: string, laterIso: string): number | null {
  const mA = /^(\d{4})-(\d{2})-(\d{2})$/.exec(earlierIso);
  const mB = /^(\d{4})-(\d{2})-(\d{2})$/.exec(laterIso);
  if (!mA || !mB) return null;
  const msA = Date.UTC(Number(mA[1]), Number(mA[2]) - 1, Number(mA[3]));
  const msB = Date.UTC(Number(mB[1]), Number(mB[2]) - 1, Number(mB[3]));
  return Math.round((msB - msA) / 86_400_000);
}

/**
 * Extracts a student's TRUE admission date ("Ngày nhập học" / "Ngày bắt đầu học")
 * from Việt Bắc's student record — strictly distinct from per-class `startsOn` / transfer dates.
 *
 * Priority:
 * 1) `student.firstStartedOn` (official "Ngày bắt đầu học" in Việt Bắc student profile)
 * 2) Earliest `studyPeriods[].startedOn` ("Các đợt học tại cơ sở")
 * 3) When `isFullDetail === true`, earliest non-CANCELLED enrollment `startsOn` across full history
 * 4) Explicit student-level admission fields (`joinedOn`, `joinDate`, `enrolledOn`, `enrolledAt`)
 */
export function extractStudentAdmissionDateIso(
  student: ServerStudentRecord | null | undefined,
  options?: { isFullDetail?: boolean },
): string {
  if (!student) return '';

  const firstStarted = parseJoinDateToIso(student.firstStartedOn);
  if (firstStarted) return firstStarted;

  if (Array.isArray(student.studyPeriods) && student.studyPeriods.length > 0) {
    let earliestPeriod = '';
    for (const p of student.studyPeriods) {
      const iso = parseJoinDateToIso(p?.startedOn);
      if (iso) {
        earliestPeriod = pickEarlierIsoDate(earliestPeriod, iso);
      }
    }
    if (earliestPeriod) return earliestPeriod;
  }

  if (options?.isFullDetail && Array.isArray(student.enrollments) && student.enrollments.length > 0) {
    let earliestEnr = '';
    for (const enr of student.enrollments) {
      if (!enr) continue;
      if (String(enr.endReason ?? '').toUpperCase() === 'CANCELLED') continue;
      const iso = parseJoinDateToIso(enr.startsOn);
      if (iso) {
        earliestEnr = pickEarlierIsoDate(earliestEnr, iso);
      }
    }
    if (earliestEnr) return earliestEnr;
  }

  for (const raw of [student.joinedOn, student.joinDate, student.enrolledOn, student.enrolledAt]) {
    const iso = parseJoinDateToIso(raw);
    if (iso) return iso;
  }

  return '';
}

/**
 * Extracts per-class join / class-transfer metadata from a student's full enrollment history
 * (`GET /api/students/:id`). Distinguishes true class transfers (`endReason === 'TRANSFER'`)
 * from initial admission or adding a new class/subject.
 */
export function extractStudentClassJoinHistory(student: ServerStudentRecord | null | undefined): {
  byClassId: Record<string, StudentClassJoinInfo>;
  allJoins: StudentClassJoinInfo[];
} {
  const byClassId: Record<string, StudentClassJoinInfo> = {};
  const allJoins: StudentClassJoinInfo[] = [];
  if (!student || !Array.isArray(student.enrollments) || student.enrollments.length === 0) {
    return { byClassId, allJoins };
  }

  const validEnrollments = student.enrollments
    .filter((e) => e && String(e.endReason ?? '').toUpperCase() !== 'CANCELLED')
    .map((e) => ({
      enrollmentId: toIdKey(e.id) || '',
      classId: toIdKey(e.classId) || '',
      className: (e.className || '').trim(),
      subjectId: toIdKey(e.subjectId) || '',
      subjectName: (e.subjectName || '').trim(),
      mathParts: e.mathParts ?? null,
      startsOn: parseJoinDateToIso(e.startsOn),
      endedOn: parseJoinDateToIso(e.endedOn),
      endReason: String(e.endReason ?? '').toUpperCase(),
    }))
    .filter((e) => Boolean(e.startsOn));

  const transferOuts = validEnrollments.filter((e) => e.endReason === 'TRANSFER' && Boolean(e.endedOn));

  for (const enr of validEnrollments) {
    let matchedTransferFrom: (typeof transferOuts)[number] | undefined;
    for (const prev of transferOuts) {
      if (prev.classId && enr.classId && prev.classId === enr.classId) continue;
      if (prev.subjectId && enr.subjectId && prev.subjectId !== enr.subjectId) continue;
      const gap = diffIsoDays(prev.endedOn, enr.startsOn);
      if (gap !== null && gap >= 0 && gap <= 14) {
        if (!matchedTransferFrom || prev.endedOn > matchedTransferFrom.endedOn) {
          matchedTransferFrom = prev;
        }
      }
    }

    const info: StudentClassJoinInfo = {
      startsOn: enr.startsOn,
      isTransfer: Boolean(matchedTransferFrom),
      fromClassName: matchedTransferFrom?.className || undefined,
      className: enr.className || undefined,
      classId: enr.classId || undefined,
      enrollmentId: enr.enrollmentId || undefined,
      endedOn: enr.endedOn || undefined,
      endReason: enr.endReason || undefined,
      subjectId: enr.subjectId || undefined,
      subjectName: enr.subjectName || undefined,
      mathParts: enr.mathParts,
    };

    allJoins.push(info);
    if (enr.classId) {
      const existing = byClassId[enr.classId];
      // Keep the most recent start for a given class (or prefer transfer info if same date)
      if (
        !existing ||
        info.startsOn > existing.startsOn ||
        (info.startsOn === existing.startsOn && info.isTransfer && !existing.isTransfer)
      ) {
        byClassId[enr.classId] = info;
      }
    }
  }

  return { byClassId, allJoins };
}

/**
 * Picks the most relevant class-join / class-transfer info to display for a student
 * given the currently selected class filter and accounting month.
 */
export function pickRelevantClassJoinInfo(params: {
  selectedClassId: string;
  byClassId?: Record<string, StudentClassJoinInfo> | null;
  allJoins?: StudentClassJoinInfo[] | null;
  fallbackClassStartIso?: string | null;
  admissionIso?: string | null;
  yearMonth: string;
}): StudentClassJoinInfo | null {
  const { selectedClassId, byClassId, allJoins, fallbackClassStartIso, admissionIso, yearMonth } =
    params;
  const admIso = parseJoinDateToIso(admissionIso);

  if (selectedClassId && selectedClassId !== 'all' && selectedClassId !== '__non_math__') {
    const exact = byClassId?.[selectedClassId];
    if (exact) return exact;
    const fbIso = parseJoinDateToIso(fallbackClassStartIso);
    if (fbIso) {
      return { startsOn: fbIso, isTransfer: false };
    }
    return null;
  }

  const list = allJoins ?? [];
  const inMonthDistinct = list
    .filter(
      (j) =>
        j.startsOn.startsWith(yearMonth) &&
        (j.isTransfer || !admIso || j.startsOn > admIso),
    )
    .sort((a, b) => {
      if (a.isTransfer !== b.isTransfer) return a.isTransfer ? -1 : 1;
      return b.startsOn.localeCompare(a.startsOn);
    });
  if (inMonthDistinct.length > 0) return inMonthDistinct[0];

  const anyTransfer = list
    .filter((j) => j.isTransfer)
    .sort((a, b) => b.startsOn.localeCompare(a.startsOn));
  if (anyTransfer.length > 0) return anyTransfer[0];

  const fbIso = parseJoinDateToIso(fallbackClassStartIso);
  if (fbIso && fbIso.startsWith(yearMonth) && admIso && fbIso > admIso) {
    return { startsOn: fbIso, isTransfer: false };
  }

  return null;
}

/**
 * Formats a concise secondary badge distinguishing "Chuyển lớp dd/mm" or "Vào lớp dd/mm"
 * from the student's true admission date ("Ngày nhập học").
 * Returns `null` when the class start matches the student's admission date.
 */
export function formatClassJoinBadge(
  info: StudentClassJoinInfo | null | undefined,
  admissionDateRaw?: string | null,
  yearMonth?: string,
): { text: string; title: string; isTransfer: boolean } | null {
  const startIso = parseJoinDateToIso(info?.startsOn);
  if (!startIso || !info) return null;

  const admIso = parseJoinDateToIso(admissionDateRaw);
  // If the student started this class on their admission day (not a transfer), no extra badge needed
  if (admIso && startIso <= admIso && !info.isTransfer) {
    return null;
  }
  // If admission date isn't known yet, only show explicit transfers or mid-month class starts
  if (!admIso && !info.isTransfer && yearMonth && !startIso.startsWith(yearMonth)) {
    return null;
  }

  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(startIso);
  const shortDate = m ? `${m[3]}/${m[2]}` : startIso;
  const fullDate = formatJoinDateDisplay(startIso);
  const admDisplay = admIso ? formatJoinDateDisplay(admIso) : '';

  if (info.isTransfer) {
    const route =
      info.fromClassName && info.className
        ? `từ ${info.fromClassName} sang ${info.className}`
        : info.fromClassName
          ? `từ ${info.fromClassName}`
          : info.className
            ? `sang ${info.className}`
            : 'lớp';
    return {
      text: `Chuyển lớp ${shortDate}`,
      title: `Chuyển ${route} ngày ${fullDate}${admDisplay ? ` · Ngày nhập học gốc: ${admDisplay}` : ''}`,
      isTransfer: true,
    };
  }

  return {
    text: `Vào lớp ${shortDate}`,
    title: `Bắt đầu học${info.className ? ` lớp ${info.className}` : ' lớp này'} từ ${fullDate}${admDisplay ? ` · Ngày nhập học gốc: ${admDisplay}` : ''}`,
    isTransfer: false,
  };
}

/**
 * Checks whether a student returned by `/api/class-sessions/monthly-attendance`
 * had active enrollment or any recorded attendance in `[monthFrom, monthTo]`.
 */
export function isMonthlyAttendanceStudentInMonth(
  student: ServerMonthlyAttendanceStudent,
  sessions: ServerMonthlyAttendanceSession[],
  monthFrom: string,
  monthTo: string,
): boolean {
  const sessionDateById = new Map<string, string>();
  for (const s of sessions || []) {
    const sKey = toIdKey(s?.id);
    const sDate = toIsoDatePrefix(s?.date);
    if (sKey && sDate) sessionDateById.set(sKey, sDate);
  }

  for (const mark of student.attendances || []) {
    if (!mark || mark.status === null || mark.status === undefined) continue;
    const sKey = toIdKey(mark.sessionId);
    const sDate = sKey ? sessionDateById.get(sKey) : '';
    if (sDate && sDate >= monthFrom && sDate <= monthTo) {
      return true;
    }
  }

  const joinStart = toIsoDatePrefix(student.classJoin?.startsOn);
  if (joinStart && joinStart > monthTo) return false;

  const effectiveEnd = resolveClassExitEffectiveEndDate(student.classExit);
  if (effectiveEnd && effectiveEnd < monthFrom) return false;

  return true;
}

/**
 * Counts how many attended sessions (status 1=PRESENT or 5=MAKEUP) a student has in `monthly-attendance`
 * within `[monthFrom, monthTo]`, used as a safe fallback for mid-month exited students if schedule count is 0.
 */
export function countAttendedMarksInMonth(
  student: ServerMonthlyAttendanceStudent,
  sessions: ServerMonthlyAttendanceSession[],
  monthFrom: string,
  monthTo: string,
): number {
  const sessionDateById = new Map<string, string>();
  for (const s of sessions || []) {
    const sKey = toIdKey(s?.id);
    const sDate = toIsoDatePrefix(s?.date);
    if (sKey && sDate) sessionDateById.set(sKey, sDate);
  }

  const seen = new Set<string>();
  let count = 0;
  for (const mark of student.attendances || []) {
    if (!mark || mark.status === null || mark.status === undefined) continue;
    const stCode = Number(mark.status);
    if (stCode !== 1 && stCode !== 5) continue;
    const sKey = toIdKey(mark.sessionId);
    if (!sKey || seen.has(sKey)) continue;
    const sDate = sessionDateById.get(sKey);
    if (!sDate || sDate < monthFrom || sDate > monthTo) continue;
    seen.add(sKey);
    count += 1;
  }
  return count;
}

export interface CalendarSessionItem {
  classId: string;
  date: string;
  shiftId: string;
  state: string;
  isExtra: boolean;
  isCatchup: boolean;
  notTaught: boolean;
  movedToDate: string;
  movedFromDate: string;
  mathTopic: string | null;
}

/**
 * Parses `/api/class-sessions/calendar?view=detail` into structured per-class session records,
 * plus builds per-class sets of excluded `(date|shiftId)` keys and sessions moved into the month.
 */
export function parseMonthlyCalendarAndExclusions(params: {
  calendarDetail: unknown;
  notTaughtSessions: ServerExcludedSession[];
  cancelledTuitionSessions: ServerExcludedSession[];
  monthFrom: string;
  monthTo: string;
}): {
  excludedByClass: Map<string, Set<string>>;
  movedInDatesByClass: Map<string, string[]>;
  calendarMainSessionsByClass: Map<string, CalendarSessionItem[]>;
} {
  const excludedByClass = new Map<string, Set<string>>();
  const movedInDatesByClass = new Map<string, string[]>();
  const calendarMainSessionsByClass = new Map<string, CalendarSessionItem[]>();

  const addExcluded = (classId: string, date: string, shiftId?: string | null) => {
    if (!classId || !date) return;
    if (date < params.monthFrom || date > params.monthTo) return;
    const set = excludedByClass.get(classId) ?? new Set<string>();
    set.add(`${date}|${shiftId || '*'}`);
    excludedByClass.set(classId, set);
  };

  for (const item of [...params.notTaughtSessions, ...params.cancelledTuitionSessions]) {
    const clsKey = toIdKey(item?.classId);
    const date = toIsoDatePrefix(item?.date);
    const shiftKey = toIdKey(item?.shiftId);
    if (clsKey && date) {
      addExcluded(clsKey, date, shiftKey);
    }
  }

  // Original date of sessions moved within this month, keyed by `class|new date`
  const inMonthMoveOrigins = new Map<string, string>();
  const seenCalendarKeys = new Set<string>();
  const visitEntry = (raw: unknown, parentDate?: string) => {
    if (!raw || typeof raw !== 'object') return;
    const obj = raw as Record<string, unknown>;
    const clsKey = toIdKey(obj.classId);
    const date = toIsoDatePrefix(typeof obj.date === 'string' ? obj.date : parentDate);
    if (!clsKey || !date) return;

    const shiftKey = toIdKey(obj.shiftId) ?? '';
    const state = typeof obj.state === 'string' ? obj.state : '';
    const isExtra = Boolean(obj.isExtra);
    const isCatchup = Boolean(obj.isCatchup);
    const notTaught = Boolean(
      state === 'notTaught' || obj.notTaught || obj.cancelled || obj.isCancelled,
    );

    let movedToDate = '';
    if (typeof obj.movedTo === 'string') {
      movedToDate = toIsoDatePrefix(obj.movedTo);
    } else if (obj.movedTo && typeof obj.movedTo === 'object') {
      const mt = obj.movedTo as Record<string, unknown>;
      movedToDate = toIsoDatePrefix(typeof mt.toDate === 'string' ? mt.toDate : typeof mt.date === 'string' ? mt.date : '');
    }

    let movedFromDate = '';
    if (typeof obj.movedFrom === 'string') {
      movedFromDate = toIsoDatePrefix(obj.movedFrom);
    } else if (obj.movedFrom && typeof obj.movedFrom === 'object') {
      const mf = obj.movedFrom as Record<string, unknown>;
      movedFromDate = toIsoDatePrefix(typeof mf.fromDate === 'string' ? mf.fromDate : typeof mf.date === 'string' ? mf.date : '');
    }

    const dedupe = `${clsKey}|${date}|${shiftKey}|${isExtra ? 1 : 0}|${isCatchup ? 1 : 0}`;
    if (seenCalendarKeys.has(dedupe)) return;
    seenCalendarKeys.add(dedupe);

    if (notTaught) {
      addExcluded(clsKey, date, shiftKey || '*');
      return;
    }

    // If a scheduled session in this month was moved to a date OUTSIDE this month, exclude it from this month
    if ((state === 'moved' || obj.movedTo) && movedToDate && (movedToDate < params.monthFrom || movedToDate > params.monthTo)) {
      addExcluded(clsKey, date, shiftKey || '*');
      return;
    }

    if (movedToDate) inMonthMoveOrigins.set(`${clsKey}|${movedToDate}`, date);

    // If a session from OUTSIDE this month was moved INTO this month, count it as an extra in-month date
    if (movedFromDate && (movedFromDate < params.monthFrom || movedFromDate > params.monthTo) && date >= params.monthFrom && date <= params.monthTo) {
      const arr = movedInDatesByClass.get(clsKey) ?? [];
      arr.push(date);
      movedInDatesByClass.set(clsKey, arr);
    }

    if (!isExtra && !isCatchup && state !== 'moved' && !obj.movedTo && date >= params.monthFrom && date <= params.monthTo) {
      const arr = calendarMainSessionsByClass.get(clsKey) ?? [];
      arr.push({
        classId: clsKey,
        date,
        shiftId: shiftKey,
        state,
        isExtra,
        isCatchup,
        notTaught,
        movedToDate,
        movedFromDate,
        mathTopic: typeof obj.mathTopic === 'string' ? obj.mathTopic : null,
      });
      calendarMainSessionsByClass.set(clsKey, arr);
    }
  };

  const cal = params.calendarDetail;
  if (cal && typeof cal === 'object') {
    const root = cal as Record<string, unknown>;
    const lists = [root.items, root.sessions, root.days, root.dates, cal];
    for (const candidate of lists) {
      if (!Array.isArray(candidate)) continue;
      for (const entry of candidate) {
        if (!entry || typeof entry !== 'object') continue;
        const e = entry as Record<string, unknown>;
        const dayDate = toIsoDatePrefix(typeof e.date === 'string' ? e.date : undefined);
        if (Array.isArray(e.sessions)) {
          for (const s of e.sessions) visitEntry(s, dayDate);
        } else if (Array.isArray(e.items)) {
          for (const s of e.items) visitEntry(s, dayDate);
        } else {
          visitEntry(e, dayDate);
        }
      }
    }
  }

  for (const [clsKey, items] of calendarMainSessionsByClass) {
    for (const item of items) {
      if (!item.movedFromDate) {
        item.movedFromDate = inMonthMoveOrigins.get(`${clsKey}|${item.date}`) ?? '';
      }
    }
  }

  return { excludedByClass, movedInDatesByClass, calendarMainSessionsByClass };
}

function normalizeWeekdayToJsDay(rawWeekday: number, usesVn2To8: boolean): number {
  if (usesVn2To8) {
    return rawWeekday === 8 ? 0 : rawWeekday - 1;
  }
  if (rawWeekday === 7) return 0;
  return ((rawWeekday % 7) + 7) % 7;
}

/**
 * Finds when a class timetable changed inside the month.
 * - `replacedOn`: first day of the newest active slots. Only known when every active slot is dated;
 *   deactivated slots are valid strictly before it (this ignores slots entered by mistake and
 *   replaced by a back-dated correction).
 * - `calendarUntil`: before this day the dated class calendar may complete the timetable.
 * - `changedOn`: latest sign of a change, even if it cannot be dated reliably.
 */
function findTimetableChange(
  schedules: ServerClassSchedule[],
  monthFrom: string,
  monthTo: string,
): { replacedOn: string; calendarUntil: string; changedOn: string } {
  const latest = (dates: string[]) =>
    dates.filter((d) => d > monthFrom && d <= monthTo).sort().pop() ?? '';
  const active = schedules.filter((s) => s.isActive !== false);
  const activeStarts = active.map((s) => toIsoDatePrefix(s.startsOn));
  const allDated = active.length > 0 && activeStarts.every(Boolean);
  const newestStart = latest(activeStarts);
  const afterEnded = latest(
    schedules
      .filter((s) => s.isActive === false && toIsoDatePrefix(s.endedOn))
      .map((s) => shiftIsoDate(toIsoDatePrefix(s.endedOn), 1)),
  );
  const changedOn = newestStart > afterEnded ? newestStart : afterEnded;
  return {
    replacedOn: allDated ? newestStart : '',
    calendarUntil: allDated ? changedOn : '',
    changedOn,
  };
}

/**
 * Compares sessions actually taught before a mid-month timetable change with the sessions the
 * timetable yields for the same days. Returns null when nothing is missing.
 */
export function findMissingSessionsBeforeTimetableChange(params: {
  schedules: ServerClassSchedule[];
  yearMonth: string;
  attendanceSessions: ServerMonthlyAttendanceSession[];
  excludedKeys?: Set<string> | null;
  movedInDates?: string[] | null;
  fallbackCalendarSessions?: CalendarSessionItem[] | null;
}): { changedOn: string; taught: number; counted: number } | null {
  const { from, to } = getMonthDateBounds(params.yearMonth);
  const { changedOn } = findTimetableChange(params.schedules, from, to);
  if (!changedOn) return null;
  const taught = params.attendanceSessions.filter((s) => {
    const d = toIsoDatePrefix(s?.date);
    return !s.isExtra && !s.isCatchup && d >= from && d < changedOn;
  }).length;
  const counted = countSessionsForEnrollmentInMonth({
    ...params,
    enrollment: { startsOn: null, endedOn: subtractOneDayIso(changedOn) },
  });
  return taught > counted ? { changedOn, taught, counted } : null;
}

/**
 * Lists stays overlapping the month in classes missing from the branch's active class list
 * (closed classes), which class-by-class loading can never see.
 */
export function listClosedClassStays(
  joins: StudentClassJoinInfo[] | null | undefined,
  activeClassIds: Set<string>,
  monthFrom: string,
  monthTo: string,
): StudentClassJoinInfo[] {
  return (joins ?? []).filter((j) => {
    if (!j.classId || activeClassIds.has(j.classId) || !j.endedOn) return false;
    const lastDay = resolveClassExitEffectiveEndDate({ endedOn: j.endedOn, reason: j.endReason });
    return j.startsOn <= monthTo && lastDay >= monthFrom && lastDay >= j.startsOn;
  });
}

/**
 * Counts exact billable sessions in `yearMonth` for a given schedule set and optional student enrollment.
 * Enforces:
 * 1) Schedule effective date window (`startsOn <= isoDate <= endedOn`) — prevents double-counting old schedules!
 * 2) Deduplication by `(weekday, shiftId)` per date — matches Việt Bắc's timetable logic.
 * 3) Student enrollment window (`enrollment.startsOn <= isoDate <= enrollment.endedOn`).
 * 4) Math parts filtering (`ALGEBRA` / `GEOMETRY`) when enrollment specifies `mathParts`.
 * 5) Subtraction of `not-taught` and `cancelled-sessions` on exact `(date, shiftId)`.
 * 6) Mid-month timetable changes: days before the change also use the replaced slots and the
 *    dated class calendar, because the server may only return the newest slots.
 */
export function countSessionsForEnrollmentInMonth(params: {
  schedules: ServerClassSchedule[];
  yearMonth: string;
  enrollment?: Pick<ServerClassEnrollment, 'startsOn' | 'endedOn' | 'mathParts'> | null;
  excludedKeys?: Set<string> | null;
  movedInDates?: string[] | null;
  fallbackCalendarSessions?: CalendarSessionItem[] | null;
}): number {
  const { from, to, daysInMonth } = getMonthDateBounds(params.yearMonth);
  const [year, month] = from.split('-').map(Number);

  const enrStart = toIsoDatePrefix(params.enrollment?.startsOn);
  const enrEnd = toIsoDatePrefix(params.enrollment?.endedOn);
  const mathParts =
    Array.isArray(params.enrollment?.mathParts) && params.enrollment.mathParts.length > 0
      ? new Set(params.enrollment.mathParts.map((p) => String(p).toUpperCase()))
      : null;

  // If enrollment completely outside this month, 0 sessions
  if (enrStart && enrStart > to) return 0;
  if (enrEnd && enrEnd < from) return 0;

  const isDateInEnrollmentWindow = (isoDate: string): boolean => {
    if (enrStart && isoDate < enrStart) return false;
    if (enrEnd && isoDate > enrEnd) return false;
    return true;
  };

  const knownSchedules = (params.schedules || []).filter(
    (s) => s && Number.isFinite(Number(s.weekday)),
  );
  const activeSchedules = knownSchedules.filter((s) => s.isActive !== false);
  const replacedSchedules = knownSchedules.filter(
    (s) => s.isActive === false && toIsoDatePrefix(s.endedOn),
  );
  const calList = params.fallbackCalendarSessions ?? [];

  if (activeSchedules.length === 0 && (calList.length > 0 || replacedSchedules.length === 0)) {
    // Fallback to detail calendar main sessions when class schedule list is empty
    if (calList.length === 0) return 0;
    let count = 0;
    for (const item of calList) {
      if (!isDateInEnrollmentWindow(item.date)) continue;
      if (mathParts && item.mathTopic && !mathParts.has(item.mathTopic.toUpperCase())) continue;
      count += 1;
    }
    return count;
  }

  const { replacedOn, calendarUntil } = findTimetableChange(knownSchedules, from, to);
  const validSchedules = [...activeSchedules, ...replacedSchedules];
  const allWeekdays = validSchedules.map((s) => Number(s.weekday));

  // Calendar sessions by their originally planned date (moved-in ones are added separately below)
  const calendarByDate = new Map<string, CalendarSessionItem[]>();
  if (calendarUntil) {
    for (const item of calList) {
      if (item.movedFromDate && (item.movedFromDate < from || item.movedFromDate > to)) continue;
      const plannedDate = item.movedFromDate || item.date;
      if (plannedDate >= calendarUntil) continue;
      calendarByDate.set(plannedDate, [...(calendarByDate.get(plannedDate) ?? []), item]);
    }
  }
  const usesVn2To8 =
    allWeekdays.some((w) => w === 8) && !allWeekdays.some((w) => w === 0 || w === 1);

  const excluded = params.excludedKeys ?? null;
  const mmStr = String(month).padStart(2, '0');
  let total = 0;

  for (let day = 1; day <= daysInMonth; day++) {
    const ddStr = String(day).padStart(2, '0');
    const isoDate = `${year}-${mmStr}-${ddStr}`;
    if (!isDateInEnrollmentWindow(isoDate)) continue;

    const jsDay = new Date(Date.UTC(year, month - 1, day)).getUTCDay();

    // Deduplicate active schedule slots on this exact date by shiftId (or startTime)
    const activeSlotsToday = new Map<string, ServerClassSchedule>();
    for (let i = 0; i < validSchedules.length; i++) {
      const slot = validSchedules[i];
      if (slot.isActive === false && activeSchedules.length > 0 && isoDate >= replacedOn) continue;
      const slotJsDay = normalizeWeekdayToJsDay(Number(slot.weekday), usesVn2To8);
      if (slotJsDay !== jsDay) continue;

      const slotStart = toIsoDatePrefix(slot.startsOn);
      const slotEnd = toIsoDatePrefix(slot.endedOn);
      if (slotStart && slotStart > isoDate) continue;
      if (slotEnd && slotEnd < isoDate) continue;

      const shiftKey =
        toIdKey(slot.shiftId) ||
        (slot.startTime ? `t_${slot.startTime}` : `idx_${i}`);
      if (!activeSlotsToday.has(shiftKey)) {
        activeSlotsToday.set(shiftKey, slot);
      }
    }

    for (const [shiftKey, slot] of activeSlotsToday.entries()) {
      if (mathParts && slot.mathTopic && !mathParts.has(String(slot.mathTopic).toUpperCase())) {
        continue;
      }
      if (
        excluded &&
        (excluded.has(`${isoDate}|${shiftKey}`) || excluded.has(`${isoDate}|*`))
      ) {
        continue;
      }
      total += 1;
    }

    // Days before a timetable change: add dated sessions the returned slots do not explain
    const slotsComparable = Array.from(activeSlotsToday.keys()).every(
      (k) => !k.startsWith('t_') && !k.startsWith('idx_'),
    );
    const seenShifts = new Set<string>(activeSlotsToday.keys());
    for (const item of calendarByDate.get(isoDate) ?? []) {
      if (activeSlotsToday.size > 0 && (!slotsComparable || !item.shiftId || item.movedFromDate)) {
        continue;
      }
      if (seenShifts.has(item.shiftId)) continue;
      seenShifts.add(item.shiftId);
      if (mathParts && item.mathTopic && !mathParts.has(item.mathTopic.toUpperCase())) continue;
      if (
        excluded &&
        (excluded.has(`${isoDate}|${item.shiftId}`) || excluded.has(`${isoDate}|*`))
      ) {
        continue;
      }
      total += 1;
    }
  }

  // Add sessions moved INTO this month from outside this month
  if (params.movedInDates && params.movedInDates.length > 0) {
    for (const d of params.movedInDates) {
      if (d >= from && d <= to && isDateInEnrollmentWindow(d)) {
        total += 1;
      }
    }
  }

  return total;
}

/**
 * Counts timetable sessions of a student's EARLIER, already ended stays in one class
 * (left, then re-enrolled in the same class). `countedStartIso` is the start of the stay
 * already counted; earlier stays are clipped before it so no date is counted twice.
 */
export function countEarlierStaySessionsInMonth(params: {
  classId: string;
  joins: StudentClassJoinInfo[] | null | undefined;
  countedStartIso: string;
  mathParts?: string[] | null;
  schedules: ServerClassSchedule[];
  yearMonth: string;
  excludedKeys?: Set<string> | null;
  movedInDates?: string[] | null;
  fallbackCalendarSessions?: CalendarSessionItem[] | null;
  /** Also count stays that have not ended (classes no other step counts) */
  includeOpenStays?: boolean;
}): { sessions: number; stays: Array<{ from: string; to: string }> } {
  let earliestStartIso = params.countedStartIso;
  let sessions = 0;
  const stays: Array<{ from: string; to: string }> = [];
  if (!earliestStartIso) return { sessions, stays };

  const earlierStays = (params.joins ?? [])
    .filter(
      (j) =>
        j.classId === params.classId &&
        (j.endedOn || params.includeOpenStays) &&
        j.startsOn < params.countedStartIso,
    )
    .sort((a, b) => b.startsOn.localeCompare(a.startsOn));

  for (const stay of earlierStays) {
    if (stay.startsOn >= earliestStartIso) continue;
    const lastDay = pickEarlierIsoDate(
      resolveClassExitEffectiveEndDate({ endedOn: stay.endedOn, reason: stay.endReason }),
      subtractOneDayIso(earliestStartIso),
    );
    if (lastDay < stay.startsOn) continue;
    sessions += countSessionsForEnrollmentInMonth({
      schedules: params.schedules,
      yearMonth: params.yearMonth,
      enrollment: {
        startsOn: stay.startsOn,
        endedOn: lastDay,
        mathParts: stay.mathParts ?? params.mathParts,
      },
      excludedKeys: params.excludedKeys,
      movedInDates: params.movedInDates,
      fallbackCalendarSessions: params.fallbackCalendarSessions,
    });
    stays.push({ from: stay.startsOn, to: lastDay });
    earliestStartIso = stay.startsOn;
  }

  return { sessions, stays };
}

/**
 * Lists the distinct sessions of `yearMonth` a student was marked present (1) or makeup (5) in.
 */
export function listAttendedSessionDatesInMonth(
  student: ServerMonthlyAttendanceStudent,
  sessions: ServerMonthlyAttendanceSession[],
  monthFrom: string,
  monthTo: string,
): string[] {
  const attended = new Set<string>();
  for (const mark of student.attendances || []) {
    const status = Number(mark?.status);
    const sKey = toIdKey(mark?.sessionId);
    if (sKey && (status === 1 || status === 5)) attended.add(sKey);
  }
  const dates: string[] = [];
  for (const s of sessions || []) {
    const sKey = toIdKey(s?.id);
    const sDate = toIsoDatePrefix(s?.date);
    if (!sKey || !attended.delete(sKey)) continue;
    if (sDate && sDate >= monthFrom && sDate <= monthTo) dates.push(sDate);
  }
  return dates;
}

/**
 * Legacy helper kept for backward compatibility (counts class-level sessions in month respecting startsOn/endedOn).
 */
export function countScheduledSessionsInMonth(
  schedules: ServerClassSchedule[],
  yearMonth: string,
): number {
  return countSessionsForEnrollmentInMonth({ schedules, yearMonth });
}

/**
 * Parses percentage billing rate from Ghi chú (e.g., "70%" -> 0.7). Defaults to 1 (100%).
 */
export function parseNoteRateMultiplier(note: string): number {
  const match = /(\d{1,3})\s*%/.exec(note || '');
  if (!match) return 1;
  const pct = Number(match[1]);
  if (!Number.isFinite(pct) || pct <= 0 || pct > 100) return 1;
  return pct / 100;
}

export function getSubjectPrice(
  config: AccountingBranchConfig,
  subject: AccountingSubjectKey,
): number {
  switch (subject) {
    case 'math':
      return config.mathPrice;
    case 'chemistry':
      return config.chemistryPrice;
    case 'physics':
      return config.physicsPrice;
    case 'english':
      return config.englishPrice;
  }
}

export function computeSubjectAmount(
  sessions: number,
  unitPriceThousand: number,
  note: string,
): number {
  if (!Number.isFinite(sessions) || sessions <= 0 || unitPriceThousand <= 0) return 0;
  const multiplier = parseNoteRateMultiplier(note);
  return Math.round(sessions * unitPriceThousand * multiplier);
}

export function computeRowAutoTotal(row: AccountingLedgerRow): number {
  return (
    (row.mathAmount || 0) +
    (row.mathOldDebt || 0) +
    (row.chemistryAmount || 0) +
    (row.chemistryOldDebt || 0) +
    (row.physicsAmount || 0) +
    (row.physicsOldDebt || 0) +
    (row.englishAmount || 0) +
    (row.englishOldDebt || 0)
  );
}

export function getRowDisplayTotal(row: AccountingLedgerRow): number {
  return row.paidAmount >= 0 ? row.paidAmount : computeRowAutoTotal(row);
}

export function recalculateRowAmounts(
  row: AccountingLedgerRow,
  config: AccountingBranchConfig,
): AccountingLedgerRow {
  return {
    ...row,
    mathAmount: computeSubjectAmount(row.mathSessions, config.mathPrice, row.note),
    chemistryAmount: computeSubjectAmount(row.chemistrySessions, config.chemistryPrice, row.note),
    physicsAmount: computeSubjectAmount(row.physicsSessions, config.physicsPrice, row.note),
    englishAmount: computeSubjectAmount(row.englishSessions, config.englishPrice, row.note),
  };
}

export function createDefaultBranchConfig(branchId: string, defaultPrice = 100): AccountingBranchConfig {
  return {
    branchId,
    defaultUnitPrice: defaultPrice,
    mathPrice: defaultPrice,
    chemistryPrice: defaultPrice,
    physicsPrice: defaultPrice,
    englishPrice: defaultPrice,
    highlightMissingPhone: true,
    updatedBy: '',
  };
}

export function createBlankLedgerRow(
  studentKey: string,
  sortOrder: number,
  fullName: string,
  sourceLabel: AccountingLedgerRow['sourceLabel'] = 'manual',
): AccountingLedgerRow {
  return {
    studentKey,
    sortOrder,
    fullName,
    fatherPhone: '',
    motherPhone: '',
    joinDate: '',
    mathSessions: 0,
    mathAmount: 0,
    mathOldDebt: 0,
    chemistrySessions: 0,
    chemistryAmount: 0,
    chemistryOldDebt: 0,
    physicsSessions: 0,
    physicsAmount: 0,
    physicsOldDebt: 0,
    englishSessions: 0,
    englishAmount: 0,
    englishOldDebt: 0,
    paidAmount: -1,
    paidDate: '',
    collector: '',
    payer: '',
    note: '',
    highlightName: false,
    highlightFatherPhone: false,
    highlightMotherPhone: false,
    persistedInDb: false,
    sourceLabel,
  };
}

/**
 * Generates a deterministic safe Firestore ID segment (<= 40 chars, [a-zA-Z0-9_-]) from a student name.
 */
export function buildImportedStudentKey(fullName: string, fallbackIndex: number): string {
  const slug = normalizeVietnamese(fullName)
    .replace(/[^a-z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 24);
  let hash = 5381;
  const normalized = normalizeVietnamese(fullName);
  for (let i = 0; i < normalized.length; i++) {
    hash = ((hash << 5) + hash + normalized.charCodeAt(i)) >>> 0;
  }
  const suffix = hash.toString(36).slice(0, 8);
  return `imp_${slug || `hs${fallbackIndex}`}_${suffix}`.slice(0, 40);
}

export function formatPhoneClean(raw: string | null | undefined): string {
  if (!raw) return '';
  return String(raw).trim().slice(0, 32);
}

export function normalizeNameKey(fullName: string): string {
  return normalizeVietnamese(fullName).replace(/\s+/g, ' ');
}

export function formatNumberDisplay(val: number): string {
  if (!Number.isFinite(val) || val === 0) return '';
  return new Intl.NumberFormat('vi-VN', { maximumFractionDigits: 1 }).format(val);
}

export function sortLedgerRowsByName(rows: AccountingLedgerRow[]): AccountingLedgerRow[] {
  const getLastNameKey = (fullName: string) => {
    const parts = fullName.trim().split(/\s+/);
    if (parts.length <= 1) return fullName.trim();
    return `${parts[parts.length - 1]} ${fullName.trim()}`;
  };
  return [...rows]
    .sort((a, b) => getLastNameKey(a.fullName).localeCompare(getLastNameKey(b.fullName), 'vi'))
    .map((row, idx) => ({ ...row, sortOrder: idx + 1 }));
}

export function sortLedgerRowsByJoinDate(
  rows: AccountingLedgerRow[],
  direction: 'newest' | 'oldest' = 'newest',
  resolveJoinDate?: (row: AccountingLedgerRow) => string,
): AccountingLedgerRow[] {
  const getLastNameKey = (fullName: string) => {
    const parts = fullName.trim().split(/\s+/);
    if (parts.length <= 1) return fullName.trim();
    return `${parts[parts.length - 1]} ${fullName.trim()}`;
  };
  return [...rows]
    .sort((a, b) => {
      const isoA = parseJoinDateToIso(resolveJoinDate ? resolveJoinDate(a) : a.joinDate);
      const isoB = parseJoinDateToIso(resolveJoinDate ? resolveJoinDate(b) : b.joinDate);
      if (isoA && !isoB) return -1;
      if (!isoA && isoB) return 1;
      if (isoA && isoB && isoA !== isoB) {
        return direction === 'newest' ? isoB.localeCompare(isoA) : isoA.localeCompare(isoB);
      }
      return getLastNameKey(a.fullName).localeCompare(getLastNameKey(b.fullName), 'vi');
    })
    .map((row, idx) => ({ ...row, sortOrder: idx + 1 }));
}

export function createEmptyAttendanceBreakdown(): SubjectAttendanceBreakdown {
  return {
    present: 0,
    makeup: 0,
    supplementary: 0,
    excused: 0,
    unreachable: 0,
  };
}

export function createEmptyStudentAttendanceTally(
  studentKey: string,
  fullName: string,
): StudentAttendanceTally {
  return {
    studentKey,
    fullName,
    bySubject: {
      math: createEmptyAttendanceBreakdown(),
      chemistry: createEmptyAttendanceBreakdown(),
      physics: createEmptyAttendanceBreakdown(),
      english: createEmptyAttendanceBreakdown(),
    },
  };
}

export function computeEffectiveAttendedCount(
  breakdown: SubjectAttendanceBreakdown | undefined,
  options: { includeMakeup: boolean; includeSupplementary: boolean },
): number {
  if (!breakdown) return 0;
  return (
    breakdown.present +
    (options.includeMakeup ? breakdown.makeup : 0) +
    (options.includeSupplementary ? breakdown.supplementary : 0)
  );
}

/**
 * Aggregates server monthly attendance registers across classes of a grade,
 * counting only sessions whose date is within `yearMonth` and `<= cutoffDate`.
 */
export function aggregateMonthlyAttendanceToDate(params: {
  yearMonth: string;
  gradeLevel: string;
  cutoffDate: string;
  classResults: Array<{
    classId: string;
    subjectKey: AccountingSubjectKey;
    data: ServerMonthlyAttendanceResponse;
  }>;
}): AccountingAttendanceSnapshot {
  const { from, to } = getMonthDateBounds(params.yearMonth);
  const cutoff = toIsoDatePrefix(params.cutoffDate) || getTodayVietnamDate();
  const effectiveTo = cutoff < to ? cutoff : to;

  const byStudentId: Record<string, StudentAttendanceTally> = {};
  const byNormName: Record<string, StudentAttendanceTally> = {};
  const seenMarks = new Set<string>();
  const countedSessions = new Set<string>();

  for (const item of params.classResults) {
    const sessionDateById = new Map<string, string>();
    for (const sess of item.data.sessions || []) {
      const sKey = toIdKey(sess?.id);
      const sDate = toIsoDatePrefix(sess?.date);
      if (!sKey || !sDate) continue;
      sessionDateById.set(sKey, sDate);
      if (sDate >= from && sDate <= effectiveTo) {
        countedSessions.add(`${item.classId}|${sKey}`);
      }
    }

    for (const st of item.data.students || []) {
      const studentKey = toIdKey(st?.studentId);
      if (!studentKey) continue;
      const fullName = (st.fullName || '').trim();
      const classJoinIso = parseJoinDateToIso(st.classJoin?.startsOn);

      let tally = byStudentId[studentKey];
      if (!tally) {
        tally = createEmptyStudentAttendanceTally(studentKey, fullName);
        if (classJoinIso) tally.classJoinDate = classJoinIso;
        byStudentId[studentKey] = tally;
      } else {
        if (!tally.fullName && fullName) {
          tally.fullName = fullName;
        }
        if (classJoinIso) {
          tally.classJoinDate = pickLaterIsoDate(tally.classJoinDate, classJoinIso);
        }
      }

      if (tally.fullName) {
        const norm = normalizeNameKey(tally.fullName);
        if (norm && !byNormName[norm]) {
          byNormName[norm] = tally;
        }
      }

      const bucket = tally.bySubject[item.subjectKey];
      for (const mark of st.attendances || []) {
        if (!mark || mark.status === null || mark.status === undefined) continue;
        const sKey = toIdKey(mark.sessionId);
        if (!sKey) continue;
        const sDate = sessionDateById.get(sKey);
        if (!sDate || sDate < from || sDate > effectiveTo) continue;

        const dedupeKey = `${studentKey}|${item.classId}|${sKey}`;
        if (seenMarks.has(dedupeKey)) continue;
        seenMarks.add(dedupeKey);

        switch (Number(mark.status)) {
          case 1:
            bucket.present += 1;
            break;
          case 5:
            bucket.makeup += 1;
            break;
          case 6:
            bucket.supplementary += 1;
            break;
          case 3:
            bucket.excused += 1;
            break;
          case 4:
            bucket.unreachable += 1;
            break;
          default:
            break;
        }
      }
    }
  }

  return {
    yearMonth: params.yearMonth,
    gradeLevel: params.gradeLevel,
    cutoffDate: cutoff,
    classesScanned: params.classResults.length,
    sessionsCounted: countedSessions.size,
    byStudentId,
    byNormName,
  };
}
