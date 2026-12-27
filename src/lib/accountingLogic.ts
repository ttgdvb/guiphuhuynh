import type {
  AccountingBranchConfig,
  AccountingLedgerRow,
  AccountingSubjectKey,
} from '../types/accounting';
import { toIdKey, type ServerClassSchedule, type ServerSubject, type ServerTuitionSettings } from './api';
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

function normalizeVietnamese(raw: string): string {
  return raw
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .trim();
}

/**
 * Maps a Việt Bắc subject object (name / code) strictly to one of the 4 accounting columns.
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

export function normalizeGradeLevel(raw: unknown): string {
  if (raw === null || raw === undefined) return '';
  const text = String(raw).trim();
  if (!text) return '';
  const match = /\b(1[0-2]|[1-9])\b/.exec(text);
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

/**
 * Counts how many times weekly class schedule slots fall within `yearMonth`.
 * Supports both JS getUTCDay() (0=Sun..6=Sat) and ISO weekday (1=Mon..7=Sun) conventions.
 */
export function countScheduledSessionsInMonth(
  schedules: ServerClassSchedule[],
  yearMonth: string,
): number {
  if (!schedules || schedules.length === 0) return 0;
  const activeSlots = schedules
    .filter((s) => s && s.isActive !== false)
    .map((s) => Number(s.weekday))
    .filter((w) => Number.isFinite(w));
  if (activeSlots.length === 0) return 0;

  const { from, daysInMonth } = getMonthDateBounds(yearMonth);
  const [year, month] = from.split('-').map(Number);

  // Detect if server uses 1..7 (ISO, where 1=Mon..7=Sun) or 0..6 (JS, where 0=Sun) or 2..8 (VN T2..CN)
  const usesVn2To8 = activeSlots.some((w) => w === 8) && !activeSlots.some((w) => w === 0 || w === 1);

  const normalizeToJsDay = (w: number): number => {
    if (usesVn2To8) {
      return w === 8 ? 0 : w - 1;
    }
    if (w === 7) return 0;
    return ((w % 7) + 7) % 7;
  };

  const countPerJsDay = new Map<number, number>();
  for (const weekday of activeSlots) {
    const jsDay = normalizeToJsDay(weekday);
    countPerJsDay.set(jsDay, (countPerJsDay.get(jsDay) ?? 0) + 1);
  }

  let total = 0;
  for (let day = 1; day <= daysInMonth; day++) {
    const jsDay = new Date(Date.UTC(year, month - 1, day)).getUTCDay();
    total += countPerJsDay.get(jsDay) ?? 0;
  }
  return total;
}

/**
 * Extracts per-class session count from `/api/class-sessions/calendar` response if available.
 */
export function countCalendarSessionsByClass(calendarData: unknown): Map<string, number> {
  const counts = new Map<string, number>();
  if (!calendarData || typeof calendarData !== 'object') return counts;

  const visitSession = (item: unknown) => {
    if (!item || typeof item !== 'object') return;
    const obj = item as Record<string, unknown>;
    const classId = toIdKey(obj.classId);
    const notTaught = Boolean(obj.notTaught || obj.cancelled || obj.isCancelled);
    const isExtra = Boolean(obj.isExtra);
    const hasMovedTo = obj.movedTo !== null && obj.movedTo !== undefined && obj.movedTo !== '';
    if (classId !== null && !notTaught && !isExtra && !hasMovedTo) {
      counts.set(classId, (counts.get(classId) ?? 0) + 1);
    }
  };

  const root = calendarData as Record<string, unknown>;
  const lists = [root.items, root.sessions, root.days, root.dates, calendarData];
  for (const candidate of lists) {
    if (!Array.isArray(candidate)) continue;
    for (const entry of candidate) {
      if (!entry || typeof entry !== 'object') continue;
      const e = entry as Record<string, unknown>;
      if (Array.isArray(e.sessions)) {
        for (const s of e.sessions) visitSession(s);
      } else if (Array.isArray(e.items)) {
        for (const s of e.items) visitSession(s);
      } else {
        visitSession(e);
      }
    }
  }

  return counts;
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
