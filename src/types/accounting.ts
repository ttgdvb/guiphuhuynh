export type AccountingSubjectKey = 'math' | 'chemistry' | 'physics' | 'english';

export interface AccountingSubjectSlotConfig {
  key: AccountingSubjectKey;
  /** Display title used in table header, price label, and Excel E3/H3/K3/N3 */
  label: string;
  /** Optional mapped server subjectId (string-normalized) */
  subjectId: string;
}

export type AccountingSubjectSlots = Record<AccountingSubjectKey, AccountingSubjectSlotConfig>;

export type AccountingSubjectLabels = Record<AccountingSubjectKey, string>;

export interface AccountingGradeLayout {
  branchId: string;
  gradeLevel: string;
  slots: AccountingSubjectSlots;
  updatedBy: string;
}

export interface AccountingBranchConfig {
  branchId: string;
  defaultUnitPrice: number;
  mathPrice: number;
  chemistryPrice: number;
  physicsPrice: number;
  englishPrice: number;
  highlightMissingPhone: boolean;
  updatedBy: string;
}

export interface AccountingStudentProfile {
  id: string;
  branchId: string;
  studentKey: string;
  gradeLevel: string;
  fullName: string;
  fatherPhone: string;
  motherPhone: string;
  defaultNote: string;
  joinDate?: string;
}

export interface AccountingLedgerRow {
  studentKey: string;
  sortOrder: number;
  fullName: string;
  fatherPhone: string;
  motherPhone: string;
  joinDate?: string;
  mathSessions: number;
  mathAmount: number;
  mathOldDebt: number;
  chemistrySessions: number;
  chemistryAmount: number;
  chemistryOldDebt: number;
  physicsSessions: number;
  physicsAmount: number;
  physicsOldDebt: number;
  englishSessions: number;
  englishAmount: number;
  englishOldDebt: number;
  /** -1 means auto-calculate sum of all subjects' amounts + old debts */
  paidAmount: number;
  paidDate: string;
  collector: string;
  payer: string;
  note: string;
  highlightName: boolean;
  highlightFatherPhone: boolean;
  highlightMotherPhone: boolean;
  /** Local UI metadata (not stored in Firestore) */
  persistedInDb?: boolean;
  sourceLabel?: 'firebase' | 'server' | 'import' | 'manual';
}

/** A student who left the center entirely (profile status), never a single class exit */
export interface StudentStoppedInfo {
  /** ISO YYYY-MM-DD, empty when the server gives no date */
  endedOn: string;
}

export interface StudentClassJoinInfo {
  /** ISO YYYY-MM-DD when the student started studying in a specific class */
  startsOn: string;
  /** True when the student transferred from another class (endReason === 'TRANSFER') */
  isTransfer: boolean;
  classId?: string;
  /** Server enrollment id, needed to read the personal timetable of a catch-up class */
  enrollmentId?: string;
  endedOn?: string;
  endReason?: string;
  subjectId?: string;
  subjectName?: string;
  mathParts?: string[] | null;
  /** Previous class name if transferred */
  fromClassName?: string;
  /** Target class name */
  className?: string;
}

export interface AccountingSyncSummary {
  studentsFromServer: number;
  classesMatched: number;
  usedTuitionNotices: boolean;
  usedServerDebts: boolean;
  serverUnitPriceDetected: number | null;
  overflowSubjects?: string[];
}

export interface SubjectAttendanceBreakdown {
  /** Status 1 (PRESENT): đi học chính thức */
  present: number;
  /** Status 5 (MAKEUP): đi học bù */
  makeup: number;
  /** Status 6 (SUPPLEMENTARY): học tăng cường */
  supplementary: number;
  /** Status 3 (EXCUSED): nghỉ có phép */
  excused: number;
  /** Status 4 (UNREACHABLE): nghỉ không phép / KLLĐ */
  unreachable: number;
}

export interface StudentAttendanceTally {
  studentKey: string;
  fullName: string;
  bySubject: Record<AccountingSubjectKey, SubjectAttendanceBreakdown>;
  /** Class-level start date from monthly-attendance (classJoin.startsOn), NOT admission date */
  classJoinDate?: string | null;
}

export interface AccountingAttendanceSnapshot {
  yearMonth: string;
  gradeLevel: string;
  cutoffDate: string;
  classesScanned: number;
  sessionsCounted: number;
  byStudentId: Record<string, StudentAttendanceTally>;
  byNormName: Record<string, StudentAttendanceTally>;
}
