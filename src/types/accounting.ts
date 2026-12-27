export type AccountingSubjectKey = 'math' | 'chemistry' | 'physics' | 'english';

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
}

export interface AccountingLedgerRow {
  studentKey: string;
  sortOrder: number;
  fullName: string;
  fatherPhone: string;
  motherPhone: string;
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

export interface AccountingSyncSummary {
  studentsFromServer: number;
  classesMatched: number;
  usedTuitionNotices: boolean;
  usedServerDebts: boolean;
  serverUnitPriceDetected: number | null;
}
