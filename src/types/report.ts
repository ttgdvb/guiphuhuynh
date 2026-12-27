export interface AuthUser {
  id: number;
  username: string;
  fullName: string;
  role: string;
  branchId: number | null;
  canManage?: boolean;
  permissions?: string[];
}

export interface Branch {
  id: string;
  name: string;
  code: string;
  isPrimary?: boolean;
}

export interface ClassSession {
  classId: number;
  className: string;
  shiftId: number;
  shiftName: string;
  startTime: string;
  endTime: string;
  date: string;
  isExtra: boolean;
  isCatchup?: boolean;
  makeupCount?: number;
  movedTo: unknown;
  movedFrom: unknown;
  notTaught: boolean | null;
  markedAt: string | null;
}

export interface ClassGroup {
  classId: number;
  className: string;
  sessions: ClassSession[];
}

export interface StudentAttendance {
  studentId: number;
  code?: string;
  fullName: string;
  status: number | null;
  score: number | null;
  remark: string | null;
  note: string | null;
  enrollmentId?: number | null;
  hasPlannedSchedule?: boolean;
  markedInExtra?: boolean;
}

export interface AttendanceResponse {
  classId: number;
  className: string;
  shiftId: number;
  shiftName: string;
  isExtra?: boolean;
  date: string;
  markedAt: string | null;
  students: StudentAttendance[];
}

export type StudentFilterMode =
  | 'all'
  | 'present_and_makeup'
  | 'present_makeup_and_unmade_absent'
  | 'makeup_only'
  | 'present_only'
  | 'absent_not_made_up'
  | 'absent_only'
  | 'has_makeup_schedule'
  | 'has_reinforcement'
  | 'needs_followup';

export type ScoreFilterMode =
  | 'all'
  | 'below_threshold'
  | 'at_or_above_threshold'
  | 'has_score'
  | 'no_score'
  | 'custom_range';

export type ReportSortMode = 'default' | 'score_desc' | 'score_asc' | 'name_asc';

export interface DailyReportFilterState {
  groupFilter: StudentFilterMode;
  scoreFilter: ScoreFilterMode;
  minScore: string;
  maxScore: string;
  searchQuery: string;
  sortMode: ReportSortMode;
}

export interface ReinforcementRule {
  enabled: boolean;
  scoreThreshold: number;
  includeNullScore: boolean;
}

export interface StudentScheduleOverride {
  makeupSchedule?: string;
  reinforcementSchedule?: string;
}

export interface ReportRow {
  stt: number;
  studentId: number;
  fullName: string;
  status: number | null;
  statusCode: 'P' | 'K' | 'MAKEUP' | 'PRESENT' | 'OTHER';
  madeUpSameDay: boolean;
  rawScore: number | null;
  scoreDisplay: string;
  remark: string;
  makeupSchedule: string;
  reinforcementSchedule: string;
  autoMakeupSchedule: string;
  autoReinforcementSchedule: string;
  autoReinforcement: boolean;
  isManuallyOverridden: boolean;
  note: string;
}

export type MainTab = 'daily_report' | 'staff_checkouts' | 'accounting';

export interface BranchUser {
  id: number;
  username: string;
  fullName: string;
  role: string;
  isActive?: boolean;
  branchId?: number | null;
  staffProfile?: {
    id?: number;
    code?: string | null;
    position?: string | null;
  } | null;
}

export type CheckoutSession = 'morning' | 'afternoon' | 'evening';

export interface StaffCheckoutRecord {
  id: string;
  branchId: string;
  workDate: string;
  yearMonth: string;
  session: CheckoutSession;
  vbUserId: string;
  vbUsername: string;
  staffCode: string;
  staffName: string;
  checkoutTime: string;
  expiresAt?: unknown;
  createdAt?: unknown;
  updatedAt?: unknown;
}
