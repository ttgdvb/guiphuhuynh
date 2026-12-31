import type {
  AttendanceResponse,
  AuthUser,
  Branch,
  BranchUser,
  ClassSession,
} from '../types/report';

export class ApiError extends Error {
  status: number;
  code?: string;

  constructor(message: string, status: number, code?: string) {
    super(message);
    this.name = 'ApiError';
    this.status = status;
    this.code = code;
  }
}

// Held strictly in memory as a fallback if third-party iframe cookies are blocked.
let inMemoryProxySession: string | null = null;
let unauthorizedHandler: (() => void) | null = null;

export function setOnUnauthorized(handler: (() => void) | null): void {
  unauthorizedHandler = handler;
}

function buildHeaders(extra?: Record<string, string>, isMutation = false): Record<string, string> {
  const headers: Record<string, string> = {
    Accept: 'application/json',
    ...extra,
  };
  if (isMutation) {
    headers['Content-Type'] = 'application/json';
    headers['X-Requested-With'] = 'XMLHttpRequest';
  }
  if (inMemoryProxySession) {
    headers['X-Proxy-Session'] = inMemoryProxySession;
  }
  return headers;
}

async function parseErrorMessage(response: Response): Promise<{ message: string; code?: string }> {
  try {
    const body = (await response.json()) as {
      error?: { message?: string; code?: string };
      message?: string;
    };
    if (body?.error?.message) {
      return { message: body.error.message, code: body.error.code };
    }
    if (body?.message) {
      return { message: body.message };
    }
  } catch {
    // Ignore invalid JSON error bodies
  }
  return { message: `Lỗi máy chủ (${response.status})` };
}

async function requestJson<T>(
  url: string,
  options: {
    method?: 'GET' | 'POST';
    headers?: Record<string, string>;
    body?: string;
    suppressUnauthorizedCallback?: boolean;
  } = {},
): Promise<T> {
  const method = options.method ?? 'GET';
  const response = await fetch(url, {
    method,
    credentials: 'include',
    headers: buildHeaders(options.headers, method === 'POST'),
    body: options.body,
  });

  const proxyHeader = response.headers.get('X-Proxy-Session');
  if (proxyHeader) {
    inMemoryProxySession = proxyHeader;
  }

  if (response.status === 401) {
    inMemoryProxySession = null;
    if (!options.suppressUnauthorizedCallback && unauthorizedHandler) {
      unauthorizedHandler();
    }
    const errInfo = await parseErrorMessage(response);
    throw new ApiError(errInfo.message || 'Phiên đăng nhập đã hết hạn.', 401, errInfo.code);
  }

  if (!response.ok) {
    const errInfo = await parseErrorMessage(response);
    throw new ApiError(errInfo.message, response.status, errInfo.code);
  }

  return (await response.json()) as T;
}

export async function login(username: string, password: string): Promise<AuthUser> {
  return requestJson<AuthUser>('/api/auth/login', {
    method: 'POST',
    body: JSON.stringify({ username, password }),
    suppressUnauthorizedCallback: true,
  });
}

export async function logout(): Promise<void> {
  try {
    await requestJson<{ ok: boolean }>('/api/auth/logout', {
      method: 'POST',
      body: JSON.stringify({}),
      suppressUnauthorizedCallback: true,
    });
  } finally {
    inMemoryProxySession = null;
  }
}

export async function fetchMe(): Promise<AuthUser> {
  return requestJson<AuthUser>('/api/auth/me', {
    suppressUnauthorizedCallback: true,
  });
}

export async function fetchBranches(): Promise<Branch[]> {
  const data = await requestJson<{ items?: Branch[] }>('/api/branches');
  return Array.isArray(data.items) ? data.items : [];
}

export async function fetchClassSessions(
  branchId: string,
  date: string,
): Promise<ClassSession[]> {
  const params = new URLSearchParams({ date });
  const data = await requestJson<{ items?: ClassSession[] }>(
    `/api/class-sessions?${params.toString()}`,
    {
      headers: {
        'X-Branch-Id': branchId,
      },
    },
  );
  return Array.isArray(data.items) ? data.items : [];
}

export async function fetchSessionAttendance(
  branchId: string,
  classId: ServerId,
  shiftId: ServerId,
  date: string,
  isExtra: boolean,
): Promise<AttendanceResponse> {
  const params = new URLSearchParams({
    classId: String(classId),
    shiftId: String(shiftId),
    date,
  });
  if (isExtra) {
    params.set('extra', 'true');
  }

  return requestJson<AttendanceResponse>(
    `/api/class-sessions/attendance?${params.toString()}`,
    {
      headers: {
        'X-Branch-Id': branchId,
      },
    },
  );
}

export async function fetchBranchUsers(branchId: string): Promise<BranchUser[]> {
  const data = await requestJson<{ items?: BranchUser[]; users?: BranchUser[] } | BranchUser[]>(
    '/api/users',
    {
      headers: {
        'X-Branch-Id': branchId,
      },
    },
  );
  if (Array.isArray(data)) return data;
  if (Array.isArray(data.items)) return data.items;
  if (Array.isArray(data.users)) return data.users;
  return [];
}

interface RawStaffProfileItem {
  id?: number;
  userId?: number | null;
  code?: string | null;
  fullName?: string | null;
  name?: string | null;
  position?: string | null;
  isActive?: boolean;
  username?: string | null;
  role?: string | null;
}

export async function fetchStaffProfilesAllPages(branchId: string): Promise<BranchUser[]> {
  const collected: BranchUser[] = [];
  const pageSize = 100;

  for (let page = 1; page <= 10; page++) {
    const data = await requestJson<{
      items?: RawStaffProfileItem[];
      total?: number;
      totalPages?: number;
    }>(`/api/staff-profiles?page=${page}&pageSize=${pageSize}`, {
      headers: {
        'X-Branch-Id': branchId,
      },
    });

    const items = Array.isArray(data.items) ? data.items : [];
    for (const item of items) {
      const id = item.userId ?? item.id;
      const fullName = (item.fullName || item.name || '').trim();
      if (!id || !fullName) continue;
      collected.push({
        id,
        username: (item.username || item.code || String(id)).trim(),
        fullName,
        role: item.role || 'staff',
        isActive: item.isActive,
        staffProfile: {
          id: item.id,
          code: item.code ?? null,
          position: item.position ?? null,
        },
      });
    }

    if (items.length < pageSize) break;
    if (typeof data.totalPages === 'number' && page >= data.totalPages) break;
  }

  return collected;
}

export type ServerId = string | number;

export function toIdKey(value: unknown): string | null {
  if (typeof value === 'number' && Number.isFinite(value)) {
    return String(value);
  }
  if (typeof value === 'string') {
    const trimmed = value.trim();
    return trimmed.length > 0 ? trimmed : null;
  }
  return null;
}

export interface ServerAcademicYear {
  id: ServerId;
  startYear?: number | null;
  startsOn?: string | null;
  endedOn?: string | null;
  lockedAt?: string | null;
}

export interface ServerStudentFacets {
  gradeCounts?: Record<string, number> | null;
  subjects?: Array<{ id: ServerId; name: string; count?: number }> | null;
  classes?: Array<{ id: ServerId; name: string; count?: number }> | null;
}

export interface ServerSubject {
  id: ServerId;
  name: string;
  code?: string | null;
}

export interface ServerClassSchedule {
  id?: ServerId;
  weekday: number | string;
  shiftId?: ServerId;
  shiftName?: string;
  startTime?: string;
  endTime?: string;
  startsOn?: string | null;
  endedOn?: string | null;
  mathTopic?: string | null;
  isActive?: boolean;
}

export interface ServerClass {
  id: ServerId;
  name: string;
  type?: string | null;
  gradeLevel?: string | number | null;
  subjectId?: ServerId | null;
  subjectName?: string | null;
  subjectCode?: string | null;
  academicYearId?: ServerId | null;
  academicYearOpen?: boolean;
  assignedStudentCount?: number | null;
  mainSchedule?: ServerClassSchedule[] | null;
}

export interface ServerClassEnrollment {
  id?: ServerId;
  studentId?: ServerId;
  student?: {
    id?: ServerId;
    fullName?: string;
    gradeLevel?: string | number | null;
  } | null;
  fullName?: string;
  studentName?: string;
  gradeLevel?: string | number | null;
  status?: string;
  startsOn?: string | null;
  endedOn?: string | null;
  mathParts?: string[] | null;
}

export interface ServerExcludedSession {
  id?: ServerId;
  classId?: ServerId | null;
  date?: string | null;
  shiftId?: ServerId | null;
  reason?: string | null;
}

export interface ServerStudentStudyPeriod {
  id?: ServerId;
  branchId?: ServerId | null;
  branchName?: string | null;
  startedOn?: string | null;
  endedOn?: string | null;
}

export interface ServerStudentRecord {
  id: ServerId;
  code?: string | null;
  fullName: string;
  gradeLevel?: string | number | null;
  status?: string | null;
  /** Official Việt Bắc admission date ("Ngày bắt đầu học" in student profile) */
  firstStartedOn?: string | null;
  /** Official Việt Bắc branch study periods ("Các đợt học tại cơ sở") */
  studyPeriods?: ServerStudentStudyPeriod[] | null;
  joinedOn?: string | null;
  joinDate?: string | null;
  enrolledOn?: string | null;
  enrolledAt?: string | null;
  startsOn?: string | null;
  startDate?: string | null;
  createdAt?: string | null;
  fatherName?: string | null;
  fatherPhone?: string | null;
  motherName?: string | null;
  motherPhone?: string | null;
  otherContactName?: string | null;
  otherContactPhone?: string | null;
  enrollments?: Array<{
    id?: ServerId;
    classId?: ServerId;
    className?: string;
    subjectId?: ServerId;
    subjectName?: string;
    status?: string;
    startsOn?: string | null;
    endedOn?: string | null;
    endReason?: string | null;
    mathParts?: string[] | null;
  }>;
  classes?: Array<{
    id?: ServerId;
    classId?: ServerId;
    name?: string;
    className?: string;
    subjectId?: ServerId;
    subjectName?: string;
  }>;
}

export interface ServerTuitionSettings {
  unitPrice?: number | null;
  pricePerSession?: number | null;
  currentRate?: {
    unitPrice?: number | null;
    pricePerSession?: number | null;
    rate?: number | null;
  } | null;
  rates?: Array<{
    unitPrice?: number | null;
    pricePerSession?: number | null;
    rate?: number | null;
    effectiveFrom?: string | null;
    gradeLevel?: string | number | null;
    subjectId?: ServerId | null;
  }>;
}

export interface ServerTuitionNoticeLine {
  subjectId?: ServerId | null;
  subjectName?: string | null;
  classId?: ServerId | null;
  className?: string | null;
  plannedSessions?: number | null;
  sessions?: number | null;
  sessionCount?: number | null;
  unitPrice?: number | null;
  amount?: number | null;
  recordedAmount?: number | null;
}

export interface ServerTuitionNotice {
  id?: ServerId;
  studentId?: ServerId;
  student?: {
    id?: ServerId;
    fullName?: string;
    code?: string;
    gradeLevel?: string | number | null;
  } | null;
  studentName?: string;
  fullName?: string;
  gradeLevel?: string | number | null;
  previousBalance?: number | null;
  totalAmount?: number | null;
  status?: string | null;
  classes?: Array<{
    classId?: ServerId | null;
    name?: string | null;
    subjectId?: ServerId | null;
    subjectName?: string | null;
    sessions?: number | null;
  }>;
  lines?: ServerTuitionNoticeLine[];
  items?: ServerTuitionNoticeLine[];
}

export interface ServerTuitionDebt {
  studentId?: ServerId;
  student?: { id?: ServerId; fullName?: string } | null;
  fullName?: string;
  studentName?: string;
  debt?: number | null;
  totalDebt?: number | null;
  overdue?: number | null;
  subjectId?: ServerId | null;
  subjectName?: string | null;
  bySubject?: Array<{
    subjectId?: ServerId | null;
    subjectName?: string | null;
    debt?: number | null;
    amount?: number | null;
  }>;
}

export interface ServerTuitionVoucher {
  id?: ServerId;
  studentId?: ServerId;
  student?: { id?: ServerId; fullName?: string } | null;
  studentName?: string;
  fullName?: string;
  amount?: number | null;
  occurredOn?: string | null;
  paidAt?: string | null;
  createdByName?: string | null;
  collectorName?: string | null;
  payerName?: string | null;
  method?: string | null;
  note?: string | null;
  status?: string | null;
}

export async function fetchAcademicYears(branchId: string): Promise<ServerAcademicYear[]> {
  try {
    const data = await requestJson<{ items?: ServerAcademicYear[] } | ServerAcademicYear[]>(
      '/api/branches/current/academic-years',
      {
        headers: { 'X-Branch-Id': branchId },
      },
    );
    if (Array.isArray(data)) return data;
    return Array.isArray(data.items) ? data.items : [];
  } catch (err) {
    if (err instanceof ApiError && (err.status === 400 || err.status === 403 || err.status === 404)) {
      return [];
    }
    throw err;
  }
}

export async function fetchStudentFacets(
  branchId: string,
  status?: string,
): Promise<ServerStudentFacets | null> {
  try {
    const params = new URLSearchParams();
    if (status) params.set('status', status);
    const query = params.toString();
    return await requestJson<ServerStudentFacets>(
      query ? `/api/students/facets?${query}` : '/api/students/facets',
      {
        headers: { 'X-Branch-Id': branchId },
      },
    );
  } catch (err) {
    if (err instanceof ApiError && (err.status === 400 || err.status === 403 || err.status === 404)) {
      return null;
    }
    throw err;
  }
}

export async function fetchSubjects(branchId: string): Promise<ServerSubject[]> {
  const data = await requestJson<{ items?: ServerSubject[] } | ServerSubject[]>('/api/subjects', {
    headers: { 'X-Branch-Id': branchId },
  });
  if (Array.isArray(data)) return data;
  return Array.isArray(data.items) ? data.items : [];
}

export async function fetchClasses(
  branchId: string,
  academicYearId?: ServerId | null,
): Promise<ServerClass[]> {
  const params = new URLSearchParams();
  const yearKey = toIdKey(academicYearId);
  if (yearKey) {
    params.set('academicYearId', yearKey);
  }
  const query = params.toString();
  const data = await requestJson<{ items?: ServerClass[] } | ServerClass[]>(
    query ? `/api/classes?${query}` : '/api/classes',
    {
      headers: { 'X-Branch-Id': branchId },
    },
  );
  if (Array.isArray(data)) return data;
  return Array.isArray(data.items) ? data.items : [];
}

/** Classes of the branch's open academic year */
export async function fetchActiveBranchClasses(branchId: string): Promise<ServerClass[]> {
  const [allClassesRes, yearsRes] = await Promise.allSettled([
    fetchClasses(branchId),
    fetchAcademicYears(branchId),
  ]);

  if (allClassesRes.status === 'rejected') {
    throw allClassesRes.reason;
  }

  let classes = allClassesRes.value;
  const years = yearsRes.status === 'fulfilled' ? yearsRes.value : [];
  const openYear = years.find((y) => !y.endedOn && !y.lockedAt) ?? null;

  // Filter to currently active classes (open academic year)
  const openByFlag = classes.filter((c) => c.academicYearOpen !== false);
  if (openByFlag.length > 0) {
    classes = openByFlag;
  }

  if (openYear) {
    const openYearKey = toIdKey(openYear.id);
    if (openYearKey) {
      const inOpenYear = classes.filter((c) => toIdKey(c.academicYearId) === openYearKey);
      if (inOpenYear.length > 0) {
        classes = inOpenYear;
      }
    }
  }

  return classes;
}

export async function fetchClassSchedules(
  branchId: string,
  classId: ServerId,
): Promise<ServerClassSchedule[]> {
  const data = await requestJson<{ items?: ServerClassSchedule[] } | ServerClassSchedule[]>(
    `/api/classes/${encodeURIComponent(String(classId))}/schedules`,
    {
      headers: { 'X-Branch-Id': branchId },
    },
  );
  if (Array.isArray(data)) return data;
  return Array.isArray(data.items) ? data.items : [];
}

export async function fetchClassEnrollments(
  branchId: string,
  classId: ServerId,
  status = 'current',
): Promise<ServerClassEnrollment[]> {
  const params = new URLSearchParams({ status });
  const data = await requestJson<{ items?: ServerClassEnrollment[] } | ServerClassEnrollment[]>(
    `/api/classes/${encodeURIComponent(String(classId))}/enrollments?${params.toString()}`,
    {
      headers: { 'X-Branch-Id': branchId },
    },
  );
  if (Array.isArray(data)) return data;
  return Array.isArray(data.items) ? data.items : [];
}

export async function fetchStudentsAllPages(
  branchId: string,
  gradeLevel?: string,
): Promise<ServerStudentRecord[]> {
  const collected: ServerStudentRecord[] = [];
  const seenIds = new Set<string>();
  const pageSize = 100;

  for (let page = 1; page <= 50; page++) {
    const params = new URLSearchParams({
      page: String(page),
      pageSize: String(pageSize),
    });
    if (gradeLevel) {
      params.set('gradeLevels', gradeLevel);
    }

    const data = await requestJson<{
      items?: ServerStudentRecord[];
      students?: ServerStudentRecord[];
      total?: number;
      totalPages?: number;
    }>(`/api/students?${params.toString()}`, {
      headers: { 'X-Branch-Id': branchId },
    });

    const items = Array.isArray(data.items)
      ? data.items
      : Array.isArray(data.students)
        ? data.students
        : [];

    for (const item of items) {
      const idKey = toIdKey(item?.id);
      if (idKey && item.fullName && !seenIds.has(idKey)) {
        seenIds.add(idKey);
        collected.push(item);
      }
    }

    if (items.length < pageSize) break;
    if (typeof data.totalPages === 'number' && page >= data.totalPages) break;
    if (typeof data.total === 'number' && collected.length >= data.total) break;
  }

  return collected;
}

export async function fetchStudentDetail(
  branchId: string,
  studentId: ServerId,
): Promise<ServerStudentRecord | null> {
  try {
    return await requestJson<ServerStudentRecord>(
      `/api/students/${encodeURIComponent(String(studentId))}`,
      {
        headers: { 'X-Branch-Id': branchId },
      },
    );
  } catch (err) {
    if (err instanceof ApiError && (err.status === 400 || err.status === 403 || err.status === 404)) {
      return null;
    }
    throw err;
  }
}

export async function fetchStudentDetailsBatch(
  branchId: string,
  studentIds: string[],
  concurrency = 8,
): Promise<Map<string, ServerStudentRecord>> {
  const uniqueIds = Array.from(
    new Set(
      studentIds
        .map((id) => id.trim())
        .filter((id) => /^[a-zA-Z0-9_-]{1,64}$/.test(id) && !id.startsWith('imp_') && !id.startsWith('hoc_sinh_')),
    ),
  );
  const results = new Map<string, ServerStudentRecord>();
  if (uniqueIds.length === 0) return results;

  let cursor = 0;
  let unauthorizedErr: ApiError | null = null;
  const workerCount = Math.max(1, Math.min(concurrency, uniqueIds.length));

  const workers = Array.from({ length: workerCount }, async () => {
    while (cursor < uniqueIds.length && !unauthorizedErr) {
      const idx = cursor++;
      const id = uniqueIds[idx];
      if (!id) break;
      try {
        const detail = await fetchStudentDetail(branchId, id);
        if (detail) {
          results.set(id, detail);
        }
      } catch (err) {
        if (err instanceof ApiError && err.status === 401) {
          unauthorizedErr = err;
          break;
        }
      }
    }
  });

  await Promise.all(workers);
  if (unauthorizedErr) throw unauthorizedErr;
  return results;
}

export async function fetchMonthlyCalendar(
  branchId: string,
  from: string,
  to: string,
  classIds: ServerId[],
  view: 'detail' | 'summary' = 'detail',
): Promise<unknown> {
  const params = new URLSearchParams({ from, to, view });
  if (classIds.length > 0) {
    params.set('classIds', classIds.map((id) => String(id)).join(','));
  }
  return requestJson<unknown>(`/api/class-sessions/calendar?${params.toString()}`, {
    headers: { 'X-Branch-Id': branchId },
  });
}

export interface ServerMonthlyAttendanceSession {
  id: ServerId;
  date: string;
  shiftId?: ServerId | null;
  shiftName?: string | null;
  startTime?: string | null;
  endTime?: string | null;
  isExtra?: boolean;
  isCatchup?: boolean;
}

export interface ServerMonthlyAttendanceMark {
  sessionId: ServerId;
  status: number | null;
  note?: string | null;
  owesSession?: boolean;
  makeupFor?: unknown;
  madeUpBy?: unknown;
}

export interface ServerMonthlyAttendanceStudent {
  studentId: ServerId;
  fullName?: string | null;
  classJoin?: {
    startsOn?: string | null;
  } | null;
  classExit?: {
    endedOn?: string | null;
    reason?: string | null;
  } | null;
  attendances?: ServerMonthlyAttendanceMark[];
  unmarkedSessionIds?: ServerId[];
}

export interface ServerMonthlyAttendanceResponse {
  sessions: ServerMonthlyAttendanceSession[];
  students: ServerMonthlyAttendanceStudent[];
}

export async function fetchClassMonthlyAttendance(
  branchId: string,
  classId: ServerId,
  month: string,
): Promise<ServerMonthlyAttendanceResponse | null> {
  try {
    const params = new URLSearchParams({
      classId: String(classId),
      month,
    });
    const data = await requestJson<Partial<ServerMonthlyAttendanceResponse>>(
      `/api/class-sessions/monthly-attendance?${params.toString()}`,
      {
        headers: { 'X-Branch-Id': branchId },
      },
    );
    return {
      sessions: Array.isArray(data?.sessions) ? data.sessions : [],
      students: Array.isArray(data?.students) ? data.students : [],
    };
  } catch (err) {
    if (err instanceof ApiError && (err.status === 400 || err.status === 403 || err.status === 404)) {
      return null;
    }
    throw err;
  }
}

export async function fetchEnrollmentCatchupSchedules(
  branchId: string,
  enrollmentId: ServerId,
): Promise<ServerClassSchedule[]> {
  try {
    const data = await requestJson<{ items?: ServerClassSchedule[] } | ServerClassSchedule[]>(
      `/api/enrollments/${encodeURIComponent(String(enrollmentId))}/catchup-schedules`,
      {
        headers: { 'X-Branch-Id': branchId },
      },
    );
    if (Array.isArray(data)) return data;
    return Array.isArray(data.items) ? data.items : [];
  } catch (err) {
    if (err instanceof ApiError && (err.status === 400 || err.status === 403 || err.status === 404)) {
      return [];
    }
    throw err;
  }
}

export async function fetchNotTaughtSessions(
  branchId: string,
  from: string,
  to: string,
  classIds: ServerId[],
): Promise<ServerExcludedSession[]> {
  try {
    const params = new URLSearchParams({ from, to, page: '1', pageSize: '100' });
    if (classIds.length > 0) {
      params.set('classIds', classIds.map((id) => String(id)).join(','));
    }
    const data = await requestJson<{ items?: ServerExcludedSession[] } | ServerExcludedSession[]>(
      `/api/class-sessions/not-taught?${params.toString()}`,
      {
        headers: { 'X-Branch-Id': branchId },
      },
    );
    if (Array.isArray(data)) return data;
    return Array.isArray(data.items) ? data.items : [];
  } catch (err) {
    if (err instanceof ApiError && (err.status === 400 || err.status === 403 || err.status === 404)) {
      return [];
    }
    throw err;
  }
}

export async function fetchCancelledTuitionSessions(
  branchId: string,
  month: string,
): Promise<ServerExcludedSession[]> {
  try {
    const data = await requestJson<{ items?: ServerExcludedSession[] } | ServerExcludedSession[]>(
      `/api/tuition/periods/${encodeURIComponent(month)}/cancelled-sessions`,
      {
        headers: { 'X-Branch-Id': branchId },
      },
    );
    if (Array.isArray(data)) return data;
    return Array.isArray(data.items) ? data.items : [];
  } catch (err) {
    if (err instanceof ApiError && (err.status === 400 || err.status === 403 || err.status === 404)) {
      return [];
    }
    throw err;
  }
}

export async function fetchTuitionSettings(branchId: string): Promise<ServerTuitionSettings | null> {
  try {
    return await requestJson<ServerTuitionSettings>('/api/tuition/settings', {
      headers: { 'X-Branch-Id': branchId },
    });
  } catch (err) {
    if (err instanceof ApiError && (err.status === 400 || err.status === 403 || err.status === 404)) {
      return null;
    }
    throw err;
  }
}

export async function fetchTuitionNotices(
  branchId: string,
  month: string,
): Promise<ServerTuitionNotice[]> {
  try {
    const collected: ServerTuitionNotice[] = [];
    const pageSize = 100;
    for (let page = 1; page <= 15; page++) {
      const params = new URLSearchParams({ page: String(page), pageSize: String(pageSize) });
      const data = await requestJson<{
        items?: ServerTuitionNotice[];
        notices?: ServerTuitionNotice[];
        totalPages?: number;
      }>(`/api/tuition/periods/${encodeURIComponent(month)}/notices?${params.toString()}`, {
        headers: { 'X-Branch-Id': branchId },
      });
      const items = Array.isArray(data.items)
        ? data.items
        : Array.isArray(data.notices)
          ? data.notices
          : [];
      collected.push(...items);
      if (items.length < pageSize) break;
      if (typeof data.totalPages === 'number' && page >= data.totalPages) break;
    }
    return collected;
  } catch (err) {
    if (err instanceof ApiError && (err.status === 400 || err.status === 403 || err.status === 404)) {
      return [];
    }
    throw err;
  }
}

export async function fetchTuitionDebts(branchId: string): Promise<ServerTuitionDebt[]> {
  try {
    const collected: ServerTuitionDebt[] = [];
    const pageSize = 100;
    for (let page = 1; page <= 15; page++) {
      const params = new URLSearchParams({ page: String(page), pageSize: String(pageSize) });
      const data = await requestJson<
        { items?: ServerTuitionDebt[]; totalPages?: number } | ServerTuitionDebt[]
      >(`/api/tuition/debts?${params.toString()}`, {
        headers: { 'X-Branch-Id': branchId },
      });
      if (Array.isArray(data)) {
        collected.push(...data);
        break;
      }
      const items = Array.isArray(data.items) ? data.items : [];
      collected.push(...items);
      if (items.length < pageSize) break;
      if (typeof data.totalPages === 'number' && page >= data.totalPages) break;
    }
    return collected;
  } catch (err) {
    if (err instanceof ApiError && (err.status === 400 || err.status === 403 || err.status === 404)) {
      return [];
    }
    throw err;
  }
}

export async function fetchTuitionVouchers(
  branchId: string,
  month: string,
): Promise<ServerTuitionVoucher[]> {
  try {
    const collected: ServerTuitionVoucher[] = [];
    const pageSize = 100;
    for (let page = 1; page <= 15; page++) {
      const params = new URLSearchParams({
        month,
        page: String(page),
        pageSize: String(pageSize),
      });
      const data = await requestJson<
        { items?: ServerTuitionVoucher[]; totalPages?: number } | ServerTuitionVoucher[]
      >(`/api/tuition/vouchers?${params.toString()}`, {
        headers: { 'X-Branch-Id': branchId },
      });
      if (Array.isArray(data)) {
        collected.push(...data);
        break;
      }
      const items = Array.isArray(data.items) ? data.items : [];
      collected.push(...items);
      if (items.length < pageSize) break;
      if (typeof data.totalPages === 'number' && page >= data.totalPages) break;
    }
    return collected;
  } catch (err) {
    if (err instanceof ApiError && (err.status === 400 || err.status === 403 || err.status === 404)) {
      return [];
    }
    throw err;
  }
}

