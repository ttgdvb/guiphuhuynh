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
  classId: number,
  shiftId: number,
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
