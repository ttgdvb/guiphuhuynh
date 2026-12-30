import type { IncomingMessage, ServerResponse } from 'node:http';

const DEFAULT_API_BASE_URL = 'https://app.giaoducvietbac.edu.vn/api';
const DATE_PATTERN = /^\d{4}-\d{2}-\d{2}$/;
const MONTH_PATTERN = /^\d{4}-\d{2}$/;
const ID_PATTERN = /^[a-zA-Z0-9_-]{1,64}$/;
const INT_PATTERN = /^\d{1,5}$/;
const CSV_INT_PATTERN = /^\d+(,\d+)*$/;
const MAX_BODY_BYTES = 64 * 1024;

interface VercelRequest extends IncomingMessage {
  body?: unknown;
}

function resolveApiBaseUrl(rawUrl: string | undefined): { baseUrl: string; origin: string } {
  const candidate = (rawUrl || DEFAULT_API_BASE_URL).trim().replace(/\/+$/, '');
  let parsed: URL;
  try {
    parsed = new URL(candidate);
  } catch {
    throw new Error('API_BASE_URL không hợp lệ');
  }
  if (parsed.protocol !== 'https:' && parsed.protocol !== 'http:') {
    throw new Error('API_BASE_URL chỉ hỗ trợ HTTP hoặc HTTPS');
  }
  const normalized = parsed.toString().replace(/\/+$/, '');
  const baseUrl = normalized.endsWith('/api') ? normalized : `${normalized}/api`;
  return {
    baseUrl,
    origin: parsed.origin,
  };
}

function sendJson(res: ServerResponse, status: number, payload: unknown): void {
  res.statusCode = status;
  res.setHeader('Content-Type', 'application/json; charset=utf-8');
  res.setHeader('Cache-Control', 'no-store');
  res.end(JSON.stringify(payload));
}

function getHeader(req: IncomingMessage, name: string): string {
  const raw = req.headers[name.toLowerCase()];
  if (Array.isArray(raw)) return raw[0] ?? '';
  return typeof raw === 'string' ? raw : '';
}

function validateSameOriginPost(req: IncomingMessage): { ok: boolean; code?: string; message?: string } {
  const origin = getHeader(req, 'origin');
  const host = getHeader(req, 'x-forwarded-host') || getHeader(req, 'host');
  const requestedWith = getHeader(req, 'x-requested-with');

  if (origin && host) {
    try {
      const originHost = new URL(origin).host;
      if (originHost !== host) {
        return {
          ok: false,
          code: 'FORBIDDEN_ORIGIN',
          message: 'Yêu cầu không hợp lệ từ nguồn ngoài.',
        };
      }
    } catch {
      return {
        ok: false,
        code: 'FORBIDDEN_ORIGIN',
        message: 'Origin không hợp lệ.',
      };
    }
  }

  if (requestedWith !== 'XMLHttpRequest') {
    return {
      ok: false,
      code: 'CSRF_HEADER_REQUIRED',
      message: 'Thiếu header xác nhận yêu cầu hợp lệ.',
    };
  }

  return { ok: true };
}

async function readJsonBody(req: VercelRequest): Promise<unknown> {
  if (req.body !== undefined && req.body !== null) {
    if (typeof req.body === 'string') {
      return req.body ? JSON.parse(req.body) : {};
    }
    return req.body;
  }

  const chunks: Buffer[] = [];
  let totalBytes = 0;
  for await (const chunk of req) {
    const buf = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk);
    totalBytes += buf.length;
    if (totalBytes > MAX_BODY_BYTES) {
      throw new Error('BODY_TOO_LARGE');
    }
    chunks.push(buf);
  }
  const raw = Buffer.concat(chunks).toString('utf8').trim();
  if (!raw) return {};
  return JSON.parse(raw);
}

function forwardSetCookies(upstreamHeaders: Headers, res: ServerResponse): void {
  const cookies =
    typeof upstreamHeaders.getSetCookie === 'function'
      ? upstreamHeaders.getSetCookie()
      : upstreamHeaders.get('set-cookie')
        ? [upstreamHeaders.get('set-cookie') as string]
        : [];

  if (cookies.length > 0) {
    res.setHeader('Set-Cookie', cookies);
  }
}

async function forwardToBackend(
  upstreamUrl: string,
  options: {
    method: 'GET' | 'POST';
    apiOrigin: string;
    cookieHeader: string;
    branchId?: string;
    body?: string;
  },
  res: ServerResponse,
): Promise<void> {
  const headers: Record<string, string> = {
    Accept: 'application/json',
    Origin: options.apiOrigin,
  };
  if (options.cookieHeader) {
    headers.Cookie = options.cookieHeader;
  }
  if (options.branchId) {
    headers['X-Branch-Id'] = options.branchId;
  }
  if (options.body !== undefined) {
    headers['Content-Type'] = 'application/json';
  }

  const upstreamRes = await fetch(upstreamUrl, {
    method: options.method,
    headers,
    body: options.body,
  });

  forwardSetCookies(upstreamRes.headers, res);
  const text = await upstreamRes.text();
  let data: unknown = {};
  if (text) {
    try {
      data = JSON.parse(text);
    } catch {
      data = { message: text };
    }
  }
  sendJson(res, upstreamRes.status, data);
}

export default async function handler(req: VercelRequest, res: ServerResponse): Promise<void> {
  let apiBaseUrl: string;
  let apiOrigin: string;
  try {
    const resolved = resolveApiBaseUrl(process.env.API_BASE_URL || process.env.VITE_API_BASE_URL);
    apiBaseUrl = resolved.baseUrl;
    apiOrigin = resolved.origin;
  } catch (err) {
    sendJson(res, 500, {
      error: {
        code: 'INVALID_API_CONFIG',
        message: err instanceof Error ? err.message : 'Cấu hình API_BASE_URL không hợp lệ.',
      },
    });
    return;
  }

  const method = (req.method || 'GET').toUpperCase();
  const parsedUrl = new URL(req.url || '/api/proxy', 'http://localhost');
  const rawPathParam = parsedUrl.searchParams.get('__vb_path');
  parsedUrl.searchParams.delete('__vb_path');

  const routePath = (
    rawPathParam ?? parsedUrl.pathname.replace(/^\/api\/?/, '')
  ).replace(/^\/+|\/+$/g, '');

  const cookieHeader = getHeader(req, 'cookie');

  if (method === 'GET' && routePath === 'health') {
    sendJson(res, 200, { ok: true });
    return;
  }

  if (method === 'POST' && routePath === 'auth/login') {
    const csrfCheck = validateSameOriginPost(req);
    if (!csrfCheck.ok) {
      sendJson(res, 403, { error: { code: csrfCheck.code, message: csrfCheck.message } });
      return;
    }

    let parsedBody: unknown;
    try {
      parsedBody = await readJsonBody(req);
    } catch (err) {
      const tooLarge = err instanceof Error && err.message === 'BODY_TOO_LARGE';
      sendJson(res, tooLarge ? 413 : 400, {
        error: { code: 'INVALID_BODY', message: 'Dữ liệu đăng nhập không hợp lệ.' },
      });
      return;
    }

    const bodyObj = (parsedBody ?? {}) as { username?: unknown; password?: unknown };
    const username = typeof bodyObj.username === 'string' ? bodyObj.username.trim() : '';
    const password = typeof bodyObj.password === 'string' ? bodyObj.password : '';

    if (!username || !password) {
      sendJson(res, 400, {
        error: {
          code: 'INVALID_CREDENTIALS',
          message: 'Vui lòng nhập tên đăng nhập và mật khẩu.',
        },
      });
      return;
    }

    try {
      await forwardToBackend(
        `${apiBaseUrl}/auth/login`,
        {
          method: 'POST',
          apiOrigin,
          cookieHeader,
          body: JSON.stringify({ username, password }),
        },
        res,
      );
    } catch {
      sendJson(res, 502, {
        error: { code: 'UPSTREAM_UNAVAILABLE', message: 'Không thể kết nối máy chủ Việt Bắc.' },
      });
    }
    return;
  }

  if (method === 'POST' && routePath === 'auth/logout') {
    const csrfCheck = validateSameOriginPost(req);
    if (!csrfCheck.ok) {
      sendJson(res, 403, { error: { code: csrfCheck.code, message: csrfCheck.message } });
      return;
    }

    try {
      await forwardToBackend(
        `${apiBaseUrl}/auth/logout`,
        {
          method: 'POST',
          apiOrigin,
          cookieHeader,
          body: JSON.stringify({}),
        },
        res,
      );
    } catch {
      sendJson(res, 200, { ok: true });
    }
    return;
  }

  if (method === 'GET' && routePath === 'auth/me') {
    try {
      await forwardToBackend(
        `${apiBaseUrl}/auth/me`,
        { method: 'GET', apiOrigin, cookieHeader },
        res,
      );
    } catch {
      sendJson(res, 502, {
        error: { code: 'UPSTREAM_UNAVAILABLE', message: 'Không thể kiểm tra phiên đăng nhập.' },
      });
    }
    return;
  }

  if (method === 'GET' && routePath === 'branches') {
    try {
      await forwardToBackend(
        `${apiBaseUrl}/branches`,
        { method: 'GET', apiOrigin, cookieHeader },
        res,
      );
    } catch {
      sendJson(res, 502, {
        error: { code: 'UPSTREAM_UNAVAILABLE', message: 'Không thể tải danh sách cơ sở.' },
      });
    }
    return;
  }

  if (method === 'GET' && routePath === 'class-sessions') {
    const date = (parsedUrl.searchParams.get('date') || '').trim();
    const branchId = getHeader(req, 'x-branch-id').trim();

    if (!DATE_PATTERN.test(date)) {
      sendJson(res, 400, {
        error: { code: 'INVALID_DATE', message: 'Định dạng ngày phải là YYYY-MM-DD.' },
      });
      return;
    }
    if (!ID_PATTERN.test(branchId)) {
      sendJson(res, 400, {
        error: { code: 'INVALID_BRANCH', message: 'Thiếu hoặc sai mã cơ sở (X-Branch-Id).' },
      });
      return;
    }

    try {
      const target = new URL(`${apiBaseUrl}/class-sessions`);
      target.searchParams.set('date', date);
      await forwardToBackend(
        target.toString(),
        { method: 'GET', apiOrigin, cookieHeader, branchId },
        res,
      );
    } catch {
      sendJson(res, 502, {
        error: { code: 'UPSTREAM_UNAVAILABLE', message: 'Không thể tải danh sách lớp và ca học.' },
      });
    }
    return;
  }

  if (method === 'GET' && routePath === 'class-sessions/attendance') {
    const classId = (parsedUrl.searchParams.get('classId') || '').trim();
    const shiftId = (parsedUrl.searchParams.get('shiftId') || '').trim();
    const date = (parsedUrl.searchParams.get('date') || '').trim();
    const extra = (parsedUrl.searchParams.get('extra') || '').trim();
    const branchId = getHeader(req, 'x-branch-id').trim();

    if (!ID_PATTERN.test(classId) || !ID_PATTERN.test(shiftId)) {
      sendJson(res, 400, {
        error: { code: 'INVALID_PARAMS', message: 'Thiếu hoặc sai classId / shiftId.' },
      });
      return;
    }
    if (!DATE_PATTERN.test(date)) {
      sendJson(res, 400, {
        error: { code: 'INVALID_DATE', message: 'Định dạng ngày phải là YYYY-MM-DD.' },
      });
      return;
    }
    if (!ID_PATTERN.test(branchId)) {
      sendJson(res, 400, {
        error: { code: 'INVALID_BRANCH', message: 'Thiếu hoặc sai mã cơ sở (X-Branch-Id).' },
      });
      return;
    }

    try {
      const target = new URL(`${apiBaseUrl}/class-sessions/attendance`);
      target.searchParams.set('classId', classId);
      target.searchParams.set('shiftId', shiftId);
      target.searchParams.set('date', date);
      if (extra === 'true') {
        target.searchParams.set('extra', 'true');
      }
      await forwardToBackend(
        target.toString(),
        { method: 'GET', apiOrigin, cookieHeader, branchId },
        res,
      );
    } catch {
      sendJson(res, 502, {
        error: {
          code: 'UPSTREAM_UNAVAILABLE',
          message: 'Không thể tải danh sách điểm danh của ca học.',
        },
      });
    }
    return;
  }

  if (method === 'GET' && routePath === 'users') {
    const branchId = getHeader(req, 'x-branch-id').trim();
    if (!ID_PATTERN.test(branchId)) {
      sendJson(res, 400, {
        error: { code: 'INVALID_BRANCH', message: 'Thiếu hoặc sai mã cơ sở (X-Branch-Id).' },
      });
      return;
    }

    try {
      await forwardToBackend(
        `${apiBaseUrl}/users`,
        { method: 'GET', apiOrigin, cookieHeader, branchId },
        res,
      );
    } catch {
      sendJson(res, 502, {
        error: { code: 'UPSTREAM_UNAVAILABLE', message: 'Không thể tải danh sách nhân sự cơ sở.' },
      });
    }
    return;
  }

  if (method === 'GET' && routePath === 'staff-profiles') {
    const branchId = getHeader(req, 'x-branch-id').trim();
    if (!ID_PATTERN.test(branchId)) {
      sendJson(res, 400, {
        error: { code: 'INVALID_BRANCH', message: 'Thiếu hoặc sai mã cơ sở (X-Branch-Id).' },
      });
      return;
    }

    try {
      const target = new URL(`${apiBaseUrl}/staff-profiles`);
      const page = (parsedUrl.searchParams.get('page') || '').trim();
      const pageSize = (parsedUrl.searchParams.get('pageSize') || '').trim();
      if (/^\d+$/.test(page)) target.searchParams.set('page', page);
      if (/^\d+$/.test(pageSize)) target.searchParams.set('pageSize', pageSize);
      await forwardToBackend(
        target.toString(),
        { method: 'GET', apiOrigin, cookieHeader, branchId },
        res,
      );
    } catch {
      sendJson(res, 502, {
        error: { code: 'UPSTREAM_UNAVAILABLE', message: 'Không thể tải hồ sơ nhân sự.' },
      });
    }
    return;
  }

  if (method === 'GET' && (
    routePath === 'branches/current/academic-years' ||
    routePath === 'students/facets' ||
    routePath === 'students' ||
    /^students\/[a-zA-Z0-9_-]{1,64}$/.test(routePath) ||
    routePath === 'subjects' ||
    routePath === 'classes' ||
    routePath === 'class-sessions/calendar' ||
    routePath === 'class-sessions/not-taught' ||
    routePath === 'class-sessions/monthly-attendance' ||
    routePath === 'tuition/settings' ||
    routePath === 'tuition/debts' ||
    routePath === 'tuition/vouchers' ||
    /^classes\/[a-zA-Z0-9_-]{1,64}\/(schedules|enrollments)$/.test(routePath) ||
    /^enrollments\/[a-zA-Z0-9_-]{1,64}\/catchup-schedules$/.test(routePath) ||
    /^tuition\/periods\/\d{4}-\d{2}\/(notices|cancelled-sessions)$/.test(routePath)
  )) {
    const branchId = getHeader(req, 'x-branch-id').trim();
    if (!ID_PATTERN.test(branchId)) {
      sendJson(res, 400, {
        error: { code: 'INVALID_BRANCH', message: 'Thiếu hoặc sai mã cơ sở (X-Branch-Id).' },
      });
      return;
    }

    const target = new URL(`${apiBaseUrl}/${routePath}`);

    if (routePath === 'class-sessions/monthly-attendance') {
      const classId = (parsedUrl.searchParams.get('classId') || '').trim();
      const month = (parsedUrl.searchParams.get('month') || '').trim();
      if (!ID_PATTERN.test(classId)) {
        sendJson(res, 400, {
          error: { code: 'INVALID_PARAMS', message: 'Thiếu hoặc sai mã lớp (classId).' },
        });
        return;
      }
      if (!MONTH_PATTERN.test(month)) {
        sendJson(res, 400, {
          error: { code: 'INVALID_MONTH', message: 'Tháng phải có định dạng YYYY-MM.' },
        });
        return;
      }
      target.searchParams.set('classId', classId);
      target.searchParams.set('month', month);
    } else if (routePath === 'class-sessions/calendar') {
      const from = (parsedUrl.searchParams.get('from') || '').trim();
      const to = (parsedUrl.searchParams.get('to') || '').trim();
      const view = (parsedUrl.searchParams.get('view') || 'summary').trim();
      const classIds = (parsedUrl.searchParams.get('classIds') || '').trim();
      if (!DATE_PATTERN.test(from) || !DATE_PATTERN.test(to)) {
        sendJson(res, 400, {
          error: { code: 'INVALID_DATE', message: 'Khoảng ngày from/to phải có định dạng YYYY-MM-DD.' },
        });
        return;
      }
      target.searchParams.set('from', from);
      target.searchParams.set('to', to);
      if (view === 'summary' || view === 'detail') target.searchParams.set('view', view);
      if (classIds && /^[a-zA-Z0-9_-]+(,[a-zA-Z0-9_-]+)*$/.test(classIds)) {
        target.searchParams.set('classIds', classIds);
      }
    } else if (routePath === 'class-sessions/not-taught') {
      const from = (parsedUrl.searchParams.get('from') || '').trim();
      const to = (parsedUrl.searchParams.get('to') || '').trim();
      const classIds = (parsedUrl.searchParams.get('classIds') || '').trim();
      const page = (parsedUrl.searchParams.get('page') || '').trim();
      const pageSize = (parsedUrl.searchParams.get('pageSize') || '').trim();
      if (DATE_PATTERN.test(from)) target.searchParams.set('from', from);
      if (DATE_PATTERN.test(to)) target.searchParams.set('to', to);
      if (classIds && /^[a-zA-Z0-9_-]+(,[a-zA-Z0-9_-]+)*$/.test(classIds)) {
        target.searchParams.set('classIds', classIds);
      }
      if (INT_PATTERN.test(page)) target.searchParams.set('page', page);
      if (INT_PATTERN.test(pageSize)) target.searchParams.set('pageSize', pageSize);
    } else {
      const page = (parsedUrl.searchParams.get('page') || '').trim();
      const pageSize = (parsedUrl.searchParams.get('pageSize') || '').trim();
      const gradeLevel = (parsedUrl.searchParams.get('gradeLevel') || '').trim();
      const gradeLevels = (parsedUrl.searchParams.get('gradeLevels') || '').trim();
      const academicYearId = (parsedUrl.searchParams.get('academicYearId') || '').trim();
      const status = (parsedUrl.searchParams.get('status') || '').trim();
      const month = (parsedUrl.searchParams.get('month') || '').trim();
      const search = (parsedUrl.searchParams.get('search') || '').trim().slice(0, 100);
      if (INT_PATTERN.test(page)) target.searchParams.set('page', page);
      if (INT_PATTERN.test(pageSize)) target.searchParams.set('pageSize', pageSize);
      if (/^[0-9a-zA-Z_-]{1,16}$/.test(gradeLevel)) target.searchParams.set('gradeLevel', gradeLevel);
      if (CSV_INT_PATTERN.test(gradeLevels)) target.searchParams.set('gradeLevels', gradeLevels);
      if (ID_PATTERN.test(academicYearId) && routePath === 'classes') {
        target.searchParams.set('academicYearId', academicYearId);
      }
      if (/^[a-zA-Z0-9_-]{1,32}$/.test(status)) target.searchParams.set('status', status);
      if (MONTH_PATTERN.test(month)) target.searchParams.set('month', month);
      if (search && routePath === 'students') target.searchParams.set('search', search);
    }

    try {
      await forwardToBackend(
        target.toString(),
        { method: 'GET', apiOrigin, cookieHeader, branchId },
        res,
      );
    } catch {
      sendJson(res, 502, {
        error: { code: 'UPSTREAM_UNAVAILABLE', message: 'Không thể tải dữ liệu từ máy chủ Việt Bắc.' },
      });
    }
    return;
  }

  sendJson(res, 404, {
    error: { code: 'NOT_FOUND', message: 'API route không tồn tại.' },
  });
}
