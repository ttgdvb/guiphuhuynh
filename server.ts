import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import dotenv from 'dotenv';
import express, { type NextFunction, type Request, type Response } from 'express';

dotenv.config();

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const DEFAULT_API_BASE_URL = 'https://app.giaoducvietbac.edu.vn/api';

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

const { baseUrl: API_BASE_URL, origin: API_ORIGIN } = resolveApiBaseUrl(
  process.env.API_BASE_URL || process.env.VITE_API_BASE_URL,
);

const PROXY_COOKIE_NAME = 'vb_proxy_sid';
const SESSION_TTL_MS = 7 * 24 * 60 * 60 * 1000;
const DATE_PATTERN = /^\d{4}-\d{2}-\d{2}$/;
const ID_PATTERN = /^[a-zA-Z0-9_-]{1,64}$/;

interface SessionEntry {
  upstreamCookie: string;
  expiresAt: number;
}

const sessionStore = new Map<string, SessionEntry>();

function pruneExpiredSessions(): void {
  const now = Date.now();
  for (const [sid, entry] of sessionStore.entries()) {
    if (entry.expiresAt <= now) {
      sessionStore.delete(sid);
    }
  }
}

setInterval(pruneExpiredSessions, 15 * 60 * 1000).unref();

function parseCookies(cookieHeader: string | undefined): Record<string, string> {
  const out: Record<string, string> = {};
  if (!cookieHeader) return out;
  for (const part of cookieHeader.split(';')) {
    const idx = part.indexOf('=');
    if (idx <= 0) continue;
    const key = part.slice(0, idx).trim();
    const value = part.slice(idx + 1).trim();
    if (key) {
      try {
        out[key] = decodeURIComponent(value);
      } catch {
        out[key] = value;
      }
    }
  }
  return out;
}

function getRequestSessionId(req: Request): string | null {
  const cookies = parseCookies(req.headers.cookie);
  const fromCookie = cookies[PROXY_COOKIE_NAME];
  if (fromCookie && /^[a-f0-9]{64}$/.test(fromCookie)) {
    return fromCookie;
  }
  const fromHeader = req.header('x-proxy-session');
  if (fromHeader && /^[a-f0-9]{64}$/.test(fromHeader)) {
    return fromHeader;
  }
  return null;
}

function isHttpsRequest(req: Request): boolean {
  if (req.secure) return true;
  const proto = req.header('x-forwarded-proto');
  if (typeof proto === 'string' && proto.split(',')[0].trim() === 'https') {
    return true;
  }
  return false;
}

function setProxySessionCookie(req: Request, res: Response, sid: string): void {
  const parts = [
    `${PROXY_COOKIE_NAME}=${sid}`,
    'Path=/',
    'HttpOnly',
    `Max-Age=${Math.floor(SESSION_TTL_MS / 1000)}`,
  ];
  if (isHttpsRequest(req)) {
    parts.push('SameSite=None', 'Secure', 'Partitioned');
  } else {
    parts.push('SameSite=Lax');
  }
  res.setHeader('Set-Cookie', parts.join('; '));
}

function clearProxySessionCookie(req: Request, res: Response): void {
  const parts = [`${PROXY_COOKIE_NAME}=`, 'Path=/', 'HttpOnly', 'Max-Age=0'];
  if (isHttpsRequest(req)) {
    parts.push('SameSite=None', 'Secure', 'Partitioned');
  } else {
    parts.push('SameSite=Lax');
  }
  res.setHeader('Set-Cookie', parts.join('; '));
}

function extractUpstreamCookies(headers: Headers): string {
  const rawList =
    typeof headers.getSetCookie === 'function'
      ? headers.getSetCookie()
      : headers.get('set-cookie')
        ? [headers.get('set-cookie') as string]
        : [];

  const pairs: string[] = [];
  for (const raw of rawList) {
    const firstPart = raw.split(';')[0]?.trim();
    if (firstPart && firstPart.includes('=')) {
      pairs.push(firstPart);
    }
  }
  return pairs.join('; ');
}

function requireSameOriginMutation(req: Request, res: Response, next: NextFunction): void {
  const requestedWith = req.header('x-requested-with');
  const origin = req.header('origin');
  const host = req.header('x-forwarded-host') || req.header('host');

  if (origin && host) {
    try {
      const originHost = new URL(origin).host;
      if (originHost !== host) {
        res.status(403).json({
          error: { code: 'FORBIDDEN_ORIGIN', message: 'Yêu cầu không hợp lệ từ nguồn ngoài.' },
        });
        return;
      }
    } catch {
      res.status(403).json({
        error: { code: 'FORBIDDEN_ORIGIN', message: 'Origin không hợp lệ.' },
      });
      return;
    }
  }

  if (requestedWith !== 'XMLHttpRequest') {
    res.status(403).json({
      error: { code: 'CSRF_HEADER_REQUIRED', message: 'Thiếu header xác nhận yêu cầu hợp lệ.' },
    });
    return;
  }

  next();
}

async function forwardJson(
  upstreamUrl: string,
  options: {
    method: 'GET' | 'POST';
    cookie?: string;
    branchId?: string;
    body?: string;
  },
): Promise<{ status: number; data: unknown; upstreamCookie: string }> {
  const headers: Record<string, string> = {
    Accept: 'application/json',
    Origin: API_ORIGIN,
  };
  if (options.cookie) {
    headers.Cookie = options.cookie;
  }
  if (options.branchId) {
    headers['X-Branch-Id'] = options.branchId;
  }
  if (options.body !== undefined) {
    headers['Content-Type'] = 'application/json';
  }

  const response = await fetch(upstreamUrl, {
    method: options.method,
    headers,
    body: options.body,
  });

  const upstreamCookie = extractUpstreamCookies(response.headers);
  const text = await response.text();
  let data: unknown = null;
  if (text) {
    try {
      data = JSON.parse(text);
    } catch {
      data = { message: text };
    }
  }

  return {
    status: response.status,
    data,
    upstreamCookie,
  };
}

async function createServer(): Promise<void> {
  const app = express();
  app.set('trust proxy', 1);
  app.disable('x-powered-by');
  app.use(express.json({ limit: '64kb' }));

  app.get('/api/health', (_req, res) => {
    res.json({ ok: true });
  });

  app.post('/api/auth/login', requireSameOriginMutation, async (req, res) => {
    const body = req.body as { username?: unknown; password?: unknown } | undefined;
    const username = typeof body?.username === 'string' ? body.username.trim() : '';
    const password = typeof body?.password === 'string' ? body.password : '';

    if (!username || !password) {
      res.status(400).json({
        error: { code: 'INVALID_CREDENTIALS', message: 'Vui lòng nhập tên đăng nhập và mật khẩu.' },
      });
      return;
    }

    try {
      const upstream = await forwardJson(`${API_BASE_URL}/auth/login`, {
        method: 'POST',
        body: JSON.stringify({ username, password }),
      });

      if (upstream.status >= 200 && upstream.status < 300 && upstream.upstreamCookie) {
        const previousSid = getRequestSessionId(req);
        if (previousSid) {
          sessionStore.delete(previousSid);
        }
        const sid = crypto.randomBytes(32).toString('hex');
        sessionStore.set(sid, {
          upstreamCookie: upstream.upstreamCookie,
          expiresAt: Date.now() + SESSION_TTL_MS,
        });
        setProxySessionCookie(req, res, sid);
        res.setHeader('X-Proxy-Session', sid);
      }

      res.status(upstream.status).json(upstream.data ?? {});
    } catch {
      res.status(502).json({
        error: { code: 'UPSTREAM_UNAVAILABLE', message: 'Không thể kết nối máy chủ Việt Bắc.' },
      });
    }
  });

  app.post('/api/auth/logout', requireSameOriginMutation, async (req, res) => {
    const sid = getRequestSessionId(req);
    const entry = sid ? sessionStore.get(sid) : undefined;
    if (sid) {
      sessionStore.delete(sid);
    }
    clearProxySessionCookie(req, res);

    if (entry?.upstreamCookie) {
      try {
        await forwardJson(`${API_BASE_URL}/auth/logout`, {
          method: 'POST',
          cookie: entry.upstreamCookie,
        });
      } catch {
        // Ignore upstream logout failure after clearing local proxy session
      }
    }

    res.json({ ok: true });
  });

  function requireSessionCookie(req: Request, res: Response): { sid: string; cookie: string } | null {
    const sid = getRequestSessionId(req);
    if (!sid) {
      res.status(401).json({
        error: { code: 'MISSING_TOKEN', message: 'Phiên đăng nhập đã hết hạn. Vui lòng đăng nhập lại.' },
      });
      return null;
    }
    const entry = sessionStore.get(sid);
    if (!entry || entry.expiresAt <= Date.now()) {
      sessionStore.delete(sid);
      clearProxySessionCookie(req, res);
      res.status(401).json({
        error: { code: 'SESSION_EXPIRED', message: 'Phiên đăng nhập đã hết hạn. Vui lòng đăng nhập lại.' },
      });
      return null;
    }
    return { sid, cookie: entry.upstreamCookie };
  }

  app.get('/api/auth/me', async (req, res) => {
    const session = requireSessionCookie(req, res);
    if (!session) return;

    try {
      const upstream = await forwardJson(`${API_BASE_URL}/auth/me`, {
        method: 'GET',
        cookie: session.cookie,
      });

      if (upstream.status === 401) {
        sessionStore.delete(session.sid);
        clearProxySessionCookie(req, res);
      }

      res.status(upstream.status).json(upstream.data ?? {});
    } catch {
      res.status(502).json({
        error: { code: 'UPSTREAM_UNAVAILABLE', message: 'Không thể kiểm tra phiên đăng nhập.' },
      });
    }
  });

  app.get('/api/branches', async (req, res) => {
    const session = requireSessionCookie(req, res);
    if (!session) return;

    try {
      const upstream = await forwardJson(`${API_BASE_URL}/branches`, {
        method: 'GET',
        cookie: session.cookie,
      });

      if (upstream.status === 401) {
        sessionStore.delete(session.sid);
        clearProxySessionCookie(req, res);
      }

      res.status(upstream.status).json(upstream.data ?? {});
    } catch {
      res.status(502).json({
        error: { code: 'UPSTREAM_UNAVAILABLE', message: 'Không thể tải danh sách cơ sở.' },
      });
    }
  });

  app.get('/api/class-sessions', async (req, res) => {
    const session = requireSessionCookie(req, res);
    if (!session) return;

    const date = typeof req.query.date === 'string' ? req.query.date.trim() : '';
    const branchId = (req.header('x-branch-id') || '').trim();

    if (!DATE_PATTERN.test(date)) {
      res.status(400).json({
        error: { code: 'INVALID_DATE', message: 'Định dạng ngày phải là YYYY-MM-DD.' },
      });
      return;
    }
    if (!ID_PATTERN.test(branchId)) {
      res.status(400).json({
        error: { code: 'INVALID_BRANCH', message: 'Thiếu hoặc sai mã cơ sở (X-Branch-Id).' },
      });
      return;
    }

    try {
      const url = new URL(`${API_BASE_URL}/class-sessions`);
      url.searchParams.set('date', date);

      const upstream = await forwardJson(url.toString(), {
        method: 'GET',
        cookie: session.cookie,
        branchId,
      });

      if (upstream.status === 401) {
        sessionStore.delete(session.sid);
        clearProxySessionCookie(req, res);
      }

      res.status(upstream.status).json(upstream.data ?? {});
    } catch {
      res.status(502).json({
        error: { code: 'UPSTREAM_UNAVAILABLE', message: 'Không thể tải danh sách lớp và ca học.' },
      });
    }
  });

  app.get('/api/class-sessions/attendance', async (req, res) => {
    const session = requireSessionCookie(req, res);
    if (!session) return;

    const classId = typeof req.query.classId === 'string' ? req.query.classId.trim() : '';
    const shiftId = typeof req.query.shiftId === 'string' ? req.query.shiftId.trim() : '';
    const date = typeof req.query.date === 'string' ? req.query.date.trim() : '';
    const extra = typeof req.query.extra === 'string' ? req.query.extra.trim() : '';
    const branchId = (req.header('x-branch-id') || '').trim();

    if (!ID_PATTERN.test(classId) || !ID_PATTERN.test(shiftId)) {
      res.status(400).json({
        error: { code: 'INVALID_PARAMS', message: 'Thiếu hoặc sai classId / shiftId.' },
      });
      return;
    }
    if (!DATE_PATTERN.test(date)) {
      res.status(400).json({
        error: { code: 'INVALID_DATE', message: 'Định dạng ngày phải là YYYY-MM-DD.' },
      });
      return;
    }
    if (!ID_PATTERN.test(branchId)) {
      res.status(400).json({
        error: { code: 'INVALID_BRANCH', message: 'Thiếu hoặc sai mã cơ sở (X-Branch-Id).' },
      });
      return;
    }

    try {
      const url = new URL(`${API_BASE_URL}/class-sessions/attendance`);
      url.searchParams.set('classId', classId);
      url.searchParams.set('shiftId', shiftId);
      url.searchParams.set('date', date);
      if (extra === 'true') {
        url.searchParams.set('extra', 'true');
      }

      const upstream = await forwardJson(url.toString(), {
        method: 'GET',
        cookie: session.cookie,
        branchId,
      });

      if (upstream.status === 401) {
        sessionStore.delete(session.sid);
        clearProxySessionCookie(req, res);
      }

      res.status(upstream.status).json(upstream.data ?? {});
    } catch {
      res.status(502).json({
        error: { code: 'UPSTREAM_UNAVAILABLE', message: 'Không thể tải danh sách điểm danh của ca học.' },
      });
    }
  });

  app.get('/api/users', async (req, res) => {
    const session = requireSessionCookie(req, res);
    if (!session) return;

    const branchId = (req.header('x-branch-id') || '').trim();
    if (!ID_PATTERN.test(branchId)) {
      res.status(400).json({
        error: { code: 'INVALID_BRANCH', message: 'Thiếu hoặc sai mã cơ sở (X-Branch-Id).' },
      });
      return;
    }

    try {
      const upstream = await forwardJson(`${API_BASE_URL}/users`, {
        method: 'GET',
        cookie: session.cookie,
        branchId,
      });

      if (upstream.status === 401) {
        sessionStore.delete(session.sid);
        clearProxySessionCookie(req, res);
      }

      res.status(upstream.status).json(upstream.data ?? {});
    } catch {
      res.status(502).json({
        error: { code: 'UPSTREAM_UNAVAILABLE', message: 'Không thể tải danh sách nhân sự cơ sở.' },
      });
    }
  });

  app.get('/api/staff-profiles', async (req, res) => {
    const session = requireSessionCookie(req, res);
    if (!session) return;

    const branchId = (req.header('x-branch-id') || '').trim();
    if (!ID_PATTERN.test(branchId)) {
      res.status(400).json({
        error: { code: 'INVALID_BRANCH', message: 'Thiếu hoặc sai mã cơ sở (X-Branch-Id).' },
      });
      return;
    }

    try {
      const url = new URL(`${API_BASE_URL}/staff-profiles`);
      const page = typeof req.query.page === 'string' ? req.query.page.trim() : '';
      const pageSize = typeof req.query.pageSize === 'string' ? req.query.pageSize.trim() : '';
      if (/^\d+$/.test(page)) url.searchParams.set('page', page);
      if (/^\d+$/.test(pageSize)) url.searchParams.set('pageSize', pageSize);

      const upstream = await forwardJson(url.toString(), {
        method: 'GET',
        cookie: session.cookie,
        branchId,
      });

      if (upstream.status === 401) {
        sessionStore.delete(session.sid);
        clearProxySessionCookie(req, res);
      }

      res.status(upstream.status).json(upstream.data ?? {});
    } catch {
      res.status(502).json({
        error: { code: 'UPSTREAM_UNAVAILABLE', message: 'Không thể tải hồ sơ nhân sự.' },
      });
    }
  });

  if (process.env.NODE_ENV !== 'production') {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(__dirname, 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      const indexHtml = path.join(distDir, 'index.html');
      if (fs.existsSync(indexHtml)) {
        res.sendFile(indexHtml);
      } else {
        res.status(404).send('Not Found');
      }
    });
  }

  const port = Number(process.env.PORT) || 3000;
  app.listen(port, '0.0.0.0', () => {
    console.log(`Server listening on http://0.0.0.0:${port}`);
  });
}

createServer().catch((err) => {
  console.error('Failed to start server:', err instanceof Error ? err.message : err);
  process.exit(1);
});
