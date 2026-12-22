import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  Calendar,
  CheckCircle2,
  Download,
  Images,
  Moon,
  RefreshCw,
  Save,
  Search,
  Sun,
  Sunset,
  X,
} from 'lucide-react';
import { ApiError, fetchBranchUsers, fetchStaffProfilesAllPages } from '../lib/api';
import {
  downloadAllCheckoutImages,
  exportStaffCheckoutsToImages,
  type GeneratedCheckoutImage,
} from '../lib/checkoutImageExport';
import {
  type BranchStaffDirectoryRecord,
  cleanupExpiredStaffCheckouts,
  listBranchStaffDirectory,
  listDailyStaffCheckouts,
  saveStaffCheckoutForDay,
  syncBranchStaffDirectory,
} from '../lib/checkoutService';
import type { StaffCheckoutsExportInput } from '../lib/excelExport';
import { formatDisplayDate, getTodayVietnamDate } from '../lib/reportLogic';
import type {
  AuthUser,
  Branch,
  BranchUser,
  CheckoutSession,
  StaffCheckoutRecord,
} from '../types/report';
import { CheckoutImagesModal } from './CheckoutImagesModal';

const SESSION_OPTIONS: Array<{
  key: CheckoutSession;
  label: string;
  placeholder: string;
}> = [
  { key: 'morning', label: 'Sáng', placeholder: '11:30' },
  { key: 'afternoon', label: 'Chiều', placeholder: '17:30' },
  { key: 'evening', label: 'Tối', placeholder: '20:30' },
];

function getDefaultCheckoutSession(): CheckoutSession {
  try {
    const parts = new Intl.DateTimeFormat('en-GB', {
      timeZone: 'Asia/Ho_Chi_Minh',
      hour: '2-digit',
      minute: '2-digit',
      hour12: false,
    }).formatToParts(new Date());
    const hour = Number(parts.find((p) => p.type === 'hour')?.value ?? '17');
    const minute = Number(parts.find((p) => p.type === 'minute')?.value ?? '0');
    const totalMinutes = hour * 60 + minute;
    if (totalMinutes < 12 * 60 + 30) return 'morning';
    if (totalMinutes < 18 * 60) return 'afternoon';
    return 'evening';
  } catch {
    return 'afternoon';
  }
}

function isAdminUser(user: AuthUser | null): boolean {
  if (!user) return false;
  const role = (user.role || '').trim().toLowerCase();
  if (role === 'admin') return true;
  if (Array.isArray(user.permissions) && user.permissions.includes('admin.access')) {
    return true;
  }
  return false;
}

export function normalizeCheckoutTimeInput(raw: string): string | null {
  const cleaned = raw
    .trim()
    .toLowerCase()
    .replace(/[h.]/g, ':')
    .replace(/\s+/g, '');

  if (!cleaned) return null;

  let hourStr = '';
  let minuteStr = '';

  if (cleaned.includes(':')) {
    const parts = cleaned.split(':');
    if (parts.length !== 2) return null;
    hourStr = parts[0];
    minuteStr = parts[1] === '' ? '00' : parts[1];
  } else if (/^\d{1,2}$/.test(cleaned)) {
    hourStr = cleaned;
    minuteStr = '00';
  } else if (/^\d{3}$/.test(cleaned)) {
    hourStr = cleaned.slice(0, 1);
    minuteStr = cleaned.slice(1);
  } else if (/^\d{4}$/.test(cleaned)) {
    hourStr = cleaned.slice(0, 2);
    minuteStr = cleaned.slice(2);
  } else {
    return null;
  }

  if (!/^\d{1,2}$/.test(hourStr) || !/^\d{1,2}$/.test(minuteStr)) {
    return null;
  }

  const hour = Number(hourStr);
  const minute = Number(minuteStr);
  if (!Number.isInteger(hour) || !Number.isInteger(minute) || hour < 0 || hour > 23 || minute < 0 || minute > 59) {
    return null;
  }

  return `${String(hour).padStart(2, '0')}:${String(minute).padStart(2, '0')}`;
}

interface StaffCheckoutViewProps {
  user: AuthUser;
  branches: Branch[];
  branchesLoading: boolean;
  selectedBranchId: string;
  onBranchChange: (branchId: string) => void;
  onExportDataChange?: (payload: StaffCheckoutsExportInput | null) => void;
  onRequestExport?: () => void;
  exporting?: boolean;
}

interface AccountRow {
  vbUserId: string;
  username: string;
  fullName: string;
  staffCode: string;
  isCurrentUser: boolean;
}

export function StaffCheckoutView({
  user,
  branches,
  branchesLoading,
  selectedBranchId,
  onBranchChange,
  onExportDataChange,
  onRequestExport,
  exporting = false,
}: StaffCheckoutViewProps) {
  const isAdmin = isAdminUser(user);

  const [workDate, setWorkDate] = useState<string>(() => getTodayVietnamDate());
  const [selectedSession, setSelectedSession] = useState<CheckoutSession>(() =>
    getDefaultCheckoutSession(),
  );
  const [searchQuery, setSearchQuery] = useState('');
  const [draftTimes, setDraftTimes] = useState<Record<string, string>>({});
  const [savingUserId, setSavingUserId] = useState<string | null>(null);
  const [saveMessage, setSaveMessage] = useState<string | null>(null);
  const [saveError, setSaveError] = useState<string | null>(null);

  const [branchUsers, setBranchUsers] = useState<BranchUser[]>([]);
  const [firestoreDirectory, setFirestoreDirectory] = useState<BranchStaffDirectoryRecord[]>([]);
  const [checkouts, setCheckouts] = useState<StaffCheckoutRecord[]>([]);
  const [tableLoading, setTableLoading] = useState(false);
  const [tableError, setTableError] = useState<string | null>(null);
  const [exportingImages, setExportingImages] = useState(false);
  const [imagePageSize, setImagePageSize] = useState<number>(20);
  const [generatedImages, setGeneratedImages] = useState<GeneratedCheckoutImage[] | null>(null);
  const [generatedImagesSessionLabel, setGeneratedImagesSessionLabel] = useState<string>('');

  const cleanedBranchesRef = useRef<Set<string>>(new Set());

  const availableBranches = useMemo(() => {
    if (isAdmin) return branches;
    if (user.branchId != null) {
      const own = branches.filter((b) => b.id === String(user.branchId));
      if (own.length > 0) return own;
    }
    return branches.length > 0 ? [branches[0]] : [];
  }, [isAdmin, branches, user.branchId]);

  const effectiveBranchId = useMemo(() => {
    if (!isAdmin) {
      return availableBranches[0]?.id ?? '';
    }
    if (selectedBranchId && availableBranches.some((b) => b.id === selectedBranchId)) {
      return selectedBranchId;
    }
    const primary = availableBranches.find((b) => b.isPrimary) ?? availableBranches[0];
    return primary?.id ?? '';
  }, [isAdmin, availableBranches, selectedBranchId]);

  useEffect(() => {
    if (effectiveBranchId && effectiveBranchId !== selectedBranchId) {
      onBranchChange(effectiveBranchId);
    }
  }, [effectiveBranchId, selectedBranchId, onBranchChange]);

  useEffect(() => {
    if (!effectiveBranchId || cleanedBranchesRef.current.has(effectiveBranchId)) return;
    cleanedBranchesRef.current.add(effectiveBranchId);
    void cleanupExpiredStaffCheckouts(effectiveBranchId).catch(() => {
      // Background cleanup; UI also filters expired records
    });
  }, [effectiveBranchId]);

  const loadDailyBoard = useCallback(async () => {
    if (!effectiveBranchId || !workDate) {
      setBranchUsers([]);
      setCheckouts([]);
      setFirestoreDirectory([]);
      return;
    }

    setTableLoading(true);
    setTableError(null);

    try {
      const fetchApiStaff = async (): Promise<BranchUser[]> => {
        try {
          const users = await fetchBranchUsers(effectiveBranchId);
          if (users.length > 0) return users;
        } catch (err) {
          if (err instanceof ApiError && err.status === 401) throw err;
        }
        try {
          return await fetchStaffProfilesAllPages(effectiveBranchId);
        } catch (err) {
          if (err instanceof ApiError && err.status === 401) throw err;
          return [];
        }
      };

      const [apiResult, checkoutsResult, directoryResult] = await Promise.allSettled([
        fetchApiStaff(),
        listDailyStaffCheckouts(effectiveBranchId, workDate),
        listBranchStaffDirectory(effectiveBranchId),
      ]);

      if (
        apiResult.status === 'rejected' &&
        apiResult.reason instanceof ApiError &&
        apiResult.reason.status === 401
      ) {
        return;
      }

      const apiStaff = apiResult.status === 'fulfilled' ? apiResult.value : [];
      setBranchUsers(apiStaff);

      const existingDir = directoryResult.status === 'fulfilled' ? directoryResult.value : [];
      setFirestoreDirectory(existingDir);

      if (checkoutsResult.status === 'fulfilled') {
        setCheckouts(checkoutsResult.value);
      } else {
        const err = checkoutsResult.reason;
        setTableError(
          err instanceof Error ? err.message : 'Không thể tải danh sách giờ về từ Firebase.',
        );
        setCheckouts([]);
      }

      if (apiStaff.length > 0) {
        syncBranchStaffDirectory(effectiveBranchId, apiStaff, existingDir).catch(() => {
          // Best-effort sync so non-admin logins also see full branch account list
        });
      }
    } catch (err) {
      if (err instanceof ApiError && err.status === 401) return;
      setTableError(
        err instanceof Error ? err.message : 'Không thể tải danh sách nhân sự của cơ sở.',
      );
    } finally {
      setTableLoading(false);
    }
  }, [effectiveBranchId, workDate]);

  useEffect(() => {
    setDraftTimes({});
    void loadDailyBoard();
  }, [loadDailyBoard]);

  const checkoutMapsBySession = useMemo(() => {
    const maps: Record<CheckoutSession, Map<string, StaffCheckoutRecord>> = {
      morning: new Map(),
      afternoon: new Map(),
      evening: new Map(),
    };
    for (const rec of checkouts) {
      const targetMap = maps[rec.session];
      const existing = targetMap.get(rec.vbUserId);
      const isSessionScopedDoc = rec.id.includes(`_${rec.session}_`);
      if (!existing || isSessionScopedDoc) {
        targetMap.set(rec.vbUserId, rec);
      }
    }
    return maps;
  }, [checkouts]);

  const checkoutByUserId = checkoutMapsBySession[selectedSession];

  const activeSessionOption =
    SESSION_OPTIONS.find((opt) => opt.key === selectedSession) ?? SESSION_OPTIONS[1];

  const accountRows: AccountRow[] = useMemo(() => {
    const map = new Map<string, AccountRow>();
    const currentId = String(user.id);
    const currentUsername = (user.username || '').trim().toLowerCase();
    const currentFullName = (user.fullName || user.username || '').trim().toLowerCase();

    const isSameAsLoggedIn = (idStr: string, username: string, fullName: string) => {
      if (idStr === currentId) return true;
      if (currentUsername && username.trim().toLowerCase() === currentUsername) return true;
      if (currentFullName && fullName.trim().toLowerCase() === currentFullName) return true;
      return false;
    };

    for (const dir of firestoreDirectory) {
      if (!dir.isActive) continue;
      const username = dir.username || dir.staffCode || dir.vbUserId;
      const isMe = isSameAsLoggedIn(dir.vbUserId, username, dir.fullName);
      const targetId = isMe ? currentId : dir.vbUserId;
      map.set(targetId, {
        vbUserId: targetId,
        username,
        fullName: dir.fullName,
        staffCode: dir.staffCode || '',
        isCurrentUser: isMe,
      });
    }

    for (const u of branchUsers) {
      if (u.isActive === false) continue;
      const idStr = String(u.id);
      const fullName = (u.fullName || u.username || '').trim();
      if (!fullName) continue;
      const username = u.username || idStr;
      const isMe = isSameAsLoggedIn(idStr, username, fullName);
      const targetId = isMe ? currentId : idStr;
      map.set(targetId, {
        vbUserId: targetId,
        username,
        fullName,
        staffCode: (u.staffProfile?.code || '').trim(),
        isCurrentUser: isMe,
      });
    }

    for (const rec of checkouts) {
      if (!map.has(rec.vbUserId)) {
        const isMe = isSameAsLoggedIn(rec.vbUserId, rec.vbUsername, rec.staffName);
        map.set(rec.vbUserId, {
          vbUserId: rec.vbUserId,
          username: rec.vbUsername || rec.vbUserId,
          fullName: rec.staffName || rec.vbUsername,
          staffCode: rec.staffCode || '',
          isCurrentUser: isMe,
        });
      }
    }

    if (!map.has(currentId)) {
      map.set(currentId, {
        vbUserId: currentId,
        username: user.username,
        fullName: user.fullName || user.username,
        staffCode: '',
        isCurrentUser: true,
      });
    }

    return Array.from(map.values()).sort((a, b) => a.fullName.localeCompare(b.fullName, 'vi'));
  }, [branchUsers, firestoreDirectory, checkouts, user.id, user.fullName, user.username]);

  const filteredRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return accountRows;
    return accountRows.filter((row) => row.fullName.toLowerCase().includes(q));
  }, [accountRows, searchQuery]);

  const draftKeyFor = (vbUserId: string) => `${selectedSession}:${vbUserId}`;

  const handleTimeDraftChange = (vbUserId: string, nextValue: string) => {
    setSaveMessage(null);
    setSaveError(null);
    const key = draftKeyFor(vbUserId);
    setDraftTimes((prev) => ({
      ...prev,
      [key]: nextValue,
    }));
  };

  const handleTimeBlur = (staff: AccountRow) => {
    const key = draftKeyFor(staff.vbUserId);
    const raw = draftTimes[key];
    if (raw === undefined || !raw.trim()) return;
    const normalized = normalizeCheckoutTimeInput(raw);
    if (normalized) {
      setDraftTimes((prev) => ({
        ...prev,
        [key]: normalized,
      }));
    }
  };

  const handleSaveRow = async (staff: AccountRow) => {
    if (!effectiveBranchId || !workDate || savingUserId) return;

    const key = draftKeyFor(staff.vbUserId);
    const savedRec = checkoutByUserId.get(staff.vbUserId);
    const rawInput = draftTimes[key] ?? savedRec?.checkoutTime ?? '';
    const normalized = normalizeCheckoutTimeInput(rawInput);

    if (!normalized) {
      setSaveMessage(null);
      setSaveError(
        `Giờ về buổi ${activeSessionOption.label} của ${staff.fullName} chưa đúng định dạng 24 giờ (ví dụ ${activeSessionOption.placeholder}).`,
      );
      return;
    }

    setSaveError(null);
    setSaveMessage(null);
    setSavingUserId(staff.vbUserId);

    try {
      await saveStaffCheckoutForDay({
        branchId: effectiveBranchId,
        workDate,
        session: selectedSession,
        vbUserId: staff.vbUserId,
        vbUsername: staff.username || staff.vbUserId,
        staffCode: staff.staffCode,
        staffName: staff.fullName,
        checkoutTime: normalized,
      });

      setDraftTimes((prev) => ({
        ...prev,
        [key]: normalized,
      }));
      setSaveMessage(
        `Đã lưu giờ về buổi ${activeSessionOption.label} (${normalized}) cho ${staff.fullName} ngày ${formatDisplayDate(workDate)}.`,
      );
      await loadDailyBoard();
    } catch (err) {
      setSaveError(
        err instanceof Error ? err.message : 'Lưu giờ về thất bại. Vui lòng thử lại.',
      );
    } finally {
      setSavingUserId(null);
    }
  };

  const activeBranch =
    availableBranches.find((b) => b.id === effectiveBranchId) ??
    branches.find((b) => b.id === effectiveBranchId) ??
    null;

  useEffect(() => {
    if (!onExportDataChange) return;
    if (!effectiveBranchId || !workDate || tableLoading || accountRows.length === 0) {
      onExportDataChange(null);
      return;
    }
    onExportDataChange({
      branchName: activeBranch?.name ?? 'Co_so',
      workDate,
      sessionLabel: activeSessionOption.label,
      rows: accountRows.map((staff, index) => ({
        stt: index + 1,
        fullName: staff.fullName,
        checkoutTime: checkoutByUserId.get(staff.vbUserId)?.checkoutTime ?? '',
      })),
    });
  }, [
    onExportDataChange,
    effectiveBranchId,
    activeBranch,
    workDate,
    activeSessionOption.label,
    tableLoading,
    accountRows,
    checkoutByUserId,
  ]);

  const canExportTable = Boolean(
    effectiveBranchId && workDate && !tableLoading && !exporting && accountRows.length > 0,
  );

  const canExportImages = Boolean(
    effectiveBranchId && workDate && !tableLoading && !exportingImages && accountRows.length > 0,
  );

  const handleExportImages = async (
    pageSizeOverride?: number,
    shouldAutoDownload = true,
  ) => {
    if (!canExportImages) return;
    const targetPageSize = pageSizeOverride ?? imagePageSize;
    setSaveError(null);
    setExportingImages(true);
    try {
      const images = await exportStaffCheckoutsToImages(
        {
          branchName: activeBranch?.name ?? 'Co_so',
          workDate,
          sessionLabel: activeSessionOption.label,
          rows: accountRows.map((staff, index) => ({
            stt: index + 1,
            fullName: staff.fullName,
            checkoutTime: checkoutByUserId.get(staff.vbUserId)?.checkoutTime ?? '',
          })),
        },
        targetPageSize,
      );
      setGeneratedImagesSessionLabel(activeSessionOption.label);
      setGeneratedImages(images);
      if (shouldAutoDownload) {
        void downloadAllCheckoutImages(images);
      }
    } catch (err) {
      setSaveError(
        err instanceof Error ? err.message : 'Xuất file ảnh thất bại. Vui lòng thử lại.',
      );
    } finally {
      setExportingImages(false);
    }
  };

  const handleCheckoutImagePageSizeChange = (nextSize: number) => {
    setImagePageSize(nextSize);
    if (generatedImages) {
      void handleExportImages(nextSize, false);
    }
  };

  return (
    <div className="space-y-4">
      {/* Top Controls */}
      <section className="bg-white rounded-xl border border-slate-200 shadow-xs p-5 space-y-4">
        <div className="flex flex-wrap items-start justify-between gap-4 pb-3 border-b border-slate-100">
          <div>
            <h1 className="text-base font-bold text-slate-900">
              Báo giờ về — {activeBranch ? activeBranch.name : 'Đang xác định cơ sở'}
            </h1>
            <p className="text-xs text-slate-500 mt-0.5">
              Tìm tên của bạn, nhập giờ về (VD: 18:15) và ấn Lưu · Dữ liệu lưu trên Firebase và tự xóa sau 2 ngày
            </p>
          </div>

          {effectiveBranchId && (
            <button
              type="button"
              onClick={() => void loadDailyBoard()}
              disabled={tableLoading}
              className="inline-flex items-center gap-1.5 text-xs font-medium text-teal-700 hover:text-teal-800 disabled:opacity-50 whitespace-nowrap shrink-0"
            >
              <RefreshCw
                className={`w-3.5 h-3.5 ${tableLoading ? 'animate-spin' : ''}`}
                aria-hidden="true"
              />
              Tải lại
            </button>
          )}
        </div>

        <div className="grid grid-cols-1 md:grid-cols-12 gap-3.5 items-end">
          <div className="md:col-span-4 space-y-1.5">
            <label htmlFor="checkout-branch" className="block text-xs font-semibold text-slate-700">
              Cơ sở đang đăng nhập
            </label>
            {isAdmin ? (
              <select
                id="checkout-branch"
                value={effectiveBranchId}
                onChange={(e) => {
                  setSaveMessage(null);
                  setSaveError(null);
                  onBranchChange(e.target.value);
                }}
                disabled={branchesLoading || availableBranches.length === 0}
                className="w-full h-10 rounded-lg border border-slate-300 bg-white px-3 text-sm text-slate-900 focus:border-teal-600 focus:outline-none focus:ring-2 focus:ring-teal-600/20 disabled:bg-slate-50"
              >
                <option value="">
                  {branchesLoading ? 'Đang tải cơ sở...' : '-- Chọn cơ sở --'}
                </option>
                {availableBranches.map((branch) => (
                  <option key={branch.id} value={branch.id}>
                    {branch.name}
                  </option>
                ))}
              </select>
            ) : (
              <div
                id="checkout-branch"
                className="h-10 px-3 rounded-lg border border-slate-200 bg-slate-50 flex items-center text-sm font-medium text-slate-800"
              >
                {branchesLoading
                  ? 'Đang tải cơ sở...'
                  : activeBranch?.name || 'Chưa xác định cơ sở'}
              </div>
            )}
          </div>

          <div className="md:col-span-3 space-y-1.5">
            <label htmlFor="checkout-date" className="block text-xs font-semibold text-slate-700">
              Ngày làm việc
            </label>
            <div className="relative">
              <Calendar
                className="w-4 h-4 text-slate-400 pointer-events-none absolute left-3 top-1/2 -translate-y-1/2"
                aria-hidden="true"
              />
              <input
                id="checkout-date"
                type="date"
                value={workDate}
                onChange={(e) => {
                  if (e.target.value) {
                    setSaveMessage(null);
                    setSaveError(null);
                    setWorkDate(e.target.value);
                  }
                }}
                className="w-full h-10 rounded-lg border border-slate-300 bg-white pl-9 pr-3 text-sm text-slate-900 font-mono-tabular focus:border-teal-600 focus:outline-none focus:ring-2 focus:ring-teal-600/20"
              />
            </div>
          </div>

          <div className="md:col-span-5 space-y-1.5">
            <label htmlFor="checkout-search" className="block text-xs font-semibold text-slate-700">
              Tìm tên của bạn
            </label>
            <div className="flex items-center gap-2">
              <div className="relative flex-1">
                <Search
                  className="w-4 h-4 text-slate-400 pointer-events-none absolute left-3 top-1/2 -translate-y-1/2"
                  aria-hidden="true"
                />
                <input
                  id="checkout-search"
                  type="text"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  placeholder="Nhập họ tên..."
                  className="w-full h-10 rounded-lg border border-slate-300 bg-white pl-9 pr-8 text-sm text-slate-900 placeholder:text-slate-400 focus:border-teal-600 focus:outline-none focus:ring-2 focus:ring-teal-600/20"
                />
                {searchQuery && (
                  <button
                    type="button"
                    onClick={() => setSearchQuery('')}
                    aria-label="Xóa tìm kiếm"
                    className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600"
                  >
                    <X className="w-4 h-4" aria-hidden="true" />
                  </button>
                )}
              </div>
              <button
                type="button"
                onClick={() => setSearchQuery(user.fullName || user.username)}
                className="h-10 px-3 rounded-lg border border-slate-300 bg-white text-xs font-semibold text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0"
              >
                Tìm tên tôi
              </button>
            </div>
          </div>
        </div>

        {saveError && (
          <div
            role="alert"
            className="rounded-lg border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs text-red-800"
          >
            {saveError}
          </div>
        )}

        {saveMessage && (
          <div
            role="status"
            className="flex items-center gap-2 rounded-lg border border-teal-200 bg-teal-50 px-3.5 py-2.5 text-xs text-teal-900"
          >
            <CheckCircle2 className="w-4 h-4 text-teal-700 shrink-0" aria-hidden="true" />
            <span>{saveMessage}</span>
          </div>
        )}
      </section>

      {/* Compact Table: Sáng / Chiều / Tối + STT | HỌ TÊN | GIỜ VỀ | THAO TÁC */}
      <section className="w-full max-w-2xl bg-white rounded-xl border border-slate-200 shadow-xs overflow-hidden">
        {/* Session Switcher: Sáng | Chiều | Tối */}
        <div
          role="tablist"
          aria-label="Chọn buổi báo giờ về"
          className="grid grid-cols-3 border-b border-slate-200 bg-slate-50/80"
        >
          {SESSION_OPTIONS.map((opt) => {
            const isActive = opt.key === selectedSession;
            const reportedInSession = checkoutMapsBySession[opt.key].size;
            const SessionIcon =
              opt.key === 'morning' ? Sun : opt.key === 'afternoon' ? Sunset : Moon;

            return (
              <button
                key={opt.key}
                type="button"
                role="tab"
                aria-selected={isActive}
                onClick={() => {
                  setSelectedSession(opt.key);
                  setSaveMessage(null);
                  setSaveError(null);
                }}
                className={`relative flex items-center justify-center gap-2 py-3 px-3 text-sm font-semibold transition-colors border-r last:border-r-0 border-slate-200 ${
                  isActive
                    ? 'bg-white text-teal-700'
                    : 'text-slate-600 hover:bg-white/60 hover:text-slate-900'
                }`}
              >
                <SessionIcon
                  className={`w-4 h-4 shrink-0 ${isActive ? 'text-teal-700' : 'text-slate-400'}`}
                  aria-hidden="true"
                />
                <span>{opt.label}</span>
                <span
                  className={`text-xs font-mono-tabular ${
                    isActive ? 'text-teal-700' : 'text-slate-400'
                  }`}
                >
                  ({reportedInSession})
                </span>
                {isActive && (
                  <span
                    aria-hidden="true"
                    className="absolute inset-x-0 bottom-0 h-0.5 bg-teal-700"
                  />
                )}
              </button>
            );
          })}
        </div>

        <div className="px-4 py-3 border-b border-slate-100 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600">
          <span>
            Buổi <strong className="text-slate-900">{activeSessionOption.label}</strong> · Ngày{' '}
            <strong className="font-mono-tabular text-slate-900">{formatDisplayDate(workDate)}</strong> ·{' '}
            <strong className="font-mono-tabular text-slate-900">{accountRows.length}</strong> nhân sự ·{' '}
            <strong className="font-mono-tabular text-teal-700">{checkoutByUserId.size}</strong> đã báo giờ về
          </span>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <div className="inline-flex items-center shrink-0">
              <select
                value={imagePageSize}
                onChange={(e) => setImagePageSize(Number(e.target.value))}
                disabled={exportingImages}
                aria-label="Số nhân sự mỗi ảnh"
                title="Số nhân sự tối đa trên mỗi ảnh"
                className="h-8 rounded-l-lg border border-r-0 border-slate-300 bg-slate-50 px-2 text-xs font-semibold text-slate-700 font-mono-tabular focus:bg-white focus:outline-none focus:ring-2 focus:ring-teal-600 focus:z-10 disabled:opacity-60"
              >
                {[10, 20, 30].map((size) => (
                  <option key={size} value={size}>
                    {size}/ảnh
                  </option>
                ))}
              </select>
              <button
                type="button"
                onClick={() => void handleExportImages()}
                disabled={!canExportImages}
                title={`Xuất buổi ${activeSessionOption.label} thành nhiều ảnh PNG (tối đa ${imagePageSize} nhân sự mỗi ảnh)`}
                className="h-8 inline-flex items-center gap-1.5 rounded-r-lg border border-slate-300 bg-white px-3 text-xs font-semibold text-slate-700 hover:bg-slate-50 transition-colors disabled:bg-slate-100 disabled:text-slate-400 disabled:border-slate-200 disabled:cursor-not-allowed whitespace-nowrap shrink-0"
              >
                <Images className="w-3.5 h-3.5" aria-hidden="true" />
                {exportingImages ? 'Đang tạo ảnh...' : 'Xuất ảnh'}
              </button>
            </div>
            {onRequestExport && (
              <button
                type="button"
                onClick={onRequestExport}
                disabled={!canExportTable}
                className="h-8 inline-flex items-center gap-1.5 rounded-lg bg-teal-700 px-3 text-xs font-semibold text-white hover:bg-teal-800 transition-colors disabled:bg-slate-200 disabled:text-slate-500 disabled:cursor-not-allowed whitespace-nowrap shrink-0"
              >
                <Download className="w-3.5 h-3.5" aria-hidden="true" />
                {exporting ? 'Đang tạo Excel...' : 'Xuất Excel'}
              </button>
            )}
          </div>
        </div>

        {!effectiveBranchId ? (
          <div className="p-10 text-center text-sm text-slate-500">
            Vui lòng chọn cơ sở để xem danh sách và báo giờ về.
          </div>
        ) : tableLoading ? (
          <div className="p-10 text-center text-sm text-slate-500">
            Đang tải danh sách nhân sự của cơ sở...
          </div>
        ) : tableError ? (
          <div className="p-8 text-center space-y-3">
            <p className="text-sm text-red-700">{tableError}</p>
            <button
              type="button"
              onClick={() => void loadDailyBoard()}
              className="h-9 inline-flex items-center rounded-lg border border-slate-300 bg-white px-3.5 text-sm font-medium text-slate-700 hover:bg-slate-50"
            >
              Thử lại
            </button>
          </div>
        ) : filteredRows.length === 0 ? (
          <div className="p-10 text-center text-sm text-slate-500">
            Không tìm thấy nhân sự nào khớp với &ldquo;{searchQuery}&rdquo;.
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-sm">
              <thead>
                <tr className="bg-slate-100 text-slate-700 text-xs">
                  <th className="w-12 px-2.5 py-2.5 text-center font-bold border-b border-r border-slate-200">
                    STT
                  </th>
                  <th className="w-56 px-3.5 py-2.5 text-left font-bold border-b border-r border-slate-200">
                    HỌ TÊN
                  </th>
                  <th className="w-32 px-3 py-2.5 text-center font-bold border-b border-r border-slate-200">
                    GIỜ VỀ
                  </th>
                  <th className="w-28 px-3 py-2.5 text-center font-bold border-b border-slate-200">
                    THAO TÁC
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200 bg-white">
                {filteredRows.map((staff, idx) => {
                  const savedRec = checkoutByUserId.get(staff.vbUserId);
                  const inputValue =
                    draftTimes[draftKeyFor(staff.vbUserId)] ?? savedRec?.checkoutTime ?? '';
                  const isSavingThis = savingUserId === staff.vbUserId;

                  return (
                    <tr
                      key={`${selectedSession}_${staff.vbUserId}`}
                      className={staff.isCurrentUser ? 'bg-red-50/45' : 'hover:bg-slate-50/70'}
                    >
                      <td
                        className={`px-2.5 py-2 text-center border-r border-slate-200 font-mono-tabular text-xs ${
                          staff.isCurrentUser ? 'text-red-700 font-bold' : 'text-slate-600'
                        }`}
                      >
                        {idx + 1}
                      </td>
                      <td className="px-3.5 py-2 border-r border-slate-200">
                        <span
                          className={
                            staff.isCurrentUser
                              ? 'font-bold text-red-600'
                              : 'font-medium text-slate-900'
                          }
                        >
                          {staff.fullName}
                        </span>
                      </td>
                      <td className="px-2.5 py-1.5 text-center border-r border-slate-200">
                        <input
                          type="text"
                          inputMode="numeric"
                          maxLength={5}
                          placeholder={activeSessionOption.placeholder}
                          aria-label={`Giờ về buổi ${activeSessionOption.label} của ${staff.fullName}`}
                          value={inputValue}
                          onChange={(e) => handleTimeDraftChange(staff.vbUserId, e.target.value)}
                          onBlur={() => handleTimeBlur(staff)}
                          onKeyDown={(e) => {
                            if (e.key === 'Enter') {
                              e.preventDefault();
                              void handleSaveRow(staff);
                            }
                          }}
                          className="w-full h-9 rounded-lg border border-slate-300 bg-white px-2 text-sm text-center text-slate-900 font-mono-tabular placeholder:text-slate-400 focus:border-teal-600 focus:outline-none focus:ring-2 focus:ring-teal-600/20"
                        />
                      </td>
                      <td className="px-2.5 py-1.5 text-center">
                        <button
                          type="button"
                          onClick={() => void handleSaveRow(staff)}
                          disabled={Boolean(savingUserId) || !inputValue.trim()}
                          className="h-9 w-full inline-flex items-center justify-center gap-1.5 rounded-lg bg-teal-700 px-2.5 text-xs font-semibold text-white hover:bg-teal-800 transition-colors disabled:bg-slate-200 disabled:text-slate-500 disabled:cursor-not-allowed whitespace-nowrap"
                        >
                          <Save className="w-3.5 h-3.5" aria-hidden="true" />
                          {isSavingThis ? 'Đang lưu...' : savedRec ? 'Cập nhật' : 'Lưu'}
                        </button>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </section>

      {generatedImages && (
        <CheckoutImagesModal
          images={generatedImages}
          sessionLabel={generatedImagesSessionLabel}
          pageSize={imagePageSize}
          onPageSizeChange={handleCheckoutImagePageSizeChange}
          regenerating={exportingImages}
          onClose={() => setGeneratedImages(null)}
        />
      )}
    </div>
  );
}
