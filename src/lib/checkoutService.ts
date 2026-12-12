import {
  Timestamp,
  collection,
  doc,
  getDoc,
  getDocs,
  limit,
  query,
  serverTimestamp,
  setDoc,
  updateDoc,
  where,
  writeBatch,
} from 'firebase/firestore';
import { db } from '../firebase';
import type { BranchUser, CheckoutSession, StaffCheckoutRecord } from '../types/report';
import { handleFirestoreError, OperationType } from './firestoreErrors';

const COLLECTION_NAME = 'staff_checkouts';
const STAFF_DIRECTORY_COLLECTION = 'branch_staff';

const TWO_DAYS_MS = 2 * 24 * 60 * 60 * 1000;

const SAFE_ID_PATTERN = /^[a-zA-Z0-9_-]{1,64}$/;
const WORK_DATE_PATTERN = /^\d{4}-\d{2}-\d{2}$/;
const YEAR_MONTH_PATTERN = /^\d{4}-\d{2}$/;
const TIME_24H_PATTERN = /^([01]\d|2[0-3]):[0-5]\d$/;
const VALID_SESSIONS: ReadonlySet<CheckoutSession> = new Set([
  'morning',
  'afternoon',
  'evening',
]);

export function inferSessionFromTime(checkoutTime?: string): CheckoutSession {
  if (checkoutTime && TIME_24H_PATTERN.test(checkoutTime)) {
    const [h, m] = checkoutTime.split(':').map(Number);
    const totalMinutes = h * 60 + m;
    if (totalMinutes < 12 * 60 + 30) return 'morning';
    if (totalMinutes < 18 * 60) return 'afternoon';
    return 'evening';
  }
  return 'afternoon';
}

export function buildCheckoutDocId(
  branchId: string,
  workDate: string,
  session: CheckoutSession,
  vbUserId: string,
): string {
  return `${branchId}_${workDate}_${session}_${vbUserId}`;
}

export interface SaveStaffCheckoutInput {
  branchId: string;
  workDate: string;
  session: CheckoutSession;
  vbUserId: string;
  vbUsername: string;
  staffCode: string;
  staffName: string;
  checkoutTime: string;
}

export interface BranchStaffDirectoryRecord {
  id: string;
  branchId: string;
  vbUserId: string;
  username?: string;
  fullName: string;
  staffCode: string;
  position: string;
  isActive: boolean;
}

function extractMillis(ts: unknown): number | null {
  if (!ts) return null;
  if (ts instanceof Timestamp) return ts.toMillis();
  if (ts instanceof Date) return ts.getTime();
  if (typeof ts === 'object') {
    const maybe = ts as { toMillis?: () => number; seconds?: number };
    if (typeof maybe.toMillis === 'function') {
      return maybe.toMillis();
    }
    if (typeof maybe.seconds === 'number') {
      return maybe.seconds * 1000;
    }
  }
  return null;
}

export function isCheckoutExpired(
  record: { expiresAt?: unknown; createdAt?: unknown },
  nowMs: number = Date.now(),
): boolean {
  const expiresMs = extractMillis(record.expiresAt);
  if (expiresMs !== null) {
    return expiresMs <= nowMs;
  }

  const createdMs = extractMillis(record.createdAt);
  if (createdMs !== null) {
    return nowMs - createdMs >= TWO_DAYS_MS;
  }

  return false;
}

export async function saveStaffCheckoutForDay(input: SaveStaffCheckoutInput): Promise<void> {
  const branchId = input.branchId.trim();
  const workDate = input.workDate.trim();
  const yearMonth = workDate.slice(0, 7);
  const session = input.session;
  const vbUserId = input.vbUserId.trim();
  const vbUsername = input.vbUsername.trim().slice(0, 100);
  const staffCode = input.staffCode.trim().slice(0, 64);
  const staffName = input.staffName.trim().slice(0, 150);
  const checkoutTime = input.checkoutTime.trim();

  if (!SAFE_ID_PATTERN.test(branchId)) {
    throw new Error('Mã cơ sở không hợp lệ.');
  }
  if (!WORK_DATE_PATTERN.test(workDate) || !YEAR_MONTH_PATTERN.test(yearMonth)) {
    throw new Error('Ngày làm việc không hợp lệ.');
  }
  if (!VALID_SESSIONS.has(session)) {
    throw new Error('Buổi báo giờ về không hợp lệ.');
  }
  if (!SAFE_ID_PATTERN.test(vbUserId)) {
    throw new Error('Mã nhân sự không hợp lệ.');
  }
  if (!vbUsername || !staffName) {
    throw new Error('Thiếu thông tin tên nhân sự.');
  }
  if (!TIME_24H_PATTERN.test(checkoutTime)) {
    throw new Error('Giờ về phải đúng định dạng 24 giờ (HH:mm).');
  }

  const expiresAt = Timestamp.fromMillis(Date.now() + TWO_DAYS_MS);
  const docId = buildCheckoutDocId(branchId, workDate, session, vbUserId);
  const docRef = doc(db, COLLECTION_NAME, docId);
  const path = `${COLLECTION_NAME}/${docId}`;

  let exists = false;
  try {
    const existingSnap = await getDoc(docRef);
    exists = existingSnap.exists();
  } catch (error) {
    handleFirestoreError(error, OperationType.GET, path);
  }

  if (!exists) {
    try {
      await setDoc(docRef, {
        branchId,
        workDate,
        yearMonth,
        session,
        vbUserId,
        vbUsername,
        staffCode,
        staffName,
        checkoutTime,
        expiresAt,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    } catch (error) {
      handleFirestoreError(error, OperationType.CREATE, path);
    }
  } else {
    try {
      await updateDoc(docRef, {
        checkoutTime,
        staffName,
        staffCode,
        vbUsername,
        expiresAt,
        updatedAt: serverTimestamp(),
      });
    } catch (error) {
      handleFirestoreError(error, OperationType.UPDATE, path);
    }
  }
}

export async function listDailyStaffCheckouts(
  branchId: string,
  workDate: string,
): Promise<StaffCheckoutRecord[]> {
  if (!SAFE_ID_PATTERN.test(branchId) || !WORK_DATE_PATTERN.test(workDate)) {
    return [];
  }

  try {
    const q = query(
      collection(db, COLLECTION_NAME),
      where('branchId', '==', branchId),
      where('workDate', '==', workDate),
      limit(500),
    );
    const snap = await getDocs(q);
    const nowMs = Date.now();
    const results: StaffCheckoutRecord[] = [];
    for (const d of snap.docs) {
      const rawData = d.data() as Omit<StaffCheckoutRecord, 'id' | 'session'> & {
        session?: unknown;
      };
      if (!isCheckoutExpired(rawData, nowMs)) {
        const resolvedSession: CheckoutSession =
          typeof rawData.session === 'string' && VALID_SESSIONS.has(rawData.session as CheckoutSession)
            ? (rawData.session as CheckoutSession)
            : inferSessionFromTime(rawData.checkoutTime);
        results.push({
          id: d.id,
          ...rawData,
          session: resolvedSession,
        });
      }
    }
    return results;
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, COLLECTION_NAME);
  }
}

export async function cleanupExpiredStaffCheckouts(branchId: string): Promise<number> {
  if (!SAFE_ID_PATTERN.test(branchId)) return 0;

  let snap;
  try {
    const q = query(
      collection(db, COLLECTION_NAME),
      where('branchId', '==', branchId),
      limit(500),
    );
    snap = await getDocs(q);
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, COLLECTION_NAME);
  }

  const nowMs = Date.now();
  const expiredRefs = snap.docs
    .filter((d) => isCheckoutExpired(d.data() as { expiresAt?: unknown; createdAt?: unknown }, nowMs))
    .map((d) => d.ref);

  if (expiredRefs.length === 0) return 0;

  let deleted = 0;
  for (let i = 0; i < expiredRefs.length; i += 400) {
    const chunk = expiredRefs.slice(i, i + 400);
    const batch = writeBatch(db);
    for (const ref of chunk) {
      batch.delete(ref);
    }
    try {
      await batch.commit();
      deleted += chunk.length;
    } catch (error) {
      handleFirestoreError(error, OperationType.DELETE, COLLECTION_NAME);
    }
  }
  return deleted;
}

export async function listBranchStaffDirectory(
  branchId: string,
): Promise<BranchStaffDirectoryRecord[]> {
  if (!SAFE_ID_PATTERN.test(branchId)) return [];

  try {
    const q = query(
      collection(db, STAFF_DIRECTORY_COLLECTION),
      where('branchId', '==', branchId),
      limit(500),
    );
    const snap = await getDocs(q);
    return snap.docs.map((d) => ({
      id: d.id,
      ...(d.data() as Omit<BranchStaffDirectoryRecord, 'id'>),
    }));
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, STAFF_DIRECTORY_COLLECTION);
  }
}

export async function syncBranchStaffDirectory(
  branchId: string,
  apiUsers: BranchUser[],
  existingDirectory: BranchStaffDirectoryRecord[],
): Promise<void> {
  if (!SAFE_ID_PATTERN.test(branchId) || apiUsers.length === 0) return;

  const existingByUserId = new Map<string, BranchStaffDirectoryRecord>();
  for (const item of existingDirectory) {
    existingByUserId.set(item.vbUserId, item);
  }

  const pendingOps: Array<{
    docKey: string;
    isUpdate: boolean;
    payload: {
      branchId: string;
      vbUserId: string;
      username: string;
      fullName: string;
      staffCode: string;
      position: string;
      isActive: boolean;
      updatedAt: ReturnType<typeof serverTimestamp>;
    };
  }> = [];

  for (const user of apiUsers) {
    const vbUserId = String(user.id).trim();
    if (!SAFE_ID_PATTERN.test(vbUserId)) continue;

    const fullName = (user.fullName || user.username || '').trim().slice(0, 150);
    const username = (user.username || String(user.id)).trim().slice(0, 100);
    if (!fullName || !username) continue;

    const staffCode = (user.staffProfile?.code || '').trim().slice(0, 64);
    const position = (user.staffProfile?.position || '').trim().slice(0, 100);
    const isActive = user.isActive !== false;

    const existing = existingByUserId.get(vbUserId);
    if (
      existing &&
      existing.username === username &&
      existing.fullName === fullName &&
      existing.staffCode === staffCode &&
      existing.position === position &&
      existing.isActive === isActive
    ) {
      continue;
    }

    const docKey = `${branchId}_${vbUserId}`;
    pendingOps.push({
      docKey,
      isUpdate: Boolean(existing),
      payload: {
        branchId,
        vbUserId,
        username,
        fullName,
        staffCode,
        position,
        isActive,
        updatedAt: serverTimestamp(),
      },
    });
  }

  if (pendingOps.length === 0) return;

  for (let i = 0; i < pendingOps.length; i += 400) {
    const chunk = pendingOps.slice(i, i + 400);
    const batch = writeBatch(db);
    for (const op of chunk) {
      const ref = doc(db, STAFF_DIRECTORY_COLLECTION, op.docKey);
      if (op.isUpdate) {
        batch.update(ref, {
          username: op.payload.username,
          fullName: op.payload.fullName,
          staffCode: op.payload.staffCode,
          position: op.payload.position,
          isActive: op.payload.isActive,
          updatedAt: op.payload.updatedAt,
        });
      } else {
        batch.set(ref, op.payload);
      }
    }
    try {
      await batch.commit();
    } catch (error) {
      handleFirestoreError(error, OperationType.WRITE, STAFF_DIRECTORY_COLLECTION);
    }
  }
}
