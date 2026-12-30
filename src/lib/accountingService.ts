import {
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
import type {
  AccountingBranchConfig,
  AccountingGradeLayout,
  AccountingLedgerRow,
  AccountingStudentProfile,
} from '../types/accounting';
import { handleFirestoreError, OperationType } from './firestoreErrors';

const CONFIGS_COLLECTION = 'accounting_configs';
const PROFILES_COLLECTION = 'accounting_student_profiles';
const ENTRIES_COLLECTION = 'accounting_entries';
const GRADE_LAYOUTS_COLLECTION = 'accounting_grade_layouts';

const SAFE_ID_PATTERN = /^[a-zA-Z0-9_-]{1,64}$/;
const GRADE_PATTERN = /^[a-zA-Z0-9_-]{1,16}$/;
const YEAR_MONTH_PATTERN = /^\d{4}-\d{2}$/;

function clampNumber(value: number, min: number, max: number): number {
  if (!Number.isFinite(value)) return Math.max(min, 0);
  const rounded = Math.round(value * 10) / 10;
  return Math.min(max, Math.max(min, rounded));
}

function sanitizeStr(value: string | null | undefined, maxLen: number): string {
  return String(value ?? '')
    .trim()
    .slice(0, maxLen);
}

export function buildEntryDocId(
  branchId: string,
  yearMonth: string,
  gradeLevel: string,
  studentKey: string,
): string {
  return `${branchId}_${yearMonth}_${gradeLevel}_${studentKey}`;
}

export function buildProfileDocId(branchId: string, studentKey: string): string {
  return `${branchId}_${studentKey}`;
}

export async function getAccountingBranchConfig(
  branchId: string,
): Promise<AccountingBranchConfig | null> {
  if (!SAFE_ID_PATTERN.test(branchId)) return null;
  const path = `${CONFIGS_COLLECTION}/${branchId}`;
  try {
    const snap = await getDoc(doc(db, CONFIGS_COLLECTION, branchId));
    if (!snap.exists()) return null;
    const data = snap.data() as Partial<AccountingBranchConfig>;
    const fallbackPrice = typeof data.defaultUnitPrice === 'number' ? data.defaultUnitPrice : 100;
    return {
      branchId,
      defaultUnitPrice: fallbackPrice,
      mathPrice: typeof data.mathPrice === 'number' ? data.mathPrice : fallbackPrice,
      chemistryPrice: typeof data.chemistryPrice === 'number' ? data.chemistryPrice : fallbackPrice,
      physicsPrice: typeof data.physicsPrice === 'number' ? data.physicsPrice : fallbackPrice,
      englishPrice: typeof data.englishPrice === 'number' ? data.englishPrice : fallbackPrice,
      highlightMissingPhone: Boolean(data.highlightMissingPhone),
      updatedBy: typeof data.updatedBy === 'string' ? data.updatedBy : '',
    };
  } catch (error) {
    handleFirestoreError(error, OperationType.GET, path);
  }
}

export async function saveAccountingBranchConfig(
  config: AccountingBranchConfig,
): Promise<void> {
  const branchId = config.branchId.trim();
  if (!SAFE_ID_PATTERN.test(branchId)) {
    throw new Error('Mã cơ sở không hợp lệ.');
  }

  const ref = doc(db, CONFIGS_COLLECTION, branchId);
  const path = `${CONFIGS_COLLECTION}/${branchId}`;

  let exists = false;
  try {
    const snap = await getDoc(ref);
    exists = snap.exists();
  } catch (error) {
    handleFirestoreError(error, OperationType.GET, path);
  }

  const sanitized = {
    defaultUnitPrice: clampNumber(config.defaultUnitPrice, 0, 100000),
    mathPrice: clampNumber(config.mathPrice, 0, 100000),
    chemistryPrice: clampNumber(config.chemistryPrice, 0, 100000),
    physicsPrice: clampNumber(config.physicsPrice, 0, 100000),
    englishPrice: clampNumber(config.englishPrice, 0, 100000),
    highlightMissingPhone: Boolean(config.highlightMissingPhone),
    updatedBy: sanitizeStr(config.updatedBy, 150),
    updatedAt: serverTimestamp(),
  };

  if (!exists) {
    try {
      await setDoc(ref, {
        branchId,
        ...sanitized,
      });
    } catch (error) {
      handleFirestoreError(error, OperationType.CREATE, path);
    }
  } else {
    try {
      await updateDoc(ref, sanitized);
    } catch (error) {
      handleFirestoreError(error, OperationType.UPDATE, path);
    }
  }
}

export function buildGradeLayoutDocId(branchId: string, gradeLevel: string): string {
  return `${branchId}_${gradeLevel}`;
}

export async function getAccountingGradeLayout(
  branchId: string,
  gradeLevel: string,
): Promise<AccountingGradeLayout | null> {
  if (!SAFE_ID_PATTERN.test(branchId) || !GRADE_PATTERN.test(gradeLevel)) return null;
  const docId = buildGradeLayoutDocId(branchId, gradeLevel);
  const path = `${GRADE_LAYOUTS_COLLECTION}/${docId}`;
  try {
    const snap = await getDoc(doc(db, GRADE_LAYOUTS_COLLECTION, docId));
    if (!snap.exists()) return null;
    const data = snap.data() as Record<string, unknown>;
    return {
      branchId,
      gradeLevel,
      slots: {
        math: {
          key: 'math',
          label: sanitizeStr(String(data.slot1Label ?? ''), 64) || 'Toán',
          subjectId: sanitizeStr(String(data.slot1SubjectId ?? ''), 64),
        },
        chemistry: {
          key: 'chemistry',
          label: sanitizeStr(String(data.slot2Label ?? ''), 64) || 'Hoá học',
          subjectId: sanitizeStr(String(data.slot2SubjectId ?? ''), 64),
        },
        physics: {
          key: 'physics',
          label: sanitizeStr(String(data.slot3Label ?? ''), 64) || 'Vật Lý',
          subjectId: sanitizeStr(String(data.slot3SubjectId ?? ''), 64),
        },
        english: {
          key: 'english',
          label: sanitizeStr(String(data.slot4Label ?? ''), 64) || 'Tiếng Anh',
          subjectId: sanitizeStr(String(data.slot4SubjectId ?? ''), 64),
        },
      },
      updatedBy: sanitizeStr(String(data.updatedBy ?? ''), 150),
    };
  } catch (error) {
    handleFirestoreError(error, OperationType.GET, path);
  }
}

export async function saveAccountingGradeLayout(layout: AccountingGradeLayout): Promise<void> {
  const branchId = layout.branchId.trim();
  const gradeLevel = layout.gradeLevel.trim();
  if (!SAFE_ID_PATTERN.test(branchId)) throw new Error('Mã cơ sở không hợp lệ.');
  if (!GRADE_PATTERN.test(gradeLevel)) throw new Error('Khối lớp không hợp lệ.');

  const docId = buildGradeLayoutDocId(branchId, gradeLevel);
  const ref = doc(db, GRADE_LAYOUTS_COLLECTION, docId);
  const path = `${GRADE_LAYOUTS_COLLECTION}/${docId}`;

  let exists = false;
  try {
    const snap = await getDoc(ref);
    exists = snap.exists();
  } catch (error) {
    handleFirestoreError(error, OperationType.GET, path);
  }

  const mutable = {
    slot1Label: sanitizeStr(layout.slots.math.label, 64) || 'Toán',
    slot2Label: sanitizeStr(layout.slots.chemistry.label, 64) || 'Hoá học',
    slot3Label: sanitizeStr(layout.slots.physics.label, 64) || 'Vật Lý',
    slot4Label: sanitizeStr(layout.slots.english.label, 64) || 'Tiếng Anh',
    slot1SubjectId: sanitizeStr(layout.slots.math.subjectId, 64),
    slot2SubjectId: sanitizeStr(layout.slots.chemistry.subjectId, 64),
    slot3SubjectId: sanitizeStr(layout.slots.physics.subjectId, 64),
    slot4SubjectId: sanitizeStr(layout.slots.english.subjectId, 64),
    updatedBy: sanitizeStr(layout.updatedBy, 150),
    updatedAt: serverTimestamp(),
  };

  if (!exists) {
    try {
      await setDoc(ref, {
        branchId,
        gradeLevel,
        ...mutable,
      });
    } catch (error) {
      handleFirestoreError(error, OperationType.CREATE, path);
    }
  } else {
    try {
      await updateDoc(ref, mutable);
    } catch (error) {
      handleFirestoreError(error, OperationType.UPDATE, path);
    }
  }
}

export async function listAccountingStudentProfiles(
  branchId: string,
  gradeLevel?: string,
): Promise<AccountingStudentProfile[]> {
  if (!SAFE_ID_PATTERN.test(branchId)) return [];
  try {
    const constraints = [
      where('branchId', '==', branchId),
      ...(gradeLevel && GRADE_PATTERN.test(gradeLevel)
        ? [where('gradeLevel', '==', gradeLevel)]
        : []),
      limit(500),
    ];
    const q = query(collection(db, PROFILES_COLLECTION), ...constraints);
    const snap = await getDocs(q);
    return snap.docs.map((d) => {
      const data = d.data() as Omit<AccountingStudentProfile, 'id'>;
      return {
        id: d.id,
        branchId: data.branchId,
        studentKey: data.studentKey,
        gradeLevel: data.gradeLevel,
        fullName: data.fullName,
        fatherPhone: data.fatherPhone || '',
        motherPhone: data.motherPhone || '',
        defaultNote: data.defaultNote || '',
        joinDate: typeof data.joinDate === 'string' ? data.joinDate : '',
      };
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, PROFILES_COLLECTION);
  }
}

export async function listAccountingLedgerEntries(
  branchId: string,
  yearMonth: string,
  gradeLevel: string,
): Promise<AccountingLedgerRow[]> {
  if (
    !SAFE_ID_PATTERN.test(branchId) ||
    !YEAR_MONTH_PATTERN.test(yearMonth) ||
    !GRADE_PATTERN.test(gradeLevel)
  ) {
    return [];
  }

  try {
    const q = query(
      collection(db, ENTRIES_COLLECTION),
      where('branchId', '==', branchId),
      where('yearMonth', '==', yearMonth),
      where('gradeLevel', '==', gradeLevel),
      limit(500),
    );
    const snap = await getDocs(q);
    const rows: AccountingLedgerRow[] = snap.docs.map((d) => {
      const data = d.data() as Record<string, unknown>;
      return {
        studentKey: String(data.studentKey ?? ''),
        sortOrder: typeof data.sortOrder === 'number' ? data.sortOrder : 0,
        fullName: String(data.fullName ?? ''),
        fatherPhone: String(data.fatherPhone ?? ''),
        motherPhone: String(data.motherPhone ?? ''),
        joinDate: String(data.joinDate ?? ''),
        mathSessions: typeof data.mathSessions === 'number' ? data.mathSessions : 0,
        mathAmount: typeof data.mathAmount === 'number' ? data.mathAmount : 0,
        mathOldDebt: typeof data.mathOldDebt === 'number' ? data.mathOldDebt : 0,
        chemistrySessions: typeof data.chemistrySessions === 'number' ? data.chemistrySessions : 0,
        chemistryAmount: typeof data.chemistryAmount === 'number' ? data.chemistryAmount : 0,
        chemistryOldDebt: typeof data.chemistryOldDebt === 'number' ? data.chemistryOldDebt : 0,
        physicsSessions: typeof data.physicsSessions === 'number' ? data.physicsSessions : 0,
        physicsAmount: typeof data.physicsAmount === 'number' ? data.physicsAmount : 0,
        physicsOldDebt: typeof data.physicsOldDebt === 'number' ? data.physicsOldDebt : 0,
        englishSessions: typeof data.englishSessions === 'number' ? data.englishSessions : 0,
        englishAmount: typeof data.englishAmount === 'number' ? data.englishAmount : 0,
        englishOldDebt: typeof data.englishOldDebt === 'number' ? data.englishOldDebt : 0,
        paidAmount: typeof data.paidAmount === 'number' ? data.paidAmount : -1,
        paidDate: String(data.paidDate ?? ''),
        collector: String(data.collector ?? ''),
        payer: String(data.payer ?? ''),
        note: String(data.note ?? ''),
        highlightName: Boolean(data.highlightName),
        highlightFatherPhone: Boolean(data.highlightFatherPhone),
        highlightMotherPhone: Boolean(data.highlightMotherPhone),
        persistedInDb: true,
        sourceLabel: 'firebase',
      };
    });

    rows.sort((a, b) => a.sortOrder - b.sortOrder || a.fullName.localeCompare(b.fullName, 'vi'));
    return rows;
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, ENTRIES_COLLECTION);
  }
}

export async function saveAccountingLedgerToFirebase(params: {
  branchId: string;
  yearMonth: string;
  gradeLevel: string;
  rows: AccountingLedgerRow[];
  removedStudentKeys: string[];
  existingProfileMap: Map<string, AccountingStudentProfile>;
  alsoSaveProfiles?: boolean;
}): Promise<{ savedEntries: number; deletedEntries: number; savedProfiles: number }> {
  const branchId = params.branchId.trim();
  const yearMonth = params.yearMonth.trim();
  const gradeLevel = params.gradeLevel.trim();

  if (!SAFE_ID_PATTERN.test(branchId)) throw new Error('Mã cơ sở không hợp lệ.');
  if (!YEAR_MONTH_PATTERN.test(yearMonth)) throw new Error('Tháng kế toán không hợp lệ.');
  if (!GRADE_PATTERN.test(gradeLevel)) throw new Error('Khối lớp không hợp lệ.');

  const existingEntries = await listAccountingLedgerEntries(branchId, yearMonth, gradeLevel);
  const existingEntryKeys = new Set(existingEntries.map((r) => r.studentKey));

  const operations: Array<(batch: ReturnType<typeof writeBatch>) => void> = [];
  let savedEntries = 0;
  let deletedEntries = 0;
  let savedProfiles = 0;

  for (let idx = 0; idx < params.rows.length; idx++) {
    const row = params.rows[idx];
    const studentKey = row.studentKey.trim();
    const fullName = sanitizeStr(row.fullName, 150);
    if (!SAFE_ID_PATTERN.test(studentKey) || !fullName) continue;

    const docId = buildEntryDocId(branchId, yearMonth, gradeLevel, studentKey);
    if (docId.length > 128) continue;

    const entryRef = doc(db, ENTRIES_COLLECTION, docId);
    const mutableFields = {
      sortOrder: clampNumber(idx + 1, 0, 10000),
      fullName,
      fatherPhone: sanitizeStr(row.fatherPhone, 32),
      motherPhone: sanitizeStr(row.motherPhone, 32),
      joinDate: sanitizeStr(row.joinDate, 32),
      mathSessions: clampNumber(row.mathSessions, 0, 100),
      mathAmount: clampNumber(row.mathAmount, 0, 1000000),
      mathOldDebt: clampNumber(row.mathOldDebt, -1000000, 1000000),
      chemistrySessions: clampNumber(row.chemistrySessions, 0, 100),
      chemistryAmount: clampNumber(row.chemistryAmount, 0, 1000000),
      chemistryOldDebt: clampNumber(row.chemistryOldDebt, -1000000, 1000000),
      physicsSessions: clampNumber(row.physicsSessions, 0, 100),
      physicsAmount: clampNumber(row.physicsAmount, 0, 1000000),
      physicsOldDebt: clampNumber(row.physicsOldDebt, -1000000, 1000000),
      englishSessions: clampNumber(row.englishSessions, 0, 100),
      englishAmount: clampNumber(row.englishAmount, 0, 1000000),
      englishOldDebt: clampNumber(row.englishOldDebt, -1000000, 1000000),
      paidAmount: clampNumber(row.paidAmount, -1, 5000000),
      paidDate: sanitizeStr(row.paidDate, 32),
      collector: sanitizeStr(row.collector, 150),
      payer: sanitizeStr(row.payer, 150),
      note: sanitizeStr(row.note, 200),
      highlightName: Boolean(row.highlightName),
      highlightFatherPhone: Boolean(row.highlightFatherPhone),
      highlightMotherPhone: Boolean(row.highlightMotherPhone),
      updatedAt: serverTimestamp(),
    };

    if (existingEntryKeys.has(studentKey)) {
      operations.push((batch) => batch.update(entryRef, mutableFields));
    } else {
      operations.push((batch) =>
        batch.set(entryRef, {
          branchId,
          yearMonth,
          gradeLevel,
          studentKey,
          ...mutableFields,
          createdAt: serverTimestamp(),
        }),
      );
    }
    savedEntries += 1;

    if (params.alsoSaveProfiles !== false) {
      const profileId = buildProfileDocId(branchId, studentKey);
      if (profileId.length <= 128) {
        const existingProfile = params.existingProfileMap.get(studentKey);
        const fatherPhone = mutableFields.fatherPhone;
        const motherPhone = mutableFields.motherPhone;
        const defaultNote = mutableFields.note;
        const joinDate = mutableFields.joinDate;

        const changed =
          !existingProfile ||
          existingProfile.gradeLevel !== gradeLevel ||
          existingProfile.fullName !== fullName ||
          existingProfile.fatherPhone !== fatherPhone ||
          existingProfile.motherPhone !== motherPhone ||
          existingProfile.defaultNote !== defaultNote ||
          (existingProfile.joinDate || '') !== joinDate;

        if (changed) {
          const profileRef = doc(db, PROFILES_COLLECTION, profileId);
          if (existingProfile) {
            operations.push((batch) =>
              batch.update(profileRef, {
                gradeLevel,
                fullName,
                fatherPhone,
                motherPhone,
                defaultNote,
                joinDate,
                updatedAt: serverTimestamp(),
              }),
            );
          } else {
            operations.push((batch) =>
              batch.set(profileRef, {
                branchId,
                studentKey,
                gradeLevel,
                fullName,
                fatherPhone,
                motherPhone,
                defaultNote,
                joinDate,
                updatedAt: serverTimestamp(),
              }),
            );
          }
          savedProfiles += 1;
        }
      }
    }
  }

  for (const removedKey of params.removedStudentKeys) {
    if (!SAFE_ID_PATTERN.test(removedKey) || !existingEntryKeys.has(removedKey)) continue;
    const docId = buildEntryDocId(branchId, yearMonth, gradeLevel, removedKey);
    if (docId.length > 128) continue;
    const ref = doc(db, ENTRIES_COLLECTION, docId);
    operations.push((batch) => batch.delete(ref));
    deletedEntries += 1;
  }

  // Commit in chunks of 350 to stay safely below Firestore's 500-op batch limit
  for (let i = 0; i < operations.length; i += 350) {
    const chunk = operations.slice(i, i + 350);
    const batch = writeBatch(db);
    for (const apply of chunk) {
      apply(batch);
    }
    try {
      await batch.commit();
    } catch (error) {
      handleFirestoreError(error, OperationType.WRITE, ENTRIES_COLLECTION);
    }
  }

  return { savedEntries, deletedEntries, savedProfiles };
}
