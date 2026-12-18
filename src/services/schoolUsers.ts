import { User } from 'firebase/auth';
import {
  Timestamp,
  collection,
  deleteDoc,
  doc,
  getDoc,
  getDocs,
  limit,
  orderBy,
  query,
  serverTimestamp,
  setDoc,
  updateDoc,
  where,
} from 'firebase/firestore';
import {
  LoginLogEntry,
  PortalMode,
  SchoolCloudConfig,
  SchoolProfile,
  SchoolUserAccount,
  StaffInvite,
  UserAccountStatus,
  UserRole,
} from '../types/governance';
import { auth, db } from './googleAuth';

export const BOOTSTRAP_ADMIN_EMAIL = 'srenoy.high.school.moeys@gmail.com';

export enum OperationType {
  CREATE = 'create',
  UPDATE = 'update',
  DELETE = 'delete',
  LIST = 'list',
  GET = 'get',
  WRITE = 'write',
}

export interface FirestoreErrorInfo {
  error: string;
  operationType: OperationType;
  path: string | null;
  authInfo: {
    userId?: string | null;
    email?: string | null;
    emailVerified?: boolean | null;
    isAnonymous?: boolean | null;
    tenantId?: string | null;
    providerInfo?: {
      providerId?: string | null;
      email?: string | null;
    }[];
  };
}

export function handleFirestoreError(
  error: unknown,
  operationType: OperationType,
  path: string | null
): never {
  const errInfo: FirestoreErrorInfo = {
    error: error instanceof Error ? error.message : String(error),
    authInfo: {
      userId: auth.currentUser?.uid,
      email: auth.currentUser?.email,
      emailVerified: auth.currentUser?.emailVerified,
      isAnonymous: auth.currentUser?.isAnonymous,
      tenantId: auth.currentUser?.tenantId,
      providerInfo:
        auth.currentUser?.providerData?.map((provider) => ({
          providerId: provider.providerId,
          email: provider.email,
        })) || [],
    },
    operationType,
    path,
  };
  console.error('Firestore Error: ', JSON.stringify(errInfo));
  throw new Error(JSON.stringify(errInfo));
}

function clampString(value: string | null | undefined, maxLen: number, fallback = ''): string {
  const trimmed = (value ?? '').trim();
  if (!trimmed) return fallback.slice(0, maxLen);
  return trimmed.slice(0, maxLen);
}

function formatTimestamp(val: unknown): string | null {
  if (!val) return null;
  if (val instanceof Timestamp) {
    return val.toDate().toISOString();
  }
  if (typeof val === 'object' && val !== null && 'toDate' in val) {
    const fn = (val as { toDate?: () => Date }).toDate;
    if (typeof fn === 'function') {
      return fn().toISOString();
    }
  }
  return null;
}

export async function hashEmailToId(email: string): Promise<string> {
  const normalized = email.trim().toLowerCase();
  const encoder = new TextEncoder();
  const data = encoder.encode(normalized);
  const hashBuffer = await crypto.subtle.digest('SHA-256', data);
  const hashArray = Array.from(new Uint8Array(hashBuffer));
  return hashArray.map((b) => b.toString(16).padStart(2, '0')).join('');
}

function mapUserDoc(data: Record<string, unknown>): SchoolUserAccount {
  return {
    uid: String(data.uid || ''),
    email: String(data.email || ''),
    displayName: String(data.displayName || ''),
    role: (data.role as UserRole) || 'pending',
    status: (data.status as UserAccountStatus) || 'pending',
    requestedRole: (data.requestedRole as PortalMode) || 'teacher',
    assignedClass: String(data.assignedClass || ''),
    subject: String(data.subject || ''),
    phone: String(data.phone || ''),
    inviteId: String(data.inviteId || ''),
    lastLoginAt: formatTimestamp(data.lastLoginAt),
    createdAt: formatTimestamp(data.createdAt),
    updatedAt: formatTimestamp(data.updatedAt),
  };
}

function mapInviteDoc(data: Record<string, unknown>): StaffInvite {
  return {
    inviteId: String(data.inviteId || ''),
    email: String(data.email || ''),
    displayName: String(data.displayName || ''),
    role: data.role === 'principal' ? 'principal' : 'teacher',
    assignedClass: String(data.assignedClass || ''),
    subject: String(data.subject || ''),
    status: data.status === 'revoked' ? 'revoked' : 'active',
    createdBy: String(data.createdBy || ''),
    createdAt: formatTimestamp(data.createdAt),
    updatedAt: formatTimestamp(data.updatedAt),
  };
}

function mapLoginLogDoc(data: Record<string, unknown>): LoginLogEntry {
  return {
    logId: String(data.logId || ''),
    uid: String(data.uid || ''),
    email: String(data.email || ''),
    displayName: String(data.displayName || ''),
    role: (data.role as UserRole) || 'pending',
    portalMode: data.portalMode === 'principal' ? 'principal' : 'teacher',
    action: data.action === 'logout' ? 'logout' : 'login',
    createdAt: formatTimestamp(data.createdAt),
  };
}

export function isManagerRole(role: UserRole | undefined): boolean {
  return role === 'admin' || role === 'principal';
}

export function getRoleLabelKm(role: UserRole): string {
  switch (role) {
    case 'admin':
      return 'អ្នកគ្រប់គ្រងប្រព័ន្ធ (នាយក)';
    case 'principal':
      return 'នាយកសាលា / គណៈគ្រប់គ្រង';
    case 'teacher':
      return 'គ្រូបង្រៀន';
    case 'pending':
    default:
      return 'រង់ចាំការអនុម័ត';
  }
}

export function getStatusLabelKm(status: UserAccountStatus): string {
  switch (status) {
    case 'active':
      return 'សកម្ម';
    case 'suspended':
      return 'បានផ្អាក';
    case 'pending':
    default:
      return 'រង់ចាំអនុម័ត';
  }
}

async function lookupMyActiveInvite(email: string): Promise<StaffInvite | null> {
  const inviteId = await hashEmailToId(email);
  const path = `staffInvites/${inviteId}`;
  try {
    const snap = await getDoc(doc(db, 'staffInvites', inviteId));
    if (!snap.exists()) return null;
    const invite = mapInviteDoc(snap.data() as Record<string, unknown>);
    if (invite.status === 'active' && invite.email === email.trim().toLowerCase()) {
      return invite;
    }
    return null;
  } catch (error) {
    handleFirestoreError(error, OperationType.GET, path);
  }
}

/**
 * Resolves the authenticated user's Firestore RBAC profile, creating it if first sign-in
 * or auto-activating it if a pre-authorized staff invite matches their verified email.
 */
export async function resolveOrCreateUserAccount(
  firebaseUser: User,
  requestedPortal: PortalMode
): Promise<SchoolUserAccount> {
  const uid = firebaseUser.uid;
  const email = (firebaseUser.email || '').trim().toLowerCase();
  const userPath = `users/${uid}`;
  const userRef = doc(db, 'users', uid);

  let existingSnap;
  try {
    existingSnap = await getDoc(userRef);
  } catch (error) {
    handleFirestoreError(error, OperationType.GET, userPath);
  }

  if (existingSnap.exists()) {
    const current = mapUserDoc(existingSnap.data() as Record<string, unknown>);

    // If pending, check if Principal has since created an active invite for this email
    if (current.status === 'pending' && current.role === 'pending') {
      const invite = await lookupMyActiveInvite(email);
      if (invite) {
        try {
          await updateDoc(userRef, {
            displayName: clampString(invite.displayName || current.displayName, 120, email),
            role: invite.role,
            status: 'active',
            assignedClass: clampString(invite.assignedClass || current.assignedClass, 60),
            subject: clampString(invite.subject || current.subject, 80),
            inviteId: invite.inviteId,
            lastLoginAt: serverTimestamp(),
            updatedAt: serverTimestamp(),
          });
          const refreshed = await getDoc(userRef);
          return mapUserDoc(refreshed.data() as Record<string, unknown>);
        } catch (error) {
          handleFirestoreError(error, OperationType.UPDATE, userPath);
        }
      }
    }

    // Record login timestamp for non-suspended users
    if (current.status !== 'suspended') {
      try {
        await updateDoc(userRef, {
          lastLoginAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
      } catch (error) {
        handleFirestoreError(error, OperationType.UPDATE, userPath);
      }
    }

    return current;
  }

  // First-time sign-in: check bootstrap admin or pre-authorized invite
  const isBootstrap = email === BOOTSTRAP_ADMIN_EMAIL;
  const invite = isBootstrap ? null : await lookupMyActiveInvite(email);

  const displayName = clampString(
    invite?.displayName || firebaseUser.displayName || email.split('@')[0],
    120,
    'អ្នកប្រើប្រាស់'
  );

  const role: UserRole = isBootstrap ? 'admin' : invite ? invite.role : 'pending';
  const status: UserAccountStatus = isBootstrap || invite ? 'active' : 'pending';

  const newAccountPayload = {
    uid,
    email: clampString(email, 200),
    displayName,
    role,
    status,
    requestedRole: requestedPortal,
    assignedClass: clampString(invite?.assignedClass, 60),
    subject: clampString(invite?.subject, 80),
    phone: '',
    inviteId: invite ? invite.inviteId : '',
    lastLoginAt: serverTimestamp(),
    createdAt: serverTimestamp(),
    updatedAt: serverTimestamp(),
  };

  try {
    await setDoc(userRef, newAccountPayload);
    const createdSnap = await getDoc(userRef);
    return mapUserDoc(createdSnap.data() as Record<string, unknown>);
  } catch (error) {
    handleFirestoreError(error, OperationType.CREATE, userPath);
  }
}

export async function refreshMyUserAccount(uid: string): Promise<SchoolUserAccount | null> {
  const userPath = `users/${uid}`;
  try {
    const snap = await getDoc(doc(db, 'users', uid));
    if (!snap.exists()) return null;
    return mapUserDoc(snap.data() as Record<string, unknown>);
  } catch (error) {
    handleFirestoreError(error, OperationType.GET, userPath);
  }
}

export async function updateOwnUserProfile(
  uid: string,
  updates: {
    displayName: string;
    requestedRole: PortalMode;
    assignedClass: string;
    subject: string;
    phone: string;
  }
): Promise<SchoolUserAccount> {
  const userPath = `users/${uid}`;
  const userRef = doc(db, 'users', uid);
  try {
    await updateDoc(userRef, {
      displayName: clampString(updates.displayName, 120, 'អ្នកប្រើប្រាស់'),
      requestedRole: updates.requestedRole,
      assignedClass: clampString(updates.assignedClass, 60),
      subject: clampString(updates.subject, 80),
      phone: clampString(updates.phone, 30),
      updatedAt: serverTimestamp(),
    });
    const snap = await getDoc(userRef);
    return mapUserDoc(snap.data() as Record<string, unknown>);
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, userPath);
  }
}

export async function recordAuthEvent(
  account: Pick<SchoolUserAccount, 'uid' | 'email' | 'displayName' | 'role'>,
  portalMode: PortalMode,
  action: 'login' | 'logout'
): Promise<void> {
  const randomPart = Math.random().toString(36).slice(2, 10);
  const logId = `log_${Date.now()}_${randomPart}`;
  const logPath = `loginLogs/${logId}`;
  try {
    await setDoc(doc(db, 'loginLogs', logId), {
      logId,
      uid: account.uid,
      email: clampString(account.email.toLowerCase(), 200),
      displayName: clampString(account.displayName, 120, 'អ្នកប្រើប្រាស់'),
      role: account.role,
      portalMode,
      action,
      createdAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.CREATE, logPath);
  }
}

export async function listSchoolUsers(): Promise<SchoolUserAccount[]> {
  const path = 'users';
  try {
    const q = query(collection(db, path), orderBy('createdAt', 'desc'), limit(100));
    const snap = await getDocs(q);
    return snap.docs.map((d) => mapUserDoc(d.data() as Record<string, unknown>));
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, path);
  }
}

export async function updateSchoolUserByManager(
  targetUid: string,
  updates: {
    displayName: string;
    role: UserRole;
    status: UserAccountStatus;
    assignedClass: string;
    subject: string;
    phone: string;
  }
): Promise<void> {
  const path = `users/${targetUid}`;
  try {
    await updateDoc(doc(db, 'users', targetUid), {
      displayName: clampString(updates.displayName, 120, 'អ្នកប្រើប្រាស់'),
      role: updates.role,
      status: updates.status,
      assignedClass: clampString(updates.assignedClass, 60),
      subject: clampString(updates.subject, 80),
      phone: clampString(updates.phone, 30),
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, path);
  }
}

export async function deleteSchoolUserByAdmin(targetUid: string): Promise<void> {
  const path = `users/${targetUid}`;
  try {
    await deleteDoc(doc(db, 'users', targetUid));
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, path);
  }
}

export async function listStaffInvites(): Promise<StaffInvite[]> {
  const path = 'staffInvites';
  try {
    const q = query(collection(db, path), orderBy('createdAt', 'desc'), limit(100));
    const snap = await getDocs(q);
    return snap.docs.map((d) => mapInviteDoc(d.data() as Record<string, unknown>));
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, path);
  }
}

export async function createOrUpdateStaffInvite(
  actorUid: string,
  input: {
    email: string;
    displayName: string;
    role: 'principal' | 'teacher';
    assignedClass: string;
    subject: string;
  }
): Promise<StaffInvite> {
  const normalizedEmail = input.email.trim().toLowerCase();
  if (!normalizedEmail || !normalizedEmail.includes('@') || normalizedEmail.length > 200) {
    throw new Error('សូមបញ្ចូលអាសយដ្ឋានអ៊ីមែល Google ឱ្យបានត្រឹមត្រូវ។');
  }

  const inviteId = await hashEmailToId(normalizedEmail);
  const path = `staffInvites/${inviteId}`;
  const ref = doc(db, 'staffInvites', inviteId);

  try {
    const existing = await getDoc(ref);
    if (existing.exists()) {
      await updateDoc(ref, {
        displayName: clampString(input.displayName, 120, normalizedEmail.split('@')[0]),
        role: input.role,
        assignedClass: clampString(input.assignedClass, 60),
        subject: clampString(input.subject, 80),
        status: 'active',
        updatedAt: serverTimestamp(),
      });
    } else {
      await setDoc(ref, {
        inviteId,
        email: normalizedEmail,
        displayName: clampString(input.displayName, 120, normalizedEmail.split('@')[0]),
        role: input.role,
        assignedClass: clampString(input.assignedClass, 60),
        subject: clampString(input.subject, 80),
        status: 'active',
        createdBy: actorUid,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    }
    const snap = await getDoc(ref);
    return mapInviteDoc(snap.data() as Record<string, unknown>);
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export async function deleteStaffInvite(inviteId: string): Promise<void> {
  const path = `staffInvites/${inviteId}`;
  try {
    await deleteDoc(doc(db, 'staffInvites', inviteId));
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, path);
  }
}

export async function listLoginLogs(
  isManager: boolean,
  currentUid: string
): Promise<LoginLogEntry[]> {
  const path = 'loginLogs';
  try {
    const q = isManager
      ? query(collection(db, path), orderBy('createdAt', 'desc'), limit(60))
      : query(
          collection(db, path),
          where('uid', '==', currentUid),
          orderBy('createdAt', 'desc'),
          limit(30)
        );
    const snap = await getDocs(q);
    return snap.docs.map((d) => mapLoginLogDoc(d.data() as Record<string, unknown>));
  } catch (error) {
    handleFirestoreError(error, OperationType.LIST, path);
  }
}

export async function loadSchoolCloudConfig(): Promise<SchoolCloudConfig | null> {
  const path = 'schoolConfig/primary';
  try {
    const snap = await getDoc(doc(db, 'schoolConfig', 'primary'));
    if (!snap.exists()) return null;
    const data = snap.data() as Record<string, unknown>;
    return {
      configId: 'primary',
      schoolName: String(data.schoolName || ''),
      province: String(data.province || ''),
      district: String(data.district || ''),
      academicYear: String(data.academicYear || ''),
      principalName: String(data.principalName || ''),
      smcChairName: String(data.smcChairName || ''),
      spreadsheetId: String(data.spreadsheetId || ''),
      spreadsheetTitle: String(data.spreadsheetTitle || ''),
      dualSourceConfigJson:
        typeof data.dualSourceConfigJson === 'string' ? data.dualSourceConfigJson : '',
      updatedBy: String(data.updatedBy || ''),
      createdAt: formatTimestamp(data.createdAt),
      updatedAt: formatTimestamp(data.updatedAt),
    };
  } catch (error) {
    handleFirestoreError(error, OperationType.GET, path);
  }
}

export async function saveSchoolCloudConfig(
  actorUid: string,
  profile: SchoolProfile,
  spreadsheetId: string,
  spreadsheetTitle: string,
  dualSourceConfigJson?: string
): Promise<void> {
  const path = 'schoolConfig/primary';
  const ref = doc(db, 'schoolConfig', 'primary');
  try {
    const existing = await getDoc(ref);
    const baseFields: Record<string, unknown> = {
      schoolName: clampString(profile.schoolName, 160, 'សាលារៀន'),
      province: clampString(profile.province, 100),
      district: clampString(profile.district, 100),
      academicYear: clampString(profile.academicYear, 40),
      principalName: clampString(profile.principalName, 120),
      smcChairName: clampString(profile.smcChairName, 120),
      spreadsheetId: clampString(spreadsheetId, 160),
      spreadsheetTitle: clampString(spreadsheetTitle, 200),
      updatedBy: actorUid,
      updatedAt: serverTimestamp(),
    };
    if (typeof dualSourceConfigJson === 'string') {
      baseFields.dualSourceConfigJson = clampString(dualSourceConfigJson, 4000);
    }

    if (existing.exists()) {
      await updateDoc(ref, baseFields);
    } else {
      await setDoc(ref, {
        configId: 'primary',
        ...baseFields,
        createdAt: serverTimestamp(),
      });
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}

export async function saveSchoolCloudDualSourceConfig(
  actorUid: string,
  dualSourceConfigJson: string,
  fallbackProfile?: SchoolProfile,
  fallbackSpreadsheet?: { id: string; title: string }
): Promise<void> {
  const path = 'schoolConfig/primary';
  const ref = doc(db, 'schoolConfig', 'primary');
  const clampedJson = clampString(dualSourceConfigJson, 4000);
  try {
    const existing = await getDoc(ref);
    if (existing.exists()) {
      await updateDoc(ref, {
        dualSourceConfigJson: clampedJson,
        updatedBy: actorUid,
        updatedAt: serverTimestamp(),
      });
    } else if (fallbackProfile) {
      await setDoc(ref, {
        configId: 'primary',
        schoolName: clampString(fallbackProfile.schoolName, 160, 'សាលារៀន'),
        province: clampString(fallbackProfile.province, 100),
        district: clampString(fallbackProfile.district, 100),
        academicYear: clampString(fallbackProfile.academicYear, 40),
        principalName: clampString(fallbackProfile.principalName, 120),
        smcChairName: clampString(fallbackProfile.smcChairName, 120),
        spreadsheetId: clampString(fallbackSpreadsheet?.id || '', 160),
        spreadsheetTitle: clampString(fallbackSpreadsheet?.title || '', 200),
        dualSourceConfigJson: clampedJson,
        updatedBy: actorUid,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    }
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, path);
  }
}
