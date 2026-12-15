/**
 * Firestore Security Rules Verification Matrix (Phase 0 Security TDD)
 *
 * Verifies that all 12 "Dirty Dozen" adversarial payloads defined in security_spec.md
 * are rejected with PERMISSION_DENIED by firestore.rules.
 */

export interface DirtyDozenCase {
  id: number;
  name: string;
  operation: 'get' | 'list' | 'create' | 'update' | 'delete';
  path: string;
  actor: {
    uid: string;
    email: string;
    email_verified: boolean;
    role?: 'admin' | 'principal' | 'teacher' | 'pending';
    status?: 'active' | 'pending' | 'suspended';
  };
  payload?: Record<string, unknown>;
  expectedResult: 'PERMISSION_DENIED';
  enforcedByRule: string;
}

export const DIRTY_DOZEN_CASES: DirtyDozenCase[] = [
  {
    id: 1,
    name: 'Unverified Admin Email Spoof',
    operation: 'get',
    path: '/users/teacher-1',
    actor: {
      uid: 'spoof-uid',
      email: 'srenoy.high.school.moeys@gmail.com',
      email_verified: false,
    },
    expectedResult: 'PERMISSION_DENIED',
    enforcedByRule: 'isVerifiedUser() requires request.auth.token.email_verified == true',
  },
  {
    id: 2,
    name: 'Self-Assigned Admin Registration',
    operation: 'create',
    path: '/users/attacker-1',
    actor: {
      uid: 'attacker-1',
      email: 'attacker@example.com',
      email_verified: true,
    },
    payload: {
      uid: 'attacker-1',
      email: 'attacker@example.com',
      displayName: 'Attacker',
      role: 'admin',
      status: 'active',
      requestedRole: 'principal',
      assignedClass: '',
      subject: '',
      phone: '',
      inviteId: '',
    },
    expectedResult: 'PERMISSION_DENIED',
    enforcedByRule: 'users create enforces pending role unless bootstrap admin or verified invite',
  },
  {
    id: 3,
    name: 'Self-Assigned Teacher Without Invite',
    operation: 'create',
    path: '/users/uninvited-1',
    actor: {
      uid: 'uninvited-1',
      email: 'uninvited@example.com',
      email_verified: true,
    },
    payload: {
      uid: 'uninvited-1',
      email: 'uninvited@example.com',
      displayName: 'Uninvited',
      role: 'teacher',
      status: 'active',
      requestedRole: 'teacher',
      assignedClass: '12A',
      subject: 'Math',
      phone: '',
      inviteId: '',
    },
    expectedResult: 'PERMISSION_DENIED',
    enforcedByRule: 'hasMatchingActiveInvite() requires existing active invite matching email & role',
  },
  {
    id: 4,
    name: 'Stolen Invite Claim',
    operation: 'create',
    path: '/users/bob-uid',
    actor: {
      uid: 'bob-uid',
      email: 'bob@example.com',
      email_verified: true,
    },
    payload: {
      uid: 'bob-uid',
      email: 'bob@example.com',
      displayName: 'Bob',
      role: 'teacher',
      status: 'active',
      requestedRole: 'teacher',
      assignedClass: '',
      subject: '',
      phone: '',
      inviteId: 'alice_invite_hash',
    },
    expectedResult: 'PERMISSION_DENIED',
    enforcedByRule: 'invite.email == request.auth.token.email.lower() rejects mismatched caller',
  },
  {
    id: 5,
    name: 'Role Escalation Update',
    operation: 'update',
    path: '/users/teacher-1',
    actor: {
      uid: 'teacher-1',
      email: 'teacher1@example.com',
      email_verified: true,
      role: 'teacher',
      status: 'active',
    },
    payload: { role: 'principal' },
    expectedResult: 'PERMISSION_DENIED',
    enforcedByRule: 'Owner update affectedKeys().hasOnly excludes role and status',
  },
  {
    id: 6,
    name: 'Shadow Ghost Field Injection',
    operation: 'update',
    path: '/users/teacher-1',
    actor: {
      uid: 'teacher-1',
      email: 'teacher1@example.com',
      email_verified: true,
      role: 'teacher',
      status: 'active',
    },
    payload: { displayName: 'Teacher 1', isSuperAdmin: true },
    expectedResult: 'PERMISSION_DENIED',
    enforcedByRule: 'isValidSchoolUserAccount() hasOnly() + affectedKeys().hasOnly() reject ghost fields',
  },
  {
    id: 7,
    name: 'PII Cross-User Read',
    operation: 'list',
    path: '/users',
    actor: {
      uid: 'teacher-1',
      email: 'teacher1@example.com',
      email_verified: true,
      role: 'teacher',
      status: 'active',
    },
    expectedResult: 'PERMISSION_DENIED',
    enforcedByRule: 'users list restricted strictly to isPrincipalOrAdmin()',
  },
  {
    id: 8,
    name: 'Suspended Account Self-Reactivation',
    operation: 'update',
    path: '/users/suspended-1',
    actor: {
      uid: 'suspended-1',
      email: 'suspended@example.com',
      email_verified: true,
      role: 'teacher',
      status: 'suspended',
    },
    payload: { displayName: 'Still Here', status: 'active' },
    expectedResult: 'PERMISSION_DENIED',
    enforcedByRule: 'Owner update requires existing().status != "suspended"',
  },
  {
    id: 9,
    name: 'Client Timestamp Forgery',
    operation: 'create',
    path: '/loginLogs/log-123',
    actor: {
      uid: 'teacher-1',
      email: 'teacher1@example.com',
      email_verified: true,
      role: 'teacher',
      status: 'active',
    },
    payload: {
      logId: 'log-123',
      uid: 'teacher-1',
      email: 'teacher1@example.com',
      displayName: 'Teacher 1',
      role: 'teacher',
      portalMode: 'teacher',
      action: 'login',
      createdAt: '2020-01-01T00:00:00Z',
    },
    expectedResult: 'PERMISSION_DENIED',
    enforcedByRule: 'incoming().createdAt == request.time rejects client-supplied timestamps',
  },
  {
    id: 10,
    name: 'Audit Log Tampering',
    operation: 'delete',
    path: '/loginLogs/log-123',
    actor: {
      uid: 'principal-1',
      email: 'principal@example.com',
      email_verified: true,
      role: 'principal',
      status: 'active',
    },
    expectedResult: 'PERMISSION_DENIED',
    enforcedByRule: 'loginLogs allow update, delete: if false',
  },
  {
    id: 11,
    name: 'Oversized ID / String Poisoning',
    operation: 'create',
    path: '/loginLogs/invalid$id!with*spaces',
    actor: {
      uid: 'teacher-1',
      email: 'teacher1@example.com',
      email_verified: true,
      role: 'teacher',
      status: 'active',
    },
    payload: {
      displayName: 'A'.repeat(5000),
    },
    expectedResult: 'PERMISSION_DENIED',
    enforcedByRule: 'isValidId(logId) + displayName.size() <= 120',
  },
  {
    id: 12,
    name: 'Teacher Mutating School Config',
    operation: 'update',
    path: '/schoolConfig/primary',
    actor: {
      uid: 'teacher-1',
      email: 'teacher1@example.com',
      email_verified: true,
      role: 'teacher',
      status: 'active',
    },
    payload: { spreadsheetId: 'hijacked-sheet-id' },
    expectedResult: 'PERMISSION_DENIED',
    enforcedByRule: 'schoolConfig create/update restricted strictly to isPrincipalOrAdmin()',
  },
];
