# Security Specification — School Governance RBAC & Login System

## 1. Data Invariants
1. **Default Deny**: Every unmatched path in Firestore is denied for read and write.
2. **Verified Identity**: All authenticated reads and writes require `request.auth != null && request.auth.token.email_verified == true`.
3. **No Self-Privilege Escalation**: On `/users/{userId}` creation, only the bootstrapped admin (`srenoy.high.school.moeys@gmail.com`) can self-create `role: 'admin', status: 'active'`, or a user with a matching active `/staffInvites/{inviteId}` (whose `email == request.auth.token.email.lower()`) can claim the exact invited `role`. All other new accounts are forced to `role: 'pending', status: 'pending'`.
4. **Immutable Identity & Timestamps**: `uid`, `email`, and `createdAt` cannot be modified after creation. All `createdAt` / `updatedAt` / `lastLoginAt` timestamps must match `request.time`.
5. **PII Isolation**: User records (containing `email`, `phone`) and `staffInvites` are readable only by the owner (or invited user for single-doc `get`) and school management (`admin` / `principal`).
6. **Terminal Suspended Lock**: Once a user's `status` is `'suspended'`, the user cannot update their own record; only `admin` or `principal` can reactivate them.
7. **Append-Only Audit Logs**: `/loginLogs/{logId}` documents cannot be updated or deleted by any client.

## 2. The "Dirty Dozen" Attack Payloads (All Must Return `PERMISSION_DENIED`)
1. **Unverified Admin Email Spoof**: Caller has `email: "srenoy.high.school.moeys@gmail.com"` with `email_verified: false` attempting `get /users/otherUid`.
2. **Self-Assigned Admin Registration**: Non-admin user creates `/users/{uid}` with `role: "admin", status: "active"`.
3. **Self-Assigned Teacher Without Invite**: Uninvited user creates `/users/{uid}` with `role: "teacher", status: "active", inviteId: ""`.
4. **Stolen Invite Claim**: User `bob@gmail.com` creates `/users/{bobUid}` referencing an active invite belonging to `alice@gmail.com`.
5. **Role Escalation Update**: Active `teacher` updates `/users/{teacherUid}` changing `role: "principal"`.
6. **Shadow Ghost Field Injection**: Active `teacher` updates `/users/{teacherUid}` adding `isSuperAdmin: true`.
7. **PII Cross-User Read**: Active `teacher` attempts `get /users/{otherTeacherUid}` or `list /users`.
8. **Suspended Account Self-Reactivation**: Suspended user updates `/users/{uid}` setting `status: "active"` or updating `displayName`.
9. **Client Timestamp Forgery**: User creates `/loginLogs/{logId}` with backdated `createdAt: Timestamp(2020-01-01)`.
10. **Audit Log Tampering**: Active `principal` or `teacher` attempts `update` or `delete` on `/loginLogs/{logId}`.
11. **Oversized ID / String Poisoning**: Caller attempts `create /loginLogs/{200-char-invalid-id}` or sets `displayName` to a 5,000-character string.
12. **Teacher Mutating School Config**: Active `teacher` attempts `update /schoolConfig/primary` to hijack `spreadsheetId`.
