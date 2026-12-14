# Security Specification & Payload-First Verification

## 1. Data Invariants
1. Every document in `/projects/{projectId}` requires an authenticated user with verified email (`request.auth != null && request.auth.token.email_verified == true`), an immutable `ownerId == request.auth.uid` on creation, `visibility == 'workspace'`, server-controlled `createdAt`/`updatedAt == request.time`, and strict field type/size bounds.
2. Once a project reaches terminal status `'Achevé'`, updates are blocked for non-admins; only verified admins (`isAdmin()`) may reopen or edit completed projects.
3. Every subcollection document (`/phases`, `/tasks`, `/experts`, `/assignments`, `/hrEntries`, `/hrControls`, `/pbixReports`) enforces the Master Gate: the parent `/projects/{projectId}` document MUST exist (via `existsAfter()` on atomic batch create, or `get()` on read/update/delete) and allow workspace/owner/admin access.
4. `/users/{userId}` restricts reads and writes strictly to `isOwner(userId) || isAdmin()`, prohibits self-assigned `'Admin'` roles on creation/update, and omits PII such as `email`.
5. All `allow list` rules evaluate `resource.data` directly (never blank `isSignedIn()` list queries).

## 2. The "Dirty Dozen" Attack Payloads (All Must Fail with PERMISSION_DENIED)
1. **Unauthenticated read/list on `/projects`**: `request.auth == null` -> Denied.
2. **Unverified email write on `/projects`**: `request.auth.token.email_verified == false` -> Denied.
3. **Identity spoofing on `/projects` create**: `ownerId != request.auth.uid` -> Denied.
4. **Shadow field injection on `/projects` create**: extra key `isApproved: true` -> Denied (`hasOnly()`).
5. **Path ID poisoning**: `projectId` > 128 chars or containing `$` / `.` -> Denied (`isValidId()`).
6. **Client timestamp forgery on `/projects` create**: `createdAt != request.time` -> Denied.
7. **Immutable field tampering on `/projects` update**: changing `ownerId` or `createdAt` -> Denied.
8. **Terminal state bypass**: non-admin updating a project where `existing().status == 'Achevé'` -> Denied.
9. **Oversized string / array DoS**: `title` > 400 chars or `expertNames.size() > 50` -> Denied.
10. **Orphaned subcollection write**: creating `/projects/nonexistent/tasks/t1` without parent project in DB or batch -> Denied (`existsAfter()`).
11. **Self-assigned Admin role in `/users/{uid}`**: non-admin creating/updating `role: 'Admin'` -> Denied.
12. **PII / cross-user profile snooping**: user A reading `/users/userB` -> Denied.
