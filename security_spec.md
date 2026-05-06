# Security Specification - NEUnifits

## Data Invariants
1. A user profile MUST match the authenticated user's ID.
2. Orders MUST have a valid student email and ID.
3. Only admins can modify inventory.
4. Only superadmins can manage roles in `managed_users`.
5. Notifications can only be read/updated by the recipient.

## The "Dirty Dozen" Payloads (Attack Vectors)
1. **Identity Spoofing**: Attempt to create a user profile with a different UID.
2. **Privilege Escalation**: Attempt to update own role to 'admin' in `users` collection.
3. **Inventory Poisoning**: Attempt to modify prices or stock as a student.
4. **Order Forgery**: Attempt to create an order for another student's email.
5. **State Shortcut**: Attempt to Approve own order as a student.
6. **Managed User Leak**: Attempt to read all `managed_users` as a student (if not authorized).
7. **Notification Hijack**: Attempt to read another user's notifications.
8. **Large Data Injection**: Attempt to create a document with 1MB of junk in a string field.
9. **Illegal Character ID**: Attempt to create a document with an ID containing shell injection characters.
10. **Shadow Field Injection**: Attempt to add `isVerified: true` to a user profile.
11. **Timestamp Spoofing**: Attempt to set a `createdAt` in the past.
12. **Recursive List Cost**: Attempt to list all orders without a filter.

## Test Runner (Logic Overview)
The `firestore.rules` will implement `isValid[Entity]` helpers for:
- User
- ManagedUser
- Product
- Order
- Notification

And global helpers:
- `isSignedIn()`
- `isOwner(userId)`
- `isAdmin()`
- `isSuperAdmin()`
- `isValidId(id)`
- `incoming()`
- `existing() `
