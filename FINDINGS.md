# OneDrive Graph API — Credential Test Findings

**Date:** 2026-06-09
**App registration:** `Lacy Financial file upload`
**Tenant ID:** _(redacted — see `.env`)_
**Client ID:** _(redacted — see `.env`)_
**Target user:** _(redacted — see `.env`)_
**Auth flow:** App-only (client credentials)

---

## Summary

| Check | Result |
|-------|--------|
| Network connectivity to Microsoft | ✅ OK |
| Credentials valid (tenant + client ID + secret) | ✅ OK — token issued |
| Application permissions consented | ❌ **None** |
| Read drive / upload / read-back | ❌ Blocked by missing permissions |

**Bottom line:** The credentials themselves are **correct and working**. The
only problem is that the app registration has **no Microsoft Graph application
permissions granted with admin consent**, so the access token cannot touch any
data.

---

## Findings

### 1. Token acquisition succeeds
The client-credentials request returns a valid access token (expires in ~3599s).
This confirms `TENANT_ID`, `CLIENT_ID`, and `CLIENT_SECRET` are all correct and
the secret is not expired.

> Note: a token is **always** issued for valid app credentials even when no
> permissions are granted. A successful token does **not** by itself mean the
> app can access data.

### 2. The token's `roles` claim is empty
Decoding the access token (`diagnose.js`) showed:

```
aud (audience) : https://graph.microsoft.com
tid (tenant)   : (redacted)
app name       : Lacy Financial file upload
roles          : (EMPTY)
```

For app-only access, **Microsoft Graph authorizes data calls based on the
`roles` claim** (the consented *application* permissions). An empty `roles`
claim means no application permission has been admin-consented, so every data
call is rejected.

### 3. Every data endpoint is denied (consistent with the empty `roles`)

```
GET /organization      → 403 Authorization_RequestDenied: Insufficient privileges
GET /users/{target}    → 403 Authorization_RequestDenied: Insufficient privileges
GET /users/{t}/drive   → 401 generalException: General exception while processing
GET /users/{t}/drives  → 401 generalException: General exception while processing
```

The 403 on `/organization` and `/users` is the clearest signal — those endpoints
fail with "Insufficient privileges" precisely because no application role is
present. The `/drive` calls surface the same underlying problem as a less
specific 401 `generalException`.

---

## Raw API responses

Captured with `--raw`. **Secrets and tenant identifiers are redacted**; only the
structure and error codes are kept.

### Token request — `POST /oauth2/v2.0/token` → `200 OK`
The token is issued successfully (credentials are valid). The JWT string itself
is never printed by the tool.

```json
{
  "token_type": "Bearer",
  "expires_in": 3599,
  "ext_expires_in": 3599,
  "access_token": "(redacted — JWT)"
}
```

### Decoded token claims (key fields)
The decisive field is `roles` — it is **absent**, meaning no application
permission is consented. (Tenant/app/object IDs redacted.)

```json
{
  "aud": "https://graph.microsoft.com",
  "app_displayname": "Lacy Financial file upload",
  "appid": "(redacted)",
  "idtyp": "app",
  "oid": "(redacted)",
  "tid": "(redacted)",
  "ver": "1.0"
  // NOTE: no "roles" claim present
}
```

### `GET /me/.../drive` → `401 Unauthorized`

```json
{
  "error": {
    "code": "generalException",
    "message": "General exception while processing",
    "innerError": { "date": "...", "request-id": "(redacted)" }
  }
}
```

### `GET /organization` and `GET /users/{target}` → `403 Forbidden`

```json
{
  "error": {
    "code": "Authorization_RequestDenied",
    "message": "Insufficient privileges to complete the operation.",
    "innerError": { "date": "...", "request-id": "(redacted)" }
  }
}
```

> To regenerate this output yourself: `node diagnose.js --raw` (full decoded
> claims + bodies) or `node test-onedrive.js --raw` (per-step bodies). The raw
> output contains tenant/app IDs — keep it private.

---

## Root cause

The app registration **"Lacy Financial file upload"** does not have any
Microsoft Graph **Application** permission granted with **admin consent**.

Common reasons this happens:
- Only **Delegated** permissions were added (these do **not** work for app-only /
  client-credentials flows — they require a signed-in user).
- Application permissions were added but **"Grant admin consent" was never
  clicked**, so their status is "Not granted".

---

## Solution (Azure portal — no code changes needed)

In **Microsoft Entra ID / Azure → App registrations → "Lacy Financial file
upload" → API permissions**:

1. Click **+ Add a permission** → **Microsoft Graph**.
2. Select **Application permissions** ⚠️ (not Delegated).
3. Add **`Files.ReadWrite.All`**.
4. *(Optional, see below)* also add **`User.Read.All`**.
5. Click **✓ Grant admin consent for [tenant]**.
   - The Status column must show green **"Granted for …"** checkmarks.
   - This requires a **Global Administrator** (or Privileged Role Admin). If you
     don't have that role, ask whoever administers the tenant to perform this
     step.

### Permissions explained

| Permission | Why |
|------------|-----|
| `Files.ReadWrite.All` (Application) | **Required.** Read + write files in any user's OneDrive / SharePoint. Enables upload and read-back. |
| `User.Read.All` (Application) | **Optional.** Lets `/users/{email}` resolve the target by email. Without it, the user lookup may 403; you can instead target the drive by its **drive ID** directly. |

---

## Verification after the fix

Admin consent can take 1–2 minutes to propagate. The scripts always request a
fresh token, so just re-run them (no need to wait for the old 1-hour token to
expire).

```bash
# 1. Confirm the token now carries the right role
node diagnose.js
#    Expect: roles (granted app permissions): Files.ReadWrite.All

# 2. Run the full end-to-end test (token → read drive → upload → read back → cleanup)
node test-onedrive.js
#    Expect: "All checks passed"
```

---

## Notes / gotchas

- **Use the client secret VALUE, not the Secret ID** (already correct here, since
  the token was issued).
- App-only has **no "me"** — you must target a specific user's OneDrive by UPN
  (email) or object ID, and that user must have a **OneDrive provisioned**
  (licensed and signed into OneDrive at least once).
- A successful token ≠ working permissions. Always check the `roles` claim.
- If, after consent, `/drive` still returns 401/404 while `roles` is correct,
  the cause shifts to the **target user being unlicensed or having no OneDrive
  provisioned**.

---

## Files in this project

| File | Purpose |
|------|---------|
| `test-onedrive.js` | End-to-end test: token → read drive → upload → read back → cleanup |
| `diagnose.js` | Decodes token `roles` claim and probes endpoints to localize failures |
| `.env` / `.env.example` | Credentials configuration |
| `README.md` | Setup + usage |
| `FINDINGS.md` | This document |
