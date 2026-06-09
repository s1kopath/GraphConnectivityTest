# OneDrive Graph API credential test

A tiny, zero-dependency Node.js project that verifies Microsoft Graph **app-only**
(client credentials) access to OneDrive — connectivity, permissions, upload, and
read-back.

## What's in here

| File | Purpose |
|------|---------|
| `test-onedrive.js` | End-to-end test: token → read drive → upload → read back → cleanup |
| `diagnose.js` | Decodes the token's `roles` claim and probes endpoints to pinpoint failures |
| `.env` / `.env.example` | Credentials configuration |
| `README.md` | This file |
| `FINDINGS.md` | Findings + solutions from the latest test run |

## What `test-onedrive.js` checks, in order

1. **Connectivity + credentials** — acquires an access token.
2. **Permissions (read)** — reads the target user's drive.
3. **Write** — uploads a small text file.
4. **Read** — downloads it back and confirms the content matches.
5. **Cleanup** — deletes the test file (skip with `--keep`).

## Prerequisites

In your Azure app registration (Microsoft Entra ID):

- **API permissions** → Microsoft Graph → **Application permissions** →
  add **`Files.ReadWrite.All`** → then **Grant admin consent**.
  (Application, *not* Delegated — app-only flow has no signed-in user.)
  - Optionally add **`User.Read.All`** (Application) so the target user can be
    looked up by email. Without it, target the drive by its **drive ID** instead.
- A **client secret** (copy the secret **Value**, not the Secret ID).
- Note your **Tenant ID** and **Client ID**.
- Granting admin consent requires a **Global Administrator** on the tenant.

> App-only access has no "me", so you must target a specific user's OneDrive by
> their email (UPN) or object ID. That user must have a OneDrive provisioned
> (licensed and signed into OneDrive at least once).

> ⚠️ A successful token does **not** mean permissions are set up. A token is
> always issued for valid app credentials; Graph still rejects data calls if the
> token's `roles` claim is empty. Use `diagnose.js` to inspect it.

## Setup

```bash
cp .env.example .env
# edit .env and fill in TENANT_ID, CLIENT_ID, CLIENT_SECRET, TARGET_USER
```

Requires Node.js 18+ (uses the built-in `fetch`). No `npm install` needed.

## Run

```bash
# Full end-to-end test
node test-onedrive.js

# Keep the uploaded file instead of deleting it
node test-onedrive.js --keep

# Show the raw HTTP responses (status, content-type, full JSON body) for every call
node test-onedrive.js --raw

# Diagnose permission/credential problems (decodes token, probes endpoints)
node diagnose.js

# Diagnose with full raw output (entire decoded token payload + full response bodies)
node diagnose.js --raw
```

> `--raw` prints the complete Graph responses so you can inspect exactly what the
> API returns. Secret values are masked: the access-token JWT string is never
> printed, though `diagnose.js --raw` does show the token's **decoded claims**
> (which include IDs like tenant/app ID — keep that output private).

A successful test run ends with **"All checks passed"**. Any failure prints the
exact Graph error code/message and a hint about the likely cause.

## Troubleshooting

| Symptom | Likely cause |
| --- | --- |
| Token request fails (`invalid_client`) | Wrong secret value, expired secret, or secret ID used instead of value |
| Token fails (`unauthorized_client` / `AADSTS700016`) | Wrong tenant or client ID |
| `diagnose.js` shows **empty `roles` claim** | No application permission admin-consented — add `Files.ReadWrite.All` (Application) + Grant admin consent |
| `/organization` or `/users` → `403 Authorization_RequestDenied` | Same as above — no consented application role |
| Drive read → `401 generalException` with empty `roles` | Missing/un-consented application permissions |
| Drive read → `401`/`404` while `roles` looks correct | Target user is unlicensed or has no OneDrive provisioned |

For a worked example of a real failure and its fix, see **`FINDINGS.md`**.
