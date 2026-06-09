// Test Microsoft Graph (OneDrive) app-only credentials end-to-end.
//
//   1. Acquire an access token        -> validates credentials + connectivity
//   2. Read the target user's drive   -> validates Files.* permission (read)
//   3. Upload a small text file       -> validates write permission
//   4. Download the file back         -> validates read + confirms round-trip
//   5. Delete the test file           -> cleanup (optional)
//
// Usage:  cp .env.example .env  (fill it in)  then:  node test-onedrive.js
// Pass --keep to skip deleting the uploaded test file.

import { readFileSync } from "node:fs";

const GRAPH = "https://graph.microsoft.com/v1.0";

// ---- tiny .env loader (no dependencies) -----------------------------------
function loadEnv() {
  try {
    const raw = readFileSync(new URL(".env", import.meta.url), "utf8");
    for (const line of raw.split("\n")) {
      const trimmed = line.trim();
      if (!trimmed || trimmed.startsWith("#")) continue;
      const eq = trimmed.indexOf("=");
      if (eq === -1) continue;
      const key = trimmed.slice(0, eq).trim();
      let val = trimmed.slice(eq + 1).trim();
      if (
        (val.startsWith('"') && val.endsWith('"')) ||
        (val.startsWith("'") && val.endsWith("'"))
      ) {
        val = val.slice(1, -1);
      }
      if (!(key in process.env)) process.env[key] = val;
    }
  } catch {
    // no .env file — rely on real environment variables
  }
}

// ---- pretty step logging --------------------------------------------------
const ok = (m) => console.log(`  \x1b[32m✓\x1b[0m ${m}`);
const fail = (m) => console.log(`  \x1b[31m✗\x1b[0m ${m}`);
const step = (n, m) => console.log(`\n\x1b[1m[${n}] ${m}\x1b[0m`);

// Print the raw HTTP response (status + headers + body) when --raw is passed.
const RAW = process.argv.includes("--raw");
function showRaw(label, res, bodyText) {
  if (!RAW) return;
  console.log(`\x1b[90m  ── raw: ${label} ──\x1b[0m`);
  console.log(`\x1b[90m  HTTP ${res.status} ${res.statusText}\x1b[0m`);
  const ct = res.headers.get("content-type") || "";
  console.log(`\x1b[90m  content-type: ${ct}\x1b[0m`);
  let pretty = bodyText;
  if (ct.includes("application/json")) {
    try {
      pretty = JSON.stringify(JSON.parse(bodyText), null, 2);
    } catch {}
  }
  console.log("\x1b[90m" + (pretty || "(empty body)") + "\x1b[0m");
  console.log("\x1b[90m  ──────────\x1b[0m");
}

// Surface the Graph error message from an already-read response body.
function describeText(res, text) {
  try {
    const json = JSON.parse(text);
    const e = json.error || {};
    return `${res.status} ${res.statusText} — ${e.code || "?"}: ${e.message || text}`;
  } catch {
    return `${res.status} ${res.statusText} — ${text || "(empty body)"}`;
  }
}

// Mask secret values before printing a raw token response.
function redactToken(text) {
  try {
    const json = JSON.parse(text);
    if (json.access_token) json.access_token = "(redacted — JWT)";
    if (json.refresh_token) json.refresh_token = "(redacted)";
    return JSON.stringify(json, null, 2);
  } catch {
    return text;
  }
}

async function main() {
  loadEnv();

  const { TENANT_ID, CLIENT_ID, CLIENT_SECRET, TARGET_USER } = process.env;
  const TEST_FOLDER = (process.env.TEST_FOLDER || "").trim();
  const keep = process.argv.includes("--keep");

  // Validate config up front.
  const missing = ["TENANT_ID", "CLIENT_ID", "CLIENT_SECRET", "TARGET_USER"].filter(
    (k) => !process.env[k]
  );
  if (missing.length) {
    fail(`Missing required env var(s): ${missing.join(", ")}`);
    console.log("\nCopy .env.example to .env and fill in your values.");
    process.exit(1);
  }

  console.log("\x1b[1mMicrosoft Graph / OneDrive credential test\x1b[0m");
  console.log(`Tenant : ${TENANT_ID}`);
  console.log(`Client : ${CLIENT_ID}`);
  console.log(`Target : ${TARGET_USER}`);

  // --- Step 1: acquire token ----------------------------------------------
  step(1, "Acquiring access token (client credentials)");
  let token;
  {
    const body = new URLSearchParams({
      client_id: CLIENT_ID,
      client_secret: CLIENT_SECRET,
      scope: "https://graph.microsoft.com/.default",
      grant_type: "client_credentials",
    });
    const res = await fetch(
      `https://login.microsoftonline.com/${TENANT_ID}/oauth2/v2.0/token`,
      { method: "POST", headers: { "Content-Type": "application/x-www-form-urlencoded" }, body }
    );
    const text = await res.text();
    // In raw mode, redact the actual token/secret values from the dump.
    showRaw("POST /oauth2/v2.0/token", res, redactToken(text));
    if (!res.ok) {
      fail(`Token request failed: ${describeText(res, text)}`);
      console.log(
        "\nCommon causes: wrong tenant/client ID, expired or wrong client secret value,\n" +
          "or the secret ID was used instead of the secret VALUE."
      );
      process.exit(1);
    }
    const json = JSON.parse(text);
    token = json.access_token;
    ok(`Token acquired (expires in ${json.expires_in}s). Connectivity + credentials OK.`);
  }

  const auth = { Authorization: `Bearer ${token}` };
  const userBase = `${GRAPH}/users/${encodeURIComponent(TARGET_USER)}`;

  // --- Step 2: read the drive (permission check) --------------------------
  step(2, "Reading target user's drive (permission check)");
  {
    const res = await fetch(`${userBase}/drive`, { headers: auth });
    const text = await res.text();
    showRaw("GET /drive", res, text);
    if (!res.ok) {
      fail(`Cannot read drive: ${describeText(res, text)}`);
      console.log(
        "\nIf this is 403/Authorization_RequestDenied, the app likely lacks the\n" +
          "Files.ReadWrite.All APPLICATION permission with admin consent granted.\n" +
          "If 404, check that TARGET_USER exists and has a OneDrive provisioned."
      );
      process.exit(1);
    }
    const drive = JSON.parse(text);
    ok(`Drive found: "${drive.name}" (type: ${drive.driveType}, id: ${drive.id})`);
    if (drive.quota) {
      const gb = (n) => (n / 1024 ** 3).toFixed(2);
      ok(`Quota: ${gb(drive.quota.used)} GB used / ${gb(drive.quota.total)} GB total`);
    }
  }

  // --- Step 3: upload a file (write check) --------------------------------
  step(3, "Uploading a test file (write check)");
  const stamp = new Date().toISOString().replace(/[:.]/g, "-");
  const fileName = `graph-connectivity-test-${stamp}.txt`;
  const filePath = TEST_FOLDER ? `${TEST_FOLDER}/${fileName}` : fileName;
  const fileContent = `OneDrive Graph API connectivity test\nUploaded at: ${new Date().toISOString()}\nMarker: ${stamp}\n`;
  let itemId;
  {
    // PUT to the drive item path; small-file simple upload (< 4 MB).
    const uploadUrl = `${userBase}/drive/root:/${filePath
      .split("/")
      .map(encodeURIComponent)
      .join("/")}:/content`;
    const res = await fetch(uploadUrl, {
      method: "PUT",
      headers: { ...auth, "Content-Type": "text/plain" },
      body: fileContent,
    });
    const text = await res.text();
    showRaw("PUT /drive/root:/…:/content", res, text);
    if (!res.ok) {
      fail(`Upload failed: ${describeText(res, text)}`);
      process.exit(1);
    }
    const item = JSON.parse(text);
    itemId = item.id;
    ok(`Uploaded: ${item.name} (${item.size} bytes, id: ${item.id})`);
    if (item.webUrl) ok(`Web URL: ${item.webUrl}`);
  }

  // --- Step 4: download and verify round-trip -----------------------------
  step(4, "Downloading the file back (read check)");
  {
    const res = await fetch(`${userBase}/drive/items/${itemId}/content`, { headers: auth });
    const text = await res.text();
    showRaw("GET /drive/items/{id}/content", res, text);
    if (!res.ok) {
      fail(`Download failed: ${describeText(res, text)}`);
      process.exit(1);
    }
    if (text === fileContent) {
      ok("Downloaded content matches what was uploaded. Round-trip verified.");
    } else {
      fail("Downloaded content does NOT match the uploaded content!");
      console.log("--- expected ---\n" + fileContent + "--- got ---\n" + text);
      process.exit(1);
    }
  }

  // --- Step 5: cleanup -----------------------------------------------------
  step(5, keep ? "Skipping cleanup (--keep)" : "Deleting the test file (cleanup)");
  if (!keep) {
    const res = await fetch(`${userBase}/drive/items/${itemId}`, {
      method: "DELETE",
      headers: auth,
    });
    const text = await res.text();
    showRaw("DELETE /drive/items/{id}", res, text);
    if (res.ok || res.status === 204) {
      ok("Test file deleted.");
    } else {
      fail(`Could not delete test file (left in place): ${describeText(res, text)}`);
    }
  } else {
    ok(`Left in place at: ${filePath}`);
  }

  console.log("\n\x1b[1;32mAll checks passed — credentials, permissions, upload, and read all work.\x1b[0m");
}

main().catch((err) => {
  console.error("\n\x1b[31mUnexpected error:\x1b[0m", err.message);
  process.exit(1);
});
