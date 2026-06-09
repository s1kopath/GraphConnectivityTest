// Diagnose why OneDrive drive access fails even though the token is valid.
//
// Decodes the access token's `roles` claim (which application permissions were
// actually granted + admin-consented) and probes a few endpoints to pinpoint
// whether the problem is permissions or a missing/unlicensed OneDrive.
//
// Usage:  node diagnose.js

import { readFileSync } from "node:fs";

const GRAPH = "https://graph.microsoft.com/v1.0";

function loadEnv() {
  try {
    const raw = readFileSync(new URL(".env", import.meta.url), "utf8");
    for (const line of raw.split("\n")) {
      const t = line.trim();
      if (!t || t.startsWith("#")) continue;
      const eq = t.indexOf("=");
      if (eq === -1) continue;
      const k = t.slice(0, eq).trim();
      let v = t.slice(eq + 1).trim();
      if ((v.startsWith('"') && v.endsWith('"')) || (v.startsWith("'") && v.endsWith("'")))
        v = v.slice(1, -1);
      if (!(k in process.env)) process.env[k] = v;
    }
  } catch {}
}

const ok = (m) => console.log(`  \x1b[32m✓\x1b[0m ${m}`);
const bad = (m) => console.log(`  \x1b[31m✗\x1b[0m ${m}`);
const info = (m) => console.log(`  \x1b[36mi\x1b[0m ${m}`);

function decodeJwt(token) {
  const payload = token.split(".")[1];
  const json = Buffer.from(payload, "base64url").toString("utf8");
  return JSON.parse(json);
}

const RAW = process.argv.includes("--raw");

async function probe(label, url, headers) {
  const res = await fetch(url, { headers });
  const body = await res.text();
  let msg = body;
  try {
    const j = JSON.parse(body);
    msg = j.error ? `${j.error.code}: ${j.error.message}` : "(ok)";
  } catch {}
  const line = `${label}: ${res.status} ${res.statusText} — ${msg}`;
  res.ok ? ok(line) : bad(line);
  if (RAW) {
    let pretty = body;
    try {
      pretty = JSON.stringify(JSON.parse(body), null, 2);
    } catch {}
    console.log("\x1b[90m" + (pretty || "(empty body)").replace(/^/gm, "      ") + "\x1b[0m");
  }
  return { res, body };
}

async function main() {
  loadEnv();
  const { TENANT_ID, CLIENT_ID, CLIENT_SECRET, TARGET_USER } = process.env;

  console.log("\x1b[1mOneDrive Graph diagnostic\x1b[0m\n");

  // 1. Token
  const tokRes = await fetch(
    `https://login.microsoftonline.com/${TENANT_ID}/oauth2/v2.0/token`,
    {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({
        client_id: CLIENT_ID,
        client_secret: CLIENT_SECRET,
        scope: "https://graph.microsoft.com/.default",
        grant_type: "client_credentials",
      }),
    }
  );
  if (!tokRes.ok) {
    bad("Could not get token: " + (await tokRes.text()));
    process.exit(1);
  }
  const token = (await tokRes.json()).access_token;
  ok("Access token acquired.");

  // 2. Decode + show the granted application permissions
  console.log("\n\x1b[1mToken claims\x1b[0m");
  const claims = decodeJwt(token);
  if (RAW) {
    // Full decoded JWT payload (the token string itself is NOT printed).
    console.log("\x1b[90m" + JSON.stringify(claims, null, 2).replace(/^/gm, "  ") + "\x1b[0m");
  }
  info(`aud (audience) : ${claims.aud}`);
  info(`tid (tenant)   : ${claims.tid}`);
  info(`app name       : ${claims.app_displayname || "(none)"}`);
  const roles = claims.roles || [];
  if (roles.length === 0) {
    bad("roles claim is EMPTY — no application permissions are admin-consented.");
    console.log(
      "      → In Azure: App registration → API permissions → add a Microsoft Graph\n" +
        "        APPLICATION permission (Files.ReadWrite.All) → 'Grant admin consent'.\n" +
        "        Delegated permissions do NOT work for app-only flows."
    );
  } else {
    ok(`roles (granted app permissions): ${roles.join(", ")}`);
    const fileRoles = roles.filter((r) => /^(Files|Sites)\./.test(r));
    if (fileRoles.length === 0)
      bad("None of the granted roles allow file/drive access (need Files.* or Sites.*).");
  }

  // 3. Probe endpoints to localize the failure
  console.log("\n\x1b[1mEndpoint probes\x1b[0m");
  const auth = { Authorization: `Bearer ${token}` };
  const u = encodeURIComponent(TARGET_USER);

  await probe("GET /organization      ", `${GRAPH}/organization`, auth);
  const { res: userRes } = await probe(
    "GET /users/{target}    ",
    `${GRAPH}/users/${u}?$select=id,displayName,userPrincipalName,assignedLicenses`,
    auth
  );
  await probe("GET /users/{t}/drive   ", `${GRAPH}/users/${u}/drive`, auth);
  await probe(
    "GET /users/{t}/drives  ",
    `${GRAPH}/users/${u}/drives`,
    auth
  );

  // 4. License hint
  if (userRes.ok) {
    const user = await (
      await fetch(
        `${GRAPH}/users/${u}?$select=assignedLicenses`,
        { headers: auth }
      )
    ).json();
    const lic = user.assignedLicenses || [];
    console.log("");
    if (lic.length === 0)
      bad("Target user has NO assigned licenses → no OneDrive provisioned. Drive access will fail.");
    else info(`Target user has ${lic.length} assigned license(s).`);
  }

  console.log("\n\x1b[1mHow to read this:\x1b[0m");
  console.log("  • roles empty / no Files.* role   → grant + admin-consent Files.ReadWrite.All (Application).");
  console.log("  • roles OK but /drive 401/404     → user unlicensed or OneDrive not provisioned.");
  console.log("  • /users/{target} itself 404/403  → wrong TARGET_USER, or no User.Read.All app permission.");
}

main().catch((e) => {
  console.error("Unexpected:", e.message);
  process.exit(1);
});
