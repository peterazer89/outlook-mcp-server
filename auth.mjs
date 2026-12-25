import { AsyncLocalStorage } from "node:async_hooks";
import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
export const PLUGIN_ROOT = path.resolve(__dirname, "..");
const CONFIG_PATH = path.join(PLUGIN_ROOT, ".config.json");
const TOKENS_PATH = path.join(PLUGIN_ROOT, ".tokens.json");
const DEVICE_CODE_PATH = path.join(PLUGIN_ROOT, ".device_code.json");

// Holds a per-request OAuth Bearer token when running behind Streamable HTTP OAuth passthrough
export const requestTokenContext = new AsyncLocalStorage();
let memoryTokens = null;

export const DEFAULT_SCOPES = [
  "offline_access",
  "User.Read",
  "Mail.Read",
  "Mail.ReadWrite",
  "Mail.Send",
  "Calendars.Read",
  "Calendars.ReadWrite",
];

async function readJsonFile(filePath) {
  try {
    const raw = await fs.readFile(filePath, "utf8");
    return JSON.parse(raw);
  } catch (err) {
    if (err && err.code === "ENOENT") return null;
    throw err;
  }
}

async function writeJsonFile(filePath, data) {
  await fs.writeFile(filePath, JSON.stringify(data, null, 2) + "\n", {
    encoding: "utf8",
    mode: 0o600,
  });
}

export async function getAuthConfig() {
  const fileCfg = (await readJsonFile(CONFIG_PATH)) || {};
  const clientId = (process.env.OUTLOOK_CLIENT_ID || fileCfg.clientId || "").trim();
  const tenantId = (process.env.OUTLOOK_TENANT_ID || fileCfg.tenantId || "common").trim();
  return { clientId, tenantId };
}

export async function saveAuthConfig({ clientId, tenantId = "common" }) {
  if (!clientId || !clientId.trim()) {
    throw new Error("clientId is required.");
  }
  const normalized = {
    clientId: clientId.trim(),
    tenantId: (tenantId || "common").trim(),
  };
  await writeJsonFile(CONFIG_PATH, normalized);
  return normalized;
}

export async function getStoredTokens() {
  const fileTokens = await readJsonFile(TOKENS_PATH);
  if (fileTokens) return fileTokens;
  if (memoryTokens) return memoryTokens;
  if (process.env.OUTLOOK_REFRESH_TOKEN) {
    return {
      access_token: null,
      refresh_token: process.env.OUTLOOK_REFRESH_TOKEN.trim(),
      expires_at: 0,
    };
  }
  return null;
}

export async function saveTokens(tokenResponse) {
  const nowSec = Math.floor(Date.now() / 1000);
  const existing = (await getStoredTokens()) || {};
  const tokens = {
    access_token: tokenResponse.access_token,
    refresh_token: tokenResponse.refresh_token || existing.refresh_token || null,
    token_type: tokenResponse.token_type || "Bearer",
    scope: tokenResponse.scope || existing.scope || DEFAULT_SCOPES.join(" "),
    expires_at: nowSec + Number(tokenResponse.expires_in || 3600),
    updated_at: new Date().toISOString(),
  };
  memoryTokens = tokens;
  try {
    await writeJsonFile(TOKENS_PATH, tokens);
  } catch {
    // Read-only filesystem (e.g., stateless container): keep refreshed token in memory
  }
  return tokens;
}

export async function clearTokens() {
  memoryTokens = null;
  await fs.rm(TOKENS_PATH, { force: true });
  await fs.rm(DEVICE_CODE_PATH, { force: true });
}

export async function startDeviceCodeFlow() {
  const { clientId, tenantId } = await getAuthConfig();
  if (!clientId) {
    throw new Error(
      "Outlook plugin is not configured with a Microsoft Entra ID Application (client) ID. " +
        "Call outlook_auth_configure with your clientId (or set OUTLOOK_CLIENT_ID in mcp_config.json). " +
        "See README.md for 2-minute setup instructions."
    );
  }

  const url = `https://login.microsoftonline.com/${encodeURIComponent(tenantId)}/oauth2/v2.0/devicecode`;
  const body = new URLSearchParams({
    client_id: clientId,
    scope: DEFAULT_SCOPES.join(" "),
  });

  const resp = await fetch(url, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body,
  });
  const data = await resp.json();
  if (!resp.ok) {
    throw new Error(
      `Failed to start device code flow (${resp.status}): ${data.error_description || data.error || JSON.stringify(data)}`
    );
  }

  const state = {
    clientId,
    tenantId,
    device_code: data.device_code,
    user_code: data.user_code,
    verification_uri: data.verification_uri,
    message: data.message,
    interval: Number(data.interval || 5),
    expires_at: Math.floor(Date.now() / 1000) + Number(data.expires_in || 900),
  };
  await writeJsonFile(DEVICE_CODE_PATH, state);

  return {
    user_code: state.user_code,
    verification_uri: state.verification_uri,
    message: state.message,
    expires_in: Number(data.expires_in || 900),
  };
}

export async function completeDeviceCodeFlow({ waitSeconds = 5 } = {}) {
  const state = await readJsonFile(DEVICE_CODE_PATH);
  if (!state || !state.device_code) {
    throw new Error("No pending sign-in found. Call outlook_auth_start first.");
  }
  const nowSec = Math.floor(Date.now() / 1000);
  if (nowSec >= state.expires_at) {
    await fs.rm(DEVICE_CODE_PATH, { force: true });
    throw new Error("The device code expired. Call outlook_auth_start to get a new code.");
  }

  const url = `https://login.microsoftonline.com/${encodeURIComponent(state.tenantId)}/oauth2/v2.0/token`;
  const deadline = Date.now() + Math.max(0, waitSeconds) * 1000;
  const pollIntervalMs = Math.max(2, state.interval || 5) * 1000;

  while (true) {
    const body = new URLSearchParams({
      grant_type: "urn:ietf:params:oauth:grant-type:device_code",
      client_id: state.clientId,
      device_code: state.device_code,
    });

    const resp = await fetch(url, {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body,
    });
    const data = await resp.json();

    if (resp.ok && data.access_token) {
      const tokens = await saveTokens(data);
      await fs.rm(DEVICE_CODE_PATH, { force: true });
      return { status: "authenticated", expires_at: tokens.expires_at };
    }

    if (data.error === "authorization_pending" || data.error === "slow_down") {
      if (Date.now() >= deadline) {
        return {
          status: "pending",
          user_code: state.user_code,
          verification_uri: state.verification_uri,
          message:
            "Sign-in is still pending. Complete verification in the browser, then call outlook_auth_complete again.",
        };
      }
      await new Promise((r) => setTimeout(r, Math.min(pollIntervalMs, Math.max(500, deadline - Date.now()))));
      continue;
    }

    await fs.rm(DEVICE_CODE_PATH, { force: true });
    throw new Error(
      `Sign-in failed (${data.error || resp.status}): ${data.error_description || JSON.stringify(data)}`
    );
  }
}

export async function refreshAccessToken() {
  const { clientId, tenantId } = await getAuthConfig();
  const tokens = await getStoredTokens();
  if (!clientId) {
    throw new Error("OUTLOOK_CLIENT_ID is not configured.");
  }
  if (!tokens || !tokens.refresh_token) {
    throw new Error("Not signed in to Outlook. Run outlook_auth_start to authenticate.");
  }

  const url = `https://login.microsoftonline.com/${encodeURIComponent(tenantId)}/oauth2/v2.0/token`;
  const body = new URLSearchParams({
    grant_type: "refresh_token",
    client_id: clientId,
    refresh_token: tokens.refresh_token,
    scope: DEFAULT_SCOPES.join(" "),
  });

  const resp = await fetch(url, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body,
  });
  const data = await resp.json();
  if (!resp.ok || !data.access_token) {
    throw new Error(
      `Failed to refresh Outlook token (${data.error || resp.status}): ${data.error_description || JSON.stringify(data)}. Run outlook_auth_start to sign in again.`
    );
  }
  return saveTokens(data);
}

export async function getValidAccessToken() {
  const reqToken = requestTokenContext.getStore()?.accessToken;
  if (reqToken) {
    return reqToken;
  }
  const tokens = await getStoredTokens();
  if (!tokens || (!tokens.access_token && !tokens.refresh_token)) {
    throw new Error(
      "Not signed in to Outlook. Call outlook_auth_start to sign in with your Microsoft account."
    );
  }
  const nowSec = Math.floor(Date.now() / 1000);
  if (tokens.access_token && tokens.expires_at && nowSec < tokens.expires_at - 120) {
    return tokens.access_token;
  }
  const refreshed = await refreshAccessToken();
  return refreshed.access_token;
}

// Standalone CLI entry point: node auth.mjs login [--client-id ID] [--tenant-id TENANT]
if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const args = process.argv.slice(2);
  const cmd = args[0] || "status";

  const getArg = (flag) => {
    const idx = args.indexOf(flag);
    return idx !== -1 && args[idx + 1] ? args[idx + 1] : null;
  };

  (async () => {
    const clientIdArg = getArg("--client-id");
    const tenantIdArg = getArg("--tenant-id");
    if (clientIdArg) {
      await saveAuthConfig({ clientId: clientIdArg, tenantId: tenantIdArg || "common" });
      console.log("Saved Microsoft Entra ID config to .config.json");
    }

    if (cmd === "logout") {
      await clearTokens();
      console.log("Signed out and cleared local Outlook tokens.");
      return;
    }

    if (cmd === "status") {
      const cfg = await getAuthConfig();
      const tokens = await getStoredTokens();
      console.log(
        JSON.stringify(
          {
            configured: Boolean(cfg.clientId),
            tenantId: cfg.tenantId,
            signedIn: Boolean(tokens && tokens.access_token),
            expiresAt: tokens?.expires_at ? new Date(tokens.expires_at * 1000).toISOString() : null,
          },
          null,
          2
        )
      );
      return;
    }

    if (cmd === "login") {
      const flow = await startDeviceCodeFlow();
      console.log("\n" + flow.message + "\n");
      console.log("Waiting for you to complete sign-in in your browser...");
      const result = await completeDeviceCodeFlow({ waitSeconds: Math.min(flow.expires_in, 300) });
      if (result.status === "authenticated") {
        console.log("Successfully authenticated with Microsoft Outlook!");
      } else {
        console.log("Sign-in timed out while still pending. Please run again.");
        process.exitCode = 1;
      }
      return;
    }

    console.error("Usage: node auth.mjs [login|status|logout] [--client-id <id>] [--tenant-id <tenant>]");
    process.exitCode = 1;
  })().catch((err) => {
    console.error("Error:", err.message);
    process.exitCode = 1;
  });
}
