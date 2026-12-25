import { DEFAULT_SCOPES } from "../auth.mjs";

function getOrigin(req) {
  const proto = String(req.headers["x-forwarded-proto"] || "https").split(",")[0].trim();
  const fallbackHost = process.env.VERCEL_PROJECT_PRODUCTION_URL || process.env.VERCEL_URL || "localhost:8080";
  const host = String(req.headers["x-forwarded-host"] || req.headers.host || fallbackHost)
    .split(",")[0]
    .trim();
  return `${proto}://${host}`;
}

export default function handler(req, res) {
  res.setHeader("Access-Control-Allow-Origin", "*");
  res.setHeader("Access-Control-Allow-Methods", "GET, OPTIONS");
  res.setHeader("Access-Control-Allow-Headers", "Content-Type, Authorization, MCP-Protocol-Version");

  if (req.method === "OPTIONS") {
    res.statusCode = 204;
    res.end();
    return;
  }

  const origin = getOrigin(req);
  const url = new URL(req.url || "/", origin);
  const kind = url.searchParams.get("kind") || "protected-resource";

  res.statusCode = 200;
  res.setHeader("Content-Type", "application/json");
  res.setHeader("Cache-Control", "public, max-age=300");

  if (kind === "authorization-server") {
    res.end(
      JSON.stringify({
        issuer: origin,
        authorization_endpoint: `${origin}/oauth/authorize`,
        token_endpoint: `${origin}/oauth/token`,
        response_types_supported: ["code"],
        response_modes_supported: ["query"],
        grant_types_supported: ["authorization_code", "refresh_token"],
        code_challenge_methods_supported: ["S256"],
        token_endpoint_auth_methods_supported: ["client_secret_post", "client_secret_basic", "none"],
        scopes_supported: DEFAULT_SCOPES,
      })
    );
    return;
  }

  res.end(
    JSON.stringify({
      resource: `${origin}/mcp`,
      authorization_servers: [origin],
      scopes_supported: DEFAULT_SCOPES,
      bearer_methods_supported: ["header"],
    })
  );
}
