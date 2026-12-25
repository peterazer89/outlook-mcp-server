import crypto from "node:crypto";
import { StreamableHTTPServerTransport } from "@modelcontextprotocol/sdk/server/streamableHttp.js";
import { DEFAULT_SCOPES, requestTokenContext } from "../auth.mjs";
import { createOutlookServer } from "../tools.mjs";

function safeEqual(a, b) {
  const bufA = Buffer.from(a);
  const bufB = Buffer.from(b);
  if (bufA.length !== bufB.length) return false;
  return crypto.timingSafeEqual(bufA, bufB);
}

function getBearerToken(req) {
  const auth = req.headers.authorization || "";
  const match = auth.match(/^Bearer\s+(.+)$/i);
  return match ? match[1].trim() : "";
}

function getOrigin(req) {
  const proto = String(req.headers["x-forwarded-proto"] || "https").split(",")[0].trim();
  const fallbackHost = process.env.VERCEL_PROJECT_PRODUCTION_URL || process.env.VERCEL_URL || "localhost:8080";
  const host = String(req.headers["x-forwarded-host"] || req.headers.host || fallbackHost)
    .split(",")[0]
    .trim();
  return `${proto}://${host}`;
}

function setCorsHeaders(res) {
  res.setHeader("Access-Control-Allow-Origin", "*");
  res.setHeader("Access-Control-Allow-Methods", "GET, POST, DELETE, OPTIONS");
  res.setHeader(
    "Access-Control-Allow-Headers",
    "Content-Type, Authorization, X-API-Key, Mcp-Session-Id, MCP-Protocol-Version"
  );
  res.setHeader("Access-Control-Expose-Headers", "WWW-Authenticate, Mcp-Session-Id");
}

function sendOAuthChallenge(req, res, message) {
  const origin = getOrigin(req);
  const resourceMetadataUrl = `${origin}/.well-known/oauth-protected-resource`;
  const scopeStr = DEFAULT_SCOPES.join(" ");
  res.setHeader(
    "WWW-Authenticate",
    `Bearer realm="outlook-mcp", resource_metadata="${resourceMetadataUrl}", scope="${scopeStr}"`
  );
  res.statusCode = 401;
  res.setHeader("Content-Type", "application/json");
  res.end(JSON.stringify({ error: "unauthorized", error_description: message }));
}

export default async function handler(req, res) {
  setCorsHeaders(res);

  if (req.method === "OPTIONS") {
    res.statusCode = 204;
    res.end();
    return;
  }

  const apiKey = (process.env.MCP_API_KEY || "").trim();
  const authMode = (process.env.MCP_AUTH_MODE || (apiKey ? "api_key" : "oauth_passthrough")).trim();
  const bearer = getBearerToken(req);
  const apiKeyHeader = String(req.headers["x-api-key"] || "").trim();
  let passthroughAccessToken = null;

  if (authMode === "api_key") {
    if (!apiKey) {
      res.statusCode = 500;
      res.setHeader("Content-Type", "application/json");
      res.end(JSON.stringify({ error: "Server misconfigured: MCP_AUTH_MODE=api_key requires MCP_API_KEY." }));
      return;
    }
    const provided = apiKeyHeader || bearer;
    if (!provided || !safeEqual(provided, apiKey)) {
      sendOAuthChallenge(req, res, "Unauthorized");
      return;
    }
  } else if (authMode === "oauth_passthrough") {
    if (bearer) {
      passthroughAccessToken = bearer;
    } else if (process.env.MCP_ALLOW_UNAUTHENTICATED !== "true") {
      sendOAuthChallenge(req, res, "Missing Authorization: Bearer <Microsoft Graph access token> header.");
      return;
    }
  }

  if (req.method !== "POST") {
    res.setHeader("Allow", "POST, OPTIONS");
    res.statusCode = 405;
    res.setHeader("Content-Type", "application/json");
    res.end(
      JSON.stringify({
        jsonrpc: "2.0",
        error: { code: -32000, message: "Method not allowed. Use POST for stateless Streamable HTTP MCP." },
        id: null,
      })
    );
    return;
  }

  const mcpServer = createOutlookServer({ iconUrl: `${getOrigin(req)}/icon.svg` });
  const transport = new StreamableHTTPServerTransport({
    sessionIdGenerator: undefined,
  });

  res.on("close", () => {
    transport.close().catch(() => {});
    mcpServer.close().catch(() => {});
  });

  try {
    await mcpServer.connect(transport);
    if (passthroughAccessToken) {
      await requestTokenContext.run({ accessToken: passthroughAccessToken }, () =>
        transport.handleRequest(req, res, req.body)
      );
    } else {
      await transport.handleRequest(req, res, req.body);
    }
  } catch (err) {
    if (!res.headersSent) {
      res.statusCode = 500;
      res.setHeader("Content-Type", "application/json");
      res.end(
        JSON.stringify({
          jsonrpc: "2.0",
          error: { code: -32603, message: err.message || "Internal server error" },
          id: null,
        })
      );
    }
  }
}
