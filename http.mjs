import crypto from "node:crypto";
import http from "node:http";
import { StreamableHTTPServerTransport } from "@modelcontextprotocol/sdk/server/streamableHttp.js";
import { requestTokenContext } from "./auth.mjs";
import { createOutlookServer } from "./tools.mjs";

const PORT = Number(process.env.PORT || 8080);
const HOST = process.env.HOST || "0.0.0.0";
const MCP_PATH = process.env.MCP_PATH || "/mcp";
const MCP_API_KEY = (process.env.MCP_API_KEY || "").trim();
const MCP_AUTH_MODE = (process.env.MCP_AUTH_MODE || (MCP_API_KEY ? "api_key" : "oauth_passthrough")).trim();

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

function sendJson(res, statusCode, payload, extraHeaders = {}) {
  const body = JSON.stringify(payload);
  res.writeHead(statusCode, {
    "Content-Type": "application/json",
    "Content-Length": Buffer.byteLength(body),
    ...extraHeaders,
  });
  res.end(body);
}

function readJsonBody(req, maxBytes = 2 * 1024 * 1024) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let total = 0;
    req.on("data", (chunk) => {
      total += chunk.length;
      if (total > maxBytes) {
        reject(new Error("Request body too large"));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on("end", () => {
      const raw = Buffer.concat(chunks).toString("utf8");
      if (!raw.trim()) {
        resolve(undefined);
        return;
      }
      try {
        resolve(JSON.parse(raw));
      } catch {
        reject(new Error("Invalid JSON body"));
      }
    });
    req.on("error", reject);
  });
}

function setCorsHeaders(res) {
  res.setHeader("Access-Control-Allow-Origin", "*");
  res.setHeader("Access-Control-Allow-Methods", "POST, OPTIONS");
  res.setHeader("Access-Control-Allow-Headers", "Content-Type, Authorization, X-API-Key, Mcp-Session-Id");
}

const httpServer = http.createServer(async (req, res) => {
  setCorsHeaders(res);
  const url = new URL(req.url || "/", `http://${req.headers.host || "localhost"}`);

  if (req.method === "OPTIONS") {
    res.writeHead(204);
    res.end();
    return;
  }

  if (url.pathname === "/healthz" && req.method === "GET") {
    sendJson(res, 200, {
      status: "ok",
      server: "outlook-graph",
      transport: "streamable-http",
      endpoint: MCP_PATH,
      authMode: MCP_AUTH_MODE,
    });
    return;
  }

  if (url.pathname !== MCP_PATH) {
    sendJson(res, 404, { error: "Not found", mcpEndpoint: MCP_PATH, healthEndpoint: "/healthz" });
    return;
  }

  if (req.method !== "POST") {
    sendJson(
      res,
      405,
      {
        jsonrpc: "2.0",
        error: { code: -32000, message: "Method not allowed. Use POST for stateless Streamable HTTP MCP." },
        id: null,
      },
      { Allow: "POST, OPTIONS" }
    );
    return;
  }

  // Authenticate incoming MCP request
  const bearer = getBearerToken(req);
  const apiKeyHeader = String(req.headers["x-api-key"] || "").trim();
  let passthroughAccessToken = null;

  if (MCP_AUTH_MODE === "api_key") {
    if (!MCP_API_KEY) {
      sendJson(res, 500, { error: "Server misconfigured: MCP_AUTH_MODE=api_key requires MCP_API_KEY." });
      return;
    }
    const provided = apiKeyHeader || bearer;
    if (!provided || !safeEqual(provided, MCP_API_KEY)) {
      sendJson(res, 401, { error: "Unauthorized" }, { "WWW-Authenticate": 'Bearer realm="outlook-mcp"' });
      return;
    }
  } else if (MCP_AUTH_MODE === "oauth_passthrough") {
    if (bearer) {
      passthroughAccessToken = bearer;
    } else if (process.env.MCP_ALLOW_UNAUTHENTICATED !== "true") {
      sendJson(
        res,
        401,
        { error: "Missing Authorization: Bearer <Microsoft Graph access token> header." },
        { "WWW-Authenticate": 'Bearer realm="outlook-mcp"' }
      );
      return;
    }
  }

  let body;
  try {
    body = await readJsonBody(req);
  } catch (err) {
    sendJson(res, 400, {
      jsonrpc: "2.0",
      error: { code: -32700, message: err.message },
      id: null,
    });
    return;
  }

  const mcpServer = createOutlookServer();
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
        transport.handleRequest(req, res, body)
      );
    } else {
      await transport.handleRequest(req, res, body);
    }
  } catch (err) {
    if (!res.headersSent) {
      sendJson(res, 500, {
        jsonrpc: "2.0",
        error: { code: -32603, message: err.message || "Internal server error" },
        id: null,
      });
    }
  }
});

httpServer.listen(PORT, HOST, () => {
  console.error(
    `[outlook-graph] Streamable HTTP MCP listening on http://${HOST}:${PORT}${MCP_PATH} (authMode=${MCP_AUTH_MODE})`
  );
});
