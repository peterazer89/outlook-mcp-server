export default function handler(req, res) {
  const apiKey = (process.env.MCP_API_KEY || "").trim();
  const authMode = (process.env.MCP_AUTH_MODE || (apiKey ? "api_key" : "oauth_passthrough")).trim();
  res.statusCode = 200;
  res.setHeader("Content-Type", "application/json");
  res.end(
    JSON.stringify({
      status: "ok",
      server: "outlook-graph",
      transport: "streamable-http",
      endpoint: "/mcp",
      authMode,
    })
  );
}
