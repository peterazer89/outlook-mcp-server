function readRawBody(req) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    req.on("data", (c) => chunks.push(c));
    req.on("end", () => resolve(Buffer.concat(chunks).toString("utf8")));
    req.on("error", reject);
  });
}

async function parseFormParams(req) {
  if (req.body && typeof req.body === "object" && !Buffer.isBuffer(req.body)) {
    const params = new URLSearchParams();
    for (const [k, v] of Object.entries(req.body)) {
      if (Array.isArray(v)) {
        for (const item of v) params.append(k, String(item));
      } else if (v !== undefined && v !== null) {
        params.set(k, String(v));
      }
    }
    return params;
  }
  const raw =
    typeof req.body === "string"
      ? req.body
      : Buffer.isBuffer(req.body)
        ? req.body.toString("utf8")
        : await readRawBody(req);
  return new URLSearchParams(raw);
}

export default async function handler(req, res) {
  res.setHeader("Access-Control-Allow-Origin", "*");
  res.setHeader("Access-Control-Allow-Methods", "POST, OPTIONS");
  res.setHeader("Access-Control-Allow-Headers", "Content-Type, Authorization");

  if (req.method === "OPTIONS") {
    res.statusCode = 204;
    res.end();
    return;
  }

  if (req.method !== "POST") {
    res.statusCode = 405;
    res.setHeader("Allow", "POST, OPTIONS");
    res.setHeader("Content-Type", "application/json");
    res.end(JSON.stringify({ error: "invalid_request", error_description: "Use POST for token requests." }));
    return;
  }

  try {
    const tenant = (process.env.OUTLOOK_TENANT_ID || "common").trim();
    const params = await parseFormParams(req);

    // Strip RFC 8707 resource parameter that Microsoft Entra ID v2.0 rejects (AADSTS9010010)
    params.delete("resource");

    const upstreamHeaders = {
      "Content-Type": "application/x-www-form-urlencoded",
      Accept: "application/json",
    };
    if (req.headers.authorization) {
      upstreamHeaders.Authorization = req.headers.authorization;
    }

    const upstreamUrl = `https://login.microsoftonline.com/${encodeURIComponent(tenant)}/oauth2/v2.0/token`;
    const upstreamResp = await fetch(upstreamUrl, {
      method: "POST",
      headers: upstreamHeaders,
      body: params.toString(),
    });

    const text = await upstreamResp.text();
    res.statusCode = upstreamResp.status;
    res.setHeader("Content-Type", upstreamResp.headers.get("content-type") || "application/json");
    res.setHeader("Cache-Control", "no-store");
    res.setHeader("Pragma", "no-cache");
    res.end(text);
  } catch (err) {
    res.statusCode = 500;
    res.setHeader("Content-Type", "application/json");
    res.end(JSON.stringify({ error: "server_error", error_description: err.message }));
  }
}
