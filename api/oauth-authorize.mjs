import { DEFAULT_SCOPES } from "../auth.mjs";

export default function handler(req, res) {
  const tenant = (process.env.OUTLOOK_TENANT_ID || "common").trim();
  const url = new URL(req.url || "/", "https://localhost");
  const params = new URLSearchParams(url.searchParams);

  // Strip RFC 8707 resource parameter that Microsoft Entra ID v2.0 rejects (AADSTS9010010)
  params.delete("resource");

  if (!params.get("scope")) {
    params.set("scope", DEFAULT_SCOPES.join(" "));
  }

  const target = `https://login.microsoftonline.com/${encodeURIComponent(tenant)}/oauth2/v2.0/authorize?${params.toString()}`;
  res.statusCode = 302;
  res.setHeader("Location", target);
  res.setHeader("Cache-Control", "no-store");
  res.end();
}
