# Microsoft Outlook MCP Server

Connect **Microsoft Outlook Mail & Calendar** directly to **Google Gemini** (Custom Connected Apps), **Antigravity**, **Claude**, **Cursor**, or any **Model Context Protocol (MCP)** client—self-hosted for free on your own Vercel account.

- **Works with Personal Outlook.com / Hotmail** and **Microsoft 365 Work / School** accounts
- **100% Stateless & Private:** Zero passwords, tokens, or emails are stored on your server
- **20 Ready-to-Use Tools:** Read, search, draft, send, reply, organize emails, and view/create/update/respond to calendar meetings
- **Gemini & Entra ID v2.0 Ready:** Includes RFC 9728 / RFC 8414 OAuth discovery + `/oauth/authorize` and `/oauth/token` proxies that strip the RFC 8707 `resource` parameter (fixing Microsoft's `AADSTS9010010` error automatically)

---

## Quick Start (5 Minutes, Free Tier)

### Step 1: Deploy your own private copy on Vercel

Click the button below to clone and deploy this repo to your own free Vercel account:

[![Deploy with Vercel](https://vercel.com/button)](https://vercel.com/new/clone?repository-url=https%3A%2F%2Fgithub.com%2Fpeterazer89%2Foutlook-mcp-server&env=MCP_AUTH_MODE,OUTLOOK_TENANT_ID&envDescription=Set%20MCP_AUTH_MODE%20to%20oauth_passthrough%20and%20OUTLOOK_TENANT_ID%20to%20common&project-name=outlook-mcp)

When Vercel asks for Environment Variables, enter:
| Variable | Value |
| --- | --- |
| `MCP_AUTH_MODE` | `oauth_passthrough` |
| `OUTLOOK_TENANT_ID` | `common` *(supports both personal Outlook/Hotmail and Microsoft 365 work/school accounts; or use your company's Directory/Tenant ID)* |

Once deployed:
1. Open your Vercel project → **Settings → Deployment Protection** and make sure **Vercel Authentication** is **disabled** for Production (otherwise Gemini cannot reach `/mcp`).
2. Copy your production URL — your MCP endpoint is:
   ```text
   https://<your-vercel-app>.vercel.app/mcp
   ```
   *(Quick test: open `https://<your-vercel-app>.vercel.app/healthz` in your browser—you should see `{"status":"ok",...}`.)*

---

### Step 2: Create a Microsoft Entra ID (Azure) App Registration

1. Open [Azure Portal — App registrations](https://portal.azure.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade) and click **+ New registration**.
2. **Name:** `Gemini Outlook MCP`
3. **Supported account types:** Select **Accounts in any organizational directory (Any Microsoft Entra ID tenant - Multitenant) and personal Microsoft accounts (e.g. Skype, Xbox)**.
4. **Redirect URI:**
   - Choose **Web** from the dropdown.
   - In Gemini's **Connect to an MCP server** dialog, expand **Additional settings**, click **Copy redirect URI**, and paste it here.
5. Click **Register**.
6. On the **Overview** page, copy the **Application (client) ID** (this is your **Client ID**).
7. In the left sidebar, go to **Certificates & secrets → + New client secret**, create one, and immediately copy the **Value** column *(not the Secret ID!)* — this is your **Client secret**.
8. In the left sidebar, go to **API permissions → + Add a permission → Microsoft Graph → Delegated permissions**, search for and check all 7 permissions, then click **Add permissions**:
   - `offline_access`
   - `User.Read`
   - `Mail.Read`
   - `Mail.ReadWrite`
   - `Mail.Send`
   - `Calendars.Read`
   - `Calendars.ReadWrite`

---

### Step 3: Connect to Google Gemini

1. In Gemini, open **Settings → Connected Apps → Connect to an MCP server**.
2. **MCP Server URL:** `https://<your-vercel-app>.vercel.app/mcp`
3. Click **Additional settings → Show more**:
   - **Client ID:** your Azure **Application (client) ID**
   - **Client secret:** your Azure **Client secret Value**
4. Click **Next** → scroll down on Google's **Link your Google Account** screen and click **Agree and continue**.
5. Sign in with your Microsoft Outlook/Hotmail (or Microsoft 365 business) account and click **Accept**.

You're connected! Try asking Gemini:
- *"Check my latest unread emails in Outlook"*
- *"Summarize my Outlook calendar for this week"*
- *"Draft a reply to the latest email from Alex"*

---

## Included Tools (20)

| Category | Tools |
| --- | --- |
| **Mail (9)** | `outlook_list_folders`, `outlook_list_messages`, `outlook_get_message`, `outlook_create_draft`, `outlook_send_mail`, `outlook_reply_message`, `outlook_update_message`, `outlook_move_message`, `outlook_delete_message` |
| **Calendar (6)** | `outlook_list_events`, `outlook_get_event`, `outlook_create_event`, `outlook_update_event`, `outlook_delete_event`, `outlook_respond_event` |
| **Auth / Status (5)** | `outlook_auth_status`, `outlook_auth_configure`, `outlook_auth_start`, `outlook_auth_complete`, `outlook_auth_logout` |

---

## Alternative Deployment & Local Usage

### Google Cloud Run (Docker)
```bash
gcloud run deploy outlook-mcp \
  --source . \
  --region us-central1 \
  --allow-unauthenticated \
  --set-env-vars MCP_AUTH_MODE=oauth_passthrough,OUTLOOK_TENANT_ID=common
```

### Local `stdio` (Antigravity, Gemini CLI, Claude Desktop)
Enable **Allow public client flows = Yes** under **Authentication** in Azure, then run:
```bash
npm install
node auth.mjs login --client-id "<your-client-id>"
```
Add to your MCP config:
```json
{
  "mcpServers": {
    "outlook": {
      "command": "node",
      "args": ["/absolute/path/to/outlook-mcp-server/index.mjs"]
    }
  }
}
```

---

## Security & Privacy
- **Stateless:** In `oauth_passthrough` mode, your server never stores passwords, OAuth tokens, or email content. Every request forwards your Bearer token directly to `https://graph.microsoft.com/v1.0` over HTTPS.
- **Keep secrets private:** Never commit `.env`, `.tokens.json`, `.config.json`, or your Azure Client Secret.
- **Revoke anytime:** Remove access at [account.live.com/consent/Manage](https://account.live.com/consent/Manage) or delete the Client Secret in Azure Portal.

## License
MIT
