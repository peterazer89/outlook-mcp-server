import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { z } from "zod";
import {
  clearTokens,
  completeDeviceCodeFlow,
  getAuthConfig,
  getStoredTokens,
  requestTokenContext,
  saveAuthConfig,
  startDeviceCodeFlow,
} from "./auth.mjs";
import {
  createDraft,
  createEvent,
  deleteEvent,
  deleteMessage,
  getEvent,
  getMe,
  getMessage,
  listEvents,
  listMailFolders,
  listMessages,
  moveMessage,
  replyMessage,
  respondEvent,
  sendMail,
  updateEvent,
  updateMessage,
} from "./graph.mjs";

function ok(data) {
  return {
    content: [
      {
        type: "text",
        text: typeof data === "string" ? data : JSON.stringify(data, null, 2),
      },
    ],
  };
}

function wrap(handler) {
  return async (args) => {
    try {
      const result = await handler(args);
      return ok(result);
    } catch (err) {
      return {
        isError: true,
        content: [{ type: "text", text: `Error: ${err.message}` }],
      };
    }
  };
}

export function createOutlookServer({ origin = null } = {}) {
  const server = new McpServer({
    name: "outlook-graph",
    title: "Microsoft Outlook",
    version: "1.2.1",
    description: "Read, search, draft, send, and organize Microsoft Outlook mail and manage calendar events.",
    ...(origin
      ? {
          icons: [
            {
              src: `${origin}/icon.png`,
              mimeType: "image/png",
              sizes: ["128x128"],
            },
            {
              src: `${origin}/icon.svg`,
              mimeType: "image/svg+xml",
              sizes: ["any"],
            },
          ],
        }
      : {}),
  });

  // --- Auth & Configuration Tools ---

  server.tool(
    "outlook_auth_status",
    "Check Microsoft Outlook authentication status, configured client/tenant IDs, and signed-in user profile.",
    {},
    wrap(async () => {
      const hasRequestBearer = Boolean(requestTokenContext.getStore()?.accessToken);
      const cfg = await getAuthConfig();
      const tokens = await getStoredTokens();
      const status = {
        authMode: hasRequestBearer ? "oauth_bearer_passthrough" : "local_or_env_tokens",
        configured: hasRequestBearer || Boolean(cfg.clientId),
        tenantId: cfg.tenantId,
        signedIn: hasRequestBearer || Boolean(tokens && (tokens.access_token || tokens.refresh_token)),
        tokenExpiresAt: tokens?.expires_at ? new Date(tokens.expires_at * 1000).toISOString() : null,
        user: null,
      };
      if (status.signedIn) {
        try {
          status.user = await getMe();
        } catch (err) {
          status.profileError = err.message;
        }
      }
      return status;
    })
  );

  server.tool(
    "outlook_auth_configure",
    "Save the Microsoft Entra ID Application (client) ID and optional tenant ID for Outlook authentication.",
    {
      clientId: z.string().min(1).describe("Application (client) ID from Microsoft Entra / Azure App Registration."),
      tenantId: z
        .string()
        .optional()
        .default("common")
        .describe('Tenant ID: "common" (personal + work/school), "consumers" (personal Outlook.com), "organizations", or a specific directory GUID.'),
    },
    wrap(async ({ clientId, tenantId }) => {
      const saved = await saveAuthConfig({ clientId, tenantId });
      return {
        saved: true,
        ...saved,
        nextStep: "Call outlook_auth_start to sign in via Microsoft Device Code Flow.",
      };
    })
  );

  server.tool(
    "outlook_auth_start",
    "Start Microsoft OAuth2 Device Code Flow to sign in to Outlook. Returns a verification URL and user code for the user.",
    {},
    wrap(async () => startDeviceCodeFlow())
  );

  server.tool(
    "outlook_auth_complete",
    "Complete a pending Microsoft Device Code sign-in after the user has authorized in their browser.",
    {
      waitSeconds: z
        .number()
        .int()
        .min(0)
        .max(30)
        .optional()
        .default(5)
        .describe("Seconds to poll before returning if authorization is still pending."),
    },
    wrap(async ({ waitSeconds }) => {
      const res = await completeDeviceCodeFlow({ waitSeconds });
      if (res.status === "authenticated") {
        const user = await getMe();
        return { ...res, user };
      }
      return res;
    })
  );

  server.tool(
    "outlook_auth_logout",
    "Sign out of Outlook by clearing locally cached OAuth tokens.",
    {},
    wrap(async () => {
      await clearTokens();
      return { signedOut: true };
    })
  );

  // --- Mail Tools ---

  server.tool(
    "outlook_list_folders",
    "List Outlook mail folders with unread and total message counts.",
    {
      top: z.number().int().min(1).max(100).optional().default(50),
    },
    wrap(async ({ top }) => listMailFolders({ top }))
  );

  server.tool(
    "outlook_list_messages",
    "List or search Outlook email messages in a folder (default: inbox).",
    {
      folder: z
        .string()
        .optional()
        .default("inbox")
        .describe('Well-known folder name ("inbox", "sentitems", "drafts", "deleteditems", "archive", "junkemail", "all") or a folder ID.'),
      top: z.number().int().min(1).max(50).optional().default(20).describe("Maximum number of messages to return."),
      unreadOnly: z.boolean().optional().default(false).describe("Return only unread messages (ignored when search is provided)."),
      search: z.string().optional().describe("Full-text KQL search query (e.g. 'from:alice@example.com invoice')."),
      filter: z.string().optional().describe("Optional OData $filter expression (ignored when search is provided)."),
    },
    wrap(async (args) => listMessages(args))
  );

  server.tool(
    "outlook_get_message",
    "Read the full content and metadata of an Outlook email message by ID.",
    {
      messageId: z.string().min(1).describe("The Graph message ID."),
      preferText: z.boolean().optional().default(true).describe("Request plain-text body instead of raw HTML."),
    },
    wrap(async ({ messageId, preferText }) => getMessage(messageId, { preferText }))
  );

  server.tool(
    "outlook_send_mail",
    "Send an email via Microsoft Outlook.",
    {
      to: z.array(z.string().email()).min(1).describe("Recipient email addresses."),
      cc: z.array(z.string().email()).optional().default([]),
      bcc: z.array(z.string().email()).optional().default([]),
      subject: z.string().describe("Email subject line."),
      body: z.string().describe("Email body content."),
      isHtml: z.boolean().optional().default(false).describe("Set true if body is HTML."),
      saveToSentItems: z.boolean().optional().default(true),
    },
    wrap(async (args) => sendMail(args))
  );

  server.tool(
    "outlook_create_draft",
    "Create a draft email in the Outlook Drafts folder without sending it.",
    {
      to: z.array(z.string().email()).optional().default([]),
      cc: z.array(z.string().email()).optional().default([]),
      bcc: z.array(z.string().email()).optional().default([]),
      subject: z.string().describe("Draft subject line."),
      body: z.string().describe("Draft body content."),
      isHtml: z.boolean().optional().default(false),
    },
    wrap(async (args) => createDraft(args))
  );

  server.tool(
    "outlook_reply_message",
    "Reply (or reply all) to an existing Outlook email message.",
    {
      messageId: z.string().min(1).describe("The Graph message ID to reply to."),
      comment: z.string().min(1).describe("Reply text."),
      replyAll: z.boolean().optional().default(false).describe("Set true to reply to all recipients."),
    },
    wrap(async ({ messageId, comment, replyAll }) => replyMessage(messageId, { comment, replyAll }))
  );

  server.tool(
    "outlook_update_message",
    "Update properties on an Outlook message (mark read/unread, flag, or set categories).",
    {
      messageId: z.string().min(1),
      isRead: z.boolean().optional(),
      categories: z.array(z.string()).optional(),
      flagStatus: z.enum(["notFlagged", "flagged", "complete"]).optional(),
    },
    wrap(async ({ messageId, isRead, categories, flagStatus }) =>
      updateMessage(messageId, { isRead, categories, flagStatus })
    )
  );

  server.tool(
    "outlook_move_message",
    "Move an Outlook email message to another folder (e.g. 'archive', 'deleteditems', 'inbox', or a folder ID).",
    {
      messageId: z.string().min(1),
      destinationId: z.string().min(1).describe('Destination folder ID or well-known name like "archive" or "deleteditems".'),
    },
    wrap(async ({ messageId, destinationId }) => moveMessage(messageId, destinationId))
  );

  server.tool(
    "outlook_delete_message",
    "Permanently or soft-delete an Outlook email message by ID.",
    {
      messageId: z.string().min(1),
    },
    wrap(async ({ messageId }) => deleteMessage(messageId))
  );

  // --- Calendar Tools ---

  server.tool(
    "outlook_list_events",
    "List Outlook calendar events. Provide startDateTime and endDateTime (ISO 8601) to expand recurring events in a window.",
    {
      startDateTime: z.string().optional().describe("ISO 8601 start timestamp, e.g. 2026-12-18T00:00:00Z."),
      endDateTime: z.string().optional().describe("ISO 8601 end timestamp, e.g. 2026-12-25T23:59:59Z."),
      top: z.number().int().min(1).max(100).optional().default(25),
      timeZone: z.string().optional().describe('Optional IANA or Windows timezone name for returned times, e.g. "UTC" or "Eastern Standard Time".'),
    },
    wrap(async (args) => listEvents(args))
  );

  server.tool(
    "outlook_get_event",
    "Get full details of an Outlook calendar event by ID.",
    {
      eventId: z.string().min(1),
      timeZone: z.string().optional(),
    },
    wrap(async ({ eventId, timeZone }) => getEvent(eventId, { timeZone }))
  );

  server.tool(
    "outlook_create_event",
    "Create a new Outlook calendar event or meeting.",
    {
      subject: z.string().min(1),
      startDateTime: z.string().min(1).describe("ISO 8601 local date/time (e.g. 2026-12-20T10:00:00)."),
      endDateTime: z.string().min(1).describe("ISO 8601 local date/time (e.g. 2026-12-20T11:00:00)."),
      timeZone: z.string().optional().default("UTC").describe('Time zone for start/end, e.g. "UTC", "America/New_York", "Europe/London".'),
      body: z.string().optional().default(""),
      isHtml: z.boolean().optional().default(false),
      location: z.string().optional().default(""),
      attendees: z.array(z.string().email()).optional().default([]).describe("Attendee email addresses."),
      isAllDay: z.boolean().optional().default(false),
      isOnlineMeeting: z.boolean().optional().default(false).describe("Set true to generate a Teams/online meeting link if supported."),
    },
    wrap(async (args) => createEvent(args))
  );

  server.tool(
    "outlook_update_event",
    "Update fields on an existing Outlook calendar event.",
    {
      eventId: z.string().min(1),
      subject: z.string().optional(),
      startDateTime: z.string().optional(),
      endDateTime: z.string().optional(),
      timeZone: z.string().optional(),
      body: z.string().optional(),
      isHtml: z.boolean().optional(),
      location: z.string().optional(),
      attendees: z.array(z.string().email()).optional(),
    },
    wrap(async ({ eventId, ...fields }) => updateEvent(eventId, fields))
  );

  server.tool(
    "outlook_delete_event",
    "Delete or cancel an Outlook calendar event by ID.",
    {
      eventId: z.string().min(1),
    },
    wrap(async ({ eventId }) => deleteEvent(eventId))
  );

  server.tool(
    "outlook_respond_event",
    "Respond to an Outlook calendar meeting invitation (accept, tentativelyAccept, or decline).",
    {
      eventId: z.string().min(1),
      action: z.enum(["accept", "tentativelyAccept", "decline"]),
      comment: z.string().optional().default(""),
      sendResponse: z.boolean().optional().default(true),
    },
    wrap(async ({ eventId, action, comment, sendResponse }) =>
      respondEvent(eventId, { action, comment, sendResponse })
    )
  );

  return server;
}
