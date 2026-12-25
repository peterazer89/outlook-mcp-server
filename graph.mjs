import { getValidAccessToken } from "./auth.mjs";

const GRAPH_BASE = "https://graph.microsoft.com/v1.0";

export async function graphRequest(endpoint, { method = "GET", query = null, body = null, headers = {} } = {}) {
  const token = await getValidAccessToken();
  const url = new URL(endpoint.startsWith("http") ? endpoint : `${GRAPH_BASE}${endpoint}`);
  if (query) {
    for (const [k, v] of Object.entries(query)) {
      if (v !== undefined && v !== null && v !== "") {
        url.searchParams.set(k, String(v));
      }
    }
  }

  const reqHeaders = {
    Authorization: `Bearer ${token}`,
    Accept: "application/json",
    ...headers,
  };
  let reqBody;
  if (body !== null && body !== undefined) {
    reqHeaders["Content-Type"] = "application/json";
    reqBody = JSON.stringify(body);
  }

  const resp = await fetch(url.toString(), {
    method,
    headers: reqHeaders,
    body: reqBody,
  });

  if (resp.status === 204 || resp.status === 202) {
    return { ok: true, status: resp.status };
  }

  const text = await resp.text();
  let data = null;
  try {
    data = text ? JSON.parse(text) : null;
  } catch {
    data = { raw: text };
  }

  if (!resp.ok) {
    const errMsg = data?.error?.message || data?.raw || resp.statusText;
    const errCode = data?.error?.code || String(resp.status);
    throw new Error(`Microsoft Graph error (${errCode}): ${errMsg}`);
  }
  return data;
}

export function toRecipients(emails) {
  if (!emails || !emails.length) return undefined;
  return emails.map((address) => ({ emailAddress: { address: address.trim() } }));
}

export async function getMe() {
  return graphRequest("/me", {
    query: { $select: "id,displayName,mail,userPrincipalName" },
  });
}

// --- Mail ---

export async function listMailFolders({ top = 50 } = {}) {
  const data = await graphRequest("/me/mailFolders", {
    query: {
      $top: top,
      $select: "id,displayName,unreadItemCount,totalItemCount,childFolderCount",
    },
  });
  return data.value || [];
}

export async function listMessages({
  folder = "inbox",
  top = 20,
  unreadOnly = false,
  search = null,
  filter = null,
} = {}) {
  const endpoint =
    folder === "all"
      ? "/me/messages"
      : `/me/mailFolders/${encodeURIComponent(folder)}/messages`;

  const query = {
    $top: top,
    $select:
      "id,subject,from,toRecipients,receivedDateTime,isRead,hasAttachments,importance,bodyPreview,conversationId",
  };
  const headers = {};

  if (search) {
    // Graph $search requires ConsistencyLevel: eventual and cannot combine with $orderby
    query.$search = `"${search.replace(/"/g, '\\"')}"`;
    headers.ConsistencyLevel = "eventual";
  } else {
    query.$orderby = "receivedDateTime desc";
    const filters = [];
    if (unreadOnly) filters.push("isRead eq false");
    if (filter) filters.push(`(${filter})`);
    if (filters.length) query.$filter = filters.join(" and ");
  }

  const data = await graphRequest(endpoint, { query, headers });
  return data.value || [];
}

export async function getMessage(messageId, { preferText = true } = {}) {
  const headers = preferText ? { Prefer: 'outlook.body-content-type="text"' } : {};
  return graphRequest(`/me/messages/${encodeURIComponent(messageId)}`, {
    query: {
      $select:
        "id,subject,from,toRecipients,ccRecipients,bccRecipients,receivedDateTime,sentDateTime,isRead,importance,hasAttachments,conversationId,body,webLink",
    },
    headers,
  });
}

export async function sendMail({
  to,
  cc = [],
  bcc = [],
  subject,
  body,
  isHtml = false,
  saveToSentItems = true,
}) {
  const message = {
    subject,
    body: {
      contentType: isHtml ? "HTML" : "Text",
      content: body,
    },
    toRecipients: toRecipients(to),
  };
  if (cc.length) message.ccRecipients = toRecipients(cc);
  if (bcc.length) message.bccRecipients = toRecipients(bcc);

  return graphRequest("/me/sendMail", {
    method: "POST",
    body: { message, saveToSentItems },
  });
}

export async function createDraft({ to = [], cc = [], bcc = [], subject, body, isHtml = false }) {
  const message = {
    subject,
    body: {
      contentType: isHtml ? "HTML" : "Text",
      content: body,
    },
  };
  if (to.length) message.toRecipients = toRecipients(to);
  if (cc.length) message.ccRecipients = toRecipients(cc);
  if (bcc.length) message.bccRecipients = toRecipients(bcc);

  return graphRequest("/me/messages", {
    method: "POST",
    body: message,
  });
}

export async function replyMessage(messageId, { comment, replyAll = false }) {
  const action = replyAll ? "replyAll" : "reply";
  return graphRequest(`/me/messages/${encodeURIComponent(messageId)}/${action}`, {
    method: "POST",
    body: { comment },
  });
}

export async function updateMessage(messageId, { isRead, categories, flagStatus }) {
  const patch = {};
  if (typeof isRead === "boolean") patch.isRead = isRead;
  if (Array.isArray(categories)) patch.categories = categories;
  if (flagStatus) patch.flag = { flagStatus };

  return graphRequest(`/me/messages/${encodeURIComponent(messageId)}`, {
    method: "PATCH",
    body: patch,
  });
}

export async function moveMessage(messageId, destinationId) {
  return graphRequest(`/me/messages/${encodeURIComponent(messageId)}/move`, {
    method: "POST",
    body: { destinationId },
  });
}

export async function deleteMessage(messageId) {
  return graphRequest(`/me/messages/${encodeURIComponent(messageId)}`, {
    method: "DELETE",
  });
}

// --- Calendar ---

export async function listEvents({
  startDateTime = null,
  endDateTime = null,
  top = 25,
  timeZone = null,
} = {}) {
  const headers = timeZone ? { Prefer: `outlook.timezone="${timeZone}"` } : {};
  if (startDateTime && endDateTime) {
    const data = await graphRequest("/me/calendarView", {
      query: {
        startDateTime,
        endDateTime,
        $top: top,
        $orderby: "start/dateTime",
        $select:
          "id,subject,start,end,location,organizer,attendees,isAllDay,isCancelled,isOnlineMeeting,onlineMeetingUrl,responseStatus,bodyPreview,webLink",
      },
      headers,
    });
    return data.value || [];
  }

  const data = await graphRequest("/me/events", {
    query: {
      $top: top,
      $orderby: "start/dateTime desc",
      $select:
        "id,subject,start,end,location,organizer,attendees,isAllDay,isCancelled,isOnlineMeeting,onlineMeetingUrl,responseStatus,bodyPreview,webLink",
    },
    headers,
  });
  return data.value || [];
}

export async function getEvent(eventId, { timeZone = null } = {}) {
  const headers = timeZone ? { Prefer: `outlook.timezone="${timeZone}"` } : {};
  return graphRequest(`/me/events/${encodeURIComponent(eventId)}`, {
    headers,
  });
}

export async function createEvent({
  subject,
  startDateTime,
  endDateTime,
  timeZone = "UTC",
  body = "",
  isHtml = false,
  location = "",
  attendees = [],
  isAllDay = false,
  isOnlineMeeting = false,
}) {
  const payload = {
    subject,
    start: { dateTime: startDateTime, timeZone },
    end: { dateTime: endDateTime, timeZone },
    isAllDay,
    isOnlineMeeting,
  };
  if (body) {
    payload.body = { contentType: isHtml ? "HTML" : "Text", content: body };
  }
  if (location) {
    payload.location = { displayName: location };
  }
  if (attendees.length) {
    payload.attendees = attendees.map((email) => ({
      emailAddress: { address: email.trim() },
      type: "required",
    }));
  }

  return graphRequest("/me/events", {
    method: "POST",
    body: payload,
  });
}

export async function updateEvent(
  eventId,
  { subject, startDateTime, endDateTime, timeZone, body, isHtml, location, attendees }
) {
  const payload = {};
  if (subject !== undefined) payload.subject = subject;
  if (startDateTime !== undefined) {
    payload.start = { dateTime: startDateTime, timeZone: timeZone || "UTC" };
  }
  if (endDateTime !== undefined) {
    payload.end = { dateTime: endDateTime, timeZone: timeZone || "UTC" };
  }
  if (body !== undefined) {
    payload.body = { contentType: isHtml ? "HTML" : "Text", content: body };
  }
  if (location !== undefined) {
    payload.location = { displayName: location };
  }
  if (attendees !== undefined) {
    payload.attendees = attendees.map((email) => ({
      emailAddress: { address: email.trim() },
      type: "required",
    }));
  }

  return graphRequest(`/me/events/${encodeURIComponent(eventId)}`, {
    method: "PATCH",
    body: payload,
  });
}

export async function deleteEvent(eventId) {
  return graphRequest(`/me/events/${encodeURIComponent(eventId)}`, {
    method: "DELETE",
  });
}

export async function respondEvent(eventId, { action, comment = "", sendResponse = true }) {
  const allowed = new Set(["accept", "tentativelyAccept", "decline"]);
  if (!allowed.has(action)) {
    throw new Error(`Invalid action "${action}". Must be accept, tentativelyAccept, or decline.`);
  }
  return graphRequest(`/me/events/${encodeURIComponent(eventId)}/${action}`, {
    method: "POST",
    body: { comment, sendResponse },
  });
}
