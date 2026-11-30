import { addHealthAlert, loadTenantState, resolveAlertsFor, saveTenantState } from "./store";
import { MicrosoftConnection, OutlookCalendarInfo, OutlookEvent } from "./types";

const GRAPH_BASE = "https://graph.microsoft.com/v1.0";

function getTenant(): string {
  return process.env.MICROSOFT_TENANT_ID || "common";
}

export function getMicrosoftAuthUrl(stateToken: string): string {
  const clientId = process.env.MICROSOFT_CLIENT_ID;
  const redirectUri =
    process.env.MICROSOFT_REDIRECT_URI ||
    `${process.env.SERVER_URL || "http://localhost:4555"}/api/auth/microsoft/callback`;
  if (!clientId) {
    throw new Error("MICROSOFT_CLIENT_ID is not configured in .env");
  }
  const params = new URLSearchParams({
    client_id: clientId,
    response_type: "code",
    redirect_uri: redirectUri,
    response_mode: "query",
    scope: "offline_access User.Read Calendars.Read",
    prompt: "select_account",
    state: stateToken,
  });
  return `https://login.microsoftonline.com/${getTenant()}/oauth2/v2.0/authorize?${params.toString()}`;
}

export async function exchangeMicrosoftCode(tenantId: string, code: string): Promise<MicrosoftConnection> {
  const clientId = process.env.MICROSOFT_CLIENT_ID!;
  const clientSecret = process.env.MICROSOFT_CLIENT_SECRET!;
  const redirectUri =
    process.env.MICROSOFT_REDIRECT_URI ||
    `${process.env.SERVER_URL || "http://localhost:4555"}/api/auth/microsoft/callback`;

  const body = new URLSearchParams({
    client_id: clientId,
    client_secret: clientSecret,
    grant_type: "authorization_code",
    code,
    redirect_uri: redirectUri,
    scope: "offline_access User.Read Calendars.Read",
  });

  const resp = await fetch(
    `https://login.microsoftonline.com/${getTenant()}/oauth2/v2.0/token`,
    {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body: body.toString(),
    }
  );
  if (!resp.ok) {
    const errText = await resp.text();
    throw new Error(`Microsoft OAuth failed (${resp.status}): ${errText}`);
  }
  const data = (await resp.json()) as {
    access_token: string;
    refresh_token?: string;
    expires_in: number;
  };

  const me = await graphFetch<{ displayName?: string; mail?: string; userPrincipalName?: string }>(
    tenantId,
    "/me",
    data.access_token
  );
  const calsResp = await graphFetch<{
    value: Array<{
      id: string;
      name: string;
      isDefaultCalendar?: boolean;
      canEdit?: boolean;
      owner?: { address?: string };
    }>;
  }>(tenantId, "/me/calendars?$select=id,name,isDefaultCalendar,canEdit,owner", data.access_token);

  const calendars: OutlookCalendarInfo[] = (calsResp.value || []).map((c) => ({
    id: c.id,
    name: c.name,
    isDefaultCalendar: c.isDefaultCalendar,
    canEdit: c.canEdit,
    ownerEmail: c.owner?.address,
  }));

  const conn: MicrosoftConnection = {
    connected: true,
    mode: "oauth",
    accessToken: data.access_token,
    refreshToken: data.refresh_token,
    expiresAt: Date.now() + data.expires_in * 1000,
    userEmail: me.mail || me.userPrincipalName || "unknown",
    displayName: me.displayName || "Microsoft 365 User",
    calendars,
    lastCheckedAt: new Date().toISOString(),
    lastError: null,
  };

  const state = await loadTenantState(tenantId);
  state.microsoft = conn;
  const defaultCal = calendars.find((c) => c.isDefaultCalendar) || calendars[0];
  if (defaultCal) {
    state.rules.selectedCalendarIds = [defaultCal.id];
  }
  await saveTenantState(tenantId, state);
  await resolveAlertsFor(tenantId, "microsoft");
  return conn;
}

async function refreshMicrosoftToken(
  tenantId: string,
  conn: MicrosoftConnection
): Promise<MicrosoftConnection> {
  if (conn.mode !== "oauth" || !conn.refreshToken) return conn;
  const clientId = process.env.MICROSOFT_CLIENT_ID;
  const clientSecret = process.env.MICROSOFT_CLIENT_SECRET;
  if (!clientId || !clientSecret) return conn;

  const body = new URLSearchParams({
    client_id: clientId,
    client_secret: clientSecret,
    grant_type: "refresh_token",
    refresh_token: conn.refreshToken,
    scope: "offline_access User.Read Calendars.Read",
  });

  const resp = await fetch(
    `https://login.microsoftonline.com/${getTenant()}/oauth2/v2.0/token`,
    {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body: body.toString(),
    }
  );
  if (!resp.ok) {
    const errText = await resp.text();
    const state = await loadTenantState(tenantId);
    if (state.microsoft) {
      state.microsoft.connected = false;
      state.microsoft.lastError = `Microsoft token refresh failed (${resp.status})`;
      await saveTenantState(tenantId, state);
    }
    await addHealthAlert(tenantId, "microsoft", "error", `Microsoft 365 token expired or revoked: ${errText}`);
    throw new Error(`Microsoft token refresh failed: ${errText}`);
  }

  const data = (await resp.json()) as {
    access_token: string;
    refresh_token?: string;
    expires_in: number;
  };

  const state = await loadTenantState(tenantId);
  const updated: MicrosoftConnection = {
    ...conn,
    connected: true,
    accessToken: data.access_token,
    refreshToken: data.refresh_token || conn.refreshToken,
    expiresAt: Date.now() + data.expires_in * 1000,
    lastCheckedAt: new Date().toISOString(),
    lastError: null,
  };
  state.microsoft = updated;
  await saveTenantState(tenantId, state);
  return updated;
}

async function graphFetch<T = any>(
  tenantId: string,
  endpoint: string,
  explicitToken?: string
): Promise<T> {
  let token = explicitToken;
  if (!token) {
    const state = await loadTenantState(tenantId);
    const conn = state.microsoft;
    if (!conn || conn.mode !== "oauth" || !conn.accessToken) {
      throw new Error("Microsoft 365 OAuth is not connected.");
    }
    if (conn.expiresAt && Date.now() > conn.expiresAt - 60_000) {
      const refreshed = await refreshMicrosoftToken(tenantId, conn);
      token = refreshed.accessToken!;
    } else {
      token = conn.accessToken;
    }
  }

  const resp = await fetch(`${GRAPH_BASE}${endpoint}`, {
    headers: {
      Authorization: `Bearer ${token}`,
      Prefer: 'outlook.timezone="UTC"',
    },
  });

  if (resp.status === 401) {
    const state = await loadTenantState(tenantId);
    if (state.microsoft && !explicitToken) {
      state.microsoft.connected = false;
      state.microsoft.lastError = "Microsoft Graph 401 Unauthorized — reconnect needed.";
      await saveTenantState(tenantId, state);
      await addHealthAlert(
        tenantId,
        "microsoft",
        "error",
        "Microsoft 365 session expired (401). Click Reconnect so calendar sync resumes."
      );
    }
    throw new Error("Microsoft Graph 401 Unauthorized");
  }

  if (!resp.ok) {
    const text = await resp.text();
    throw new Error(`Microsoft Graph ${resp.status} on ${endpoint}: ${text}`);
  }
  return (await resp.json()) as T;
}

export async function enableDemoOutlookConnection(tenantId: string): Promise<MicrosoftConnection> {
  const demoCalendars: OutlookCalendarInfo[] = [
    {
      id: "primary",
      name: "Calendar (Primary)",
      isDefaultCalendar: true,
      canEdit: true,
      ownerEmail: "alex@mycompany.com",
    },
    {
      id: "shared-sales",
      name: "Shared — Enterprise Sales Demos",
      isDefaultCalendar: false,
      canEdit: true,
      ownerEmail: "sales-demos@mycompany.com",
    },
  ];
  const conn: MicrosoftConnection = {
    connected: true,
    mode: "demo",
    userEmail: "alex@mycompany.com",
    displayName: "Alex Rivera (Sample Outlook Mode)",
    calendars: demoCalendars,
    lastCheckedAt: new Date().toISOString(),
    lastError: null,
  };
  const state = await loadTenantState(tenantId);
  state.microsoft = conn;
  state.rules.selectedCalendarIds = ["primary", "shared-sales"];
  await saveTenantState(tenantId, state);
  await resolveAlertsFor(tenantId, "microsoft");
  return conn;
}

function buildDemoEvents(selectedCalendarIds: string[]): OutlookEvent[] {
  const now = new Date();
  const addHours = (days: number, hour: number) => {
    const d = new Date(now);
    d.setUTCDate(d.getUTCDate() + days);
    d.setUTCHours(hour, 0, 0, 0);
    return d.toISOString();
  };

  const all: OutlookEvent[] = [
    {
      id: "demo-evt-recurring-1",
      seriesMasterId: "demo-series-acme",
      type: "occurrence",
      subject: "Weekly Onboarding Sync — Acme Corp",
      bodyPreview: "Recurring weekly check-in on HubSpot rollout & Teams integration.",
      start: { dateTime: addHours(1, 15), timeZone: "UTC" },
      end: { dateTime: addHours(1, 16), timeZone: "UTC" },
      isAllDay: false,
      isCancelled: false,
      isOnlineMeeting: true,
      onlineMeetingUrl: "https://teams.microsoft.com/l/meetup-join/demo-acme-1",
      lastModifiedDateTime: now.toISOString(),
      organizer: { emailAddress: { name: "Alex Rivera", address: "alex@mycompany.com" } },
      attendees: [
        { emailAddress: { name: "Sarah Chen", address: "sarah.chen@acmecorp-demo.com" } },
      ],
      categories: ["Customer Onboarding"],
      calendarId: "primary",
      calendarName: "Calendar (Primary)",
    },
    {
      id: "demo-evt-recurring-2",
      seriesMasterId: "demo-series-acme",
      type: "occurrence",
      subject: "Weekly Onboarding Sync — Acme Corp",
      bodyPreview: "Recurring weekly check-in #2 on HubSpot rollout & Teams integration.",
      start: { dateTime: addHours(8, 15), timeZone: "UTC" },
      end: { dateTime: addHours(8, 16), timeZone: "UTC" },
      isAllDay: false,
      isCancelled: false,
      isOnlineMeeting: true,
      onlineMeetingUrl: "https://teams.microsoft.com/l/meetup-join/demo-acme-2",
      lastModifiedDateTime: now.toISOString(),
      organizer: { emailAddress: { name: "Alex Rivera", address: "alex@mycompany.com" } },
      attendees: [
        { emailAddress: { name: "Sarah Chen", address: "sarah.chen@acmecorp-demo.com" } },
      ],
      categories: ["Customer Onboarding"],
      calendarId: "primary",
      calendarName: "Calendar (Primary)",
    },
    {
      id: "demo-evt-shared-demo",
      type: "singleInstance",
      subject: "Enterprise Product Demo — Northstar Logistics",
      bodyPreview: "Booked via shared sales calendar. Reviewing Q4 pricing and Outlook sync.",
      start: { dateTime: addHours(2, 18), timeZone: "UTC" },
      end: { dateTime: addHours(2, 19), timeZone: "UTC" },
      isAllDay: false,
      isCancelled: false,
      isOnlineMeeting: true,
      onlineMeetingUrl: "https://teams.microsoft.com/l/meetup-join/demo-northstar",
      lastModifiedDateTime: now.toISOString(),
      organizer: { emailAddress: { name: "Sales Coordinator", address: "sales-demos@mycompany.com" } },
      attendees: [
        { emailAddress: { name: "Marcus Vance", address: "mvance@northstar-demo.com" } },
      ],
      categories: ["Sales Demo"],
      calendarId: "shared-sales",
      calendarName: "Shared — Enterprise Sales Demos",
    },
    {
      id: "demo-evt-internal-skip",
      type: "singleInstance",
      subject: "Internal Sales Standup",
      bodyPreview: "Internal team huddle — should be excluded by CRM hygiene domain filter.",
      start: { dateTime: addHours(1, 14), timeZone: "UTC" },
      end: { dateTime: addHours(1, 14), timeZone: "UTC" },
      isAllDay: false,
      isCancelled: false,
      lastModifiedDateTime: now.toISOString(),
      organizer: { emailAddress: { name: "Alex Rivera", address: "alex@mycompany.com" } },
      attendees: [
        { emailAddress: { name: "Jordan Lee", address: "jordan@mycompany.com" } },
      ],
      calendarId: "primary",
      calendarName: "Calendar (Primary)",
    },
    {
      id: "demo-evt-cancelled",
      type: "singleInstance",
      subject: "Discovery Call — Beacon Health (Cancelled)",
      bodyPreview: "Prospect rescheduled to next month.",
      start: { dateTime: addHours(3, 17), timeZone: "UTC" },
      end: { dateTime: addHours(3, 18), timeZone: "UTC" },
      isAllDay: false,
      isCancelled: true,
      lastModifiedDateTime: now.toISOString(),
      organizer: { emailAddress: { name: "Alex Rivera", address: "alex@mycompany.com" } },
      attendees: [
        { emailAddress: { name: "Dr. Priya Patel", address: "ppatel@beaconhealth-demo.com" } },
      ],
      calendarId: "primary",
      calendarName: "Calendar (Primary)",
    },
    {
      id: "demo-evt-today-qbr",
      type: "singleInstance",
      subject: "Q4 Renewal & Executive Review — Vertex Cloud",
      bodyPreview: "Reviewing annual seat expansion and HubSpot reporting KPIs.",
      start: { dateTime: addHours(0, 16), timeZone: "UTC" },
      end: { dateTime: addHours(0, 17), timeZone: "UTC" },
      isAllDay: false,
      isCancelled: false,
      isOnlineMeeting: true,
      onlineMeetingUrl: "https://teams.microsoft.com/l/meetup-join/demo-vertex-qbr",
      lastModifiedDateTime: now.toISOString(),
      organizer: { emailAddress: { name: "Alex Rivera", address: "alex@mycompany.com" } },
      attendees: [
        { emailAddress: { name: "Elena Gomez", address: "elena.gomez@vertexcloud-demo.com" } },
      ],
      categories: ["Renewal", "VIP"],
      calendarId: "primary",
      calendarName: "Calendar (Primary)",
    },
    {
      id: "demo-evt-shared-followup",
      type: "singleInstance",
      subject: "Technical Architecture Deep Dive — Northstar Logistics",
      bodyPreview: "Follow-up call on Microsoft Graph calendar permissions & IT admin consent.",
      start: { dateTime: addHours(4, 19), timeZone: "UTC" },
      end: { dateTime: addHours(4, 20), timeZone: "UTC" },
      isAllDay: false,
      isCancelled: false,
      isOnlineMeeting: true,
      onlineMeetingUrl: "https://teams.microsoft.com/l/meetup-join/demo-northstar-tech",
      lastModifiedDateTime: now.toISOString(),
      organizer: { emailAddress: { name: "Sales Coordinator", address: "sales-demos@mycompany.com" } },
      attendees: [
        { emailAddress: { name: "Marcus Vance", address: "mvance@northstar-demo.com" } },
      ],
      categories: ["Technical Demo"],
      calendarId: "shared-sales",
      calendarName: "Shared — Enterprise Sales Demos",
    },
  ];

  return all.filter((e) => selectedCalendarIds.includes(e.calendarId));
}

export async function fetchOutlookEvents(
  tenantId: string,
  selectedCalendarIds: string[],
  lookbackDays: number,
  lookaheadDays: number
): Promise<OutlookEvent[]> {
  const state = await loadTenantState(tenantId);
  const conn = state.microsoft;
  if (!conn || !conn.connected) {
    throw new Error("Microsoft Outlook is not connected.");
  }

  if (conn.mode === "demo") {
    return buildDemoEvents(selectedCalendarIds);
  }

  const start = new Date(Date.now() - lookbackDays * 86_400_000).toISOString();
  const end = new Date(Date.now() + lookaheadDays * 86_400_000).toISOString();

  const events: OutlookEvent[] = [];
  const calLookup = new Map(conn.calendars.map((c) => [c.id, c.name]));

  for (const calId of selectedCalendarIds) {
    const query = new URLSearchParams({
      startDateTime: start,
      endDateTime: end,
      $top: "100",
      $select:
        "id,seriesMasterId,type,subject,bodyPreview,start,end,isAllDay,isCancelled,isOnlineMeeting,onlineMeetingUrl,lastModifiedDateTime,organizer,attendees,categories",
    });

    // Microsoft Graph calendarView automatically expands recurring series into individual occurrences!
    const data = await graphFetch<{ value: any[] }>(
      tenantId,
      `/me/calendars/${encodeURIComponent(calId)}/calendarView?${query.toString()}`
    );

    for (const item of data.value || []) {
      events.push({
        ...item,
        calendarId: calId,
        calendarName: calLookup.get(calId) || calId,
      });
    }
  }

  return events;
}
