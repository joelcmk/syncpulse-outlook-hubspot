import {
  addHealthAlert,
  findOrCreateTenantByPortalId,
  loadTenantState,
  resolveAlertsFor,
  saveTenantState,
} from "./store";
import { HubSpotConnection } from "./types";

const HS_API_BASE = "https://api.hubapi.com";

export function getHubSpotAuthUrl(stateToken: string): string {
  const clientId = process.env.HUBSPOT_CLIENT_ID;
  const redirectUri =
    process.env.HUBSPOT_REDIRECT_URI ||
    `${process.env.SERVER_URL || "http://localhost:4555"}/api/auth/hubspot/callback`;
  if (!clientId) {
    throw new Error("HUBSPOT_CLIENT_ID is not configured in .env");
  }
  const scopes = [
    "crm.objects.contacts.read",
    "crm.objects.contacts.write",
    "crm.objects.companies.read",
    "crm.objects.companies.write",
    "crm.objects.deals.read",
    "crm.objects.deals.write",
    "crm.objects.owners.read",
  ].join(" ");
  const params = new URLSearchParams({
    client_id: clientId,
    redirect_uri: redirectUri,
    scope: scopes,
    state: stateToken,
  });
  return `https://app.hubspot.com/oauth/authorize?${params.toString()}`;
}

export async function exchangeHubSpotCode(
  code: string
): Promise<{ tenantId: string; connection: HubSpotConnection }> {
  const clientId = process.env.HUBSPOT_CLIENT_ID!;
  const clientSecret = process.env.HUBSPOT_CLIENT_SECRET!;
  const redirectUri =
    process.env.HUBSPOT_REDIRECT_URI ||
    `${process.env.SERVER_URL || "http://localhost:4555"}/api/auth/hubspot/callback`;

  const body = new URLSearchParams({
    grant_type: "authorization_code",
    client_id: clientId,
    client_secret: clientSecret,
    redirect_uri: redirectUri,
    code,
  });

  const resp = await fetch(`${HS_API_BASE}/oauth/v1/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: body.toString(),
  });
  if (!resp.ok) {
    const errText = await resp.text();
    throw new Error(`HubSpot OAuth exchange failed (${resp.status}): ${errText}`);
  }
  const tokenData = (await resp.json()) as {
    access_token: string;
    refresh_token: string;
    expires_in: number;
  };

  return verifyAndSaveHubSpotConnection({
    mode: "oauth",
    accessToken: tokenData.access_token,
    refreshToken: tokenData.refresh_token,
    expiresAt: Date.now() + tokenData.expires_in * 1000,
  });
}

async function refreshHubSpotToken(tenantId: string, conn: HubSpotConnection): Promise<HubSpotConnection> {
  if (conn.mode !== "oauth" || !conn.refreshToken) {
    return conn;
  }
  const clientId = process.env.HUBSPOT_CLIENT_ID;
  const clientSecret = process.env.HUBSPOT_CLIENT_SECRET;
  if (!clientId || !clientSecret) return conn;

  const body = new URLSearchParams({
    grant_type: "refresh_token",
    client_id: clientId,
    client_secret: clientSecret,
    refresh_token: conn.refreshToken,
  });

  const resp = await fetch(`${HS_API_BASE}/oauth/v1/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: body.toString(),
  });
  if (!resp.ok) {
    const errText = await resp.text();
    const state = await loadTenantState(tenantId);
    if (state.hubspot) {
      state.hubspot.connected = false;
      state.hubspot.lastError = `Token refresh failed (${resp.status})`;
      await saveTenantState(tenantId, state);
    }
    await addHealthAlert(tenantId, "hubspot", "error", `HubSpot token refresh failed: ${errText}`);
    throw new Error(`HubSpot token refresh failed: ${errText}`);
  }

  const tokenData = (await resp.json()) as {
    access_token: string;
    refresh_token?: string;
    expires_in: number;
  };

  const state = await loadTenantState(tenantId);
  const updated: HubSpotConnection = {
    ...conn,
    connected: true,
    accessToken: tokenData.access_token,
    refreshToken: tokenData.refresh_token || conn.refreshToken,
    expiresAt: Date.now() + tokenData.expires_in * 1000,
    lastCheckedAt: new Date().toISOString(),
    lastError: null,
  };
  state.hubspot = updated;
  await saveTenantState(tenantId, state);
  return updated;
}

export async function getValidHubSpotToken(tenantId: string): Promise<string> {
  const state = await loadTenantState(tenantId);
  const conn = state.hubspot;
  if (!conn || !conn.accessToken) {
    throw new Error("HubSpot is not connected.");
  }
  if (conn.mode === "oauth" && conn.expiresAt && Date.now() > conn.expiresAt - 60_000) {
    const refreshed = await refreshHubSpotToken(tenantId, conn);
    return refreshed.accessToken;
  }
  return conn.accessToken;
}

function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

export async function hsFetch<T = any>(
  tenantId: string | null,
  endpoint: string,
  options: RequestInit = {},
  explicitToken?: string
): Promise<T> {
  const token = explicitToken || (tenantId ? await getValidHubSpotToken(tenantId) : "");
  if (!token) {
    throw new Error("HubSpot is not connected.");
  }

  const maxAttempts = 4;
  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    const resp = await fetch(`${HS_API_BASE}${endpoint}`, {
      ...options,
      headers: {
        Authorization: `Bearer ${token}`,
        "Content-Type": "application/json",
        ...(options.headers || {}),
      },
    });

    // Respect HubSpot 429 rate limits and transient 5xx errors with exponential backoff
    if ((resp.status === 429 || resp.status === 502 || resp.status === 503 || resp.status === 504) && attempt < maxAttempts) {
      const retryAfterSec = Number(resp.headers.get("retry-after") || "0");
      const delayMs = retryAfterSec > 0 ? retryAfterSec * 1000 : Math.min(8000, 500 * Math.pow(2, attempt - 1));
      await sleep(delayMs);
      continue;
    }

    if (resp.status === 401) {
      if (tenantId && !explicitToken) {
        const state = await loadTenantState(tenantId);
        if (state.hubspot) {
          state.hubspot.connected = false;
          state.hubspot.lastError = "HubSpot token rejected (401 Unauthorized). Reconnect required.";
          await saveTenantState(tenantId, state);
          await addHealthAlert(
            tenantId,
            "hubspot",
            "error",
            "HubSpot connection expired or revoked (401). Please reconnect immediately so meetings don't stop syncing."
          );
        }
      }
      throw new Error("HubSpot 401 Unauthorized — token expired or invalid.");
    }

    if (!resp.ok) {
      const errText = await resp.text();
      throw new Error(`HubSpot API ${resp.status} on ${endpoint}: ${errText}`);
    }
    if (resp.status === 204) return {} as T;
    return (await resp.json()) as T;
  }

  throw new Error(`HubSpot API request failed after ${maxAttempts} attempts on ${endpoint}`);
}

export async function verifyAndSaveHubSpotConnection(params: {
  mode: "private_app" | "oauth";
  accessToken: string;
  refreshToken?: string;
  expiresAt?: number;
  existingTenantId?: string;
}): Promise<{ tenantId: string; connection: HubSpotConnection }> {
  const info = await hsFetch<{
    portalId: number;
    accountType?: string;
    timeZone?: string;
    uiDomain?: string;
  }>(null, "/account-info/v3/details", { method: "GET" }, params.accessToken);

  const tenantId = params.existingTenantId || (await findOrCreateTenantByPortalId(info.portalId));

  const conn: HubSpotConnection = {
    connected: true,
    mode: params.mode,
    accessToken: params.accessToken,
    refreshToken: params.refreshToken,
    expiresAt: params.expiresAt,
    portalId: info.portalId,
    uiDomain: info.uiDomain || "app.hubspot.com",
    accountType: info.accountType || "DEVELOPER_TEST",
    timeZone: info.timeZone || "UTC",
    lastCheckedAt: new Date().toISOString(),
    lastError: null,
  };

  const state = await loadTenantState(tenantId);
  state.hubspot = conn;
  await saveTenantState(tenantId, state, info.portalId);
  await resolveAlertsFor(tenantId, "hubspot");
  return { tenantId, connection: conn };
}

export async function findContactByEmail(tenantId: string, email: string): Promise<string | null> {
  const result = await hsFetch<{ results: Array<{ id: string }> }>(
    tenantId,
    "/crm/v3/objects/contacts/search",
    {
      method: "POST",
      body: JSON.stringify({
        filterGroups: [
          {
            filters: [{ propertyName: "email", operator: "EQ", value: email }],
          },
        ],
        properties: ["email", "firstname", "lastname"],
        limit: 1,
      }),
    }
  );
  return result.results?.[0]?.id || null;
}

export async function createContact(tenantId: string, email: string, fullName?: string): Promise<string> {
  const [firstname, ...rest] = (fullName || "").trim().split(/\s+/);
  const lastname = rest.join(" ");
  const created = await hsFetch<{ id: string }>(tenantId, "/crm/v3/objects/contacts", {
    method: "POST",
    body: JSON.stringify({
      properties: {
        email,
        ...(firstname ? { firstname } : {}),
        ...(lastname ? { lastname } : {}),
      },
    }),
  });
  return created.id;
}

function isScopeOrPermissionError(err: any): boolean {
  const msg = String(err?.message || "");
  return msg.includes("(403)") || msg.includes("MISSING_SCOPES") || msg.includes("scopes");
}

export async function findOwnerByEmail(
  tenantId: string,
  email: string
): Promise<{ owner: { id: string; email: string; name: string } | null; missingScope?: boolean }> {
  const normalized = email.trim().toLowerCase();
  if (!normalized) return { owner: null };
  try {
    const resp = await hsFetch<{
      results?: Array<{ id: string; email?: string; firstName?: string; lastName?: string }>;
    }>(tenantId, `/crm/v3/owners/?email=${encodeURIComponent(normalized)}&limit=1`);
    const match = resp.results?.[0];
    if (!match) return { owner: null };
    const name = [match.firstName, match.lastName].filter(Boolean).join(" ").trim() || match.email || match.id;
    return { owner: { id: String(match.id), email: match.email || normalized, name } };
  } catch (err: any) {
    if (isScopeOrPermissionError(err)) {
      return { owner: null, missingScope: true };
    }
    return { owner: null };
  }
}

export async function getAssociatedCompanyIds(
  tenantId: string,
  contactId: string
): Promise<{ ids: string[]; missingScope?: boolean }> {
  try {
    const resp = await hsFetch<{ results?: Array<{ toObjectId: string | number }> }>(
      tenantId,
      `/crm/v4/objects/contacts/${contactId}/associations/companies`
    );
    const ids = (resp.results || []).map((r) => String(r.toObjectId));
    return { ids };
  } catch (err: any) {
    if (isScopeOrPermissionError(err)) {
      return { ids: [], missingScope: true };
    }
    return { ids: [] };
  }
}

export async function getAssociatedOpenDealIds(
  tenantId: string,
  contactId: string
): Promise<{ ids: string[]; missingScope?: boolean }> {
  try {
    const resp = await hsFetch<{ results?: Array<{ toObjectId: string | number }> }>(
      tenantId,
      `/crm/v4/objects/contacts/${contactId}/associations/deals`
    );
    const allDealIds = (resp.results || []).map((r) => String(r.toObjectId));
    if (allDealIds.length === 0) return { ids: [] };

    const batch = await hsFetch<{
      results?: Array<{
        id: string;
        properties?: { hs_is_closed?: string; dealstage?: string; dealname?: string };
      }>;
    }>(tenantId, "/crm/v3/objects/deals/batch/read", {
      method: "POST",
      body: JSON.stringify({
        inputs: allDealIds.slice(0, 50).map((id) => ({ id })),
        properties: ["dealname", "dealstage", "hs_is_closed"],
      }),
    });

    const openIds = (batch.results || [])
      .filter((d) => {
        const isClosed = String(d.properties?.hs_is_closed || "").toLowerCase();
        const stage = String(d.properties?.dealstage || "").toLowerCase();
        if (isClosed === "true") return false;
        if (stage === "closedwon" || stage === "closedlost") return false;
        return true;
      })
      .map((d) => String(d.id));

    return { ids: openIds };
  } catch (err: any) {
    if (isScopeOrPermissionError(err)) {
      return { ids: [], missingScope: true };
    }
    return { ids: [] };
  }
}

export async function upsertHubSpotMeeting(
  tenantId: string,
  params: {
    existingMeetingId?: string;
    title: string;
    body: string;
    startTimeMs?: number;
    endTimeMs?: number;
    outcome?: "SCHEDULED" | "COMPLETED" | "RESCHEDULED" | "NO_SHOW" | "CANCELED";
    ownerId?: string;
    contactIds: string[];
    companyIds?: string[];
    dealIds?: string[];
  }
): Promise<{
  meetingId: string;
  companiesLinked: number;
  dealsLinked: number;
  scopeWarnings: string[];
}> {
  const properties: Record<string, string> = {
    hs_meeting_title: params.title,
    hs_meeting_body: params.body,
    hs_meeting_outcome: params.outcome || "SCHEDULED",
  };
  if (typeof params.startTimeMs === "number") {
    properties.hs_timestamp = String(params.startTimeMs);
    properties.hs_meeting_start_time = String(params.startTimeMs);
  }
  if (typeof params.endTimeMs === "number") {
    properties.hs_meeting_end_time = String(params.endTimeMs);
  }
  if (params.ownerId) {
    properties.hubspot_owner_id = params.ownerId;
  }

  let meetingId: string;
  if (params.existingMeetingId) {
    await hsFetch(tenantId, `/crm/v3/objects/meetings/${params.existingMeetingId}`, {
      method: "PATCH",
      body: JSON.stringify({ properties }),
    });
    for (const contactId of params.contactIds) {
      await hsFetch(
        tenantId,
        `/crm/v4/objects/meetings/${params.existingMeetingId}/associations/default/contacts/${contactId}`,
        { method: "PUT" }
      );
    }
    meetingId = params.existingMeetingId;
  } else {
    const associations = params.contactIds.map((contactId) => ({
      to: { id: contactId },
      types: [
        {
          associationCategory: "HUBSPOT_DEFINED",
          associationTypeId: 200, // Meeting -> Contact
        },
      ],
    }));

    const created = await hsFetch<{ id: string }>(tenantId, "/crm/v3/objects/meetings", {
      method: "POST",
      body: JSON.stringify({
        properties,
        ...(associations.length > 0 ? { associations } : {}),
      }),
    });
    meetingId = created.id;
  }

  const scopeWarnings = new Set<string>();
  let companiesLinked = 0;
  let dealsLinked = 0;

  for (const companyId of params.companyIds || []) {
    try {
      await hsFetch(
        tenantId,
        `/crm/v4/objects/meetings/${meetingId}/associations/default/companies/${companyId}`,
        { method: "PUT" }
      );
      companiesLinked++;
    } catch (err: any) {
      if (isScopeOrPermissionError(err)) {
        scopeWarnings.add("crm.objects.companies.write");
      }
    }
  }

  for (const dealId of params.dealIds || []) {
    try {
      await hsFetch(
        tenantId,
        `/crm/v4/objects/meetings/${meetingId}/associations/default/deals/${dealId}`,
        { method: "PUT" }
      );
      dealsLinked++;
    } catch (err: any) {
      if (isScopeOrPermissionError(err)) {
        scopeWarnings.add("crm.objects.deals.write");
      }
    }
  }

  return {
    meetingId,
    companiesLinked,
    dealsLinked,
    scopeWarnings: Array.from(scopeWarnings),
  };
}
