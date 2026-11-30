import "dotenv/config";
import cors from "cors";
import express, { NextFunction, Request, Response } from "express";
import fs from "fs";
import path from "path";
import {
  signOAuthState,
  signSessionToken,
  verifyOAuthState,
  verifySessionToken,
} from "./crypto";
import {
  exchangeHubSpotCode,
  getHubSpotAuthUrl,
  hsFetch,
  verifyAndSaveHubSpotConnection,
} from "./hubspot";
import {
  enableDemoOutlookConnection,
  exchangeMicrosoftCode,
  fetchOutlookEvents,
  getMicrosoftAuthUrl,
} from "./microsoft";
import {
  getSchedulerStatus,
  reconfigureScheduler,
  runCronSyncAllTenants,
  startAllSchedulers,
  stopAllSchedulers,
} from "./scheduler";
import {
  getDatabaseHealth,
  getFirstTenantId,
  getPublicState,
  loadTenantState,
  resolveAlertsFor,
  saveTenantState,
  tenantExists,
} from "./store";
import { getExternalAttendeeEmails, runCalendarSync } from "./syncEngine";

const app = express();
const PORT = Number(process.env.PORT || 4555);
const IS_PROD = process.env.NODE_ENV === "production";
const IS_VERCEL = Boolean(process.env.VERCEL);
const APP_URL = process.env.APP_URL || (IS_PROD ? "" : "http://localhost:5175");
const SESSION_COOKIE = "sp_session";
const LOGGED_OUT_COOKIE = "sp_logged_out";

if (IS_PROD || IS_VERCEL) {
  app.set("trust proxy", 1);
}

app.use(
  cors({
    origin: IS_PROD ? (APP_URL || true) : /^http:\/\/localhost:\d+$/,
    credentials: true,
  })
);
app.use(express.json());

// ---------------- Cookie & Session Helpers ----------------
function parseCookies(req: Request): Record<string, string> {
  const header = req.headers.cookie;
  if (!header) return {};
  const result: Record<string, string> = {};
  for (const part of header.split(";")) {
    const idx = part.indexOf("=");
    if (idx === -1) continue;
    const key = part.slice(0, idx).trim();
    const val = part.slice(idx + 1).trim();
    if (key) result[key] = decodeURIComponent(val);
  }
  return result;
}

function setSessionCookie(res: Response, tenantId: string): void {
  const token = signSessionToken(tenantId);
  const maxAge = 30 * 24 * 60 * 60; // 30 days
  const flags = [
    `${SESSION_COOKIE}=${encodeURIComponent(token)}`,
    "Path=/",
    "HttpOnly",
    "SameSite=Lax",
    `Max-Age=${maxAge}`,
    ...(IS_PROD || IS_VERCEL ? ["Secure"] : []),
  ];
  res.append("Set-Cookie", flags.join("; "));
  res.append("Set-Cookie", `${LOGGED_OUT_COOKIE}=; Path=/; HttpOnly; SameSite=Lax; Max-Age=0`);
}

function clearSessionCookie(res: Response): void {
  res.append("Set-Cookie", `${SESSION_COOKIE}=; Path=/; HttpOnly; SameSite=Lax; Max-Age=0`);
  res.append("Set-Cookie", `${LOGGED_OUT_COOKIE}=1; Path=/; HttpOnly; SameSite=Lax; Max-Age=86400`);
}

async function resolveTenantId(req: Request): Promise<string | null> {
  const cookies = parseCookies(req);
  const verified = verifySessionToken(cookies[SESSION_COOKIE]);
  if (verified && (await tenantExists(verified.tenantId))) {
    return verified.tenantId;
  }
  if (!IS_PROD && !IS_VERCEL && !cookies[LOGGED_OUT_COOKIE]) {
    return getFirstTenantId();
  }
  return null;
}

interface TenantRequest extends Request {
  tenantId?: string;
}

async function requireTenant(req: TenantRequest, res: Response, next: NextFunction): Promise<void> {
  try {
    const tenantId = await resolveTenantId(req);
    if (!tenantId) {
      res.status(401).json({
        authenticated: false,
        error: "Not signed in. Connect your HubSpot account to continue.",
        oauthConfigured: {
          hubspot: Boolean(process.env.HUBSPOT_CLIENT_ID && process.env.HUBSPOT_CLIENT_SECRET),
          microsoft: Boolean(process.env.MICROSOFT_CLIENT_ID && process.env.MICROSOFT_CLIENT_SECRET),
        },
        isProduction: IS_PROD || IS_VERCEL,
      });
      return;
    }
    req.tenantId = tenantId;
    next();
  } catch (err: any) {
    res.status(500).json({ error: err.message });
  }
}

async function buildPublicState(tenantId: string) {
  const [pub, autoSync] = await Promise.all([
    getPublicState(tenantId),
    getSchedulerStatus(tenantId),
  ]);
  return { ...pub, autoSync };
}

async function bootstrapFromEnv() {
  const envToken = process.env.HUBSPOT_ACCESS_TOKEN?.trim();
  if (envToken && !(await getFirstTenantId())) {
    try {
      const { tenantId } = await verifyAndSaveHubSpotConnection({
        mode: "private_app",
        accessToken: envToken,
      });
      console.log(`Auto-connected HubSpot using HUBSPOT_ACCESS_TOKEN from .env (tenant: ${tenantId})`);
    } catch (err: any) {
      console.warn("Could not auto-connect HUBSPOT_ACCESS_TOKEN:", err.message);
    }
  }
}

// ---------------- Health, Cron & Legal Routes ----------------
app.get("/api/health", async (_req, res) => {
  try {
    const db = await getDatabaseHealth();
    res.json({
      ok: db.ok,
      backend: db.backend,
      tenants: db.tenantCount,
      environment: IS_PROD ? "production" : "development",
      serverless: IS_VERCEL,
      timestamp: new Date().toISOString(),
    });
  } catch (err: any) {
    res.status(500).json({ ok: false, error: err.message });
  }
});

// Vercel Cron / External Cron Endpoint
app.get("/api/cron/sync", async (req, res) => {
  const cronSecret = process.env.CRON_SECRET?.trim();
  if (cronSecret) {
    const authHeader = req.headers.authorization || "";
    if (authHeader !== `Bearer ${cronSecret}`) {
      return res.status(401).json({ error: "Unauthorized cron invocation." });
    }
  }
  try {
    const force = req.query.force === "1" || req.query.force === "true";
    const results = await runCronSyncAllTenants(force);
    res.json({ ok: true, timestamp: new Date().toISOString(), results });
  } catch (err: any) {
    res.status(500).json({ ok: false, error: err.message });
  }
});

app.get("/privacy", (_req, res) => {
  res.type("html").send(`<!doctype html>
<html lang="en"><head><meta charset="utf-8"><title>SyncPulse Privacy Policy</title>
<style>body{font-family:system-ui,-apple-system,sans-serif;max-width:720px;margin:48px auto;padding:0 20px;line-height:1.6;color:#1e293b}</style></head>
<body>
<h1>SyncPulse Privacy Policy</h1>
<p>SyncPulse connects your Microsoft 365 / Outlook calendar and HubSpot CRM solely to synchronize calendar meetings according to your configured rules.</p>
<h2>Data We Store</h2>
<ul>
  <li>Encrypted OAuth access and refresh tokens (AES-256-GCM) for HubSpot and Microsoft Graph.</li>
  <li>Your sync rules, calendar selections, event-to-meeting ID mappings, and sync audit logs.</li>
</ul>
<h2>Data Usage &amp; Deletion</h2>
<p>We never sell or share your CRM or calendar data with third parties. Disconnecting HubSpot or Microsoft revokes active syncing immediately; contact support to permanently delete your tenant record.</p>
</body></html>`);
});

app.get("/terms", (_req, res) => {
  res.type("html").send(`<!doctype html>
<html lang="en"><head><meta charset="utf-8"><title>SyncPulse Terms of Service</title>
<style>body{font-family:system-ui,-apple-system,sans-serif;max-width:720px;margin:48px auto;padding:0 20px;line-height:1.6;color:#1e293b}</style></head>
<body>
<h1>SyncPulse Terms of Service</h1>
<p>By installing and using SyncPulse, you authorize the application to read selected Outlook calendars and create or update meeting engagements in your connected HubSpot portal in accordance with your sync rules.</p>
<p>The service is provided "as is" without warranties of any kind. You may disconnect your accounts at any time from the dashboard.</p>
</body></html>`);
});

// ---------------- Session & Status ----------------
app.get("/api/status", requireTenant, async (req: TenantRequest, res) => {
  try {
    res.json(await buildPublicState(req.tenantId!));
  } catch (err: any) {
    res.status(500).json({ error: err.message });
  }
});

app.post("/api/auth/logout", (_req, res) => {
  clearSessionCookie(res);
  res.json({ ok: true });
});

// ---------------- HubSpot Auth Routes ----------------
app.post("/api/auth/hubspot/token", async (req: TenantRequest, res) => {
  try {
    if ((IS_PROD || IS_VERCEL) && process.env.ALLOW_PRIVATE_APP_AUTH !== "true") {
      return res.status(403).json({
        error: "Private App token auth is disabled in production. Please sign in with HubSpot OAuth.",
      });
    }
    const token = String(req.body?.accessToken || "").trim();
    if (!token) {
      return res.status(400).json({ error: "Please provide a HubSpot Private App access token." });
    }
    const existingTenantId = (await resolveTenantId(req)) || undefined;
    const { tenantId } = await verifyAndSaveHubSpotConnection({
      mode: "private_app",
      accessToken: token,
      existingTenantId,
    });
    setSessionCookie(res, tenantId);
    await reconfigureScheduler(tenantId);
    res.json(await buildPublicState(tenantId));
  } catch (err: any) {
    res.status(400).json({ error: err.message });
  }
});

app.get("/api/auth/hubspot/start", async (req, res) => {
  try {
    const existingTenantId = (await resolveTenantId(req)) || undefined;
    const stateToken = signOAuthState({ provider: "hubspot", tenantId: existingTenantId });
    res.redirect(getHubSpotAuthUrl(stateToken));
  } catch (err: any) {
    res.status(400).json({ error: err.message });
  }
});

app.get("/api/auth/hubspot/callback", async (req, res) => {
  const redirectBase = APP_URL || "/";
  try {
    const code = String(req.query.code || "");
    const stateParam = String(req.query.state || "");
    if (!code) return res.status(400).send("Missing OAuth code");
    if (stateParam && !verifyOAuthState(stateParam, "hubspot")) {
      return res.redirect(
        `${redirectBase}?error=${encodeURIComponent("Invalid or expired OAuth state. Please try again.")}`
      );
    }
    const { tenantId } = await exchangeHubSpotCode(code);
    setSessionCookie(res, tenantId);
    await reconfigureScheduler(tenantId);
    res.redirect(`${redirectBase}?connected=hubspot`);
  } catch (err: any) {
    res.redirect(`${redirectBase}?error=${encodeURIComponent(err.message)}`);
  }
});

app.post("/api/auth/hubspot/verify", requireTenant, async (req: TenantRequest, res) => {
  const tenantId = req.tenantId!;
  try {
    const state = await loadTenantState(tenantId);
    if (!state.hubspot?.accessToken) {
      return res.status(400).json({ error: "HubSpot is not connected." });
    }
    await hsFetch(tenantId, "/account-info/v3/details");
    state.hubspot.connected = true;
    state.hubspot.lastCheckedAt = new Date().toISOString();
    state.hubspot.lastError = null;
    await saveTenantState(tenantId, state);
    await resolveAlertsFor(tenantId, "hubspot");
    await reconfigureScheduler(tenantId);
    res.json(await buildPublicState(tenantId));
  } catch (err: any) {
    res.status(400).json({ error: err.message, state: await buildPublicState(tenantId) });
  }
});

app.post("/api/auth/hubspot/disconnect", requireTenant, async (req: TenantRequest, res) => {
  const tenantId = req.tenantId!;
  const state = await loadTenantState(tenantId);
  state.hubspot = null;
  await saveTenantState(tenantId, state);
  await reconfigureScheduler(tenantId);
  res.json(await buildPublicState(tenantId));
});

// ---------------- Microsoft Outlook Auth Routes ----------------
app.get("/api/auth/microsoft/start", requireTenant, (req: TenantRequest, res) => {
  try {
    const stateToken = signOAuthState({ provider: "microsoft", tenantId: req.tenantId! });
    res.redirect(getMicrosoftAuthUrl(stateToken));
  } catch (err: any) {
    res.status(400).json({ error: err.message });
  }
});

app.get("/api/auth/microsoft/callback", async (req, res) => {
  const redirectBase = APP_URL || "/";
  try {
    const code = String(req.query.code || "");
    const stateParam = String(req.query.state || "");
    if (!code) return res.status(400).send("Missing OAuth code");

    const verifiedState = verifyOAuthState(stateParam, "microsoft");
    const tenantId = verifiedState?.tenantId || (await resolveTenantId(req));
    if (!tenantId) {
      return res.redirect(
        `${redirectBase}?error=${encodeURIComponent("Session expired. Please sign in with HubSpot first.")}`
      );
    }

    await exchangeMicrosoftCode(tenantId, code);
    setSessionCookie(res, tenantId);
    await reconfigureScheduler(tenantId);
    res.redirect(`${redirectBase}?connected=microsoft`);
  } catch (err: any) {
    res.redirect(`${redirectBase}?error=${encodeURIComponent(err.message)}`);
  }
});

app.post("/api/auth/microsoft/demo", requireTenant, async (req: TenantRequest, res) => {
  const tenantId = req.tenantId!;
  await enableDemoOutlookConnection(tenantId);
  await reconfigureScheduler(tenantId);
  res.json(await buildPublicState(tenantId));
});

app.post("/api/auth/microsoft/disconnect", requireTenant, async (req: TenantRequest, res) => {
  const tenantId = req.tenantId!;
  const state = await loadTenantState(tenantId);
  state.microsoft = null;
  await saveTenantState(tenantId, state);
  await reconfigureScheduler(tenantId);
  res.json(await buildPublicState(tenantId));
});

// ---------------- Sync Rules & Execution ----------------
app.put("/api/rules", requireTenant, async (req: TenantRequest, res) => {
  const tenantId = req.tenantId!;
  const state = await loadTenantState(tenantId);
  const incoming = req.body || {};
  state.rules = {
    ...state.rules,
    selectedCalendarIds: Array.isArray(incoming.selectedCalendarIds)
      ? incoming.selectedCalendarIds
      : state.rules.selectedCalendarIds,
    syncRecurringEvents:
      typeof incoming.syncRecurringEvents === "boolean"
        ? incoming.syncRecurringEvents
        : state.rules.syncRecurringEvents,
    syncCancellations:
      typeof incoming.syncCancellations === "boolean"
        ? incoming.syncCancellations
        : state.rules.syncCancellations,
    syncAllDayEvents:
      typeof incoming.syncAllDayEvents === "boolean"
        ? incoming.syncAllDayEvents
        : state.rules.syncAllDayEvents,
    autoCreateMissingContacts:
      typeof incoming.autoCreateMissingContacts === "boolean"
        ? incoming.autoCreateMissingContacts
        : state.rules.autoCreateMissingContacts,
    excludedDomains: Array.isArray(incoming.excludedDomains)
      ? incoming.excludedDomains
      : state.rules.excludedDomains,
    lookbackDays:
      typeof incoming.lookbackDays === "number" ? incoming.lookbackDays : state.rules.lookbackDays,
    lookaheadDays:
      typeof incoming.lookaheadDays === "number" ? incoming.lookaheadDays : state.rules.lookaheadDays,
    alertEmail:
      typeof incoming.alertEmail === "string" ? incoming.alertEmail : state.rules.alertEmail,
    autoSyncEnabled:
      typeof incoming.autoSyncEnabled === "boolean"
        ? incoming.autoSyncEnabled
        : state.rules.autoSyncEnabled,
    autoSyncIntervalMinutes:
      typeof incoming.autoSyncIntervalMinutes === "number"
        ? Math.max(1, Math.min(1440, Math.round(incoming.autoSyncIntervalMinutes)))
        : state.rules.autoSyncIntervalMinutes,
    associateCompanies:
      typeof incoming.associateCompanies === "boolean"
        ? incoming.associateCompanies
        : state.rules.associateCompanies,
    associateOpenDeals:
      typeof incoming.associateOpenDeals === "boolean"
        ? incoming.associateOpenDeals
        : state.rules.associateOpenDeals,
    mapMeetingOwner:
      typeof incoming.mapMeetingOwner === "boolean"
        ? incoming.mapMeetingOwner
        : state.rules.mapMeetingOwner,
  };
  await saveTenantState(tenantId, state);
  await reconfigureScheduler(tenantId);
  res.json(await buildPublicState(tenantId));
});

app.post("/api/sync/run", requireTenant, async (req: TenantRequest, res) => {
  const tenantId = req.tenantId!;
  try {
    const dryRun = Boolean(req.body?.dryRun);
    const summary = await runCalendarSync(tenantId, { dryRun });
    res.json({ summary, state: await buildPublicState(tenantId) });
  } catch (err: any) {
    res.status(400).json({ error: err.message, state: await buildPublicState(tenantId) });
  }
});

app.post("/api/sync/clear-log", requireTenant, async (req: TenantRequest, res) => {
  const tenantId = req.tenantId!;
  const state = await loadTenantState(tenantId);
  state.auditLog = [];
  await saveTenantState(tenantId, state);
  res.json(await buildPublicState(tenantId));
});

// ---------------- Calendar View Endpoint ----------------
app.get("/api/calendar/events", requireTenant, async (req: TenantRequest, res) => {
  const tenantId = req.tenantId!;
  try {
    const state = await loadTenantState(tenantId);
    if (!state.microsoft?.connected) {
      return res.json({ connected: false, events: [], calendars: [] });
    }

    const allCalIds = state.microsoft.calendars.map((c) => c.id);
    const events = await fetchOutlookEvents(
      tenantId,
      allCalIds,
      Math.max(state.rules.lookbackDays, 14),
      Math.max(state.rules.lookaheadDays, 45)
    );

    const enriched = events.map((ev) => {
      const isRecurring = Boolean(
        ev.seriesMasterId || ev.type === "occurrence" || ev.type === "exception"
      );
      const mapped = state.eventMap[ev.id];
      const calEnabled = state.rules.selectedCalendarIds.includes(ev.calendarId);
      const totalAttendees = (ev.attendees || []).filter((a) => a.emailAddress?.address?.trim()).length;
      const externalAttendees = getExternalAttendeeEmails(ev, state.rules.excludedDomains);

      let syncStatus: "synced" | "cancelled" | "skipped" | "pending" = "pending";
      let syncReason = "Ready to sync on next run.";

      if (mapped && mapped.status === "cancelled") {
        syncStatus = "cancelled";
        syncReason = `Marked CANCELED in HubSpot (Meeting #${mapped.hubspotMeetingId}).`;
      } else if (mapped && mapped.status === "active") {
        syncStatus = "synced";
        syncReason = `Synced to HubSpot CRM (Meeting #${mapped.hubspotMeetingId}).`;
      } else if (!calEnabled) {
        syncStatus = "skipped";
        syncReason = `Calendar "${ev.calendarName}" is unselected in Sync Rules.`;
      } else if (ev.isCancelled) {
        syncStatus = "skipped";
        syncReason = "Cancelled in Outlook before syncing.";
      } else if (ev.isAllDay && !state.rules.syncAllDayEvents) {
        syncStatus = "skipped";
        syncReason = "All-day event (excluded by Sync Rules).";
      } else if (isRecurring && !state.rules.syncRecurringEvents) {
        syncStatus = "skipped";
        syncReason = "Recurring meeting (disabled in Sync Rules).";
      } else if (externalAttendees.length === 0) {
        syncStatus = "skipped";
        syncReason =
          totalAttendees === 0
            ? "No attendees invited on this event."
            : "Internal-only meeting (all attendees match Excluded Domains).";
      }

      return {
        ...ev,
        isRecurring,
        syncStatus,
        syncReason,
        hubspotMeetingId: mapped?.hubspotMeetingId || null,
        syncedAt: mapped?.syncedAt || null,
        externalAttendees,
      };
    });

    res.json({
      connected: true,
      mode: state.microsoft.mode,
      calendars: state.microsoft.calendars,
      events: enriched,
    });
  } catch (err: any) {
    res.status(400).json({ error: err.message });
  }
});

// ---------------- Production Static Frontend Serving (non-Vercel hosts) ----------------
if (!IS_VERCEL) {
  const clientDistDir = path.resolve(process.cwd(), "client/dist");
  if (fs.existsSync(clientDistDir)) {
    app.use(express.static(clientDistDir));
    app.get("*", (req, res, next) => {
      if (req.path.startsWith("/api/") || req.path === "/privacy" || req.path === "/terms") {
        return next();
      }
      res.sendFile(path.join(clientDistDir, "index.html"));
    });
  }

  const server = app.listen(PORT, async () => {
    await bootstrapFromEnv();
    await startAllSchedulers();
    console.log(`SyncPulse API running on http://localhost:${PORT} (${IS_PROD ? "production" : "development"})`);
  });

  function shutdown() {
    stopAllSchedulers();
    server.close(() => process.exit(0));
    setTimeout(() => process.exit(0), 500).unref();
  }
  process.on("SIGTERM", shutdown);
  process.on("SIGINT", shutdown);
}

export default app;
