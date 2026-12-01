import fs from "fs";
import path from "path";
import { Pool } from "pg";
import { decryptJson, encryptJson } from "./crypto";
import { AppState, HealthAlert, HubSpotConnection, MicrosoftConnection, SyncAuditEntry } from "./types";

const DATA_DIR = process.env.DATA_DIR?.trim() || path.resolve(process.cwd(), "data");
const TENANTS_DIR = path.join(DATA_DIR, "tenants");
const LEGACY_STATE_FILE = path.join(DATA_DIR, "state.json");

export const DEFAULT_RULES = {
  selectedCalendarIds: ["primary"],
  syncRecurringEvents: true,
  syncCancellations: true,
  syncAllDayEvents: false,
  autoCreateMissingContacts: false,
  excludedDomains: ["mycompany.com"],
  lookbackDays: 7,
  lookaheadDays: 30,
  alertEmail: "",
  autoSyncEnabled: false,
  autoSyncIntervalMinutes: 5,
  associateCompanies: true,
  associateOpenDeals: true,
  mapMeetingOwner: true,
};

interface StoredTenantRecord {
  id: string;
  portalId: number | null;
  hubspotEnc: string | null;
  microsoftEnc: string | null;
  rules: AppState["rules"];
  eventMap: AppState["eventMap"];
  auditLog: AppState["auditLog"];
  alerts: AppState["alerts"];
  lastSyncAt: string | null;
  createdAt: string;
  updatedAt: string;
}

function createDefaultState(): AppState {
  return {
    hubspot: null,
    microsoft: null,
    rules: {
      ...DEFAULT_RULES,
      selectedCalendarIds: [...DEFAULT_RULES.selectedCalendarIds],
      excludedDomains: [...DEFAULT_RULES.excludedDomains],
    },
    eventMap: {},
    auditLog: [],
    alerts: [],
    lastSyncAt: null,
  };
}

function getPostgresUrl(): string | null {
  return (
    process.env.DATABASE_URL?.trim() ||
    process.env.POSTGRES_URL?.trim() ||
    null
  );
}

// ---------------- Postgres Backend ----------------
let pgPool: Pool | null = null;
let pgSchemaReady: Promise<void> | null = null;

function getPgPool(): Pool {
  if (!pgPool) {
    const connStr = getPostgresUrl()!;
    const needsSsl =
      process.env.NODE_ENV === "production" ||
      connStr.includes("sslmode=require") ||
      connStr.includes("neon.tech") ||
      connStr.includes("supabase.co");
    pgPool = new Pool({
      connectionString: connStr,
      max: 5,
      ...(needsSsl ? { ssl: { rejectUnauthorized: false } } : {}),
    });
  }
  return pgPool;
}

async function ensurePgSchema(): Promise<void> {
  if (!pgSchemaReady) {
    pgSchemaReady = getPgPool()
      .query(
        `
        CREATE TABLE IF NOT EXISTS tenants (
          id TEXT PRIMARY KEY,
          portal_id BIGINT UNIQUE,
          hubspot_enc TEXT,
          microsoft_enc TEXT,
          rules_json JSONB NOT NULL,
          event_map_json JSONB NOT NULL,
          audit_log_json JSONB NOT NULL,
          alerts_json JSONB NOT NULL,
          last_sync_at TIMESTAMPTZ,
          created_at TIMESTAMPTZ NOT NULL DEFAULT NOW(),
          updated_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
        );
        CREATE TABLE IF NOT EXISTS beta_signups (
          email TEXT PRIMARY KEY,
          source TEXT,
          created_at TIMESTAMPTZ NOT NULL DEFAULT NOW()
        );
      `
      )
      .then(() => undefined);
  }
  await pgSchemaReady;
}

/** Store a beta-access email signup (idempotent per email). */
export async function addBetaSignup(email: string, source: string): Promise<void> {
  if (getPostgresUrl()) {
    await ensurePgSchema();
    await getPgPool().query(
      "INSERT INTO beta_signups (email, source) VALUES ($1, $2) ON CONFLICT (email) DO NOTHING",
      [email, source]
    );
    return;
  }
  if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR, { recursive: true });
  const file = path.join(DATA_DIR, "beta-signups.json");
  const list: Array<{ email: string; source: string; createdAt: string }> = fs.existsSync(file)
    ? JSON.parse(fs.readFileSync(file, "utf-8"))
    : [];
  if (!list.some((s) => s.email === email)) {
    list.push({ email, source, createdAt: new Date().toISOString() });
    fs.writeFileSync(file, JSON.stringify(list, null, 2), "utf-8");
  }
}

function rowToState(row: {
  id: string;
  hubspot_enc: string | null;
  microsoft_enc: string | null;
  rules_json: any;
  event_map_json: any;
  audit_log_json: any;
  alerts_json: any;
  last_sync_at: string | Date | null;
}): AppState {
  let hubspot: HubSpotConnection | null = null;
  let microsoft: MicrosoftConnection | null = null;
  try {
    hubspot = decryptJson<HubSpotConnection>(row.hubspot_enc);
  } catch (err) {
    console.error(`[Store] Failed to decrypt HubSpot connection for ${row.id}:`, err);
  }
  try {
    microsoft = decryptJson<MicrosoftConnection>(row.microsoft_enc);
  } catch (err) {
    console.error(`[Store] Failed to decrypt Microsoft connection for ${row.id}:`, err);
  }

  const parsedRules = typeof row.rules_json === "string" ? JSON.parse(row.rules_json) : row.rules_json || {};
  const parsedEventMap =
    typeof row.event_map_json === "string" ? JSON.parse(row.event_map_json) : row.event_map_json || {};
  const parsedAuditLog =
    typeof row.audit_log_json === "string" ? JSON.parse(row.audit_log_json) : row.audit_log_json || [];
  const parsedAlerts =
    typeof row.alerts_json === "string" ? JSON.parse(row.alerts_json) : row.alerts_json || [];

  return {
    hubspot,
    microsoft,
    rules: { ...DEFAULT_RULES, ...parsedRules },
    eventMap: parsedEventMap,
    auditLog: Array.isArray(parsedAuditLog) ? parsedAuditLog : [],
    alerts: Array.isArray(parsedAlerts) ? parsedAlerts : [],
    lastSyncAt:
      row.last_sync_at instanceof Date
        ? row.last_sync_at.toISOString()
        : row.last_sync_at || null,
  };
}

// ---------------- Local File Fallback (for zero-config local dev) ----------------
function safeTenantFile(tenantId: string): string {
  const safe = tenantId.replace(/[^a-zA-Z0-9_-]/g, "_");
  return path.join(TENANTS_DIR, `${safe}.json`);
}

let localInitialized = false;

function ensureLocalStoreInitialized(): void {
  if (localInitialized) return;
  localInitialized = true;

  if (!fs.existsSync(TENANTS_DIR)) {
    fs.mkdirSync(TENANTS_DIR, { recursive: true });
  }

  const existingFiles = fs.readdirSync(TENANTS_DIR).filter((f) => f.endsWith(".json"));
  if (existingFiles.length === 0 && fs.existsSync(LEGACY_STATE_FILE)) {
    try {
      const parsed = JSON.parse(fs.readFileSync(LEGACY_STATE_FILE, "utf-8"));
      const portalId: number | null =
        typeof parsed.hubspot?.portalId === "number" ? parsed.hubspot.portalId : null;
      const tenantId = portalId ? `portal-${portalId}` : "local-default";

      const migrated: AppState = {
        hubspot: parsed.hubspot || null,
        microsoft: parsed.microsoft || null,
        rules: { ...DEFAULT_RULES, ...(parsed.rules || {}) },
        eventMap: parsed.eventMap || {},
        auditLog: Array.isArray(parsed.auditLog) ? parsed.auditLog : [],
        alerts: Array.isArray(parsed.alerts) ? parsed.alerts : [],
        lastSyncAt: parsed.lastSyncAt || null,
      };

      saveLocalTenantState(tenantId, migrated, portalId);

      const backupPath = `${LEGACY_STATE_FILE}.migrated.bak`;
      if (!fs.existsSync(backupPath)) {
        fs.renameSync(LEGACY_STATE_FILE, backupPath);
      }
      console.log(`[Store] Migrated legacy state.json into encrypted tenant "${tenantId}".`);
    } catch (err) {
      console.error("[Store] Failed migrating legacy state.json:", err);
    }
  }
}

function readLocalRawRecord(tenantId: string): StoredTenantRecord | null {
  ensureLocalStoreInitialized();
  const filePath = safeTenantFile(tenantId);
  if (!fs.existsSync(filePath)) return null;
  try {
    return JSON.parse(fs.readFileSync(filePath, "utf-8")) as StoredTenantRecord;
  } catch (err) {
    console.error(`[Store] Failed reading tenant "${tenantId}":`, err);
    return null;
  }
}

function readAllLocalRawRecords(): StoredTenantRecord[] {
  ensureLocalStoreInitialized();
  const files = fs.readdirSync(TENANTS_DIR).filter((f) => f.endsWith(".json"));
  const records: StoredTenantRecord[] = [];
  for (const file of files) {
    try {
      const parsed = JSON.parse(fs.readFileSync(path.join(TENANTS_DIR, file), "utf-8")) as StoredTenantRecord;
      if (parsed?.id) records.push(parsed);
    } catch {
      // skip corrupted temp/file
    }
  }
  records.sort((a, b) => (b.updatedAt || "").localeCompare(a.updatedAt || ""));
  return records;
}

function saveLocalTenantState(
  tenantId: string,
  state: AppState,
  explicitPortalId?: number | null
): void {
  ensureLocalStoreInitialized();
  const existing = readLocalRawRecord(tenantId);
  const now = new Date().toISOString();
  const portalId =
    explicitPortalId !== undefined
      ? explicitPortalId
      : typeof state.hubspot?.portalId === "number"
        ? state.hubspot.portalId
        : existing?.portalId ?? null;

  const record: StoredTenantRecord = {
    id: tenantId,
    portalId,
    hubspotEnc: state.hubspot ? encryptJson(state.hubspot) : null,
    microsoftEnc: state.microsoft ? encryptJson(state.microsoft) : null,
    rules: state.rules,
    eventMap: state.eventMap,
    auditLog: state.auditLog,
    alerts: state.alerts,
    lastSyncAt: state.lastSyncAt,
    createdAt: existing?.createdAt || now,
    updatedAt: now,
  };

  const target = safeTenantFile(tenantId);
  const tmp = `${target}.${process.pid}.${Date.now()}.tmp`;
  fs.writeFileSync(tmp, JSON.stringify(record, null, 2), "utf-8");
  fs.renameSync(tmp, target);
}

// ---------------- Unified Async Store API ----------------
export async function tenantExists(tenantId: string): Promise<boolean> {
  if (getPostgresUrl()) {
    await ensurePgSchema();
    const res = await getPgPool().query("SELECT 1 FROM tenants WHERE id = $1", [tenantId]);
    return res.rowCount !== null && res.rowCount > 0;
  }
  ensureLocalStoreInitialized();
  return fs.existsSync(safeTenantFile(tenantId));
}

export async function listTenantIds(): Promise<string[]> {
  if (getPostgresUrl()) {
    await ensurePgSchema();
    const res = await getPgPool().query("SELECT id FROM tenants ORDER BY updated_at DESC");
    return res.rows.map((r) => String(r.id));
  }
  return readAllLocalRawRecords().map((r) => r.id);
}

export async function getFirstTenantId(): Promise<string | null> {
  if (getPostgresUrl()) {
    await ensurePgSchema();
    const res = await getPgPool().query("SELECT id FROM tenants ORDER BY updated_at DESC LIMIT 1");
    return res.rows[0]?.id ? String(res.rows[0].id) : null;
  }
  const all = readAllLocalRawRecords();
  return all[0]?.id || null;
}

export async function findOrCreateTenantByPortalId(portalId: number): Promise<string> {
  if (getPostgresUrl()) {
    await ensurePgSchema();
    const existing = await getPgPool().query("SELECT id FROM tenants WHERE portal_id = $1", [portalId]);
    if (existing.rows[0]?.id) return String(existing.rows[0].id);

    const tenantId = `portal-${portalId}`;
    if (!(await tenantExists(tenantId))) {
      await saveTenantState(tenantId, createDefaultState(), portalId);
    }
    return tenantId;
  }

  const existing = readAllLocalRawRecords().find((r) => r.portalId === portalId);
  if (existing) return existing.id;

  const tenantId = `portal-${portalId}`;
  if (!(await tenantExists(tenantId))) {
    await saveTenantState(tenantId, createDefaultState(), portalId);
  }
  return tenantId;
}

export async function loadTenantState(tenantId: string): Promise<AppState> {
  if (getPostgresUrl()) {
    await ensurePgSchema();
    const res = await getPgPool().query("SELECT * FROM tenants WHERE id = $1", [tenantId]);
    if (!res.rows[0]) return createDefaultState();
    return rowToState(res.rows[0]);
  }

  const rec = readLocalRawRecord(tenantId);
  if (!rec) return createDefaultState();
  return rowToState({
    id: rec.id,
    hubspot_enc: rec.hubspotEnc,
    microsoft_enc: rec.microsoftEnc,
    rules_json: rec.rules,
    event_map_json: rec.eventMap,
    audit_log_json: rec.auditLog,
    alerts_json: rec.alerts,
    last_sync_at: rec.lastSyncAt,
  });
}

export async function saveTenantState(
  tenantId: string,
  state: AppState,
  explicitPortalId?: number | null
): Promise<void> {
  if (getPostgresUrl()) {
    await ensurePgSchema();
    const portalId =
      explicitPortalId !== undefined
        ? explicitPortalId
        : typeof state.hubspot?.portalId === "number"
          ? state.hubspot.portalId
          : null;

    const hubspotEnc = state.hubspot ? encryptJson(state.hubspot) : null;
    const microsoftEnc = state.microsoft ? encryptJson(state.microsoft) : null;

    await getPgPool().query(
      `
      INSERT INTO tenants (
        id, portal_id, hubspot_enc, microsoft_enc,
        rules_json, event_map_json, audit_log_json, alerts_json,
        last_sync_at, created_at, updated_at
      ) VALUES ($1, $2, $3, $4, $5::jsonb, $6::jsonb, $7::jsonb, $8::jsonb, $9, NOW(), NOW())
      ON CONFLICT (id) DO UPDATE SET
        portal_id = COALESCE(EXCLUDED.portal_id, tenants.portal_id),
        hubspot_enc = EXCLUDED.hubspot_enc,
        microsoft_enc = EXCLUDED.microsoft_enc,
        rules_json = EXCLUDED.rules_json,
        event_map_json = EXCLUDED.event_map_json,
        audit_log_json = EXCLUDED.audit_log_json,
        alerts_json = EXCLUDED.alerts_json,
        last_sync_at = EXCLUDED.last_sync_at,
        updated_at = NOW()
      `,
      [
        tenantId,
        portalId,
        hubspotEnc,
        microsoftEnc,
        JSON.stringify(state.rules),
        JSON.stringify(state.eventMap),
        JSON.stringify(state.auditLog),
        JSON.stringify(state.alerts),
        state.lastSyncAt,
      ]
    );
    return;
  }

  saveLocalTenantState(tenantId, state, explicitPortalId);
}

export async function appendAuditEntries(tenantId: string, entries: SyncAuditEntry[]): Promise<void> {
  if (entries.length === 0) return;
  const state = await loadTenantState(tenantId);

  // Deduplicate repeated identical "skipped" entries (e.g. same internal meeting skipped every 5m)
  // while always preserving created, updated, cancelled, error, and dry_run history.
  const incomingSkipKeys = new Set(
    entries
      .filter((e) => e.action === "skipped")
      .map((e) => `${e.subject}|${e.startTime || ""}|${e.reason}`)
  );

  const filteredExisting = state.auditLog.filter((existing) => {
    if (existing.action !== "skipped") return true;
    const key = `${existing.subject}|${existing.startTime || ""}|${existing.reason}`;
    return !incomingSkipKeys.has(key);
  });

  state.auditLog = [...entries, ...filteredExisting].slice(0, 200);
  await saveTenantState(tenantId, state);
}

export async function addHealthAlert(
  tenantId: string,
  provider: "hubspot" | "microsoft",
  severity: "warning" | "error",
  message: string
): Promise<HealthAlert> {
  const state = await loadTenantState(tenantId);
  const alert: HealthAlert = {
    id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
    timestamp: new Date().toISOString(),
    provider,
    severity,
    message,
    resolved: false,
  };
  state.alerts = [alert, ...state.alerts].slice(0, 50);
  await saveTenantState(tenantId, state);
  return alert;
}

export async function resolveAlertsFor(tenantId: string, provider: "hubspot" | "microsoft"): Promise<void> {
  const state = await loadTenantState(tenantId);
  state.alerts = state.alerts.map((a) => (a.provider === provider ? { ...a, resolved: true } : a));
  await saveTenantState(tenantId, state);
}

export async function getPublicState(tenantId: string) {
  const state = await loadTenantState(tenantId);
  return {
    tenantId,
    hubspot: state.hubspot
      ? {
          connected: state.hubspot.connected,
          mode: state.hubspot.mode,
          portalId: state.hubspot.portalId,
          uiDomain: state.hubspot.uiDomain,
          accountType: state.hubspot.accountType,
          timeZone: state.hubspot.timeZone,
          expiresAt: state.hubspot.expiresAt,
          lastCheckedAt: state.hubspot.lastCheckedAt,
          lastError: state.hubspot.lastError,
        }
      : null,
    microsoft: state.microsoft
      ? {
          connected: state.microsoft.connected,
          mode: state.microsoft.mode,
          userEmail: state.microsoft.userEmail,
          displayName: state.microsoft.displayName,
          calendars: state.microsoft.calendars,
          expiresAt: state.microsoft.expiresAt,
          lastCheckedAt: state.microsoft.lastCheckedAt,
          lastError: state.microsoft.lastError,
        }
      : null,
    rules: state.rules,
    syncedCount: Object.keys(state.eventMap).length,
    auditLog: state.auditLog,
    alerts: state.alerts,
    lastSyncAt: state.lastSyncAt,
    oauthConfigured: {
      hubspot: Boolean(process.env.HUBSPOT_CLIENT_ID && process.env.HUBSPOT_CLIENT_SECRET),
      microsoft: Boolean(process.env.MICROSOFT_CLIENT_ID && process.env.MICROSOFT_CLIENT_SECRET),
    },
    isProduction: process.env.NODE_ENV === "production",
  };
}

export async function getDatabaseHealth(): Promise<{ ok: boolean; backend: "postgres" | "local-encrypted"; tenantCount: number }> {
  if (getPostgresUrl()) {
    await ensurePgSchema();
    const res = await getPgPool().query("SELECT COUNT(*)::int as count FROM tenants");
    return { ok: true, backend: "postgres", tenantCount: Number(res.rows[0]?.count || 0) };
  }
  ensureLocalStoreInitialized();
  return { ok: true, backend: "local-encrypted", tenantCount: (await listTenantIds()).length };
}
