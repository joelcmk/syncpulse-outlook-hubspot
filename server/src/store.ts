import fs from "fs";
import path from "path";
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

function safeTenantFile(tenantId: string): string {
  const safe = tenantId.replace(/[^a-zA-Z0-9_-]/g, "_");
  return path.join(TENANTS_DIR, `${safe}.json`);
}

let initialized = false;

function ensureStoreInitialized(): void {
  if (initialized) return;
  initialized = true;

  if (!fs.existsSync(TENANTS_DIR)) {
    fs.mkdirSync(TENANTS_DIR, { recursive: true });
  }

  // One-time automatic migration from legacy single-tenant data/state.json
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

      saveTenantState(tenantId, migrated, portalId);

      // Rename legacy plaintext file so tokens aren't left unencrypted in state.json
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

function readRawRecord(tenantId: string): StoredTenantRecord | null {
  ensureStoreInitialized();
  const filePath = safeTenantFile(tenantId);
  if (!fs.existsSync(filePath)) return null;
  try {
    return JSON.parse(fs.readFileSync(filePath, "utf-8")) as StoredTenantRecord;
  } catch (err) {
    console.error(`[Store] Failed reading tenant "${tenantId}":`, err);
    return null;
  }
}

function readAllRawRecords(): StoredTenantRecord[] {
  ensureStoreInitialized();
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

export function tenantExists(tenantId: string): boolean {
  ensureStoreInitialized();
  return fs.existsSync(safeTenantFile(tenantId));
}

export function listTenantIds(): string[] {
  return readAllRawRecords().map((r) => r.id);
}

export function getFirstTenantId(): string | null {
  const all = readAllRawRecords();
  return all[0]?.id || null;
}

export function findOrCreateTenantByPortalId(portalId: number): string {
  const existing = readAllRawRecords().find((r) => r.portalId === portalId);
  if (existing) return existing.id;

  const tenantId = `portal-${portalId}`;
  if (!tenantExists(tenantId)) {
    saveTenantState(tenantId, createDefaultState(), portalId);
  }
  return tenantId;
}

export function loadTenantState(tenantId: string): AppState {
  const rec = readRawRecord(tenantId);
  if (!rec) {
    return createDefaultState();
  }

  let hubspot: HubSpotConnection | null = null;
  let microsoft: MicrosoftConnection | null = null;
  try {
    hubspot = decryptJson<HubSpotConnection>(rec.hubspotEnc);
  } catch (err) {
    console.error(`[Store] Failed to decrypt HubSpot connection for ${tenantId}:`, err);
  }
  try {
    microsoft = decryptJson<MicrosoftConnection>(rec.microsoftEnc);
  } catch (err) {
    console.error(`[Store] Failed to decrypt Microsoft connection for ${tenantId}:`, err);
  }

  return {
    hubspot,
    microsoft,
    rules: { ...DEFAULT_RULES, ...(rec.rules || {}) },
    eventMap: rec.eventMap || {},
    auditLog: Array.isArray(rec.auditLog) ? rec.auditLog : [],
    alerts: Array.isArray(rec.alerts) ? rec.alerts : [],
    lastSyncAt: rec.lastSyncAt || null,
  };
}

export function saveTenantState(
  tenantId: string,
  state: AppState,
  explicitPortalId?: number | null
): void {
  ensureStoreInitialized();
  const existing = readRawRecord(tenantId);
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

  // Atomic write-then-rename to prevent partial writes
  const target = safeTenantFile(tenantId);
  const tmp = `${target}.${process.pid}.${Date.now()}.tmp`;
  fs.writeFileSync(tmp, JSON.stringify(record, null, 2), "utf-8");
  fs.renameSync(tmp, target);
}

export function appendAuditEntries(tenantId: string, entries: SyncAuditEntry[]): void {
  const state = loadTenantState(tenantId);
  state.auditLog = [...entries, ...state.auditLog].slice(0, 200);
  saveTenantState(tenantId, state);
}

export function addHealthAlert(
  tenantId: string,
  provider: "hubspot" | "microsoft",
  severity: "warning" | "error",
  message: string
): HealthAlert {
  const state = loadTenantState(tenantId);
  const alert: HealthAlert = {
    id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
    timestamp: new Date().toISOString(),
    provider,
    severity,
    message,
    resolved: false,
  };
  state.alerts = [alert, ...state.alerts].slice(0, 50);
  saveTenantState(tenantId, state);
  return alert;
}

export function resolveAlertsFor(tenantId: string, provider: "hubspot" | "microsoft"): void {
  const state = loadTenantState(tenantId);
  state.alerts = state.alerts.map((a) => (a.provider === provider ? { ...a, resolved: true } : a));
  saveTenantState(tenantId, state);
}

export function getPublicState(tenantId: string) {
  const state = loadTenantState(tenantId);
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

export function getDatabaseHealth(): { ok: boolean; tenantCount: number } {
  ensureStoreInitialized();
  return { ok: true, tenantCount: listTenantIds().length };
}
