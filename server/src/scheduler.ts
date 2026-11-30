import { listTenantIds, loadTenantState } from "./store";
import { isSyncRunning, runCalendarSync } from "./syncEngine";

export interface AutoSyncStatus {
  enabled: boolean;
  intervalMinutes: number;
  running: boolean;
  nextRunAt: string | null;
  lastRunAt: string | null;
  lastError: string | null;
  mode: "timer" | "cron";
}

interface TenantSchedule {
  timer: ReturnType<typeof setTimeout> | null;
  nextRunAt: string | null;
  lastRunAt: string | null;
  lastError: string | null;
}

const IS_SERVERLESS = Boolean(process.env.VERCEL);
const schedules = new Map<string, TenantSchedule>();

function getOrCreateSchedule(tenantId: string): TenantSchedule {
  let sched = schedules.get(tenantId);
  if (!sched) {
    sched = { timer: null, nextRunAt: null, lastRunAt: null, lastError: null };
    schedules.set(tenantId, sched);
  }
  return sched;
}

function clearTenantTimer(tenantId: string) {
  const sched = schedules.get(tenantId);
  if (!sched) return;
  if (sched.timer) {
    clearTimeout(sched.timer);
    sched.timer = null;
  }
  sched.nextRunAt = null;
}

export function stopAllSchedulers(): void {
  for (const tenantId of schedules.keys()) {
    clearTenantTimer(tenantId);
  }
}

export async function startAllSchedulers(): Promise<void> {
  if (IS_SERVERLESS) return;
  const tenantIds = await listTenantIds();
  for (const tenantId of tenantIds) {
    await reconfigureScheduler(tenantId);
  }
}

export async function getSchedulerStatus(tenantId: string): Promise<AutoSyncStatus> {
  const state = await loadTenantState(tenantId);
  const sched = schedules.get(tenantId);
  return {
    enabled: Boolean(state.rules.autoSyncEnabled),
    intervalMinutes: state.rules.autoSyncIntervalMinutes || 5,
    running: isSyncRunning(tenantId),
    nextRunAt: sched?.nextRunAt || null,
    lastRunAt: sched?.lastRunAt || state.lastSyncAt || null,
    lastError: sched?.lastError || null,
    mode: IS_SERVERLESS ? "cron" : "timer",
  };
}

export async function reconfigureScheduler(tenantId: string): Promise<void> {
  clearTenantTimer(tenantId);
  if (IS_SERVERLESS) return;

  const state = await loadTenantState(tenantId);
  const enabled = Boolean(state.rules.autoSyncEnabled);
  const intervalMinutes = Math.max(1, Math.min(1440, Number(state.rules.autoSyncIntervalMinutes) || 5));

  if (!enabled) return;
  if (!state.hubspot?.connected || !state.microsoft?.connected) return;

  const sched = getOrCreateSchedule(tenantId);
  const delayMs = intervalMinutes * 60 * 1000;
  sched.nextRunAt = new Date(Date.now() + delayMs).toISOString();

  sched.timer = setTimeout(async () => {
    sched.timer = null;
    sched.nextRunAt = null;

    const current = await loadTenantState(tenantId);
    if (!current.rules.autoSyncEnabled || !current.hubspot?.connected || !current.microsoft?.connected) {
      return;
    }

    if (!isSyncRunning(tenantId)) {
      try {
        console.log(`[Auto-Sync:${tenantId}] Running scheduled calendar sync (every ${intervalMinutes}m)...`);
        const summary = await runCalendarSync(tenantId, { dryRun: false });
        sched.lastRunAt = new Date().toISOString();
        sched.lastError = summary.errors > 0 ? `${summary.errors} event(s) had sync errors.` : null;
        console.log(
          `[Auto-Sync:${tenantId}] Done: scanned=${summary.totalScanned}, created=${summary.created}, updated=${summary.updated}, cancelled=${summary.cancelled}, skipped=${summary.skipped}, errors=${summary.errors}`
        );
      } catch (err: any) {
        sched.lastRunAt = new Date().toISOString();
        sched.lastError = err?.message || "Scheduled sync failed";
        console.warn(`[Auto-Sync:${tenantId}] Failed:`, sched.lastError);
      }
    }

    await reconfigureScheduler(tenantId);
  }, delayMs);
}

/**
 * Serverless Cron Runner (called by Vercel Cron or external cron on GET /api/cron/sync).
 * Syncs every connected tenant with autoSyncEnabled whose interval has elapsed.
 */
export async function runCronSyncAllTenants(force = false): Promise<
  Array<{ tenantId: string; status: "synced" | "skipped" | "error"; detail: string }>
> {
  const tenantIds = await listTenantIds();
  const results: Array<{ tenantId: string; status: "synced" | "skipped" | "error"; detail: string }> = [];

  for (const tenantId of tenantIds) {
    try {
      const state = await loadTenantState(tenantId);
      if (!state.rules.autoSyncEnabled) {
        results.push({ tenantId, status: "skipped", detail: "autoSyncEnabled is false" });
        continue;
      }
      if (!state.hubspot?.connected || !state.microsoft?.connected) {
        results.push({ tenantId, status: "skipped", detail: "HubSpot or Microsoft not connected" });
        continue;
      }
      if (!force && state.lastSyncAt) {
        const intervalMs = Math.max(1, state.rules.autoSyncIntervalMinutes || 5) * 60 * 1000;
        const elapsedMs = Date.now() - Date.parse(state.lastSyncAt);
        if (elapsedMs < intervalMs - 15_000) {
          results.push({ tenantId, status: "skipped", detail: "Interval not elapsed yet" });
          continue;
        }
      }
      const summary = await runCalendarSync(tenantId, { dryRun: false });
      results.push({
        tenantId,
        status: "synced",
        detail: `scanned=${summary.totalScanned}, created=${summary.created}, updated=${summary.updated}, cancelled=${summary.cancelled}, errors=${summary.errors}`,
      });
    } catch (err: any) {
      results.push({ tenantId, status: "error", detail: err?.message || "Sync failed" });
    }
  }

  return results;
}
