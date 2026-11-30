import { listTenantIds, loadTenantState } from "./store";
import { isSyncRunning, runCalendarSync } from "./syncEngine";

export interface AutoSyncStatus {
  enabled: boolean;
  intervalMinutes: number;
  running: boolean;
  nextRunAt: string | null;
  lastRunAt: string | null;
  lastError: string | null;
}

interface TenantSchedule {
  timer: ReturnType<typeof setTimeout> | null;
  nextRunAt: string | null;
  lastRunAt: string | null;
  lastError: string | null;
}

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

export function startAllSchedulers(): void {
  for (const tenantId of listTenantIds()) {
    reconfigureScheduler(tenantId);
  }
}

export function getSchedulerStatus(tenantId: string): AutoSyncStatus {
  const state = loadTenantState(tenantId);
  const sched = schedules.get(tenantId);
  return {
    enabled: Boolean(state.rules.autoSyncEnabled),
    intervalMinutes: state.rules.autoSyncIntervalMinutes || 5,
    running: isSyncRunning(tenantId),
    nextRunAt: sched?.nextRunAt || null,
    lastRunAt: sched?.lastRunAt || null,
    lastError: sched?.lastError || null,
  };
}

export function reconfigureScheduler(tenantId: string): void {
  clearTenantTimer(tenantId);

  const state = loadTenantState(tenantId);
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

    const current = loadTenantState(tenantId);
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

    reconfigureScheduler(tenantId);
  }, delayMs);
}
