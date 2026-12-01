import {
  createContact,
  findContactByEmail,
  findOwnerByEmail,
  getAssociatedCompanyIds,
  getAssociatedOpenDealIds,
  upsertHubSpotMeeting,
} from "./hubspot";
import { fetchOutlookEvents } from "./microsoft";
import { appendAuditEntries, loadTenantState, saveTenantState } from "./store";
import { OutlookEvent, SyncAuditEntry } from "./types";

function parseUtcMs(dateTimeStr: string): number {
  const normalized = dateTimeStr.endsWith("Z") ? dateTimeStr : `${dateTimeStr}Z`;
  const parsed = Date.parse(normalized);
  return Number.isNaN(parsed) ? Date.now() : parsed;
}

export function getExternalAttendeeEmails(
  event: OutlookEvent,
  excludedDomains: string[],
  selfEmail?: string | null
): Array<{ email: string; name?: string }> {
  const excluded = new Set(excludedDomains.map((d) => d.trim().toLowerCase()).filter(Boolean));
  const self = selfEmail?.trim().toLowerCase() || "";
  const seen = new Set<string>();
  const results: Array<{ email: string; name?: string }> = [];

  const candidates: Array<{ address?: string; name?: string }> = [
    ...(event.attendees || []).map((a) => ({
      address: a.emailAddress?.address,
      name: a.emailAddress?.name,
    })),
  ];

  // Include external organizer for inbound invites (when someone else invites you to a meeting)
  if (event.organizer?.emailAddress?.address) {
    candidates.push({
      address: event.organizer.emailAddress.address,
      name: event.organizer.emailAddress.name,
    });
  }

  for (const person of candidates) {
    const email = person.address?.trim().toLowerCase();
    if (!email || email === self || seen.has(email)) continue;
    const domain = email.split("@")[1] || "";
    if (excluded.has(domain)) continue;
    seen.add(email);
    results.push({ email, name: person.name });
  }
  return results;
}

export interface SyncRunSummary {
  dryRun: boolean;
  totalScanned: number;
  created: number;
  updated: number;
  cancelled: number;
  skipped: number;
  errors: number;
  entries: SyncAuditEntry[];
}

const runningTenants = new Set<string>();

export function isSyncRunning(tenantId: string): boolean {
  return runningTenants.has(tenantId);
}

export async function runCalendarSync(
  tenantId: string,
  options: { dryRun?: boolean } = {}
): Promise<SyncRunSummary> {
  if (runningTenants.has(tenantId)) {
    throw new Error("A calendar sync is already in progress. Please wait a moment.");
  }
  runningTenants.add(tenantId);
  try {
    return await executeCalendarSync(tenantId, options);
  } finally {
    runningTenants.delete(tenantId);
  }
}

async function executeCalendarSync(
  tenantId: string,
  options: { dryRun?: boolean } = {}
): Promise<SyncRunSummary> {
  const dryRun = Boolean(options.dryRun);
  const state = await loadTenantState(tenantId);
  const { rules } = state;

  if (!state.microsoft?.connected) {
    throw new Error("Connect Microsoft Outlook (or enable Sample Outlook Mode) first.");
  }
  if (!dryRun && !state.hubspot?.connected) {
    throw new Error("Connect your HubSpot account before running a live sync.");
  }

  const nowMs = Date.now();
  const windowStartMs = nowMs - rules.lookbackDays * 24 * 60 * 60 * 1000;
  const windowEndMs = nowMs + rules.lookaheadDays * 24 * 60 * 60 * 1000;

  const events = await fetchOutlookEvents(
    tenantId,
    rules.selectedCalendarIds,
    rules.lookbackDays,
    rules.lookaheadDays
  );
  const seenEventIds = new Set(events.map((e) => e.id));

  const entries: SyncAuditEntry[] = [];
  const ownerCache = new Map<
    string,
    { owner: { id: string; email: string; name: string } | null; missingScope?: boolean }
  >();
  let created = 0;
  let updated = 0;
  let cancelled = 0;
  let skipped = 0;
  let errors = 0;

  for (const ev of events) {
    const isRecurring = Boolean(ev.seriesMasterId || ev.type === "occurrence" || ev.type === "exception");
    const entryBase = {
      id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
      timestamp: new Date().toISOString(),
      subject: ev.subject || "(No Subject)",
      startTime: ev.start?.dateTime,
      calendarName: ev.calendarName,
      isRecurring,
    };

    // Rule 1: All-day events
    if (ev.isAllDay && !rules.syncAllDayEvents) {
      skipped++;
      entries.push({
        ...entryBase,
        action: "skipped",
        matchedContacts: [],
        reason: "Skipped: All-day event (disabled in Sync Rules).",
      });
      continue;
    }

    // Rule 2: Recurring meetings toggle
    if (isRecurring && !rules.syncRecurringEvents) {
      skipped++;
      entries.push({
        ...entryBase,
        action: "skipped",
        matchedContacts: [],
        reason: "Skipped: Recurring meeting (enable 'Sync recurring meetings' to include).",
      });
      continue;
    }

    // Rule 3: External attendee & internal-domain CRM hygiene filter (includes inbound external organizers)
    const selfEmail = state.microsoft?.userEmail;
    const totalAttendees = (ev.attendees || []).filter((a) => a.emailAddress?.address?.trim()).length;
    const externalAttendees = getExternalAttendeeEmails(ev, rules.excludedDomains, selfEmail);
    if (externalAttendees.length === 0) {
      skipped++;
      entries.push({
        ...entryBase,
        action: "skipped",
        matchedContacts: [],
        reason:
          totalAttendees === 0
            ? "Skipped: No attendees invited on this event."
            : "Skipped: Internal-only meeting (all attendees match Excluded Domains).",
      });
      continue;
    }

    const existing = state.eventMap[ev.id];

    // Rule 4: Cancelled meetings
    if (ev.isCancelled) {
      if (!rules.syncCancellations) {
        skipped++;
        entries.push({
          ...entryBase,
          action: "skipped",
          matchedContacts: externalAttendees.map((a) => a.email),
          reason: "Skipped: Cancelled event (cancellation sync disabled).",
        });
        continue;
      }

      if (!existing) {
        skipped++;
        entries.push({
          ...entryBase,
          action: "skipped",
          matchedContacts: externalAttendees.map((a) => a.email),
          reason: "Skipped: Event was already cancelled in Outlook before ever syncing to HubSpot.",
        });
        continue;
      }

      if (existing.status === "cancelled") {
        skipped++;
        if (dryRun) {
          entries.push({
            ...entryBase,
            action: "skipped",
            matchedContacts: externalAttendees.map((a) => a.email),
            hubspotMeetingId: existing.hubspotMeetingId,
            reason: "Unchanged: Already marked CANCELED in HubSpot.",
          });
        }
        continue;
      }

      if (dryRun) {
        cancelled++;
        entries.push({
          ...entryBase,
          action: "dry_run",
          matchedContacts: externalAttendees.map((a) => a.email),
          hubspotMeetingId: existing.hubspotMeetingId,
          reason: "Dry-run: Would mark existing HubSpot meeting as CANCELED.",
        });
        continue;
      }

      try {
        await upsertHubSpotMeeting(tenantId, {
          existingMeetingId: existing.hubspotMeetingId,
          title: `[Cancelled] ${ev.subject || "(No Subject)"}`,
          body: ev.bodyPreview || "",
          startTimeMs: parseUtcMs(ev.start.dateTime),
          endTimeMs: parseUtcMs(ev.end.dateTime),
          outcome: "CANCELED",
          contactIds: [],
        });
        state.eventMap[ev.id] = {
          ...existing,
          status: "cancelled",
          lastModifiedDateTime: ev.lastModifiedDateTime,
          syncedAt: new Date().toISOString(),
        };
        cancelled++;
        entries.push({
          ...entryBase,
          action: "cancelled",
          matchedContacts: externalAttendees.map((a) => a.email),
          hubspotMeetingId: existing.hubspotMeetingId,
          reason: "Marked HubSpot meeting outcome as CANCELED.",
        });
      } catch (err: any) {
        errors++;
        entries.push({
          ...entryBase,
          action: "error",
          matchedContacts: externalAttendees.map((a) => a.email),
          reason: `Error cancelling in HubSpot: ${err.message}`,
        });
      }
      continue;
    }

    // Rule 5: Unchanged event check (idempotency)
    if (existing && existing.lastModifiedDateTime === ev.lastModifiedDateTime && existing.status === "active") {
      // Backfill timing metadata on legacy records so deleted-event detection can track them
      if (!existing.startTime && ev.start?.dateTime) {
        state.eventMap[ev.id] = {
          ...existing,
          calendarName: ev.calendarName,
          startTime: ev.start.dateTime,
          endTime: ev.end?.dateTime,
          isRecurring,
        };
      }
      skipped++;
      // Only include unchanged entries in dry-run previews; don't spam the persistent audit log on every auto-sync
      if (dryRun) {
        entries.push({
          ...entryBase,
          action: "skipped",
          matchedContacts: externalAttendees.map((a) => a.email),
          hubspotMeetingId: existing.hubspotMeetingId,
          reason: "Unchanged: Already synced and up-to-date in HubSpot.",
        });
      }
      continue;
    }

    if (dryRun) {
      const verb = existing ? "update existing" : "create new";
      entries.push({
        ...entryBase,
        action: "dry_run",
        matchedContacts: externalAttendees.map((a) => a.email),
        hubspotMeetingId: existing?.hubspotMeetingId,
        reason: `Dry-run: Would ${verb} HubSpot meeting${isRecurring ? " (recurring occurrence)" : ""} from "${ev.calendarName}".`,
      });
      if (existing) updated++;
      else created++;
      continue;
    }

    // Live sync into HubSpot
    try {
      const matchedContactIds: string[] = [];
      const matchedEmails: string[] = [];

      for (const att of externalAttendees) {
        let contactId = await findContactByEmail(tenantId, att.email);
        if (!contactId && rules.autoCreateMissingContacts) {
          contactId = await createContact(tenantId, att.email, att.name);
        }
        if (contactId) {
          matchedContactIds.push(contactId);
          matchedEmails.push(att.email);
        }
      }

      if (!existing && matchedContactIds.length === 0 && !rules.autoCreateMissingContacts) {
        skipped++;
        entries.push({
          ...entryBase,
          action: "skipped",
          matchedContacts: [],
          reason:
            "Skipped: No matching HubSpot contact found (Auto-create missing contacts is OFF to prevent orphan meetings).",
        });
        continue;
      }

      const companyIdSet = new Set<string>();
      const dealIdSet = new Set<string>();
      const scopeWarnings = new Set<string>();

      if (rules.associateCompanies) {
        for (const cid of matchedContactIds) {
          const res = await getAssociatedCompanyIds(tenantId, cid);
          if (res.missingScope) scopeWarnings.add("crm.objects.companies.read");
          res.ids.forEach((id) => companyIdSet.add(id));
        }
      }

      if (rules.associateOpenDeals) {
        for (const cid of matchedContactIds) {
          const res = await getAssociatedOpenDealIds(tenantId, cid);
          if (res.missingScope) scopeWarnings.add("crm.objects.deals.read");
          res.ids.forEach((id) => dealIdSet.add(id));
        }
      }

      let matchedOwner: { id: string; email: string; name: string } | null = null;
      if (rules.mapMeetingOwner) {
        const candidateEmails = [
          ev.organizer?.emailAddress?.address?.trim().toLowerCase(),
          state.microsoft?.userEmail?.trim().toLowerCase(),
        ].filter((e): e is string => Boolean(e));

        for (const email of candidateEmails) {
          let cached = ownerCache.get(email);
          if (!cached) {
            cached = await findOwnerByEmail(tenantId, email);
            ownerCache.set(email, cached);
          }
          if (cached.missingScope) {
            scopeWarnings.add("crm.objects.owners.read");
            break;
          }
          if (cached.owner) {
            matchedOwner = cached.owner;
            break;
          }
        }
      }

      const bodyParts = [
        ev.bodyPreview || "",
        ev.onlineMeetingUrl ? `\nJoin Link: ${ev.onlineMeetingUrl}` : "",
        ev.categories?.length ? `\nOutlook Categories: ${ev.categories.join(", ")}` : "",
        `\n[Synced from Outlook Calendar: ${ev.calendarName}${isRecurring ? " • Recurring Series" : ""}]`,
      ]
        .filter(Boolean)
        .join("\n");

      const upsertResult = await upsertHubSpotMeeting(tenantId, {
        existingMeetingId: existing?.hubspotMeetingId,
        title: ev.subject || "(No Subject)",
        body: bodyParts,
        startTimeMs: parseUtcMs(ev.start.dateTime),
        endTimeMs: parseUtcMs(ev.end.dateTime),
        outcome: "SCHEDULED",
        ownerId: matchedOwner?.id,
        contactIds: matchedContactIds,
        companyIds: Array.from(companyIdSet),
        dealIds: Array.from(dealIdSet),
      });
      upsertResult.scopeWarnings.forEach((s) => scopeWarnings.add(s));

      const meetingId = upsertResult.meetingId;

      state.eventMap[ev.id] = {
        outlookEventId: ev.id,
        calendarId: ev.calendarId,
        calendarName: ev.calendarName,
        hubspotMeetingId: meetingId,
        subject: ev.subject || "(No Subject)",
        startTime: ev.start.dateTime,
        endTime: ev.end.dateTime,
        isRecurring,
        lastModifiedDateTime: ev.lastModifiedDateTime,
        status: "active",
        syncedAt: new Date().toISOString(),
      };

      const extraDetails: string[] = [];
      if (upsertResult.companiesLinked > 0) {
        extraDetails.push(
          `${upsertResult.companiesLinked} compan${upsertResult.companiesLinked === 1 ? "y" : "ies"}`
        );
      }
      if (upsertResult.dealsLinked > 0) {
        extraDetails.push(
          `${upsertResult.dealsLinked} open deal${upsertResult.dealsLinked === 1 ? "" : "s"}`
        );
      }
      if (matchedOwner) {
        extraDetails.push(`owner: ${matchedOwner.name}`);
      }
      const extraSuffix = extraDetails.length > 0 ? ` • Linked ${extraDetails.join(", ")}` : "";
      const scopeSuffix =
        scopeWarnings.size > 0
          ? ` (Add HubSpot scope${scopeWarnings.size === 1 ? "" : "s"}: ${Array.from(scopeWarnings).join(", ")})`
          : "";

      if (existing) {
        updated++;
        entries.push({
          ...entryBase,
          action: "updated",
          matchedContacts: matchedEmails,
          hubspotMeetingId: meetingId,
          reason: `Updated meeting in HubSpot (${matchedEmails.length} matched contact${matchedEmails.length === 1 ? "" : "s"}${extraSuffix}).${scopeSuffix}`,
        });
      } else {
        created++;
        entries.push({
          ...entryBase,
          action: "created",
          matchedContacts: matchedEmails,
          hubspotMeetingId: meetingId,
          reason:
            matchedEmails.length > 0
              ? `Created meeting in HubSpot and associated with ${matchedEmails.join(", ")}${extraSuffix}.${scopeSuffix}`
              : `Created meeting in HubSpot${extraSuffix}.${scopeSuffix}`,
        });
      }
    } catch (err: any) {
      errors++;
      entries.push({
        ...entryBase,
        action: "error",
        matchedContacts: externalAttendees.map((a) => a.email),
        reason: `HubSpot sync error: ${err.message}`,
      });
    }
  }

  // Rule 6: Detect events deleted/cancelled from Outlook within the active sync window
  if (rules.syncCancellations) {
    const selectedSet = new Set(rules.selectedCalendarIds);
    for (const rec of Object.values(state.eventMap)) {
      if (rec.status !== "active") continue;
      if (!selectedSet.has(rec.calendarId)) continue;
      if (seenEventIds.has(rec.outlookEventId)) continue;

      const recStartMs = rec.startTime ? parseUtcMs(rec.startTime) : null;
      if (recStartMs !== null) {
        if (recStartMs < windowStartMs || recStartMs > windowEndMs) continue;
      } else {
        // Legacy record synced before startTime was stored: check if it was synced recently
        const syncedMs = parseUtcMs(rec.syncedAt);
        if (syncedMs < windowStartMs) continue;
      }

      const entryBase = {
        id: `${Date.now()}-${Math.random().toString(36).slice(2, 8)}`,
        timestamp: new Date().toISOString(),
        subject: rec.subject || "(No Subject)",
        startTime: rec.startTime,
        calendarName: rec.calendarName || "Outlook Calendar",
        isRecurring: Boolean(rec.isRecurring),
      };

      if (dryRun) {
        cancelled++;
        entries.push({
          ...entryBase,
          action: "dry_run",
          matchedContacts: [],
          hubspotMeetingId: rec.hubspotMeetingId,
          reason: "Dry-run: Event deleted/cancelled in Outlook — would mark HubSpot meeting as CANCELED.",
        });
        continue;
      }

      try {
        await upsertHubSpotMeeting(tenantId, {
          existingMeetingId: rec.hubspotMeetingId,
          title: `[Cancelled] ${rec.subject || "(No Subject)"}`,
          body: "Meeting was cancelled or deleted in Outlook Calendar.",
          ...(recStartMs !== null
            ? {
                startTimeMs: recStartMs,
                endTimeMs: rec.endTime ? parseUtcMs(rec.endTime) : recStartMs + 30 * 60 * 1000,
              }
            : {}),
          outcome: "CANCELED",
          contactIds: [],
        });
        state.eventMap[rec.outlookEventId] = {
          ...rec,
          status: "cancelled",
          syncedAt: new Date().toISOString(),
        };
        cancelled++;
        entries.push({
          ...entryBase,
          action: "cancelled",
          matchedContacts: [],
          hubspotMeetingId: rec.hubspotMeetingId,
          reason: "Cancelled/deleted in Outlook — marked HubSpot meeting outcome as CANCELED.",
        });
      } catch (err: any) {
        errors++;
        entries.push({
          ...entryBase,
          action: "error",
          matchedContacts: [],
          hubspotMeetingId: rec.hubspotMeetingId,
          reason: `Error cancelling deleted Outlook event in HubSpot: ${err.message}`,
        });
      }
    }
  }

  if (!dryRun) {
    state.lastSyncAt = new Date().toISOString();
  }
  await saveTenantState(tenantId, state);
  await appendAuditEntries(tenantId, entries);

  return {
    dryRun,
    totalScanned: events.length,
    created,
    updated,
    cancelled,
    skipped,
    errors,
    entries,
  };
}
