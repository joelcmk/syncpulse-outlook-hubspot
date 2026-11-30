export interface HubSpotConnection {
  connected: boolean;
  mode: "private_app" | "oauth";
  accessToken: string;
  refreshToken?: string;
  expiresAt?: number;
  portalId?: number;
  uiDomain?: string;
  accountType?: string;
  timeZone?: string;
  lastCheckedAt?: string;
  lastError?: string | null;
}

export interface OutlookCalendarInfo {
  id: string;
  name: string;
  isDefaultCalendar?: boolean;
  canEdit?: boolean;
  ownerEmail?: string;
}

export interface MicrosoftConnection {
  connected: boolean;
  mode: "oauth" | "demo";
  accessToken?: string;
  refreshToken?: string;
  expiresAt?: number;
  userEmail?: string;
  displayName?: string;
  calendars: OutlookCalendarInfo[];
  lastCheckedAt?: string;
  lastError?: string | null;
}

export interface SyncRules {
  selectedCalendarIds: string[];
  syncRecurringEvents: boolean;
  syncCancellations: boolean;
  syncAllDayEvents: boolean;
  autoCreateMissingContacts: boolean;
  excludedDomains: string[];
  lookbackDays: number;
  lookaheadDays: number;
  alertEmail: string;
  autoSyncEnabled: boolean;
  autoSyncIntervalMinutes: number;
  associateCompanies: boolean;
  associateOpenDeals: boolean;
  mapMeetingOwner: boolean;
}

export interface SyncedEventRecord {
  outlookEventId: string;
  calendarId: string;
  calendarName?: string;
  hubspotMeetingId: string;
  subject: string;
  startTime?: string;
  endTime?: string;
  isRecurring?: boolean;
  lastModifiedDateTime: string;
  status: "active" | "cancelled";
  syncedAt: string;
}

export type AuditAction = "created" | "updated" | "cancelled" | "skipped" | "error" | "dry_run";

export interface SyncAuditEntry {
  id: string;
  timestamp: string;
  action: AuditAction;
  subject: string;
  startTime?: string;
  calendarName: string;
  isRecurring: boolean;
  matchedContacts: string[];
  hubspotMeetingId?: string;
  reason: string;
}

export interface HealthAlert {
  id: string;
  timestamp: string;
  provider: "hubspot" | "microsoft";
  severity: "warning" | "error";
  message: string;
  resolved: boolean;
}

export interface AppState {
  hubspot: HubSpotConnection | null;
  microsoft: MicrosoftConnection | null;
  rules: SyncRules;
  eventMap: Record<string, SyncedEventRecord>;
  auditLog: SyncAuditEntry[];
  alerts: HealthAlert[];
  lastSyncAt: string | null;
}

export interface OutlookEvent {
  id: string;
  seriesMasterId?: string | null;
  type?: "singleInstance" | "occurrence" | "exception" | "seriesMaster";
  subject: string;
  bodyPreview?: string;
  start: { dateTime: string; timeZone: string };
  end: { dateTime: string; timeZone: string };
  isAllDay?: boolean;
  isCancelled?: boolean;
  isOnlineMeeting?: boolean;
  onlineMeetingUrl?: string | null;
  lastModifiedDateTime: string;
  organizer?: { emailAddress?: { name?: string; address?: string } };
  attendees?: Array<{
    type?: string;
    emailAddress?: { name?: string; address?: string };
    status?: { response?: string };
  }>;
  categories?: string[];
  calendarId: string;
  calendarName: string;
}
