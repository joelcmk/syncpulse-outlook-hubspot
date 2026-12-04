import React, { useEffect, useMemo, useState } from "react";
import {
  Calendar as CalendarIcon,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  Clock,
  ExternalLink,
  Link2,
  Play,
  RefreshCw,
  Repeat,
  Tag,
  Users,
  Video,
  X,
} from "lucide-react";

export interface EnrichedCalendarEvent {
  id: string;
  subject: string;
  bodyPreview?: string;
  start: { dateTime: string; timeZone: string };
  end: { dateTime: string; timeZone: string };
  isAllDay?: boolean;
  isCancelled?: boolean;
  isOnlineMeeting?: boolean;
  onlineMeetingUrl?: string | null;
  isRecurring: boolean;
  calendarId: string;
  calendarName: string;
  categories?: string[];
  attendees?: Array<{
    emailAddress?: { name?: string; address?: string };
  }>;
  externalAttendees: Array<{ email: string; name?: string }>;
  syncStatus: "synced" | "cancelled" | "skipped" | "pending";
  syncReason: string;
  hubspotMeetingId: string | null;
  syncedAt: string | null;
}

interface CalendarInfo {
  id: string;
  name: string;
  isDefaultCalendar?: boolean;
  ownerEmail?: string;
}

export interface CalendarViewCounts {
  total: number;
  synced: number;
  pending: number;
  skipped: number;
  cancelled: number;
}

interface CalendarViewProps {
  hubspotConnected: boolean;
  hubspotPortalId?: number;
  hubspotUiDomain?: string;
  microsoftConnected: boolean;
  microsoftMode?: "oauth" | "demo";
  microsoftOAuthConfigured: boolean;
  syncVersion: number;
  busy: string | null;
  onRunSync: (dryRun: boolean) => Promise<void>;
  onRequestLiveSync: () => void;
  onEnableDemo: () => Promise<void>;
  onCountsChange?: (counts: CalendarViewCounts) => void;
}

const CAL_COLORS = ["#0284c7", "#7c3aed", "#0d9488", "#d97706", "#db2777"];

function parseEventDate(dtStr: string): Date {
  const normalized = dtStr.endsWith("Z") ? dtStr : `${dtStr}Z`;
  return new Date(normalized);
}

function dayKey(d: Date): string {
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
}

function startOfWeek(d: Date): Date {
  const copy = new Date(d.getFullYear(), d.getMonth(), d.getDate());
  copy.setDate(copy.getDate() - copy.getDay()); // Sunday
  return copy;
}

function formatTimeRange(startIso: string, endIso: string): string {
  const s = parseEventDate(startIso);
  const e = parseEventDate(endIso);
  const fmt = (dt: Date) =>
    dt.toLocaleTimeString([], { hour: "numeric", minute: "2-digit" });
  return `${fmt(s)} – ${fmt(e)}`;
}

export default function CalendarView({
  hubspotConnected,
  hubspotPortalId,
  hubspotUiDomain,
  microsoftConnected,
  microsoftMode,
  microsoftOAuthConfigured,
  syncVersion,
  busy,
  onRunSync,
  onRequestLiveSync,
  onEnableDemo,
  onCountsChange,
}: CalendarViewProps) {
  const [events, setEvents] = useState<EnrichedCalendarEvent[]>([]);
  const [calendars, setCalendars] = useState<CalendarInfo[]>([]);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const [viewMode, setViewMode] = useState<"week" | "month" | "agenda">("week");
  const [anchorDate, setAnchorDate] = useState<Date>(() => new Date());
  const [hiddenCalIds, setHiddenCalIds] = useState<string[]>([]);
  const [statusFilter, setStatusFilter] = useState<string>("all");
  const [selectedEventId, setSelectedEventId] = useState<string | null>(null);

  async function loadEvents() {
    if (!microsoftConnected) {
      setEvents([]);
      setCalendars([]);
      return;
    }
    setLoading(true);
    setError(null);
    try {
      const resp = await fetch("/api/calendar/events");
      const data = await resp.json();
      if (!resp.ok) throw new Error(data.error || "Failed loading calendar events");
      setEvents(data.events || []);
      setCalendars(data.calendars || []);
    } catch (err: any) {
      setError(err.message);
    } finally {
      setLoading(false);
    }
  }

  useEffect(() => {
    loadEvents();
  }, [microsoftConnected, syncVersion]);

  const calColorMap = useMemo(() => {
    const map = new Map<string, string>();
    calendars.forEach((c, idx) => {
      map.set(c.id, CAL_COLORS[idx % CAL_COLORS.length]);
    });
    return map;
  }, [calendars]);

  const filteredEvents = useMemo(() => {
    return events
      .filter((ev) => !hiddenCalIds.includes(ev.calendarId))
      .filter((ev) => statusFilter === "all" || ev.syncStatus === statusFilter)
      .sort(
        (a, b) =>
          parseEventDate(a.start.dateTime).getTime() -
          parseEventDate(b.start.dateTime).getTime()
      );
  }, [events, hiddenCalIds, statusFilter]);

  const eventsByDay = useMemo(() => {
    const map = new Map<string, EnrichedCalendarEvent[]>();
    for (const ev of filteredEvents) {
      const key = dayKey(parseEventDate(ev.start.dateTime));
      const list = map.get(key) || [];
      list.push(ev);
      map.set(key, list);
    }
    return map;
  }, [filteredEvents]);

  const selectedEvent = useMemo(
    () => events.find((e) => e.id === selectedEventId) || null,
    [events, selectedEventId]
  );

  const counts = useMemo<CalendarViewCounts>(() => {
    return {
      total: events.length,
      synced: events.filter((e) => e.syncStatus === "synced").length,
      pending: events.filter((e) => e.syncStatus === "pending").length,
      skipped: events.filter((e) => e.syncStatus === "skipped").length,
      cancelled: events.filter((e) => e.syncStatus === "cancelled").length,
    };
  }, [events]);

  useEffect(() => {
    onCountsChange?.(counts);
  }, [counts, onCountsChange]);

  const [userClosedInspector, setUserClosedInspector] = useState(false);
  useEffect(() => {
    if (userClosedInspector || selectedEventId || events.length === 0) return;
    const nowMs = Date.now();
    const sorted = [...events].sort(
      (a, b) => parseEventDate(a.start.dateTime).getTime() - parseEventDate(b.start.dateTime).getTime()
    );
    const upcoming = sorted.find((e) => parseEventDate(e.start.dateTime).getTime() >= nowMs) || sorted[0];
    if (upcoming) setSelectedEventId(upcoming.id);
  }, [events, selectedEventId, userClosedInspector]);

  function navigate(dir: -1 | 1) {
    const next = new Date(anchorDate);
    if (viewMode === "month") {
      next.setMonth(next.getMonth() + dir);
    } else {
      next.setDate(next.getDate() + dir * 7);
    }
    setAnchorDate(next);
  }

  function toggleCalendarVisibility(calId: string) {
    setHiddenCalIds((prev) =>
      prev.includes(calId) ? prev.filter((id) => id !== calId) : [...prev, calId]
    );
  }

  const weekDays = useMemo(() => {
    const start = startOfWeek(anchorDate);
    return Array.from({ length: 7 }, (_, i) => {
      const d = new Date(start);
      d.setDate(start.getDate() + i);
      return d;
    });
  }, [anchorDate]);

  const monthDays = useMemo(() => {
    const first = new Date(anchorDate.getFullYear(), anchorDate.getMonth(), 1);
    const gridStart = startOfWeek(first);
    return Array.from({ length: 35 }, (_, i) => {
      const d = new Date(gridStart);
      d.setDate(gridStart.getDate() + i);
      return d;
    });
  }, [anchorDate]);

  const headerRangeLabel = useMemo(() => {
    if (viewMode === "month") {
      return anchorDate.toLocaleDateString([], { month: "long", year: "numeric" });
    }
    const s = weekDays[0];
    const e = weekDays[6];
    const sameMonth = s.getMonth() === e.getMonth();
    return `${s.toLocaleDateString([], { month: "short", day: "numeric" })} – ${e.toLocaleDateString([], {
      month: sameMonth ? undefined : "short",
      day: "numeric",
      year: "numeric",
    })}`;
  }, [viewMode, anchorDate, weekDays]);

  const todayKey = dayKey(new Date());

  const statusBadge = (status: EnrichedCalendarEvent["syncStatus"]) => {
    switch (status) {
      case "synced":
        return <span className="badge badge-green">Synced</span>;
      case "pending":
        return <span className="badge badge-blue">Pending Sync</span>;
      case "cancelled":
        return <span className="badge badge-amber">Cancelled</span>;
      default:
        return <span className="badge badge-gray">Skipped</span>;
    }
  };

  if (!microsoftConnected) {
    // Compute current Monday–Friday range so the preview calendar shows real week context
    const today = new Date();
    const dow = today.getDay(); // 0 = Sun, 1 = Mon ...
    const mondayOffset = dow === 0 ? -6 : 1 - dow;
    const monday = new Date(today.getFullYear(), today.getMonth(), today.getDate() + mondayOffset);
    const friday = new Date(monday.getFullYear(), monday.getMonth(), monday.getDate() + 4);
    const fmtShort = (d: Date) => d.toLocaleDateString([], { month: "short", day: "numeric" });
    const previewWeekLabel = `Week of ${fmtShort(monday)} – ${fmtShort(friday)}`;
    const dayDateNum = (offset: number) =>
      new Date(monday.getFullYear(), monday.getMonth(), monday.getDate() + offset).getDate();

    const previewDays = [
      {
        day: "MON",
        dateNum: dayDateNum(0),
        events: [
          {
            time: "10:00",
            title: "Enterprise Demo",
            reason: "To Deal: Acme Corp",
            badge: "Syncs",
            tone: "sync",
          },
        ],
      },
      {
        day: "TUE",
        dateNum: dayDateNum(1),
        events: [
          {
            time: "09:30",
            title: "Internal Team Standup",
            reason: "Skipped: Internal filter.",
            badge: "Skipped",
            tone: "skip",
          },
          {
            time: "14:00",
            title: "Weekly Onboarding Sync",
            reason: "To Contact: Sarah Chen · Recurring",
            badge: "Syncs",
            tone: "sync",
          },
        ],
      },
      {
        day: "WED",
        dateNum: dayDateNum(2),
        events: [
          {
            time: "11:00",
            title: "Pricing Walkthrough",
            reason: "Will update HubSpot to Canceled · Deal: Northstar",
            badge: "Syncs as Canceled",
            tone: "cancel",
          },
        ],
      },
      {
        day: "THU",
        dateNum: dayDateNum(3),
        events: [
          {
            time: "15:30",
            title: "Q4 Renewal",
            reason: "To Deal: Vertex Cloud · Shared",
            badge: "Syncs",
            tone: "sync",
          },
        ],
      },
      {
        day: "FRI",
        dateNum: dayDateNum(4),
        events: [
          {
            time: "All day",
            title: "Out of Office",
            reason: "Skipped: All-day OOO filter.",
            badge: "Skipped",
            tone: "skip",
          },
        ],
      },
    ];

    return (
      <section id="outlook-connect-card" className="card cal-onboard" aria-labelledby="cal-onboard-title">
        <div className="cal-onboard-top">
          <div className="cal-onboard-copy">
            <h2 id="cal-onboard-title" className="cal-onboard-title">
              Connect Microsoft 365 to load your Outlook calendars
            </h2>
            <p className="cal-onboard-desc">
              SyncPulse reads your selected Primary and Shared calendars and lets you verify every meeting with
              Dry-Run Preview before writing anything to HubSpot.
            </p>
            <div className="cal-onboard-trust">
              <span>Read-only (Calendars.Read)</span>
              <span aria-hidden="true">·</span>
              <span>No Outlook add-in</span>
              <span aria-hidden="true">·</span>
              <span>Auto-create contacts OFF by default</span>
            </div>
          </div>

          <div className="cal-onboard-actions">
            {microsoftOAuthConfigured ? (
              <a className="btn btn-primary" href="/api/auth/microsoft/start">
                Connect Microsoft 365
              </a>
            ) : null}
            <button className="btn" onClick={onEnableDemo} disabled={busy !== null}>
              See demo with sample data
            </button>
          </div>
        </div>

        {/* Example calendar & filter chips + week context + unified 3-state preview */}
        <div className="cal-preview-wrap" aria-label="Example of how Outlook meetings appear once connected">
          <div className="cal-preview-chips" aria-label="Example calendar selection and active filters">
            <span className="cal-preview-chip">Example Primary: you@company.com</span>
            <span className="cal-preview-chip">Example Shared: Sales Team</span>
            <span className="cal-preview-chip">Example Filters: Skip Internal, Skip OOO</span>
          </div>

          <div className="cal-preview-bar">
            <div className="cal-preview-week">
              <div className="cal-preview-arrows">
                <button
                  type="button"
                  className="btn btn-sm"
                  disabled
                  aria-label="Previous week"
                  title="Connect Outlook to browse weeks"
                >
                  <ChevronLeft size={14} />
                </button>
                <button
                  type="button"
                  className="btn btn-sm"
                  disabled
                  aria-label="Next week"
                  title="Connect Outlook to browse weeks"
                >
                  <ChevronRight size={14} />
                </button>
              </div>
              <strong className="cal-preview-week-label">{previewWeekLabel}</strong>
              <span className="cal-preview-sample-note">Sample preview</span>
            </div>
            <div className="cal-preview-legend">
              <span><i className="cal-preview-dot tone-sync" /> Syncs</span>
              <span><i className="cal-preview-dot tone-cancel" /> Syncs as Canceled</span>
              <span><i className="cal-preview-dot tone-skip" /> Skipped</span>
            </div>
          </div>

          <div className="cal-preview-grid">
            {previewDays.map((col) => (
              <div key={col.day} className="cal-preview-col">
                <div className="cal-preview-day">
                  <span>{col.day}</span>
                  <span className="cal-preview-datenum">{col.dateNum}</span>
                </div>
                <div className="cal-preview-events">
                  {col.events.map((ev) => (
                    <div key={ev.title} className={`cal-preview-event tone-${ev.tone}`}>
                      <div className="cal-preview-event-top">
                        <span className="cal-preview-time">{ev.time}</span>
                        <span className={`cal-preview-tag tone-${ev.tone}`}>{ev.badge}</span>
                      </div>
                      <strong className="cal-preview-name">{ev.title}</strong>
                      <span className="cal-preview-reason">{ev.reason}</span>
                    </div>
                  ))}
                </div>
                <div className="cal-preview-end">No more events this day</div>
              </div>
            ))}
          </div>
        </div>
      </section>
    );
  }

  return (
    <div className="cal-layout">
      <div className="card cal-main">
        {/* Single Sample Data Banner when in demo mode */}
        {microsoftMode === "demo" && (
          <div className="sample-mode-banner" role="status">
            <span>
              <strong>Viewing sample data.</strong> Connect Outlook to see real meetings.
            </span>
            {microsoftOAuthConfigured && (
              <a className="sample-mode-link" href="/api/auth/microsoft/start">
                Connect Outlook →
              </a>
            )}
          </div>
        )}

        {/* Calendar Toolbar */}
        <div className="cal-toolbar">
          <div className="cal-nav">
            <button className="btn btn-sm" onClick={() => setAnchorDate(new Date())}>
              Today
            </button>
            <div className="cal-nav-arrows">
              <button className="btn btn-sm" onClick={() => navigate(-1)} aria-label="Previous">
                <ChevronLeft size={15} />
              </button>
              <button className="btn btn-sm" onClick={() => navigate(1)} aria-label="Next">
                <ChevronRight size={15} />
              </button>
            </div>
            <h2 className="cal-range-title">{headerRangeLabel}</h2>
          </div>

          <div className="cal-controls">
            <div className="segmented">
              <button
                className={`seg-btn ${viewMode === "week" ? "active" : ""}`}
                onClick={() => setViewMode("week")}
              >
                Week
              </button>
              <button
                className={`seg-btn ${viewMode === "month" ? "active" : ""}`}
                onClick={() => setViewMode("month")}
              >
                Month
              </button>
              <button
                className={`seg-btn ${viewMode === "agenda" ? "active" : ""}`}
                onClick={() => setViewMode("agenda")}
              >
                Agenda
              </button>
            </div>
            <button className="btn btn-sm" onClick={loadEvents} disabled={loading}>
              <RefreshCw size={13} /> {loading ? "Loading..." : "Refresh"}
            </button>
          </div>
        </div>

        {/* Filter Bar: Clear Checkbox Calendar Toggles + HubSpot Sync Status */}
        <div className="cal-filters">
          <div className="cal-legend">
            {calendars.map((cal) => {
              const color = calColorMap.get(cal.id) || "#0284c7";
              const visible = !hiddenCalIds.includes(cal.id);
              return (
                <label
                  key={cal.id}
                  className={`cal-check-toggle ${visible ? "is-on" : "is-off"}`}
                >
                  <input
                    type="checkbox"
                    checked={visible}
                    onChange={() => toggleCalendarVisibility(cal.id)}
                  />
                  <span className="cal-dot" style={{ background: visible ? color : "#cbd5e1" }} />
                  <span>{cal.name}</span>
                </label>
              );
            })}
          </div>

          <div className="cal-status-pills">
            <button
              type="button"
              className={`cal-filter-pill ${statusFilter === "all" ? "selected" : ""}`}
              onClick={() => setStatusFilter("all")}
            >
              All ({counts.total})
            </button>
            <button
              type="button"
              className={`cal-filter-pill ${statusFilter === "synced" ? "selected" : ""}`}
              disabled={counts.synced === 0 && statusFilter !== "synced"}
              onClick={() => setStatusFilter("synced")}
            >
              <span className="cal-dot" style={{ background: "#16a34a" }} />
              Synced ({counts.synced})
            </button>
            <button
              type="button"
              className={`cal-filter-pill ${statusFilter === "pending" ? "selected" : ""}`}
              disabled={counts.pending === 0 && statusFilter !== "pending"}
              onClick={() => setStatusFilter("pending")}
            >
              <span className="cal-dot" style={{ background: "#2563eb" }} />
              Pending ({counts.pending})
            </button>
            <button
              type="button"
              className={`cal-filter-pill ${statusFilter === "skipped" ? "selected" : ""}`}
              disabled={counts.skipped === 0 && statusFilter !== "skipped"}
              onClick={() => setStatusFilter("skipped")}
            >
              <span className="cal-dot" style={{ background: "#64748b" }} />
              Skipped ({counts.skipped})
            </button>
          </div>
        </div>

        {error && <div className="banner banner-error">{error}</div>}

        {/* WEEK VIEW — 190px min column width, horizontal scroll, stacked card anatomy */}
        {viewMode === "week" && (
          <div className="week-grid-scroll">
            <div className="week-grid">
              {weekDays.map((day) => {
                const key = dayKey(day);
                const isToday = key === todayKey;
                const dayEvents = eventsByDay.get(key) || [];
                return (
                  <div key={key} className={`week-col ${isToday ? "is-today" : ""}`}>
                    <div className="week-col-header">
                      <span className="week-dow">
                        {day.toLocaleDateString([], { weekday: "short" })}
                      </span>
                      <span className={`week-dom ${isToday ? "today-circle" : ""}`}>
                        {day.getDate()}
                      </span>
                    </div>
                    <div className="week-col-body">
                      {dayEvents.map((ev) => {
                        const isSelected = ev.id === selectedEventId;
                        const tone =
                          ev.syncStatus === "synced"
                            ? "sync"
                            : ev.syncStatus === "pending"
                              ? "pending"
                              : ev.syncStatus === "cancelled"
                                ? "cancel"
                                : "skip";
                        const statusLabel =
                          ev.syncStatus === "synced"
                            ? "Synced"
                            : ev.syncStatus === "pending"
                              ? "Pending"
                              : ev.syncStatus === "cancelled"
                                ? "Syncs as Canceled"
                                : "Skipped";
                        const primaryContact = ev.externalAttendees?.[0];
                        const contactLine =
                          ev.syncStatus === "skipped"
                            ? ev.syncReason
                            : ev.syncStatus === "cancelled"
                              ? "Updates HubSpot to Canceled"
                              : primaryContact
                                ? `${primaryContact.name || primaryContact.email}${ev.isRecurring ? " · Recurring" : ""}`
                                : ev.calendarName;
                        const timeLabel = ev.isAllDay
                          ? "All day"
                          : parseEventDate(ev.start.dateTime).toLocaleTimeString([], {
                              hour: "numeric",
                              minute: "2-digit",
                            });

                        return (
                          <button
                            key={ev.id}
                            type="button"
                            className={`event-card tone-${tone} ${isSelected ? "selected" : ""} ${
                              ev.isCancelled ? "is-cancelled" : ""
                            }`}
                            onClick={() => {
                              setUserClosedInspector(false);
                              setSelectedEventId(ev.id);
                            }}
                          >
                            <span className="event-card-time">{timeLabel}</span>
                            <strong className="event-card-title">{ev.subject}</strong>
                            <span className="event-card-contact" title={contactLine}>
                              {contactLine}
                            </span>
                            <span className={`event-card-status tone-${tone}`}>
                              <i className={`event-status-dot tone-${tone}`} />
                              {statusLabel}
                            </span>
                          </button>
                        );
                      })}
                      <div className="cal-preview-end">
                        {dayEvents.length === 0 ? "No events this day" : "No more events this day"}
                      </div>
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        )}

        {/* MONTH VIEW */}
        {viewMode === "month" && (
          <div className="month-grid">
            {["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"].map((dow) => (
              <div key={dow} className="month-dow">
                {dow}
              </div>
            ))}
            {monthDays.map((day) => {
              const key = dayKey(day);
              const isToday = key === todayKey;
              const isOtherMonth = day.getMonth() !== anchorDate.getMonth();
              const dayEvents = eventsByDay.get(key) || [];
              return (
                <div
                  key={key}
                  className={`month-cell ${isOtherMonth ? "other-month" : ""} ${
                    isToday ? "is-today" : ""
                  }`}
                >
                  <div className="month-cell-date">
                    <span className={isToday ? "today-circle" : ""}>{day.getDate()}</span>
                  </div>
                  <div className="month-cell-events">
                    {dayEvents.map((ev) => {
                      const color = calColorMap.get(ev.calendarId) || "#0284c7";
                      return (
                        <button
                          key={ev.id}
                          type="button"
                          className={`month-event-pill ${
                            ev.id === selectedEventId ? "selected" : ""
                          } ${ev.isCancelled ? "is-cancelled" : ""}`}
                          style={{ borderLeftColor: color }}
                          onClick={() => setSelectedEventId(ev.id)}
                        >
                          <span className={`sync-dot sync-dot-${ev.syncStatus}`} />
                          <span className="month-event-text">{ev.subject}</span>
                        </button>
                      );
                    })}
                  </div>
                </div>
              );
            })}
          </div>
        )}

        {/* AGENDA VIEW */}
        {viewMode === "agenda" && (
          <div className="agenda-list">
            {filteredEvents.length === 0 ? (
              <div className="empty-state">No events match the current calendar/status filters.</div>
            ) : (
              filteredEvents.map((ev) => {
                const color = calColorMap.get(ev.calendarId) || "#0284c7";
                const dt = parseEventDate(ev.start.dateTime);
                return (
                  <button
                    key={ev.id}
                    type="button"
                    className={`agenda-row ${ev.id === selectedEventId ? "selected" : ""}`}
                    onClick={() => setSelectedEventId(ev.id)}
                  >
                    <div className="agenda-date">
                      <strong>
                        {dt.toLocaleDateString([], { weekday: "short", month: "short", day: "numeric" })}
                      </strong>
                      <span>{formatTimeRange(ev.start.dateTime, ev.end.dateTime)}</span>
                    </div>
                    <div className="agenda-body" style={{ borderLeftColor: color }}>
                      <div className="agenda-title-line">
                        <strong>{ev.subject}</strong>
                        {ev.isRecurring && <span className="badge badge-blue">Recurring</span>}
                      </div>
                      <div className="agenda-sub">
                        {ev.calendarName}
                        {ev.externalAttendees.length > 0 &&
                          ` • ${ev.externalAttendees.map((a) => a.email).join(", ")}`}
                      </div>
                    </div>
                    <div className="agenda-status">{statusBadge(ev.syncStatus)}</div>
                  </button>
                );
              })
            )}
          </div>
        )}
      </div>

      {/* EVENT INSPECTOR SIDE PANEL */}
      <aside className="card cal-inspector">
        {!selectedEvent ? (
          <div className="sync-summary-panel">
            <h3 className="sync-summary-title">Next Sync Summary</h3>
            <p className="sync-summary-sub">
              Overview of the {counts.total} meeting{counts.total === 1 ? "" : "s"} in your current calendar view.
            </p>
            <div className="ms-scope-list">
              <div className="ms-scope-row">
                <span>Will sync (pending)</span>
                <strong>{counts.pending}</strong>
              </div>
              <div className="ms-scope-row">
                <span>Already synced</span>
                <strong>{counts.synced}</strong>
              </div>
              <div className="ms-scope-row">
                <span>Will mark Canceled</span>
                <strong>{counts.cancelled}</strong>
              </div>
              <div className="ms-scope-row">
                <span>Will skip</span>
                <strong>{counts.skipped}</strong>
              </div>
            </div>
            {events.filter((e) => e.syncStatus === "skipped").length > 0 && (
              <div className="sync-summary-skips">
                <div className="meta-label" style={{ fontSize: 12, marginBottom: 6 }}>
                  Skipped meetings &amp; reasons
                </div>
                {events
                  .filter((e) => e.syncStatus === "skipped")
                  .slice(0, 4)
                  .map((ev) => (
                    <div key={ev.id} className="sync-summary-skip-item">
                      <strong>{ev.subject}</strong>
                      <span>{ev.syncReason}</span>
                    </div>
                  ))}
              </div>
            )}
            <div className="inline-actions" style={{ marginTop: 14 }}>
              <button
                type="button"
                className="btn btn-sm"
                onClick={() => onRunSync(true)}
                disabled={busy !== null}
              >
                Preview Dry Run
              </button>
              {hubspotConnected && (
                <button
                  type="button"
                  className="btn btn-primary btn-sm"
                  onClick={onRequestLiveSync}
                  disabled={busy !== null}
                >
                  Sync Now
                </button>
              )}
            </div>
          </div>
        ) : (
          <div>
            <div className="card-header" style={{ marginBottom: 10 }}>
              <div>
                <div style={{ display: "flex", gap: 6, flexWrap: "wrap", marginBottom: 6 }}>
                  {statusBadge(selectedEvent.syncStatus)}
                  {selectedEvent.isRecurring && (
                    <span className="badge badge-blue">
                      <Repeat size={11} /> Recurring
                    </span>
                  )}
                </div>
                <h3 style={{ margin: 0, fontSize: 16 }}>{selectedEvent.subject}</h3>
              </div>
              <button
                className="btn btn-sm"
                onClick={() => {
                  setUserClosedInspector(true);
                  setSelectedEventId(null);
                }}
                aria-label="Show next sync summary"
                title="Show next sync summary"
              >
                <X size={14} />
              </button>
            </div>

            {/* HubSpot Sync Box */}
            <div className={`sync-status-box sync-box-${selectedEvent.syncStatus}`}>
              <div style={{ fontWeight: 700, fontSize: 12.5, marginBottom: 4 }}>
                HubSpot CRM Sync Status
              </div>
              <div style={{ fontSize: 12.5 }}>{selectedEvent.syncReason}</div>
              <div className="inline-actions" style={{ marginTop: 10 }}>
                {selectedEvent.syncStatus === "pending" && hubspotConnected && (
                  <button
                    className="btn btn-primary btn-sm"
                    onClick={onRequestLiveSync}
                    disabled={busy !== null}
                  >
                    <Play size={12} /> {busy === "sync" ? "Syncing..." : "Sync Now to HubSpot"}
                  </button>
                )}
                {selectedEvent.hubspotMeetingId && hubspotPortalId && (
                  <a
                    className="btn btn-sm"
                    href={`https://${hubspotUiDomain || "app.hubspot.com"}/contacts/${hubspotPortalId}/objects/0-1/views/all/list`}
                    target="_blank"
                    rel="noreferrer"
                  >
                    <ExternalLink size={12} /> Open in HubSpot CRM
                  </a>
                )}
              </div>
            </div>

            <div className="meta-list" style={{ marginTop: 14 }}>
              <div className="meta-row">
                <span className="meta-label">
                  <Clock size={12} style={{ verticalAlign: "-1px", marginRight: 4 }} />
                  When
                </span>
                <span className="meta-value">
                  {parseEventDate(selectedEvent.start.dateTime).toLocaleDateString([], {
                    weekday: "short",
                    month: "short",
                    day: "numeric",
                  })}
                  <br />
                  {formatTimeRange(selectedEvent.start.dateTime, selectedEvent.end.dateTime)}
                </span>
              </div>
              <div className="meta-row">
                <span className="meta-label">Calendar</span>
                <span className="meta-value">{selectedEvent.calendarName}</span>
              </div>
              {selectedEvent.categories && selectedEvent.categories.length > 0 && (
                <div className="meta-row">
                  <span className="meta-label">
                    <Tag size={12} style={{ verticalAlign: "-1px", marginRight: 4 }} />
                    Categories
                  </span>
                  <span className="meta-value">{selectedEvent.categories.join(", ")}</span>
                </div>
              )}
            </div>

            {selectedEvent.onlineMeetingUrl && (
              <a
                className="btn btn-dark btn-sm"
                style={{ width: "100%", justifyContent: "center", marginBottom: 14 }}
                href={selectedEvent.onlineMeetingUrl}
                target="_blank"
                rel="noreferrer"
              >
                <Video size={14} /> Join Microsoft Teams Meeting
              </a>
            )}

            <div style={{ marginBottom: 14 }}>
              <div className="meta-label" style={{ fontSize: 12, marginBottom: 6 }}>
                <Users size={12} style={{ verticalAlign: "-1px", marginRight: 4 }} />
                Attendees ({selectedEvent.attendees?.length || 0})
              </div>
              {selectedEvent.attendees && selectedEvent.attendees.length > 0 ? (
                <div style={{ display: "grid", gap: 6 }}>
                  {selectedEvent.attendees.map((att, idx) => {
                    const email = att.emailAddress?.address || "";
                    const isExternal = selectedEvent.externalAttendees.some(
                      (e) => e.email === email.toLowerCase()
                    );
                    return (
                      <div key={idx} className="attendee-row">
                        <div>
                          <div style={{ fontWeight: 600, fontSize: 12.5 }}>
                            {att.emailAddress?.name || email}
                          </div>
                          <div style={{ fontSize: 11.5, color: "#64748b" }}>{email}</div>
                        </div>
                        <span className={`badge ${isExternal ? "badge-green" : "badge-gray"}`}>
                          {isExternal ? "CRM Contact" : "Internal"}
                        </span>
                      </div>
                    );
                  })}
                </div>
              ) : (
                <div style={{ fontSize: 12.5, color: "#64748b" }}>No attendees listed.</div>
              )}
            </div>

            {selectedEvent.bodyPreview && (
              <div>
                <div className="meta-label" style={{ fontSize: 12, marginBottom: 4 }}>
                  Notes / Description
                </div>
                <div className="event-notes-box">{selectedEvent.bodyPreview}</div>
              </div>
            )}

            {selectedEvent.syncedAt && (
              <div
                style={{
                  marginTop: 12,
                  fontSize: 11.5,
                  color: "#64748b",
                  display: "flex",
                  alignItems: "center",
                  gap: 5,
                }}
              >
                <CheckCircle2 size={12} color="#16a34a" />
                Last synced {new Date(selectedEvent.syncedAt).toLocaleString()}
              </div>
            )}
          </div>
        )}
      </aside>
    </div>
  );
}
