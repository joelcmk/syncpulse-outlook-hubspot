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

interface CalendarViewProps {
  hubspotConnected: boolean;
  hubspotPortalId?: number;
  hubspotUiDomain?: string;
  microsoftConnected: boolean;
  microsoftOAuthConfigured: boolean;
  syncVersion: number;
  busy: string | null;
  onRunSync: (dryRun: boolean) => Promise<void>;
  onEnableDemo: () => Promise<void>;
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
  microsoftOAuthConfigured,
  syncVersion,
  busy,
  onRunSync,
  onEnableDemo,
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

  const counts = useMemo(() => {
    return {
      total: events.length,
      synced: events.filter((e) => e.syncStatus === "synced").length,
      pending: events.filter((e) => e.syncStatus === "pending").length,
      skipped: events.filter((e) => e.syncStatus === "skipped" || e.syncStatus === "cancelled").length,
    };
  }, [events]);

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
    return (
      <section className="card cal-empty-wrap">
        {/* Faded calendar skeleton preview behind the empty state */}
        <div className="cal-skeleton-bg" aria-hidden="true">
          {["MON", "TUE", "WED", "THU", "FRI"].map((day, idx) => (
            <div key={day} className="cal-skeleton-col">
              <div className="cal-skeleton-day">{day}</div>
              <div className="cal-skeleton-event" style={{ marginTop: idx % 2 === 0 ? 12 : 44 }} />
              {idx % 2 === 1 && <div className="cal-skeleton-event short" />}
            </div>
          ))}
        </div>

        <div className="cal-empty-foreground">
          <CalendarIcon size={28} color="#475569" style={{ marginBottom: 8 }} />
          <div style={{ fontSize: 15.5, fontWeight: 700, color: "#0f172a", marginBottom: 4 }}>
            Your synced Outlook calendar will appear here
          </div>
          <p style={{ maxWidth: 420, margin: "0 auto 14px", fontSize: 13.5, color: "#475569" }}>
            See your Primary &amp; Shared calendars alongside real-time HubSpot sync status for every
            meeting.
          </p>
          <div style={{ display: "flex", gap: 10, justifyContent: "center", flexWrap: "wrap" }}>
            {microsoftOAuthConfigured && (
              <a className="btn btn-primary" href="/api/auth/microsoft/start">
                <Link2 size={15} /> Connect Outlook
              </a>
            )}
            <button
              className="btn"
              onClick={onEnableDemo}
              disabled={busy !== null}
            >
              Preview with sample events
            </button>
          </div>
        </div>
      </section>
    );
  }

  return (
    <div className="cal-layout">
      <div className="card cal-main">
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

        {/* Filter Bar: Calendars + HubSpot Sync Status */}
        <div className="cal-filters">
          <div className="cal-legend">
            {calendars.map((cal) => {
              const color = calColorMap.get(cal.id) || "#0284c7";
              const hidden = hiddenCalIds.includes(cal.id);
              return (
                <button
                  key={cal.id}
                  type="button"
                  className={`cal-filter-pill ${hidden ? "muted" : ""}`}
                  onClick={() => toggleCalendarVisibility(cal.id)}
                >
                  <span className="cal-dot" style={{ background: hidden ? "#cbd5e1" : color }} />
                  {cal.name}
                </button>
              );
            })}
          </div>

          <div className="cal-status-pills">
            <button
              className={`cal-filter-pill ${statusFilter === "all" ? "selected" : ""}`}
              onClick={() => setStatusFilter("all")}
            >
              All ({counts.total})
            </button>
            <button
              className={`cal-filter-pill ${statusFilter === "synced" ? "selected" : ""}`}
              onClick={() => setStatusFilter("synced")}
            >
              <span className="cal-dot" style={{ background: "#16a34a" }} />
              Synced ({counts.synced})
            </button>
            <button
              className={`cal-filter-pill ${statusFilter === "pending" ? "selected" : ""}`}
              onClick={() => setStatusFilter("pending")}
            >
              <span className="cal-dot" style={{ background: "#2563eb" }} />
              Pending ({counts.pending})
            </button>
            <button
              className={`cal-filter-pill ${statusFilter === "skipped" ? "selected" : ""}`}
              onClick={() => setStatusFilter("skipped")}
            >
              <span className="cal-dot" style={{ background: "#94a3b8" }} />
              Skipped ({counts.skipped})
            </button>
          </div>
        </div>

        {error && <div className="banner banner-error">{error}</div>}

        {/* WEEK VIEW */}
        {viewMode === "week" && (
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
                    {dayEvents.length === 0 ? (
                      <div className="week-empty">No meetings</div>
                    ) : (
                      dayEvents.map((ev) => {
                        const color = calColorMap.get(ev.calendarId) || "#0284c7";
                        const isSelected = ev.id === selectedEventId;
                        return (
                          <button
                            key={ev.id}
                            type="button"
                            className={`event-card ${isSelected ? "selected" : ""} ${
                              ev.isCancelled ? "is-cancelled" : ""
                            }`}
                            style={{ borderLeftColor: color }}
                            onClick={() => setSelectedEventId(ev.id)}
                          >
                            <div className="event-card-top">
                              <span className="event-time">
                                {parseEventDate(ev.start.dateTime).toLocaleTimeString([], {
                                  hour: "numeric",
                                  minute: "2-digit",
                                })}
                              </span>
                              <span
                                className={`sync-dot sync-dot-${ev.syncStatus}`}
                                title={ev.syncReason}
                              />
                            </div>
                            <div className="event-title">{ev.subject}</div>
                            <div className="event-meta-icons">
                              {ev.isRecurring && (
                                <span title="Recurring meeting">
                                  <Repeat size={11} />
                                </span>
                              )}
                              {ev.onlineMeetingUrl && (
                                <span title="Teams meeting link">
                                  <Video size={11} />
                                </span>
                              )}
                              <span className="event-sync-label">
                                {ev.syncStatus === "synced"
                                  ? "HubSpot ✓"
                                  : ev.syncStatus === "pending"
                                  ? "Pending"
                                  : "Skipped"}
                              </span>
                            </div>
                          </button>
                        );
                      })
                    )}
                  </div>
                </div>
              );
            })}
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
          <div className="empty-state" style={{ padding: "48px 16px" }}>
            <CalendarIcon size={28} color="#94a3b8" style={{ marginBottom: 8 }} />
            <div style={{ fontWeight: 600, color: "#0f172a", marginBottom: 4 }}>
              Select any meeting
            </div>
            Click an event on the calendar to inspect its HubSpot CRM sync status, attendees, and
            Teams link.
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
                onClick={() => setSelectedEventId(null)}
                aria-label="Close inspector"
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
                    onClick={() => onRunSync(false)}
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
