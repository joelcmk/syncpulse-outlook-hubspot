import React, { useEffect, useState } from "react";
import {
  Activity,
  AlertTriangle,
  BookOpen,
  Calendar,
  CheckCircle2,
  ChevronDown,
  Clock,
  Eye,
  KeyRound,
  Link2,
  LogOut,
  Play,
  RefreshCw,
  ShieldCheck,
  SlidersHorizontal,
  Trash2,
  Unplug,
  XCircle,
} from "lucide-react";
import BetaGuidePage from "./BetaGuidePage";
import CalendarView, { CalendarViewCounts } from "./CalendarView";
import LandingPage from "./LandingPage";
import PulseLogo from "./PulseLogo";

interface OutlookCalendarInfo {
  id: string;
  name: string;
  isDefaultCalendar?: boolean;
  ownerEmail?: string;
}

interface SyncAuditEntry {
  id: string;
  timestamp: string;
  action: "created" | "updated" | "cancelled" | "skipped" | "error" | "dry_run";
  subject: string;
  startTime?: string;
  calendarName: string;
  isRecurring: boolean;
  matchedContacts: string[];
  hubspotMeetingId?: string;
  reason: string;
}

interface HealthAlert {
  id: string;
  timestamp: string;
  provider: "hubspot" | "microsoft";
  severity: "warning" | "error";
  message: string;
  resolved: boolean;
}

interface SyncRules {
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

interface AutoSyncStatus {
  enabled: boolean;
  intervalMinutes: number;
  running: boolean;
  nextRunAt: string | null;
  lastRunAt: string | null;
  lastError: string | null;
}

interface PublicState {
  hubspot: {
    connected: boolean;
    mode: "private_app" | "oauth";
    portalId?: number;
    uiDomain?: string;
    accountType?: string;
    timeZone?: string;
    lastCheckedAt?: string;
    lastError?: string | null;
  } | null;
  microsoft: {
    connected: boolean;
    mode: "oauth" | "demo";
    userEmail?: string;
    displayName?: string;
    calendars: OutlookCalendarInfo[];
    lastCheckedAt?: string;
    lastError?: string | null;
  } | null;
  rules: SyncRules;
  syncedCount: number;
  auditLog: SyncAuditEntry[];
  alerts: HealthAlert[];
  lastSyncAt: string | null;
  oauthConfigured: {
    hubspot: boolean;
    microsoft: boolean;
  };
  isProduction?: boolean;
  autoSync?: AutoSyncStatus;
}

interface UnauthMeta {
  oauthConfigured: { hubspot: boolean; microsoft: boolean };
  isProduction: boolean;
}

function formatTime(iso?: string | null) {
  if (!iso) return "Never";
  try {
    return new Date(iso).toLocaleString();
  } catch {
    return iso;
  }
}

function formatRelativeTime(iso?: string | null): string {
  if (!iso) return "Never";
  const ms = Date.parse(iso);
  if (Number.isNaN(ms)) return iso;
  const diffSec = Math.max(0, Math.floor((Date.now() - ms) / 1000));
  if (diffSec < 60) return "Just now";
  const diffMin = Math.floor(diffSec / 60);
  if (diffMin < 60) return `${diffMin}m ago`;
  const diffHr = Math.floor(diffMin / 60);
  if (diffHr < 24) return `${diffHr} ${diffHr === 1 ? "hour" : "hours"} ago`;
  const diffDays = Math.floor(diffHr / 24);
  return `${diffDays} ${diffDays === 1 ? "day" : "days"} ago`;
}

function formatSyncTimestamp(iso?: string | null): string {
  if (!iso) return "Never";
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return iso;
  const now = new Date();
  const timeStr = d.toLocaleTimeString([], { hour: "numeric", minute: "2-digit" });
  const startOfToday = new Date(now.getFullYear(), now.getMonth(), now.getDate()).getTime();
  const startOfTarget = new Date(d.getFullYear(), d.getMonth(), d.getDate()).getTime();
  const diffDays = Math.round((startOfToday - startOfTarget) / 86_400_000);
  if (diffDays === 0) return `Today at ${timeStr}`;
  if (diffDays === 1) return `Yesterday at ${timeStr}`;
  const dateStr = d.toLocaleDateString([], { month: "short", day: "numeric" });
  return `${dateStr} at ${timeStr}`;
}

export default function App() {
  const [state, setState] = useState<PublicState | null>(null);
  const [unauthMeta, setUnauthMeta] = useState<UnauthMeta | null>(null);
  const [hsToken, setHsToken] = useState("");
  const [domainsInput, setDomainsInput] = useState("");
  const [alertEmail, setAlertEmail] = useState("");
  const [busy, setBusy] = useState<string | null>(null);
  const [banner, setBanner] = useState<{ type: "error" | "success" | "info"; text: string } | null>(null);
  const [actionFilter, setActionFilter] = useState<string>("all");
  const [activeTab, setActiveTab] = useState<"calendar" | "dashboard">("calendar");
  const [syncVersion, setSyncVersion] = useState(0);
  const [avatarOpen, setAvatarOpen] = useState(false);
  const [calendarCounts, setCalendarCounts] = useState<CalendarViewCounts>({
    total: 0,
    synced: 0,
    pending: 0,
    skipped: 0,
    cancelled: 0,
  });
  const [syncConfirmOpen, setSyncConfirmOpen] = useState(false);
  const [lastDryRunAt, setLastDryRunAt] = useState<string | null>(null);
  const [pathname, setPathname] = useState(() => window.location.pathname);

  useEffect(() => {
    const onPopState = () => setPathname(window.location.pathname);
    window.addEventListener("popstate", onPopState);
    return () => window.removeEventListener("popstate", onPopState);
  }, []);

  function navigateTo(path: string) {
    if (window.location.pathname !== path) {
      window.history.pushState({}, "", path);
      setPathname(path);
    }
    window.scrollTo({ top: 0, behavior: "smooth" });
  }

  function jumpToConnection(provider: "hubspot" | "microsoft") {
    setActiveTab("dashboard");
    window.setTimeout(() => {
      document.getElementById(`connection-${provider}`)?.scrollIntoView({
        behavior: "smooth",
        block: "center",
      });
    }, 60);
  }

  async function fetchStatus() {
    try {
      const resp = await fetch("/api/status");
      if (resp.status === 401) {
        const meta = await resp.json();
        setState(null);
        setUnauthMeta({
          oauthConfigured: meta.oauthConfigured || { hubspot: false, microsoft: false },
          isProduction: Boolean(meta.isProduction),
        });
        return;
      }
      const data = (await resp.json()) as PublicState;
      setUnauthMeta(null);
      setState(data);
      setDomainsInput(data.rules.excludedDomains.join(", "));
      setAlertEmail(data.rules.alertEmail || "");
    } catch (err: any) {
      setBanner({ type: "error", text: `Could not reach backend API: ${err.message}` });
    }
  }

  async function signOut() {
    await fetch("/api/auth/logout", { method: "POST" });
    setState(null);
    await fetchStatus();
  }

  useEffect(() => {
    fetchStatus();
    const params = new URLSearchParams(window.location.search);
    if (params.get("connected")) {
      setBanner({ type: "success", text: `Successfully connected ${params.get("connected")}!` });
      window.history.replaceState({}, "", "/");
    } else if (params.get("error")) {
      setBanner({ type: "error", text: params.get("error")! });
      window.history.replaceState({}, "", "/");
    }
  }, []);

  // Poll /api/status while Auto-Sync is enabled so background runs refresh the UI automatically
  useEffect(() => {
    if (!state?.rules.autoSyncEnabled) return;
    const id = window.setInterval(async () => {
      try {
        const resp = await fetch("/api/status");
        if (!resp.ok) return;
        const data = (await resp.json()) as PublicState;
        setState((prev) => {
          if (prev && prev.lastSyncAt !== data.lastSyncAt) {
            setSyncVersion((v) => v + 1);
          }
          return data;
        });
      } catch {
        // ignore transient poll errors
      }
    }, 15000);
    return () => window.clearInterval(id);
  }, [state?.rules.autoSyncEnabled]);

  async function connectHubSpotToken(e: React.FormEvent) {
    e.preventDefault();
    if (!hsToken.trim()) return;
    setBusy("hs-connect");
    setBanner(null);
    try {
      const resp = await fetch("/api/auth/hubspot/token", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ accessToken: hsToken.trim() }),
      });
      const data = await resp.json();
      if (!resp.ok) throw new Error(data.error || "Failed to connect HubSpot");
      setState(data);
      setHsToken("");
      setBanner({
        type: "success",
        text: `Connected to HubSpot Portal ${data.hubspot?.portalId} (${data.hubspot?.accountType}).`,
      });
    } catch (err: any) {
      setBanner({ type: "error", text: err.message });
    } finally {
      setBusy(null);
    }
  }

  async function verifyHubSpot() {
    setBusy("hs-verify");
    setBanner(null);
    try {
      const resp = await fetch("/api/auth/hubspot/verify", { method: "POST" });
      const data = await resp.json();
      if (!resp.ok) {
        if (data.state) setState(data.state);
        throw new Error(data.error || "Verification failed");
      }
      setState(data);
      setBanner({ type: "success", text: "HubSpot connection is healthy and active." });
    } catch (err: any) {
      setBanner({ type: "error", text: err.message });
    } finally {
      setBusy(null);
    }
  }

  async function disconnectProvider(provider: "hubspot" | "microsoft") {
    setBusy(`${provider}-disconnect`);
    try {
      const resp = await fetch(`/api/auth/${provider}/disconnect`, { method: "POST" });
      const data = await resp.json();
      setState(data);
      setBanner({ type: "info", text: `Disconnected ${provider}.` });
    } finally {
      setBusy(null);
    }
  }

  async function enableDemoOutlook() {
    setBusy("ms-demo");
    setBanner(null);
    try {
      const resp = await fetch("/api/auth/microsoft/demo", { method: "POST" });
      const data = await resp.json();
      setState(data);
      setBanner({
        type: "info",
        text: "Sample Outlook Mode enabled with 5 realistic test events (recurring series, shared calendar, cancelled event, and internal meeting).",
      });
    } finally {
      setBusy(null);
    }
  }

  async function updateRules(patch: Partial<SyncRules>) {
    if (!state) return;
    const next = { ...state.rules, ...patch };
    setState({ ...state, rules: next });
    try {
      const resp = await fetch("/api/rules", {
        method: "PUT",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(next),
      });
      const data = await resp.json();
      setState(data);
      setSyncVersion((v) => v + 1);
    } catch (err: any) {
      setBanner({ type: "error", text: `Failed saving rules: ${err.message}` });
    }
  }

  function toggleCalendar(calId: string) {
    if (!state) return;
    const current = state.rules.selectedCalendarIds;
    const next = current.includes(calId)
      ? current.filter((id) => id !== calId)
      : [...current, calId];
    updateRules({ selectedCalendarIds: next });
  }

  async function runSync(dryRun: boolean) {
    setBusy(dryRun ? "dry-run" : "sync");
    setBanner(null);
    try {
      const resp = await fetch("/api/sync/run", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ dryRun }),
      });
      const data = await resp.json();
      if (data.state) setState(data.state);
      setSyncVersion((v) => v + 1);
      if (!resp.ok) throw new Error(data.error || "Sync failed");
      if (dryRun) {
        setLastDryRunAt(new Date().toISOString());
      } else {
        setLastDryRunAt(null);
        setSyncConfirmOpen(false);
      }
      const s = data.summary;
      setBanner({
        type: s.errors > 0 ? "error" : "success",
        text: dryRun
          ? `Dry-Run Preview: Scanned ${s.totalScanned} Outlook events — would create ${s.created}, update ${s.updated}, cancel ${s.cancelled}, skip ${s.skipped}.`
          : `Sync Complete: Scanned ${s.totalScanned} events — created ${s.created}, updated ${s.updated}, cancelled ${s.cancelled}, skipped ${s.skipped}, errors ${s.errors}.`,
      });
    } catch (err: any) {
      setBanner({ type: "error", text: err.message });
    } finally {
      setBusy(null);
    }
  }

  async function clearAuditLog() {
    const resp = await fetch("/api/sync/clear-log", { method: "POST" });
    setState(await resp.json());
  }

  const isGuideRoute = pathname === "/guide" || pathname === "/beta-guide";

  if (isGuideRoute) {
    return (
      <BetaGuidePage
        isConnected={Boolean(state?.hubspot?.connected)}
        onNavigateHome={() => navigateTo("/")}
      />
    );
  }

  if (!state && unauthMeta) {
    return (
      <LandingPage
        oauthConfigured={unauthMeta.oauthConfigured}
        isProduction={unauthMeta.isProduction}
        banner={banner}
        onDismissBanner={() => setBanner(null)}
        hsToken={hsToken}
        onHsTokenChange={setHsToken}
        onConnectToken={connectHubSpotToken}
        busy={busy}
        onOpenGuide={() => navigateTo("/guide")}
      />
    );
  }

  if (!state) {
    return (
      <div className="page">
        <div className="empty-state">Loading SyncPulse dashboard...</div>
      </div>
    );
  }

  const activeAlerts = state.alerts.filter((a) => !a.resolved);
  const filteredLog =
    actionFilter === "all"
      ? state.auditLog
      : state.auditLog.filter((entry) => entry.action === actionFilter);

  const actionBadge = (action: SyncAuditEntry["action"]) => {
    switch (action) {
      case "created":
        return <span className="badge badge-green">Created</span>;
      case "updated":
        return <span className="badge badge-blue">Updated</span>;
      case "cancelled":
        return <span className="badge badge-amber">Cancelled</span>;
      case "dry_run":
        return <span className="badge badge-blue">Preview</span>;
      case "error":
        return <span className="badge badge-red">Error</span>;
      default:
        return <span className="badge badge-gray">Skipped</span>;
    }
  };

  return (
    <div className="page">
      {/* Top Bar */}
      <header className="topbar">
        <div className="brand">
          <div className="brand-icon">
            <PulseLogo size={32} />
          </div>
          <div>
            <h1>SyncPulse for Outlook + HubSpot</h1>
            <p>Keep Outlook and HubSpot calendars in sync.</p>
          </div>
        </div>
        <div className="top-actions">
          <div className="top-sync-group">
            <div className="top-sync-buttons">
              <button
                className="btn"
                onClick={() => runSync(true)}
                disabled={busy !== null || !state.microsoft?.connected}
                title={!state.microsoft?.connected ? "Connect Outlook to preview." : "Preview what will sync without modifying HubSpot"}
              >
                <Eye size={15} />
                {busy === "dry-run" ? "Previewing..." : "Preview Sync (Dry Run)"}
              </button>
              {state.microsoft?.connected && (
                <button
                  className="btn btn-primary"
                  onClick={() => setSyncConfirmOpen(true)}
                  disabled={busy !== null || !state.hubspot?.connected}
                  title={
                    !state.hubspot?.connected
                      ? "Connect HubSpot first"
                      : "Sync Outlook meetings to HubSpot now"
                  }
                >
                  <Play size={15} />
                  {busy === "sync" ? "Syncing..." : "Sync Now to HubSpot"}
                </button>
              )}
            </div>
            {!state.microsoft?.connected && (
              <span className="top-sync-hint">Connect Outlook to preview.</span>
            )}
          </div>

          <div className="avatar-menu-wrap">
            <button
              type="button"
              className="avatar-btn"
              onClick={() => setAvatarOpen((v) => !v)}
              aria-expanded={avatarOpen}
              aria-label="Account menu"
              title="Account & Sign Out"
            >
              <span className="avatar-circle">
                {(state.microsoft?.userEmail?.[0] || "H").toUpperCase()}
              </span>
              <span className="avatar-workspace">
                {state.hubspot?.accountType === "DEVELOPER_TEST" ? "HubSpot Sandbox" : "HubSpot CRM"}
              </span>
              <ChevronDown size={14} className="avatar-chevron" />
            </button>
            {avatarOpen && (
              <div className="avatar-dropdown">
                <div className="avatar-dropdown-meta">
                  <strong>{state.microsoft?.userEmail || "HubSpot Account"}</strong>
                  <span>
                    {state.hubspot?.accountType === "DEVELOPER_TEST"
                      ? "HubSpot Developer Sandbox"
                      : "HubSpot CRM"}
                  </span>
                </div>
                <button
                  type="button"
                  className="avatar-dropdown-item"
                  onClick={() => {
                    setAvatarOpen(false);
                    navigateTo("/guide");
                  }}
                >
                  <BookOpen size={14} /> Beta Quick-Start Guide
                </button>
                <button
                  type="button"
                  className="avatar-dropdown-item"
                  onClick={() => {
                    setAvatarOpen(false);
                    signOut();
                  }}
                >
                  <LogOut size={14} /> Sign Out
                </button>
              </div>
            )}
          </div>
        </div>
      </header>

      {/* Compact 2-step setup strip when Outlook is not yet connected */}
      {!state.microsoft?.connected && (
        <div className="setup-progress-bar" role="region" aria-label="Setup progress">
          <div className="setup-steps">
            <span className="setup-step is-done">
              <CheckCircle2 size={15} />
              <span>1. HubSpot connected</span>
            </span>
            <span className="setup-divider" aria-hidden="true" />
            <span className="setup-step is-current">
              <span className="setup-step-num">2</span>
              <span>Connect Outlook (read-only) to load calendars</span>
            </span>
          </div>
          <div className="setup-actions">
            <a
              className="setup-jump-link"
              href="#outlook-connect-card"
              onClick={(e) => {
                e.preventDefault();
                if (activeTab !== "calendar") setActiveTab("calendar");
                window.setTimeout(() => {
                  document.getElementById("outlook-connect-card")?.scrollIntoView({
                    behavior: "smooth",
                    block: "center",
                  });
                }, 40);
              }}
            >
              Go to Outlook setup →
            </a>
          </div>
        </div>
      )}

      {/* Banners & Active Health Alerts */}
      {banner && (
        <div className={`banner banner-${banner.type}`}>
          <span>{banner.text}</span>
          <button className="btn btn-sm" onClick={() => setBanner(null)}>
            Dismiss
          </button>
        </div>
      )}

      {activeAlerts.map((alert) => (
        <div key={alert.id} className="banner banner-error">
          <span style={{ display: "flex", alignItems: "center", gap: 8 }}>
            <AlertTriangle size={16} />
            <strong>[{alert.provider.toUpperCase()} ALERT]</strong> {alert.message}
          </span>
          <span style={{ fontSize: 12 }}>{formatTime(alert.timestamp)}</span>
        </div>
      ))}

      {/* Navigation Tabs */}
      <nav className="nav-tabs" aria-label="Workspace views">
        <button
          type="button"
          className={`nav-tab ${activeTab === "calendar" ? "active" : ""}`}
          onClick={() => setActiveTab("calendar")}
        >
          <Calendar size={15} /> Calendar View
        </button>
        <button
          type="button"
          className={`nav-tab ${activeTab === "dashboard" ? "active" : ""}`}
          onClick={() => setActiveTab("dashboard")}
        >
          <SlidersHorizontal size={15} /> Health &amp; Logs
        </button>
      </nav>

      {/* Quick Health Stats */}
      <div className="stats-strip">
        <button
          type="button"
          className="stat-box stat-box-clickable"
          onClick={() => jumpToConnection("hubspot")}
          title="View HubSpot connection in Health & Logs"
        >
          <div className="stat-label">HubSpot Status</div>
          <div className="stat-status-row">
            <span className={`stat-dot ${state.hubspot?.connected ? "dot-green" : "dot-red"}`} />
            <span className="stat-num-sm">
              {state.hubspot?.connected ? "Connected" : "Not connected"}
            </span>
          </div>
          <div className="stat-sub">
            {state.hubspot?.connected
              ? `${state.hubspot.accountType === "DEVELOPER_TEST" ? "HubSpot Sandbox" : "HubSpot CRM"} · Checked ${formatRelativeTime(state.hubspot.lastCheckedAt)}`
              : "Click to reconnect in Health & Logs"}
          </div>
        </button>

        <button
          type="button"
          className="stat-box stat-box-clickable"
          onClick={() => jumpToConnection("microsoft")}
          title="View Outlook connection in Health & Logs"
        >
          <div className="stat-label">Outlook Status</div>
          <div className="stat-status-row">
            <span className={`stat-dot ${state.microsoft?.connected ? "dot-green" : "dot-red"}`} />
            <span className="stat-num-sm">
              {state.microsoft?.connected ? "Connected" : "Not connected"}
            </span>
          </div>
          <div className="stat-sub">
            {state.microsoft?.connected
              ? state.microsoft.userEmail || "Manage calendars in Health & Logs"
              : "Action needed — connect Outlook"}
          </div>
        </button>

        <div className="stat-box">
          <div className="stat-label">Total Synced</div>
          <div className="stat-num">{state.syncedCount}</div>
          <div className="stat-sub">
            {!state.microsoft?.connected
              ? `${state.syncedCount} total, 0 pending`
              : `${calendarCounts.synced} synced, ${calendarCounts.pending} pending in view`}
          </div>
        </div>

        <div className="stat-box">
          <div className="stat-label">
            {!state.microsoft?.connected && state.lastSyncAt ? "Last Sync" : "Last Sync Run"}
          </div>
          {(() => {
            const latestEntry = state.auditLog[0];
            const isDryRunLatest =
              Boolean(lastDryRunAt) ||
              (latestEntry?.action === "dry_run" &&
                (!state.lastSyncAt || Date.parse(latestEntry.timestamp) >= Date.parse(state.lastSyncAt)));
            const dryRunTs = lastDryRunAt || latestEntry?.timestamp;
            return (
              <>
                <div
                  className="stat-num-sm"
                  style={{ marginTop: 6 }}
                  title={
                    isDryRunLatest && dryRunTs
                      ? formatTime(dryRunTs)
                      : state.lastSyncAt
                        ? formatTime(state.lastSyncAt)
                        : "No sync has run yet"
                  }
                >
                  {isDryRunLatest && dryRunTs
                    ? `Previewed ${formatRelativeTime(dryRunTs).toLowerCase()}`
                    : !state.microsoft?.connected && state.lastSyncAt
                      ? formatSyncTimestamp(state.lastSyncAt)
                      : formatRelativeTime(state.lastSyncAt)}
                </div>
                <div className="stat-sub">
                  {isDryRunLatest
                    ? "No changes sent to HubSpot"
                    : !state.lastSyncAt
                      ? "Waiting for first sync"
                      : !state.microsoft?.connected
                        ? state.auditLog.some((e) => e.calendarName.includes("Shared — Enterprise Sales Demos"))
                          ? "Sample data · Before Outlook disconnected."
                          : "Before Outlook was disconnected."
                        : `${state.syncedCount} synced, ${state.auditLog.filter((e) => e.action === "error").length} errors`}
                </div>
              </>
            );
          })()}
        </div>
      </div>

      {activeTab === "calendar" ? (
        <CalendarView
          hubspotConnected={Boolean(state.hubspot?.connected)}
          hubspotPortalId={state.hubspot?.portalId}
          hubspotUiDomain={state.hubspot?.uiDomain}
          microsoftConnected={Boolean(state.microsoft?.connected)}
          microsoftMode={state.microsoft?.mode}
          microsoftOAuthConfigured={Boolean(state.oauthConfigured?.microsoft)}
          syncVersion={syncVersion}
          busy={busy}
          onRunSync={runSync}
          onRequestLiveSync={() => setSyncConfirmOpen(true)}
          onEnableDemo={enableDemoOutlook}
          onCountsChange={setCalendarCounts}
        />
      ) : (
        <>
          {/* Connection Cards */}
      <div className="grid-2">
        {/* HubSpot Card */}
        <section id="connection-hubspot" className="card">
          <div className="card-header">
            <div>
              <h2 className="card-title">
                <ShieldCheck size={17} color="#e0472f" /> HubSpot Portal
              </h2>
              <p className="card-sub">Connect your Developer Test Account via Private App Token or OAuth</p>
            </div>
            {state.hubspot?.connected ? (
              <span className="badge badge-green">
                <CheckCircle2 size={13} /> Connected
              </span>
            ) : (
              <span className="badge badge-red">
                <XCircle size={13} /> Not Connected
              </span>
            )}
          </div>

          {state.hubspot?.connected ? (
            <>
              <div className="meta-list">
                <div className="meta-row">
                  <span className="meta-label">Portal ID</span>
                  <span className="meta-value">{state.hubspot.portalId}</span>
                </div>
                <div className="meta-row">
                  <span className="meta-label">Account Type</span>
                  <span className="meta-value">{state.hubspot.accountType}</span>
                </div>
                <div className="meta-row">
                  <span className="meta-label">Auth Mode</span>
                  <span className="meta-value">
                    {state.hubspot.mode === "private_app" ? "Private App Token" : "OAuth 2.0 (Auto-Refresh)"}
                  </span>
                </div>
                <div className="meta-row">
                  <span className="meta-label">Last Health Check</span>
                  <span className="meta-value">{formatTime(state.hubspot.lastCheckedAt)}</span>
                </div>
              </div>
              <div className="inline-actions">
                <button className="btn btn-sm" onClick={verifyHubSpot} disabled={busy !== null}>
                  <RefreshCw size={13} /> {busy === "hs-verify" ? "Checking..." : "Test Connection"}
                </button>
                <button
                  className="btn btn-sm btn-danger-ghost"
                  onClick={() => disconnectProvider("hubspot")}
                  disabled={busy !== null}
                >
                  <Unplug size={13} /> Disconnect
                </button>
              </div>
            </>
          ) : (
            <>
              <form onSubmit={connectHubSpotToken}>
                <div className="input-group">
                  <input
                    className="input"
                    type="password"
                    placeholder="pat-na1-... (Private App Access Token)"
                    value={hsToken}
                    onChange={(e) => setHsToken(e.target.value)}
                  />
                  <button className="btn btn-primary" type="submit" disabled={busy !== null || !hsToken.trim()}>
                    <KeyRound size={14} /> {busy === "hs-connect" ? "Verifying..." : "Connect"}
                  </button>
                </div>
              </form>
              <p className="help-text">
                In your HubSpot Test Account: <strong>Settings → Integrations → Private Apps</strong>. Grant{" "}
                <code>crm.objects.contacts.read</code> and <code>crm.objects.contacts.write</code> (HubSpot
                authorizes Meetings via Contacts scopes).
              </p>
              {state.oauthConfigured.hubspot && (
                <div className="inline-actions">
                  <a className="btn btn-dark btn-sm" href="/api/auth/hubspot/start">
                    <Link2 size={13} /> Connect via HubSpot OAuth
                  </a>
                </div>
              )}
            </>
          )}
        </section>

        {/* Microsoft Outlook Card */}
        <section id="connection-microsoft" className="card">
          <div className="card-header">
            <div>
              <h2 className="card-title">
                <Calendar size={17} color="#0284c7" /> Microsoft 365 / Outlook
              </h2>
              <p className="card-sub">Server-side Microsoft Graph API — no Outlook add-in required</p>
            </div>
            {state.microsoft?.connected ? (
              <span className={`badge ${state.microsoft.mode === "demo" ? "badge-amber" : "badge-green"}`}>
                <CheckCircle2 size={13} />{" "}
                {state.microsoft.mode === "demo" ? "Sample Mode" : "Connected"}
              </span>
            ) : (
              <span className="badge badge-red">
                <XCircle size={13} /> Not Connected
              </span>
            )}
          </div>

          {state.microsoft?.connected ? (
            <>
              <div className="meta-list">
                <div className="meta-row">
                  <span className="meta-label">Account</span>
                  <span className="meta-value">{state.microsoft.userEmail}</span>
                </div>
                <div className="meta-row">
                  <span className="meta-label">Mode</span>
                  <span className="meta-value">
                    {state.microsoft.mode === "demo"
                      ? "Sample Outlook Data (for testing)"
                      : "Live Microsoft Graph OAuth"}
                  </span>
                </div>
                <div className="meta-row">
                  <span className="meta-label">Calendars Detected</span>
                  <span className="meta-value">{state.microsoft.calendars.length}</span>
                </div>
              </div>

              <div>
                <div className="meta-label" style={{ fontSize: 12 }}>
                  Calendars to Sync (Primary + Shared/Secondary):
                </div>
                <div className="cal-list">
                  {state.microsoft.calendars.map((cal) => {
                    const active = state.rules.selectedCalendarIds.includes(cal.id);
                    return (
                      <button
                        key={cal.id}
                        type="button"
                        className={`cal-chip ${active ? "active" : ""}`}
                        onClick={() => toggleCalendar(cal.id)}
                      >
                        <Calendar size={13} />
                        {cal.name}
                      </button>
                    );
                  })}
                </div>
              </div>

              <div className="inline-actions">
                {state.oauthConfigured.microsoft && state.microsoft.mode === "demo" && (
                  <a className="btn btn-dark btn-sm" href="/api/auth/microsoft/start">
                    <Link2 size={13} /> Switch to Live Microsoft 365
                  </a>
                )}
                <button
                  className="btn btn-sm btn-danger-ghost"
                  onClick={() => disconnectProvider("microsoft")}
                  disabled={busy !== null}
                >
                  <Unplug size={13} /> Disconnect
                </button>
              </div>
            </>
          ) : (
            <div className="ms-connect-empty">
              <p className="help-text" style={{ marginTop: 0 }}>
                Authorize read-only calendar access via Microsoft Graph (<code>Calendars.Read</code>). SyncPulse
                never edits Outlook events or reads email bodies, and you can disconnect in one click.
              </p>
              <div className="ms-scope-list">
                <div className="ms-scope-row">
                  <span>Permissions</span>
                  <code>User.Read · Calendars.Read</code>
                </div>
                <div className="ms-scope-row">
                  <span>Calendars</span>
                  <span>Primary, shared &amp; recurring series</span>
                </div>
                <div className="ms-scope-row">
                  <span>Dry-Run safety</span>
                  <span>Preview all changes before syncing</span>
                </div>
              </div>
              <div className="inline-actions">
                {state.oauthConfigured.microsoft ? (
                  <a className="btn btn-primary" href="/api/auth/microsoft/start">
                    <Link2 size={14} /> Connect Microsoft 365
                  </a>
                ) : (
                  <button className="btn btn-dark" disabled title="Microsoft OAuth is not configured on this server">
                    <Link2 size={14} /> Microsoft OAuth unavailable
                  </button>
                )}
                <button className="btn" onClick={enableDemoOutlook} disabled={busy !== null}>
                  <Activity size={14} /> See demo with sample data
                </button>
              </div>
            </div>
          )}
        </section>
      </div>

      {/* Sync Rules Card */}
      <section className="card section-gap">
        <div className="card-header">
          <div>
            <h2 className="card-title">Sync &amp; CRM Hygiene Rules</h2>
            <p className="card-sub">
              Built directly around the top gaps reported in 1,545 HubSpot Outlook Calendar reviews
            </p>
          </div>
        </div>

        <div className="rules-grid">
          <label className="toggle-row">
            <div>
              <strong>Sync Recurring Meetings</strong>
              <span>Expands Microsoft Graph recurring series into individual HubSpot meetings</span>
            </div>
            <input
              type="checkbox"
              checked={state.rules.syncRecurringEvents}
              onChange={(e) => updateRules({ syncRecurringEvents: e.target.checked })}
            />
          </label>

          <label className="toggle-row">
            <div>
              <strong>Sync Cancellations &amp; Deletions</strong>
              <span>Marks HubSpot meeting CANCELED when cancelled or deleted in Outlook</span>
            </div>
            <input
              type="checkbox"
              checked={state.rules.syncCancellations}
              onChange={(e) => updateRules({ syncCancellations: e.target.checked })}
            />
          </label>

          <label className="toggle-row">
            <div>
              <strong>Auto-Create Missing Contacts</strong>
              <span>Keep OFF to skip unknown attendees instead of creating orphan meetings</span>
            </div>
            <input
              type="checkbox"
              checked={state.rules.autoCreateMissingContacts}
              onChange={(e) => updateRules({ autoCreateMissingContacts: e.target.checked })}
            />
          </label>

          <label className="toggle-row">
            <div>
              <strong>Include All-Day Events</strong>
              <span>Off by default so OOO / holidays don&apos;t inflate sales meeting KPIs</span>
            </div>
            <input
              type="checkbox"
              checked={state.rules.syncAllDayEvents}
              onChange={(e) => updateRules({ syncAllDayEvents: e.target.checked })}
            />
          </label>

          <label className="toggle-row">
            <div>
              <strong>Associate with Contact&apos;s Companies</strong>
              <span>Links synced meetings to each matched contact&apos;s HubSpot Company timeline</span>
            </div>
            <input
              type="checkbox"
              checked={state.rules.associateCompanies}
              onChange={(e) => updateRules({ associateCompanies: e.target.checked })}
            />
          </label>

          <label className="toggle-row">
            <div>
              <strong>Associate with Open Deals</strong>
              <span>Links meetings to active deals only (skips Closed Won / Closed Lost)</span>
            </div>
            <input
              type="checkbox"
              checked={state.rules.associateOpenDeals}
              onChange={(e) => updateRules({ associateOpenDeals: e.target.checked })}
            />
          </label>

          <label className="toggle-row">
            <div>
              <strong>Map HubSpot Meeting Owner</strong>
              <span>Matches Outlook organizer/user email to a HubSpot Owner for rep reporting</span>
            </div>
            <input
              type="checkbox"
              checked={state.rules.mapMeetingOwner}
              onChange={(e) => updateRules({ mapMeetingOwner: e.target.checked })}
            />
          </label>

          <div className="toggle-row" style={{ gridColumn: "1 / -1" }}>
            <div>
              <div style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap" }}>
                <strong>Automatic Background Sync</strong>
                {state.rules.autoSyncEnabled && (
                  <span
                    className={`badge ${
                      state.hubspot?.connected && state.microsoft?.connected ? "badge-green" : "badge-gray"
                    }`}
                  >
                    <Clock size={12} />
                    {!state.microsoft?.connected
                      ? "Auto-Sync paused — Outlook disconnected"
                      : !state.hubspot?.connected
                        ? "Auto-Sync paused — HubSpot disconnected"
                        : `Active (${state.rules.autoSyncIntervalMinutes}m)`}
                  </span>
                )}
              </div>
              <span>
                {state.rules.autoSyncEnabled
                  ? !state.microsoft?.connected
                    ? "Paused until Outlook is reconnected."
                    : state.autoSync?.nextRunAt
                      ? `Next scheduled sync at ${formatTime(state.autoSync.nextRunAt)}`
                      : "Runs automatically in the background even when this tab is closed."
                  : "Run hands-free cloud sync on a recurring schedule (refreshes OAuth tokens automatically)"}
              </span>
            </div>
            <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
              <select
                className="input"
                style={{ width: "auto", padding: "6px 10px", fontSize: 13 }}
                value={state.rules.autoSyncIntervalMinutes}
                onChange={(e) => updateRules({ autoSyncIntervalMinutes: Number(e.target.value) })}
                aria-label="Auto-sync interval"
              >
                <option value={1}>Every 1 min</option>
                <option value={5}>Every 5 min</option>
                <option value={15}>Every 15 min</option>
                <option value={30}>Every 30 min</option>
                <option value={60}>Every 60 min</option>
              </select>
              <input
                type="checkbox"
                checked={state.rules.autoSyncEnabled}
                onChange={(e) => updateRules({ autoSyncEnabled: e.target.checked })}
              />
            </div>
          </div>
        </div>

        <div className="divider" />

        <div className="rules-grid">
          <div>
            <label style={{ fontSize: 12.5, fontWeight: 600 }}>
              Excluded Internal Domains (comma-separated)
            </label>
            <div className="input-group">
              <input
                className="input"
                value={domainsInput}
                onChange={(e) => setDomainsInput(e.target.value)}
                placeholder="mycompany.com, partner.org"
              />
              <button
                className="btn btn-sm"
                type="button"
                onClick={() =>
                  updateRules({
                    excludedDomains: domainsInput
                      .split(",")
                      .map((s) => s.trim())
                      .filter(Boolean),
                  })
                }
              >
                Save
              </button>
            </div>
            <p className="help-text">Meetings with only attendees from these domains are automatically skipped.</p>
          </div>

          <div>
            <label style={{ fontSize: 12.5, fontWeight: 600 }}>Disconnect Alert Email</label>
            <div className="input-group">
              <input
                className="input"
                type="email"
                value={alertEmail}
                onChange={(e) => setAlertEmail(e.target.value)}
                placeholder="revops@mycompany.com"
              />
              <button
                className="btn btn-sm"
                type="button"
                onClick={() => updateRules({ alertEmail: alertEmail.trim() })}
              >
                Save
              </button>
            </div>
            <p className="help-text">Receives immediate notification if HubSpot or Microsoft auth breaks.</p>
          </div>
        </div>
      </section>

      {/* Sync Audit Log */}
      <section className="card">
        <div className="card-header">
          <div>
            <h2 className="card-title">Sync Audit Log (&ldquo;Why Didn&apos;t This Meeting Sync?&rdquo;)</h2>
            <p className="card-sub">Full visibility into every scanned event, matched contact, and skip reason</p>
          </div>
          <div style={{ display: "flex", gap: 8, alignItems: "center", flexWrap: "wrap" }}>
            <select
              className="input"
              style={{ width: "auto", padding: "6px 10px" }}
              value={actionFilter}
              onChange={(e) => setActionFilter(e.target.value)}
            >
              <option value="all">All Actions ({state.auditLog.length})</option>
              <option value="created">Created</option>
              <option value="updated">Updated</option>
              <option value="cancelled">Cancelled</option>
              <option value="dry_run">Preview (Dry Run)</option>
              <option value="skipped">Skipped</option>
              <option value="error">Errors</option>
            </select>
            {state.auditLog.length > 0 && (
              <button className="btn btn-sm" onClick={clearAuditLog}>
                <Trash2 size={13} /> Clear
              </button>
            )}
          </div>
        </div>

        {filteredLog.length === 0 ? (
          <div className="empty-state">
            No sync activity yet. Enable <strong>Sample Outlook Events</strong> (or connect Microsoft 365) and click{" "}
            <strong>Preview Sync (Dry Run)</strong> to see how events are evaluated.
          </div>
        ) : (
          <div className="table-wrap">
            <table>
              <thead>
                <tr>
                  <th>Status</th>
                  <th>Meeting</th>
                  <th>Calendar</th>
                  <th>Matched Contacts</th>
                  <th>Reason / Details</th>
                  <th>Time</th>
                </tr>
              </thead>
              <tbody>
                {filteredLog.map((entry) => (
                  <tr key={entry.id}>
                    <td>{actionBadge(entry.action)}</td>
                    <td>
                      <strong>{entry.subject}</strong>
                      {entry.isRecurring && (
                        <div>
                          <span className="badge badge-blue" style={{ marginTop: 4 }}>
                            Recurring
                          </span>
                        </div>
                      )}
                      {entry.hubspotMeetingId && (
                        <div style={{ fontSize: 11, color: "#64748b", marginTop: 3 }}>
                          HS Meeting #{entry.hubspotMeetingId}
                        </div>
                      )}
                    </td>
                    <td>{entry.calendarName}</td>
                    <td>{entry.matchedContacts.length > 0 ? entry.matchedContacts.join(", ") : "—"}</td>
                    <td style={{ maxWidth: 340 }}>{entry.reason}</td>
                    <td style={{ whiteSpace: "nowrap", color: "#64748b" }}>
                      {formatTime(entry.timestamp)}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </section>
        </>
      )}

      {/* Sync Now Confirmation Modal */}
      {syncConfirmOpen && (
        <div
          className="sync-modal-backdrop"
          role="dialog"
          aria-modal="true"
          aria-labelledby="sync-confirm-title"
          onClick={() => {
            if (busy !== "sync") setSyncConfirmOpen(false);
          }}
        >
          <div className="sync-modal" onClick={(e) => e.stopPropagation()}>
            <h3 id="sync-confirm-title" className="sync-modal-title">
              Sync meetings to HubSpot?
            </h3>
            <p className="sync-modal-body">
              Sync <strong>{calendarCounts.pending}</strong> pending, skip{" "}
              <strong>{calendarCounts.skipped}</strong>,{" "}
              <strong>{calendarCounts.synced}</strong> already synced
              {calendarCounts.cancelled > 0 ? `, and update ${calendarCounts.cancelled} canceled` : ""}. Continue?
            </p>
            <div className="sync-modal-actions">
              <button
                type="button"
                className="btn"
                onClick={() => setSyncConfirmOpen(false)}
                disabled={busy === "sync"}
              >
                Cancel
              </button>
              <button
                type="button"
                className="btn btn-primary"
                onClick={() => runSync(false)}
                disabled={busy === "sync"}
              >
                <Play size={14} /> {busy === "sync" ? "Syncing..." : "Confirm & Sync Now"}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
