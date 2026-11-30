import React from "react";
import {
  Activity,
  Building2,
  Calendar,
  CheckCircle2,
  Eye,
  Filter,
  Info,
  KeyRound,
  Link2,
  Lock,
  RefreshCw,
  ShieldCheck,
  Users,
} from "lucide-react";

interface LandingPageProps {
  oauthConfigured: { hubspot: boolean; microsoft: boolean };
  isProduction: boolean;
  banner: { type: "error" | "success" | "info"; text: string } | null;
  onDismissBanner: () => void;
  hsToken: string;
  onHsTokenChange: (val: string) => void;
  onConnectToken: (e: React.FormEvent) => void;
  busy: string | null;
}

export default function LandingPage({
  oauthConfigured,
  isProduction,
  banner,
  onDismissBanner,
  hsToken,
  onHsTokenChange,
  onConnectToken,
  busy,
}: LandingPageProps) {
  return (
    <div className="landing-shell">
      {/* Top Navbar */}
      <header className="landing-nav">
        <div className="brand">
          <div className="brand-icon">
            <Calendar size={20} />
          </div>
          <div>
            <h1>SyncPulse</h1>
            <p>Outlook Calendar ↔ HubSpot</p>
          </div>
        </div>
        <nav className="landing-nav-links">
          <a href="#features">Features</a>
          <a href="#how-it-works">How It Works</a>
          <a href="#security">Security</a>
          {oauthConfigured.hubspot && (
            <a className="btn btn-primary btn-sm" href="/api/auth/hubspot/start">
              <Link2 size={14} /> Connect HubSpot
            </a>
          )}
        </nav>
      </header>

      {banner && (
        <div className={`banner banner-${banner.type}`} style={{ marginBottom: 20 }}>
          <span>{banner.text}</span>
          <button className="btn btn-sm" onClick={onDismissBanner}>
            Dismiss
          </button>
        </div>
      )}

      {/* Hero Section */}
      <section className="landing-hero">
        <div className="hero-pill">
          <Activity size={13} /> Early Beta — Free for Beta Testers
        </div>
        <h2 className="hero-title">
          Outlook Calendar ↔ HubSpot sync that stays connected — <span>with zero Outlook add-in.</span>
        </h2>
        <p className="hero-subtitle">
          Built around the top gaps in 1,500+ HubSpot Marketplace reviews. Cloud-first Microsoft Graph sync
          with shared calendars, recurring &amp; deleted event handling, CRM hygiene rules, open-deal
          associations, and a transparent audit log.
        </p>

        <div className="hero-cta-row">
          {oauthConfigured.hubspot ? (
            <a className="btn btn-primary btn-lg" href="/api/auth/hubspot/start">
              <Link2 size={16} /> Connect HubSpot Free (OAuth)
            </a>
          ) : (
            <button className="btn btn-primary btn-lg" disabled>
              <Link2 size={16} /> HubSpot OAuth (Configure .env)
            </button>
          )}
          <a className="btn btn-lg" href="#how-it-works">
            <Eye size={16} /> See How It Works
          </a>
        </div>

        <div className="beta-notice">
          <Info size={16} className="beta-notice-icon" />
          <div>
            <strong>Early Beta Notice:</strong> While we complete HubSpot App Marketplace verification
            (HubSpot requires 3 beta installs before review), HubSpot displays its standard unverified-app
            confirmation prompt during OAuth. You can safely test on a <strong>free HubSpot CRM portal</strong>{" "}
            or sandbox first — SyncPulse uses read-only Outlook access (<code>Calendars.Read</code>) and
            never modifies your Outlook calendar.
          </div>
        </div>
      </section>

      {/* Live Preview Mockup */}
      <section className="preview-frame">
        <div className="preview-bar">
          <span className="dot red" />
          <span className="dot amber" />
          <span className="dot green" />
          <span className="preview-bar-title">SyncPulse — Live Sync Audit Log &amp; Hygiene Preview</span>
        </div>
        <div className="preview-rows">
          <div className="preview-row">
            <span className="badge badge-green">Created</span>
            <div>
              <strong>Enterprise Demo — Acme Corp</strong>
              <span>Linked sarah@acme.com • 1 company, 1 open deal • owner: Alex Rivera</span>
            </div>
            <span className="preview-tag">Shared Sales Calendar</span>
          </div>
          <div className="preview-row">
            <span className="badge badge-amber">Cancelled</span>
            <div>
              <strong>[Cancelled] Weekly Onboarding Check-in</strong>
              <span>Deleted in Outlook — marked HubSpot meeting outcome as CANCELED</span>
            </div>
            <span className="preview-tag">Recurring Series</span>
          </div>
          <div className="preview-row">
            <span className="badge badge-gray">Skipped</span>
            <div>
              <strong>Internal Engineering Standup</strong>
              <span>Internal-only meeting (all attendees match Excluded Domains)</span>
            </div>
            <span className="preview-tag">CRM Hygiene</span>
          </div>
        </div>
      </section>

      {/* Features Grid */}
      <section id="features" className="landing-section">
        <div className="section-heading">
          <h3>Why RevOps &amp; Sales teams use SyncPulse</h3>
          <p>The control plane and CRM hygiene layer that native Outlook sync leaves out.</p>
        </div>
        <div className="feature-grid">
          <div className="feature-card">
            <div className="feature-icon">
              <RefreshCw size={18} />
            </div>
            <h4>Zero Outlook Add-In</h4>
            <p>
              100% server-side Microsoft Graph API sync. Works on Mac, Windows, Web, and New Outlook — no
              broken sidebars or daily re-logins.
            </p>
          </div>
          <div className="feature-card">
            <div className="feature-icon">
              <Users size={18} />
            </div>
            <h4>Shared &amp; Secondary Calendars</h4>
            <p>
              Pick exactly which primary, secondary, or shared team demo calendars sync to HubSpot instead of
              being locked to one calendar.
            </p>
          </div>
          <div className="feature-card">
            <div className="feature-icon">
              <Filter size={18} />
            </div>
            <h4>CRM Hygiene Controls</h4>
            <p>
              Exclude internal domains, skip all-day OOO blocks and solo reminders, and turn off auto-contact
              creation to prevent CRM clutter.
            </p>
          </div>
          <div className="feature-card">
            <div className="feature-icon">
              <Building2 size={18} />
            </div>
            <h4>Company, Open Deal &amp; Owner Mapping</h4>
            <p>
              Automatically associates synced meetings with the contact&apos;s Company, active open Deals
              (skipping Closed Won/Lost), and matching HubSpot Owner.
            </p>
          </div>
          <div className="feature-card">
            <div className="feature-icon">
              <Calendar size={18} />
            </div>
            <h4>Recurring &amp; Deleted Event Sync</h4>
            <p>
              Expands recurring series into individual HubSpot meetings and detects cancelled or deleted
              Outlook events so HubSpot never shows ghost meetings.
            </p>
          </div>
          <div className="feature-card">
            <div className="feature-icon">
              <Eye size={18} />
            </div>
            <h4>Dry-Run Preview &amp; Audit Log</h4>
            <p>
              Preview exactly what will create, update, cancel, or skip before touching HubSpot — and inspect a
              full audit trail for every meeting.
            </p>
          </div>
        </div>
      </section>

      {/* How It Works */}
      <section id="how-it-works" className="landing-section">
        <div className="section-heading">
          <h3>Up and running in 2 minutes</h3>
          <p>Test safely with Dry-Run Preview or Sample Outlook Mode before syncing live meetings.</p>
        </div>
        <div className="steps-grid">
          <div className="step-card">
            <div className="step-num">1</div>
            <h4>Connect HubSpot (OAuth)</h4>
            <p>Authorize your HubSpot portal via standard OAuth 2.0 with automatic token refresh.</p>
          </div>
          <div className="step-card">
            <div className="step-num">2</div>
            <h4>Connect Microsoft 365 / Outlook</h4>
            <p>Connect your live Outlook account (read-only) or try Sample Mode to explore safely first.</p>
          </div>
          <div className="step-card">
            <div className="step-num">3</div>
            <h4>Preview &amp; Turn On Auto-Sync</h4>
            <p>Run a Dry-Run Preview to verify your hygiene rules, then sync manually or on a schedule.</p>
          </div>
        </div>
      </section>

      {/* Security & Privacy */}
      <section id="security" className="card security-card">
        <div className="security-header">
          <div className="feature-icon">
            <ShieldCheck size={20} />
          </div>
          <div>
            <h3>Security &amp; Data Transparency</h3>
            <p>Designed for multi-tenant isolation and least-privilege access.</p>
          </div>
        </div>
        <div className="security-points">
          <div>
            <CheckCircle2 size={15} color="#16a34a" />
            <span>
              <strong>AES-256-GCM Encryption:</strong> All HubSpot &amp; Microsoft OAuth tokens are encrypted
              at rest in PostgreSQL.
            </span>
          </div>
          <div>
            <CheckCircle2 size={15} color="#16a34a" />
            <span>
              <strong>Read-Only Outlook Access:</strong> Only requests <code>User.Read</code>,{" "}
              <code>Calendars.Read</code>, and <code>offline_access</code> — never alters your Outlook events.
            </span>
          </div>
          <div>
            <CheckCircle2 size={15} color="#16a34a" />
            <span>
              <strong>Per-Portal Isolation &amp; 1-Click Disconnect:</strong> Signed HTTP-only sessions, CSRF
              OAuth state verification, and instant disconnect anytime.
            </span>
          </div>
        </div>
      </section>

      {/* Local Dev Fallback (hidden in production) */}
      {!isProduction && (
        <section className="card" style={{ marginTop: 24 }}>
          <div className="card-header" style={{ marginBottom: 10 }}>
            <div>
              <h4 className="card-title">
                <Lock size={15} /> Local Development Fallback
              </h4>
              <p className="card-sub">Only visible in local dev — connect with a Private App access token.</p>
            </div>
          </div>
          <form onSubmit={onConnectToken}>
            <div className="input-group">
              <input
                className="input"
                type="password"
                placeholder="pat-na1-... (Private App Access Token)"
                value={hsToken}
                onChange={(e) => onHsTokenChange(e.target.value)}
              />
              <button className="btn btn-dark" type="submit" disabled={busy !== null || !hsToken.trim()}>
                <KeyRound size={14} /> {busy === "hs-connect" ? "Verifying..." : "Connect"}
              </button>
            </div>
          </form>
        </section>
      )}

      {/* Footer */}
      <footer className="landing-footer">
        <span>© {new Date().getFullYear()} SyncPulse — Outlook Calendar ↔ HubSpot Sync</span>
        <div className="landing-footer-links">
          <a href="/privacy" target="_blank" rel="noreferrer">
            Privacy Policy
          </a>
          <a href="/terms" target="_blank" rel="noreferrer">
            Terms of Service
          </a>
        </div>
      </footer>
    </div>
  );
}
