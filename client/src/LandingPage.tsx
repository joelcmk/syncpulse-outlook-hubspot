import React, { useState } from "react";
import {
  Activity,
  ArrowRight,
  BellRing,
  Building2,
  Calendar,
  CalendarOff,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Eye,
  Filter,
  KeyRound,
  Link2,
  ListChecks,
  Lock,
  Quote,
  RefreshCw,
  Search,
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

type PreviewFilter = "all" | "created" | "cancelled" | "skipped";

interface PreviewItem {
  id: string;
  status: "created" | "cancelled" | "skipped";
  badgeLabel: string;
  badgeClass: string;
  title: string;
  detail: string;
  beforeAfter?: { before: string; after: string };
  calendar: string;
  timeAgo: string;
}

const PREVIEW_ITEMS: PreviewItem[] = [
  {
    id: "1",
    status: "created",
    badgeLabel: "Created",
    badgeClass: "badge-green",
    title: "Enterprise Demo — Acme Corp",
    detail: "Linked sarah@acme.com • 1 company, 1 open deal • owner: Alex Rivera",
    calendar: "Shared Sales Calendar",
    timeAgo: "2m ago",
  },
  {
    id: "2",
    status: "cancelled",
    badgeLabel: "Cancelled",
    badgeClass: "badge-amber",
    title: "Weekly Onboarding Check-in",
    detail: "Deleted in Outlook — synced cancellation to HubSpot meeting #432181",
    beforeAfter: { before: "SCHEDULED", after: "CANCELED" },
    calendar: "Recurring Series",
    timeAgo: "14m ago",
  },
  {
    id: "3",
    status: "skipped",
    badgeLabel: "Skipped",
    badgeClass: "badge-gray",
    title: "Internal Engineering Standup",
    detail: "All attendees match Excluded Domains (mycompany.com)",
    calendar: "Primary Calendar",
    timeAgo: "38m ago",
  },
  {
    id: "4",
    status: "created",
    badgeLabel: "Created",
    badgeClass: "badge-green",
    title: "Q1 Renewal Review — Northstar",
    detail: "Linked mvance@northstar.io • 1 company, 2 open deals • owner: Alex Rivera",
    calendar: "Primary Calendar",
    timeAgo: "1h ago",
  },
];

/**
 * Real, publicly posted reviews of HubSpot's native Outlook Calendar integration
 * (HubSpot App Marketplace, office365-calendar listing). Source: office365-calendar-reviews.xlsx.
 * These describe the PROBLEM SyncPulse solves — they are not SyncPulse testimonials.
 * Add real SyncPulse beta-tester quotes to BETA_TESTIMONIALS once you have written permission.
 */
const MARKETPLACE_PAIN_QUOTES = [
  {
    quote: "It always disconnects and never lets you know it's not connected.",
    author: "Barkley, R.",
    rating: 1,
    year: 2025,
    solvedBy: "Health alerts + server-side sync",
  },
  {
    quote: "It's not syncing all calendar items and nobody from our team can figure out why.",
    author: "Zautcke, N.",
    rating: 1,
    year: 2025,
    solvedBy: "Audit log explains every skip",
  },
  {
    quote: "Having to re-login every single day is annoying. Generating \"leads\" that are just internal emails is frustrating.",
    author: "Totten, M.",
    rating: 2,
    year: 2025,
    solvedBy: "No add-in + excluded domains",
  },
];

const BETA_TESTIMONIALS: Array<{ quote: string; name: string; role: string }> = [];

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
  const [betaOpen, setBetaOpen] = useState(false);
  const [previewFilter, setPreviewFilter] = useState<PreviewFilter>("all");
  const [previewSearch, setPreviewSearch] = useState("");

  const filteredPreview = PREVIEW_ITEMS.filter((item) => {
    if (previewFilter !== "all" && item.status !== previewFilter) return false;
    if (previewSearch.trim()) {
      const q = previewSearch.trim().toLowerCase();
      return (
        item.title.toLowerCase().includes(q) ||
        item.detail.toLowerCase().includes(q) ||
        item.calendar.toLowerCase().includes(q)
      );
    }
    return true;
  });

  const renderCtaButtons = (size: "lg" | "md" = "lg") => (
    <div className="hero-cta-row">
      {oauthConfigured.hubspot ? (
        <a
          className={`btn btn-primary ${size === "lg" ? "btn-lg" : ""}`}
          href="/api/auth/hubspot/start"
        >
          <Link2 size={15} /> Connect HubSpot Free
        </a>
      ) : (
        <button className={`btn btn-primary ${size === "lg" ? "btn-lg" : ""}`} disabled>
          <Link2 size={15} /> HubSpot OAuth (Configure .env)
        </button>
      )}
      <a className={`btn ${size === "lg" ? "btn-lg" : ""}`} href="#sample-preview">
        <Eye size={15} /> See a sample sync
      </a>
    </div>
  );

  return (
    <div className="landing-page">
      {/* Sticky Header */}
      <header className="landing-sticky-header">
        <div className="landing-sticky-inner">
          <a href="#top" className="brand" style={{ textDecoration: "none", color: "inherit" }}>
            <div className="brand-icon">
              <Calendar size={19} />
            </div>
            <div>
              <h1>SyncPulse</h1>
              <p>Outlook Calendar ↔ HubSpot</p>
            </div>
          </a>
          <nav className="landing-nav-links">
            <a href="#features">Features</a>
            <a href="#how-it-works">How It Works</a>
            <a href="#security">Security</a>
            {oauthConfigured.hubspot && (
              <a className="btn btn-primary btn-sm" href="/api/auth/hubspot/start">
                <Link2 size={13} /> Connect HubSpot
              </a>
            )}
          </nav>
        </div>
      </header>

      <div id="top" className="landing-shell">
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
            <Activity size={13} /> Early Beta • Free for Beta Testers
          </div>
          <h2 className="hero-title">
            Outlook to HubSpot sync that stays connected,{" "}
            <span className="hero-accent">with no add-in.</span>
          </h2>
          <p className="hero-subtitle">
            Server-side sync for shared calendars, recurring events, and cancelled meetings, with hygiene
            rules and a full audit log.
          </p>

          <div className="hero-cta-row">
            {oauthConfigured.hubspot ? (
              <a className="btn btn-primary btn-lg" href="/api/auth/hubspot/start">
                <Link2 size={16} /> Connect HubSpot Free
              </a>
            ) : (
              <button className="btn btn-primary btn-lg" disabled>
                <Link2 size={16} /> HubSpot OAuth (Configure .env)
              </button>
            )}
            <a className="btn btn-lg" href="#sample-preview">
              <Eye size={16} /> See a sample sync
            </a>
          </div>

          <p className="hero-trust-line">
            Built from the top gaps across 1,500+ HubSpot App Marketplace reviews.
          </p>

          {/* Compact 1-line Collapsible Beta Reassurance */}
          <div className="beta-compact">
            <div className="beta-compact-row">
              <span>
                <strong>Beta:</strong> HubSpot will show an unverified app prompt. Test free on a sandbox
                portal.
              </span>
              <button
                type="button"
                className="beta-toggle-btn"
                onClick={() => setBetaOpen((v) => !v)}
                aria-expanded={betaOpen}
              >
                {betaOpen ? (
                  <>
                    Hide FAQ <ChevronUp size={13} />
                  </>
                ) : (
                  <>
                    Why? <ChevronDown size={13} />
                  </>
                )}
              </button>
            </div>
            {betaOpen && (
              <div className="beta-compact-body">
                HubSpot displays its standard unverified-app screen for every new OAuth app until it reaches
                3 active installs and completes Marketplace review. SyncPulse requests read-only Outlook
                access (<code>Calendars.Read</code>), encrypts all tokens with AES-256-GCM, and lets you
                preview every change with Dry Run before syncing.
              </div>
            )}
          </div>
        </section>

        {/* Interactive Sample Sync Preview */}
        <section id="sample-preview" className="preview-frame">
          <div className="preview-bar">
            <div className="preview-bar-left">
              <span className="dot red" />
              <span className="dot amber" />
              <span className="dot green" />
              <span className="preview-bar-title">SyncPulse Audit Log</span>
              <span className="live-pill">
                <span className="live-dot" /> Sample data
              </span>
            </div>
            <div className="preview-controls">
              <div className="preview-search">
                <Search size={13} />
                <input
                  type="text"
                  placeholder="Filter meetings..."
                  value={previewSearch}
                  onChange={(e) => setPreviewSearch(e.target.value)}
                  aria-label="Filter sample audit log"
                />
              </div>
              <div className="preview-filter-pills">
                {(
                  [
                    ["all", "All (4)"],
                    ["created", "Created"],
                    ["cancelled", "Cancelled"],
                    ["skipped", "Skipped"],
                  ] as const
                ).map(([key, label]) => (
                  <button
                    key={key}
                    type="button"
                    className={`preview-pill ${previewFilter === key ? "active" : ""}`}
                    onClick={() => setPreviewFilter(key)}
                  >
                    {label}
                  </button>
                ))}
              </div>
            </div>
          </div>

          <div className="preview-rows">
            {filteredPreview.length === 0 ? (
              <div className="preview-empty">No sample events match that filter.</div>
            ) : (
              filteredPreview.map((item) => (
                <div key={item.id} className="preview-row">
                  <span className={`badge ${item.badgeClass}`}>{item.badgeLabel}</span>
                  <div>
                    <div className="preview-row-head">
                      <strong>{item.title}</strong>
                      {item.beforeAfter && (
                        <span className="diff-chip">
                          <span className="diff-before">{item.beforeAfter.before}</span>
                          <ArrowRight size={11} />
                          <span className="diff-after">{item.beforeAfter.after}</span>
                        </span>
                      )}
                    </div>
                    <span>{item.detail}</span>
                  </div>
                  <div className="preview-meta">
                    <span className="preview-tag">{item.calendar}</span>
                    <span className="preview-time">{item.timeAgo}</span>
                  </div>
                </div>
              ))
            )}
          </div>
        </section>

        {/* Grouped Features Section */}
        <section id="features" className="landing-section">
          <div className="section-heading">
            <h3>Built for RevOps &amp; Sales teams</h3>
            <p>Everything native Outlook sync misses, organized into three clear layers.</p>
          </div>

          <div className="feature-groups">
            {/* Group 1: Sync */}
            <div className="feature-group">
              <div className="group-label group-sync">Sync</div>
              <div className="group-cards">
                <div className="feature-card">
                  <div className="feature-icon icon-sync">
                    <RefreshCw size={17} />
                  </div>
                  <div>
                    <h4>Zero Outlook Add-In</h4>
                    <p>Server-side Microsoft Graph sync across Mac, Windows, Web, and New Outlook.</p>
                  </div>
                </div>
                <div className="feature-card">
                  <div className="feature-icon icon-sync">
                    <Users size={17} />
                  </div>
                  <div>
                    <h4>Shared &amp; Secondary Calendars</h4>
                    <p>Choose primary, secondary, or shared team demo calendars to sync.</p>
                  </div>
                </div>
                <div className="feature-card">
                  <div className="feature-icon icon-sync">
                    <Calendar size={17} />
                  </div>
                  <div>
                    <h4>Recurring &amp; Deleted Events</h4>
                    <p>Expands recurring series and marks deleted Outlook meetings CANCELED.</p>
                  </div>
                </div>
              </div>
            </div>

            {/* Group 2: Hygiene */}
            <div className="feature-group">
              <div className="group-label group-hygiene">Hygiene</div>
              <div className="group-cards">
                <div className="feature-card">
                  <div className="feature-icon icon-hygiene">
                    <Filter size={17} />
                  </div>
                  <div>
                    <h4>CRM Hygiene Controls</h4>
                    <p>Exclude internal domains and block junk contact creation.</p>
                  </div>
                </div>
                <div className="feature-card">
                  <div className="feature-icon icon-hygiene">
                    <CalendarOff size={17} />
                  </div>
                  <div>
                    <h4>Skip OOO &amp; Solo Blocks</h4>
                    <p>All-day OOO events and meetings with no attendees stay out of your KPIs.</p>
                  </div>
                </div>
                <div className="feature-card">
                  <div className="feature-icon icon-hygiene">
                    <Building2 size={17} />
                  </div>
                  <div>
                    <h4>Company, Open Deal &amp; Owner Mapping</h4>
                    <p>Links meetings to Companies, open Deals only, and the matching HubSpot Owner.</p>
                  </div>
                </div>
              </div>
            </div>

            {/* Group 3: Control */}
            <div className="feature-group">
              <div className="group-label group-control">Control</div>
              <div className="group-cards">
                <div className="feature-card">
                  <div className="feature-icon icon-control">
                    <Eye size={17} />
                  </div>
                  <div>
                    <h4>Dry-Run Preview</h4>
                    <p>Inspect every create, update, cancel, or skip before touching your CRM.</p>
                  </div>
                </div>
                <div className="feature-card">
                  <div className="feature-icon icon-control">
                    <ListChecks size={17} />
                  </div>
                  <div>
                    <h4>Full Audit Log</h4>
                    <p>See exactly why every meeting synced, updated, or was skipped.</p>
                  </div>
                </div>
                <div className="feature-card">
                  <div className="feature-icon icon-control">
                    <BellRing size={17} />
                  </div>
                  <div>
                    <h4>Health Alerts</h4>
                    <p>Get flagged the moment a HubSpot or Outlook connection breaks, not weeks later.</p>
                  </div>
                </div>
              </div>
            </div>
          </div>
        </section>

        {/* How It Works */}
        <section id="how-it-works" className="landing-section">
          <div className="section-heading">
            <h3>Up and running in 2 minutes</h3>
            <p>Test safely with Dry-Run Preview or Sample Outlook Mode before syncing live.</p>
          </div>
          <div className="steps-grid">
            <div className="step-card">
              <div className="step-num">1</div>
              <h4>Connect HubSpot (OAuth)</h4>
              <p>Authorize your HubSpot portal via OAuth 2.0 with automatic token refresh.</p>
            </div>
            <div className="step-card">
              <div className="step-num">2</div>
              <h4>Connect Outlook (Read-Only)</h4>
              <p>Connect Microsoft 365 or try Sample Mode to test rules with zero risk.</p>
            </div>
            <div className="step-card">
              <div className="step-num">3</div>
              <h4>Preview &amp; Enable Auto-Sync</h4>
              <p>Verify your Dry-Run Preview, then let scheduled sync keep HubSpot up to date.</p>
            </div>
          </div>

          <div className="mid-cta-strip">
            <div>
              <strong>Ready to test on a free or sandbox HubSpot portal?</strong>
              <span>No credit card, no Outlook plugin, disconnect in one click.</span>
            </div>
            {renderCtaButtons("md")}
          </div>
        </section>

        {/* Social Proof: the problem, in HubSpot users' own words */}
        <section className="landing-section social-proof">
          <div className="section-heading">
            <h3>The problem, in HubSpot users&apos; own words</h3>
            <p>
              Real reviews of HubSpot&apos;s native Outlook Calendar integration. Disconnects and sync failures
              are the #1 and #3 most common complaints across 1,545 reviews.
            </p>
          </div>
          <div className="quote-grid">
            {MARKETPLACE_PAIN_QUOTES.map((q) => (
              <figure key={q.author} className="quote-card">
                <Quote size={16} className="quote-icon" />
                <blockquote>&ldquo;{q.quote}&rdquo;</blockquote>
                <figcaption>
                  <span className="quote-author">
                    {q.author} · {"★".repeat(q.rating)}
                    <span className="quote-stars-muted">{"★".repeat(5 - q.rating)}</span> · {q.year}
                  </span>
                  <span className="quote-source">HubSpot App Marketplace review</span>
                </figcaption>
                <div className="quote-solved">
                  <CheckCircle2 size={13} /> SyncPulse: {q.solvedBy}
                </div>
              </figure>
            ))}
          </div>

          {BETA_TESTIMONIALS.length > 0 ? (
            <div className="quote-grid" style={{ marginTop: 16 }}>
              {BETA_TESTIMONIALS.map((t) => (
                <figure key={t.name} className="quote-card quote-card-beta">
                  <Quote size={16} className="quote-icon" />
                  <blockquote>&ldquo;{t.quote}&rdquo;</blockquote>
                  <figcaption>
                    <span className="quote-author">{t.name}</span>
                    <span className="quote-source">{t.role} · SyncPulse beta tester</span>
                  </figcaption>
                </figure>
              ))}
            </div>
          ) : (
            <div className="beta-spots-strip">
              <Users size={15} />
              <span>
                <strong>Founding beta: 2 spots left.</strong> Free lifetime access for RevOps teams who share
                honest feedback.
              </span>
            </div>
          )}
        </section>

        {/* Security & Privacy */}
        <section id="security" className="card security-card">
          <div className="security-header">
            <div className="feature-icon icon-hygiene">
              <ShieldCheck size={20} />
            </div>
            <div>
              <h3>Security &amp; Data Transparency</h3>
              <p>Multi-tenant isolation and least-privilege permissions from day one.</p>
            </div>
          </div>
          <div className="security-points">
            <div>
              <CheckCircle2 size={15} color="#15803d" />
              <span>
                <strong>Your login tokens are encrypted at rest.</strong>{" "}
                <span className="tech-note">(AES-256-GCM, stored in PostgreSQL)</span>
              </span>
            </div>
            <div>
              <CheckCircle2 size={15} color="#15803d" />
              <span>
                <strong>Read-only access. We never edit your calendar.</strong>{" "}
                <span className="tech-note">
                  (Microsoft scopes: <code>User.Read</code>, <code>Calendars.Read</code>,{" "}
                  <code>offline_access</code>)
                </span>
              </span>
            </div>
            <div>
              <CheckCircle2 size={15} color="#15803d" />
              <span>
                <strong>Your data stays separate from other companies, and you can disconnect in 1 click.</strong>{" "}
                <span className="tech-note">(Per-portal isolation, signed HTTP-only sessions, CSRF-verified OAuth)</span>
              </span>
            </div>
          </div>

          <div className="security-cta-row">
            {renderCtaButtons("md")}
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
                <p className="card-sub">Only visible in local dev — connect with a Private App token.</p>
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
          <span>© {new Date().getFullYear()} SyncPulse — Outlook Calendar ↔ HubSpot</span>
          <div className="landing-footer-links">
            <a href="#how-it-works">Docs</a>
            <a href="mailto:support@syncpulse.app">Support</a>
            <a href="/api/health" target="_blank" rel="noreferrer">
              Status
            </a>
            <a href="/privacy" target="_blank" rel="noreferrer">
              Privacy Policy
            </a>
            <a href="/terms" target="_blank" rel="noreferrer">
              Terms of Service
            </a>
          </div>
        </footer>
      </div>
    </div>
  );
}
