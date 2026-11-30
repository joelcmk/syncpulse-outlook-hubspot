import React, { useEffect, useState } from "react";
import {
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
  Mail,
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
    detail: "Linked sarah@acme.com · 1 company, 1 open deal · owner: Alex Rivera",
    calendar: "Shared Sales Calendar",
    timeAgo: "2m ago",
  },
  {
    id: "2",
    status: "cancelled",
    badgeLabel: "Cancelled",
    badgeClass: "badge-amber",
    title: "Weekly Onboarding Check-in",
    detail: "Deleted in Outlook · synced cancellation to HubSpot meeting #432181",
    beforeAfter: { before: "Scheduled", after: "Canceled" },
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
];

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
    quote:
      'Having to re-login every single day is annoying. Generating "leads" that are just internal emails is frustrating.',
    author: "Totten, M.",
    rating: 2,
    year: 2025,
    solvedBy: "No add-in + excluded domains",
  },
];

const FAQ_ITEMS = [
  {
    q: "Why does HubSpot show an 'unverified app' prompt?",
    a: "HubSpot displays that confirmation screen (asking you to type 'I accept the risk') for every new OAuth app until it completes Marketplace review. You can safely test SyncPulse on a free HubSpot CRM portal or developer sandbox first.",
  },
  {
    q: "Does SyncPulse ever modify or delete my Outlook calendar?",
    a: "No. SyncPulse only requests read-only calendar access from Microsoft. Your Outlook events are never edited or deleted.",
  },
  {
    q: "Will this create junk contacts in HubSpot?",
    a: "Only if you turn Auto-Create Contacts on. By default it's off, internal domains are excluded, and solo/all-day OOO blocks are skipped.",
  },
  {
    q: "How do I disconnect or remove my data?",
    a: "Click Disconnect on either HubSpot or Microsoft inside the dashboard at any time. Your stored tokens are immediately removed and background syncing stops.",
  },
];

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
  const [openFaqIdx, setOpenFaqIdx] = useState<number | null>(0);
  const [liveTenants, setLiveTenants] = useState<number | null>(null);
  const [previewFilter, setPreviewFilter] = useState<PreviewFilter>("all");
  const [previewSearch, setPreviewSearch] = useState("");
  const [betaEmail, setBetaEmail] = useState("");
  const [betaState, setBetaState] = useState<"idle" | "submitting" | "done" | "error">("idle");
  const [betaMessage, setBetaMessage] = useState("");

  useEffect(() => {
    fetch("/api/health")
      .then((r) => (r.ok ? r.json() : null))
      .then((data) => {
        if (data && typeof data.tenants === "number" && data.tenants > 0) {
          setLiveTenants(data.tenants);
        }
      })
      .catch(() => {
        // non-blocking
      });
  }, []);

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

  async function handleBetaSignup(e: React.FormEvent) {
    e.preventDefault();
    if (!betaEmail.trim()) return;
    setBetaState("submitting");
    setBetaMessage("");
    try {
      const resp = await fetch("/api/beta-signup", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ email: betaEmail.trim(), source: "landing-mid" }),
      });
      const data = await resp.json();
      if (!resp.ok) throw new Error(data.error || "Could not submit email.");
      setBetaState("done");
      setBetaEmail("");
      setBetaMessage("You're on the beta list — we'll send your sandbox setup guide shortly.");
    } catch (err: any) {
      setBetaState("error");
      setBetaMessage(err.message || "Please enter a valid work email.");
    }
  }

  return (
    <div className="landing-page">
      {/* Sticky Header (CTA #1) */}
      <header className="landing-sticky-header">
        <div className="landing-sticky-inner">
          <a href="#top" className="brand" style={{ textDecoration: "none", color: "inherit" }}>
            <div className="brand-icon">
              <Calendar size={18} />
            </div>
            <div>
              <h1>SyncPulse</h1>
              <p>Outlook Calendar ↔ HubSpot</p>
            </div>
          </a>
          <nav className="landing-nav-links">
            <a href="#features">Features</a>
            <a href="#how-it-works">How It Works</a>
            <a href="#pricing">Pricing</a>
            <a href="#security">Security</a>
            <a href="#faq">FAQ</a>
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

        {/* Hero Section (CTA #2) */}
        <section className="landing-hero">
          <div className="hero-pill">Early Beta · Free during beta</div>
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
                <Link2 size={15} /> Connect HubSpot Free
              </a>
            ) : (
              <button className="btn btn-primary btn-lg" disabled>
                <Link2 size={15} /> HubSpot OAuth (Configure .env)
              </button>
            )}
            <a className="btn btn-lg" href="#sample-preview">
              <Eye size={15} /> See a sample sync
            </a>
          </div>

          <p className="hero-trust-line">
            {liveTenants !== null ? (
              <>
                <span className="live-dot-inline" />{" "}
                <strong>
                  {liveTenants} HubSpot {liveTenants === 1 ? "portal" : "portals"} connected
                </strong>{" "}
                in beta · Built from 1,545 Marketplace reviews.
              </>
            ) : (
              "Built from the top gaps across 1,545 HubSpot App Marketplace reviews."
            )}
          </p>

          {/* Compact 1-line inline beta reassurance */}
          <div className="beta-compact">
            <span>
              <strong>Beta:</strong> HubSpot will show an unverified app prompt. Test free on a sandbox
              portal.{" "}
              <button
                type="button"
                className="beta-inline-link"
                onClick={() => setBetaOpen((v) => !v)}
                aria-expanded={betaOpen}
              >
                {betaOpen ? "Hide" : "Why?"}
              </button>
            </span>
            {betaOpen && (
              <p className="beta-compact-body">
                During beta, HubSpot asks you to type &ldquo;I accept the risk&rdquo; on OAuth until
                Marketplace verification completes — testing on a free HubSpot CRM portal or sandbox is
                completely safe.{" "}
                <a href="#faq" className="beta-inline-link">
                  Read FAQ
                </a>
              </p>
            )}
          </div>
        </section>

        {/* Compact 3-row Interactive Sample Sync Preview */}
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
                    ["all", "All (3)"],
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
                  <span className={`badge preview-status-badge ${item.badgeClass}`}>
                    {item.badgeLabel}
                  </span>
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
                    <span className="preview-detail">{item.detail}</span>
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

        {/* Grouped, Balanced 3x3 Features Section */}
        <section id="features" className="landing-section">
          <div className="section-heading">
            <h3>Built for RevOps &amp; Sales teams</h3>
            <p>Everything native Outlook sync leaves out, in three clear layers.</p>
          </div>

          <div className="feature-groups">
            <div className="feature-group">
              <div className="group-label">Sync</div>
              <div className="group-cards">
                <div className="feature-card">
                  <div className="feature-icon">
                    <RefreshCw size={16} />
                  </div>
                  <div>
                    <h4>Zero Outlook Add-In</h4>
                    <p>Server-side sync across Mac, Windows, Web, and New Outlook.</p>
                  </div>
                </div>
                <div className="feature-card">
                  <div className="feature-icon">
                    <Users size={16} />
                  </div>
                  <div>
                    <h4>Shared &amp; Secondary Calendars</h4>
                    <p>Pick primary, secondary, or shared team demo calendars to sync.</p>
                  </div>
                </div>
                <div className="feature-card">
                  <div className="feature-icon">
                    <Calendar size={16} />
                  </div>
                  <div>
                    <h4>Recurring &amp; Deleted Events</h4>
                    <p>Expands recurring series and marks deleted meetings Canceled.</p>
                  </div>
                </div>
              </div>
            </div>

            <div className="feature-group">
              <div className="group-label">Hygiene</div>
              <div className="group-cards">
                <div className="feature-card">
                  <div className="feature-icon">
                    <Filter size={16} />
                  </div>
                  <div>
                    <h4>CRM Hygiene Controls</h4>
                    <p>Exclude internal domains and block junk contact creation.</p>
                  </div>
                </div>
                <div className="feature-card">
                  <div className="feature-icon">
                    <CalendarOff size={16} />
                  </div>
                  <div>
                    <h4>Skip OOO &amp; Solo Blocks</h4>
                    <p>Keep all-day OOO and solo reminders out of sales KPIs.</p>
                  </div>
                </div>
                <div className="feature-card">
                  <div className="feature-icon">
                    <Building2 size={16} />
                  </div>
                  <div>
                    <h4>Company, Deal &amp; Owner Mapping</h4>
                    <p>Links meetings to Companies, open Deals, and the right Owner.</p>
                  </div>
                </div>
              </div>
            </div>

            <div className="feature-group">
              <div className="group-label">Control</div>
              <div className="group-cards">
                <div className="feature-card">
                  <div className="feature-icon">
                    <Eye size={16} />
                  </div>
                  <div>
                    <h4>Dry-Run Preview</h4>
                    <p>Inspect every create, update, cancel, or skip before syncing.</p>
                  </div>
                </div>
                <div className="feature-card">
                  <div className="feature-icon">
                    <ListChecks size={16} />
                  </div>
                  <div>
                    <h4>Full Audit Log</h4>
                    <p>See exactly why any meeting synced, updated, or was skipped.</p>
                  </div>
                </div>
                <div className="feature-card">
                  <div className="feature-icon">
                    <BellRing size={16} />
                  </div>
                  <div>
                    <h4>Health Alerts</h4>
                    <p>Get flagged the moment an Outlook or HubSpot token expires.</p>
                  </div>
                </div>
              </div>
            </div>
          </div>
        </section>

        {/* How It Works + Lower-Friction Email Capture */}
        <section id="how-it-works" className="landing-section">
          <div className="section-heading">
            <h3>Up and running in 2 minutes</h3>
            <p>Test safely with Dry-Run Preview or Sample Outlook Mode before syncing live.</p>
          </div>
          <div className="steps-grid">
            <div className="step-card">
              <div className="step-num">1</div>
              <h4>Connect HubSpot (OAuth)</h4>
              <p>Authorize your HubSpot portal via OAuth with automatic token refresh.</p>
            </div>
            <div className="step-card">
              <div className="step-num">2</div>
              <h4>Connect Outlook (Read-Only)</h4>
              <p>Connect Microsoft 365 or try Sample Mode to test rules with zero risk.</p>
            </div>
            <div className="step-card">
              <div className="step-num">3</div>
              <h4>Preview &amp; Enable Auto-Sync</h4>
              <p>Verify your Dry-Run Preview, then let scheduled sync keep HubSpot current.</p>
            </div>
          </div>

          <div className="mid-cta-strip">
            <div>
              <strong>Not ready to connect OAuth today?</strong>
              <span>Get beta access and a sandbox setup guide by email — no OAuth needed yet.</span>
            </div>
            {betaState === "done" ? (
              <div className="beta-email-success">
                <CheckCircle2 size={15} /> {betaMessage}
              </div>
            ) : (
              <div className="beta-email-wrap">
                <form className="beta-email-form" onSubmit={handleBetaSignup}>
                  <input
                    className="input"
                    type="email"
                    required
                    placeholder="you@company.com"
                    value={betaEmail}
                    onChange={(e) => setBetaEmail(e.target.value)}
                    aria-label="Work email for beta access"
                  />
                  <button
                    className="btn btn-dark"
                    type="submit"
                    disabled={betaState === "submitting"}
                  >
                    <Mail size={14} />{" "}
                    {betaState === "submitting" ? "Sending..." : "Get beta access"}
                  </button>
                </form>
                <div className="beta-email-microcopy">One setup guide, no spam.</div>
                {betaState === "error" && (
                  <span className="beta-email-error">{betaMessage}</span>
                )}
              </div>
            )}
          </div>
        </section>

        {/* Social Proof: Real HubSpot Marketplace Reviews */}
        <section className="landing-section social-proof">
          <div className="section-heading">
            <h3>The problem, in HubSpot users&apos; own words</h3>
            <p>
              Real reviews of HubSpot&apos;s native Outlook Calendar integration across 1,545 Marketplace
              reviews.
            </p>
          </div>
          <div className="quote-grid">
            {MARKETPLACE_PAIN_QUOTES.map((q) => (
              <figure key={q.author} className="quote-card">
                <Quote size={15} className="quote-icon" />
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
        </section>

        {/* Two-Column Pricing Section */}
        <section id="pricing" className="landing-section">
          <div className="section-heading">
            <h3>Simple, transparent pricing</h3>
            <p>Flat per-portal pricing — no per-seat surprises.</p>
          </div>
          <div className="pricing-grid">
            <div className="pricing-col pricing-col-featured">
              <span className="group-label">During Beta</span>
              <div className="pricing-col-price">
                <span className="price-amount">$0</span>
                <span className="price-period">/ month</span>
              </div>
              <p className="pricing-col-desc">
                Full access while we complete HubSpot App Marketplace verification.
              </p>
              <ul className="pricing-list">
                <li>
                  <CheckCircle2 size={14} color="#15803d" /> Shared, secondary &amp; recurring calendar sync
                </li>
                <li>
                  <CheckCircle2 size={14} color="#15803d" /> CRM hygiene rules, open-deal &amp; owner mapping
                </li>
                <li>
                  <CheckCircle2 size={14} color="#15803d" /> Dry-run preview, full audit log &amp; health alerts
                </li>
              </ul>
            </div>

            <div className="pricing-col">
              <span className="group-label">After Beta</span>
              <div className="pricing-col-price">
                <span className="price-amount">$29–$49</span>
                <span className="price-period">/ portal / mo</span>
              </div>
              <p className="pricing-col-desc">
                Simple per-portal team pricing after Marketplace launch — never billed per seat.
              </p>
              <ul className="pricing-list">
                <li>
                  <CheckCircle2 size={14} color="#15803d" /> Founding beta testers keep 50% off founding pricing
                </li>
                <li>
                  <CheckCircle2 size={14} color="#15803d" /> No credit card required during beta
                </li>
                <li>
                  <CheckCircle2 size={14} color="#15803d" /> Disconnect or cancel in 1 click anytime
                </li>
              </ul>
            </div>
          </div>
        </section>

        {/* Security Section (Plain English, technical details linked to /docs) */}
        <section id="security" className="card security-card landing-section">
          <div className="security-header">
            <div className="feature-icon">
              <ShieldCheck size={18} />
            </div>
            <div>
              <h3>Security &amp; Data Transparency</h3>
              <p>Built for RevOps teams who need strict control over CRM and calendar data.</p>
            </div>
          </div>
          <div className="security-points">
            <div>
              <CheckCircle2 size={15} color="#15803d" />
              <span>
                <strong>Tokens encrypted at rest.</strong> Your HubSpot and Microsoft credentials are never
                stored in plain text.
              </span>
            </div>
            <div>
              <CheckCircle2 size={15} color="#15803d" />
              <span>
                <strong>Read-only Outlook access.</strong> SyncPulse reads selected calendars and never
                edits or deletes your Outlook events.
              </span>
            </div>
            <div>
              <CheckCircle2 size={15} color="#15803d" />
              <span>
                <strong>Isolated per portal, 1-click disconnect.</strong> Each HubSpot account is
                strictly separated, and disconnecting revokes syncing immediately.
              </span>
            </div>
          </div>
          <div className="security-docs-link">
            <a href="/docs#security" target="_blank" rel="noreferrer">
              Read technical security &amp; OAuth scope documentation →
            </a>
          </div>
        </section>

        {/* FAQ Accordion Section */}
        <section id="faq" className="landing-section">
          <div className="section-heading">
            <h3>Frequently asked questions</h3>
          </div>
          <div className="faq-accordion">
            {FAQ_ITEMS.map((item, idx) => {
              const isOpen = openFaqIdx === idx;
              return (
                <div key={item.q} className="faq-item">
                  <button
                    type="button"
                    className="faq-trigger"
                    onClick={() => setOpenFaqIdx(isOpen ? null : idx)}
                    aria-expanded={isOpen}
                  >
                    <span>{item.q}</span>
                    {isOpen ? <ChevronUp size={16} /> : <ChevronDown size={16} />}
                  </button>
                  {isOpen && <p className="faq-answer">{item.a}</p>}
                </div>
              );
            })}
          </div>
        </section>

        {/* Final CTA (CTA #3) */}
        <section className="final-cta-card">
          <h3>Ready to stop babysitting Outlook sync?</h3>
          <p>Test free on a sandbox or live HubSpot portal in under 2 minutes.</p>
          <div className="hero-cta-row">
            {oauthConfigured.hubspot ? (
              <a className="btn btn-primary btn-lg" href="/api/auth/hubspot/start">
                <Link2 size={15} /> Connect HubSpot Free
              </a>
            ) : (
              <button className="btn btn-primary btn-lg" disabled>
                <Link2 size={15} /> HubSpot OAuth (Configure .env)
              </button>
            )}
            <a className="btn btn-lg" href="#sample-preview">
              <Eye size={15} /> See a sample sync
            </a>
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
            <a href="/docs" target="_blank" rel="noreferrer">
              Docs
            </a>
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
