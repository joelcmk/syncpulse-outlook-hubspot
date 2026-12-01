import React, { useState } from "react";
import {
  ArrowRight,
  Calendar,
  Check,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  ExternalLink,
  Eye,
  KeyRound,
  Link2,
  Lock,
  Mail,
  Quote,
  Search,
  ShieldCheck,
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
    badgeClass: "result-created",
    title: "Enterprise Demo — Acme Corp",
    detail: "Linked sarah@acme.com · 1 company, 1 open deal · owner: Alex Rivera",
    calendar: "Shared Sales Calendar",
    timeAgo: "2m ago",
  },
  {
    id: "2",
    status: "cancelled",
    badgeLabel: "Cancelled",
    badgeClass: "result-cancelled",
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
    badgeClass: "result-skipped",
    title: "Internal Engineering Standup",
    detail: "All attendees match Excluded Domains (mycompany.com)",
    calendar: "Primary Calendar",
    timeAgo: "38m ago",
  },
];

const MARKETPLACE_REVIEWS_URL =
  "https://ecosystem.hubspot.com/marketplace/apps/productivity/email/office365-calendar";

const MARKETPLACE_PAIN_QUOTES = [
  {
    quote: "It always disconnects and never lets you know it's not connected.",
    author: "Barkley, R.",
    rating: 1,
    date: "2025",
    fix: "Health alerts + server-side sync",
  },
  {
    quote: "It's not syncing all calendar items and nobody from our team can figure out why.",
    author: "Zautcke, N.",
    rating: 1,
    date: "2025",
    fix: "Audit log explains every skip",
  },
  {
    quote:
      'Having to re-login every single day is annoying. Generating "leads" that are just internal emails is frustrating.',
    author: "Totten, M.",
    rating: 2,
    date: "2025",
    fix: "No add-in + excluded domains",
  },
];

const COMPACT_FEATURES = [
  "Shared & secondary team calendars",
  "Recurring series & deleted event detection",
  "Skip all-day OOO & solo blocks automatically",
  "Company, open Deal & HubSpot Owner mapping",
  "Per-portal tenant isolation & 1-click disconnect",
  "Proactive connection health alerts",
];

const FAQ_ITEMS = [
  {
    q: "Why does HubSpot show an 'unverified app' prompt?",
    a: "HubSpot shows a confirmation screen (asking you to type 'I accept the risk') for every new OAuth app until it reaches 3 active installs and completes Marketplace review. You can safely test SyncPulse on a free HubSpot CRM portal or sandbox first.",
  },
  {
    q: "Will this create junk contacts in HubSpot?",
    a: "Only if you turn Auto-Create Contacts on. By default it's off, internal domains are excluded, and solo or all-day OOO blocks are skipped so your CRM stays clean.",
  },
  {
    q: "Does SyncPulse ever modify or delete my Outlook calendar?",
    a: "No. SyncPulse only requests read-only calendar access from Microsoft (Calendars.Read). Your Outlook events are never edited or deleted.",
  },
  {
    q: "How do I disconnect or remove my data?",
    a: "Click Disconnect on HubSpot or Microsoft inside the dashboard at any time. Your stored tokens are removed immediately and background syncing stops.",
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
  const [openFaqs, setOpenFaqs] = useState<Set<number>>(() => new Set([0, 1]));
  const [previewHighlighted, setPreviewHighlighted] = useState(false);
  const [previewFilter, setPreviewFilter] = useState<PreviewFilter>("all");
  const [previewSearch, setPreviewSearch] = useState("");
  const [betaEmail, setBetaEmail] = useState("");
  const [betaState, setBetaState] = useState<"idle" | "submitting" | "done" | "error">("idle");
  const [betaMessage, setBetaMessage] = useState("");

  const isLocalhost =
    typeof window !== "undefined" &&
    (window.location.hostname === "localhost" || window.location.hostname === "127.0.0.1");
  const showLocalDevFallback = !isProduction && isLocalhost;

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

  function scrollToPreview(e: React.MouseEvent<HTMLAnchorElement>) {
    e.preventDefault();
    const el = document.getElementById("sample-preview");
    if (el) {
      el.scrollIntoView({ behavior: "smooth", block: "center" });
      setPreviewHighlighted(true);
      window.setTimeout(() => setPreviewHighlighted(false), 1600);
    }
  }

  function jumpToUnverifiedFaq(e: React.MouseEvent<HTMLAnchorElement>) {
    e.preventDefault();
    setOpenFaqs((prev) => new Set(prev).add(0));
    const el = document.getElementById("faq");
    if (el) el.scrollIntoView({ behavior: "smooth", block: "start" });
  }

  function toggleFaq(idx: number) {
    setOpenFaqs((prev) => {
      const next = new Set(prev);
      if (next.has(idx)) next.delete(idx);
      else next.add(idx);
      return next;
    });
  }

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
      setBetaMessage("Check your inbox for the sandbox guide.");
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
            <a className="btn btn-lg" href="#sample-preview" onClick={scrollToPreview}>
              <Eye size={15} /> See a sample sync
            </a>
          </div>

          <p className="hero-trust-line">
            No credit card required · Built from 1,545 HubSpot App Marketplace reviews.
          </p>

          <p className="hero-beta-line">
            Free during beta while we complete Marketplace verification. Test on a sandbox portal first.{" "}
            <a href="#faq" onClick={jumpToUnverifiedFaq} className="beta-inline-link">
              Why?
            </a>
          </p>
        </section>

        {/* Browser-Framed Interactive Sample Sync Preview */}
        <section
          id="sample-preview"
          className={`preview-frame ${previewHighlighted ? "preview-highlight" : ""}`}
        >
          <div className="browser-chrome">
            <div className="browser-dots">
              <span className="dot red" />
              <span className="dot amber" />
              <span className="dot green" />
            </div>
            <div className="browser-address">
              <Lock size={11} /> syncpulse-outlook-hubspot.vercel.app/audit-log
            </div>
            <span className="live-pill">Sample data</span>
          </div>

          <div className="preview-bar">
            <div className="preview-bar-left">
              <span className="preview-bar-title">Sync Audit Log</span>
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
              <div className="preview-filter-pills" role="tablist" aria-label="Filter by status">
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
                    role="tab"
                    aria-selected={previewFilter === key}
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
                  <span className={`result-badge ${item.badgeClass}`}>
                    <span className="result-dot" />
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

        {/* Features: 3 Hero Differentiators with Real UI Crops + Compact Checklist */}
        <section id="features" className="landing-section">
          <div className="section-heading">
            <h3>Built for RevOps &amp; Sales teams</h3>
            <p>The three things native Outlook sync gets wrong, solved cleanly.</p>
          </div>

          <div className="spotlight-grid">
            <div className="spotlight-card">
              <div className="mini-ui">
                <div className="mini-ui-row">
                  <span className="mini-ui-dot green" />
                  <strong>Microsoft 365 OAuth</strong>
                  <span className="mini-ui-tag">Auto-refresh</span>
                </div>
                <div className="mini-ui-sub">Mac · Windows · Web · New Outlook</div>
              </div>
              <h4>No Outlook Add-In</h4>
              <p>
                Runs 100% server-side on Microsoft Graph. Set it once, close the tab, and stop fighting
                daily sidebar re-logins.
              </p>
            </div>

            <div className="spotlight-card">
              <div className="mini-ui">
                <div className="mini-ui-row">
                  <span>Exclude domains</span>
                  <span className="mini-ui-code">mycompany.com</span>
                </div>
                <div className="mini-ui-row">
                  <span>Auto-create contacts</span>
                  <span className="mini-ui-off">OFF</span>
                </div>
              </div>
              <h4>CRM Hygiene Controls</h4>
              <p>
                Keep internal meetings, OOO blocks, solo reminders, and unknown attendees from polluting
                HubSpot reports.
              </p>
            </div>

            <div className="spotlight-card">
              <div className="mini-ui">
                <div className="mini-ui-row">
                  <span className="mini-ui-dot blue" />
                  <strong>Dry-Run Preview</strong>
                  <span className="mini-ui-tag">0 CRM writes</span>
                </div>
                <div className="mini-ui-sub">Would create 2 · cancel 1 · skip 3</div>
              </div>
              <h4>Dry-Run &amp; Audit Log</h4>
              <p>
                Preview every change before syncing, and inspect an exact skip reason whenever a meeting
                doesn&apos;t appear in HubSpot.
              </p>
            </div>
          </div>

          <div className="checklist-box">
            <div className="checklist-title">Also included out of the box</div>
            <ul className="compact-checklist">
              {COMPACT_FEATURES.map((feat) => (
                <li key={feat}>
                  <Check size={14} className="checklist-check" />
                  <span>{feat}</span>
                </li>
              ))}
            </ul>
          </div>
        </section>

        {/* How It Works + Lower-Friction Email Capture */}
        <section id="how-it-works" className="landing-section">
          <div className="section-heading">
            <h3>Up and running in 2 minutes</h3>
            <p>Connect once, verify with Dry-Run Preview, then close the tab.</p>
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
              <p>
                Authorize Microsoft 365 read-only calendar access.{" "}
                <span className="step-alt">Prefer zero setup? Try Sample Mode first.</span>
              </p>
            </div>
            <div className="step-card">
              <div className="step-num">3</div>
              <h4>Preview &amp; Enable Auto-Sync</h4>
              <p>Verify your rules with Dry-Run Preview, then let background sync run every 5 minutes.</p>
            </div>
          </div>

          <div className="mid-cta-strip">
            <div>
              <strong>Not ready to connect OAuth today?</strong>
              <span>Get the sandbox setup guide and early beta invite by email.</span>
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
                    placeholder="Work email"
                    value={betaEmail}
                    onChange={(e) => setBetaEmail(e.target.value)}
                    aria-label="Work email"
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
              Real complaints from HubSpot&apos;s native Outlook Calendar listing (
              <a
                href={MARKETPLACE_REVIEWS_URL}
                target="_blank"
                rel="noreferrer"
                className="source-link"
              >
                Source: HubSpot App Marketplace <ExternalLink size={11} />
              </a>
              ).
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
                    <span className="quote-stars-muted">{"★".repeat(5 - q.rating)}</span> · {q.date}
                  </span>
                  <a
                    href={MARKETPLACE_REVIEWS_URL}
                    target="_blank"
                    rel="noreferrer"
                    className="quote-source"
                  >
                    HubSpot App Marketplace ↗
                  </a>
                </figcaption>
                <div className="quote-solved">
                  <CheckCircle2 size={13} /> Fix: {q.fix}
                </div>
              </figure>
            ))}
          </div>
        </section>

        {/* Two-Column Pricing Section */}
        <section id="pricing" className="landing-section">
          <div className="section-heading">
            <h3>Simple, transparent pricing</h3>
            <p>Flat per-portal pricing — never billed per seat.</p>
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
                <span className="price-amount">$39</span>
                <span className="price-period">/ portal / mo</span>
              </div>
              <p className="pricing-col-desc">
                One flat rate per HubSpot portal — unlimited calendars and synced meetings.
              </p>
              <ul className="pricing-list">
                <li>
                  <CheckCircle2 size={14} color="#15803d" /> Early beta testers get 50% off for 12 months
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

        {/* Security Section (Concrete, Plain English) */}
        <section id="security" className="card security-card landing-section">
          <div className="security-header">
            <div className="feature-icon">
              <ShieldCheck size={18} />
            </div>
            <div>
              <h3>Security &amp; Data Handling</h3>
              <p>Clear answers for RevOps and IT security reviews.</p>
            </div>
          </div>
          <div className="security-points">
            <div>
              <CheckCircle2 size={15} color="#15803d" />
              <span>
                <strong>What is encrypted:</strong> HubSpot and Microsoft OAuth access and refresh tokens are
                encrypted at rest (never stored in plain text).
              </span>
            </div>
            <div>
              <CheckCircle2 size={15} color="#15803d" />
              <span>
                <strong>Where data is hosted:</strong> US-East cloud infrastructure on Vercel and Neon
                PostgreSQL, strictly isolated per HubSpot portal.
              </span>
            </div>
            <div>
              <CheckCircle2 size={15} color="#15803d" />
              <span>
                <strong>Retention &amp; read-only access:</strong> SyncPulse never edits Outlook events;
                sync logs retain the latest 200 entries per portal and can be cleared or disconnected in 1
                click.
              </span>
            </div>
          </div>
          <div className="security-docs-link">
            <a href="/docs#security" target="_blank" rel="noreferrer">
              Read technical security &amp; OAuth scope documentation →
            </a>
          </div>
        </section>

        {/* FAQ Accordion (First two open by default) */}
        <section id="faq" className="landing-section">
          <div className="section-heading">
            <h3>Frequently asked questions</h3>
          </div>
          <div className="faq-accordion">
            {FAQ_ITEMS.map((item, idx) => {
              const isOpen = openFaqs.has(idx);
              return (
                <div key={item.q} className="faq-item">
                  <button
                    type="button"
                    className="faq-trigger"
                    onClick={() => toggleFaq(idx)}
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
            <a className="btn btn-lg" href="#sample-preview" onClick={scrollToPreview}>
              <Eye size={15} /> See a sample sync
            </a>
          </div>
        </section>

        {/* Local Dev Fallback — strictly localhost only, never ships to production */}
        {showLocalDevFallback && (
          <section className="card" style={{ marginTop: 24 }}>
            <div className="card-header" style={{ marginBottom: 10 }}>
              <div>
                <h4 className="card-title">
                  <Lock size={15} /> Localhost Development Fallback
                </h4>
                <p className="card-sub">Only rendered on localhost — connect with a Private App token.</p>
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

        {/* B2B Footer */}
        <footer className="landing-footer">
          <span>© {new Date().getFullYear()} SyncPulse — Outlook Calendar ↔ HubSpot</span>
          <div className="landing-footer-links">
            <a href="/docs" target="_blank" rel="noreferrer">
              Docs
            </a>
            <a href="/docs#changelog" target="_blank" rel="noreferrer">
              Changelog
            </a>
            <a href="/api/health" target="_blank" rel="noreferrer">
              Status
            </a>
            <a href="mailto:support@syncpulse.app">support@syncpulse.app</a>
            <a href="/privacy" target="_blank" rel="noreferrer">
              Privacy
            </a>
            <a href="/terms" target="_blank" rel="noreferrer">
              Terms
            </a>
          </div>
        </footer>
      </div>
    </div>
  );
}
