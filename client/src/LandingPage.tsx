import React, { useState } from "react";
import {
  Activity,
  ArrowRight,
  Check,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Clock,
  ExternalLink,
  Eye,
  Filter,
  KeyRound,
  Link2,
  ListChecks,
  Lock,
  Mail,
  RefreshCw,
  Search,
  Server,
  ShieldCheck,
} from "lucide-react";
import PulseLogo from "./PulseLogo";

interface LandingPageProps {
  oauthConfigured: { hubspot: boolean; microsoft: boolean };
  isProduction: boolean;
  banner: { type: "error" | "success" | "info"; text: string } | null;
  onDismissBanner: () => void;
  hsToken: string;
  onHsTokenChange: (val: string) => void;
  onConnectToken: (e: React.FormEvent) => void;
  busy: string | null;
  onOpenGuide: () => void;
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
    initials: "RB",
    avatarClass: "quote-avatar-slate",
    rating: 1,
    date: "2025",
    fix: "Health alerts + server-side sync",
  },
  {
    quote: "It's not syncing all calendar items and nobody from our team can figure out why.",
    author: "Zautcke, N.",
    initials: "NZ",
    avatarClass: "quote-avatar-teal",
    rating: 1,
    date: "2025",
    fix: "Audit log explains every skip",
  },
  {
    quote:
      'Having to re-login every single day is annoying. Generating "leads" that are just internal emails is frustrating.',
    author: "Totten, M.",
    initials: "MT",
    avatarClass: "quote-avatar-indigo",
    rating: 2,
    date: "2025",
    fix: "No add-in + excluded domains",
  },
];

const DRY_RUN_PREVIEW_ITEMS = [
  {
    id: "dr-1",
    action: "Will Create",
    badgeClass: "result-created",
    title: "Q3 Renewal Review — Northstar",
    detail: "Matches kim@northstar.io → Northstar Logistics · Open Deal ($48k)",
    rule: "Deal & owner mapped",
  },
  {
    id: "dr-2",
    action: "Will Cancel",
    badgeClass: "result-cancelled",
    title: "Pricing Walkthrough (Rescheduled)",
    detail: "Removed in Outlook Shared Sales Calendar → updates HubSpot #439104",
    rule: "Cancellation sync",
  },
  {
    id: "dr-3",
    action: "Will Skip",
    badgeClass: "result-skipped",
    title: "Alex OOO — Dental Appointment",
    detail: "0 external attendees · all-day/solo block excluded from CRM",
    rule: "Hygiene rule",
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
    a: "This is normal for every new HubSpot app. HubSpot shows this confirmation until an app has 3 active installs and completes Marketplace review. You can safely test SyncPulse on a free CRM portal or sandbox first.",
  },
  {
    q: "Will this create junk contacts in HubSpot?",
    a: "Only if you turn Auto-Create Contacts on. By default it's off, and your company's email domain is excluded, so coworkers never become contacts. Meetings with no external attendees and all-day out-of-office blocks are skipped too, so your CRM stays clean.",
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
  onOpenGuide,
}: LandingPageProps) {
  const [openFaq, setOpenFaq] = useState<number | null>(0);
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
    setOpenFaq(0);
    const el = document.getElementById("faq");
    if (el) el.scrollIntoView({ behavior: "smooth", block: "start" });
  }

  function toggleFaq(idx: number) {
    setOpenFaq((prev) => (prev === idx ? null : idx));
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
      {/* Sticky Header */}
      <header className="landing-sticky-header">
        <div className="landing-sticky-inner">
          <a href="#top" className="brand" style={{ textDecoration: "none", color: "inherit" }}>
            <div className="brand-icon">
              <PulseLogo size={32} />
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
            <a
              href="/guide"
              onClick={(e) => {
                e.preventDefault();
                onOpenGuide();
              }}
            >
              Beta Guide
            </a>
            {oauthConfigured.hubspot && (
              <a className="btn btn-primary btn-sm" href="/api/auth/hubspot/start">
                <Link2 size={13} /> Connect HubSpot
              </a>
            )}
          </nav>
        </div>
      </header>

      {/* Band 1: White — Hero + Bigger Audit Log Preview */}
      <div id="top" className="band band-white">
        <div className="band-inner band-inner-hero">
          {banner && (
            <div className={`banner banner-${banner.type}`} style={{ marginBottom: 24 }}>
              <span>{banner.text}</span>
              <button className="btn btn-sm" onClick={onDismissBanner}>
                Dismiss
              </button>
            </div>
          )}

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

          {/* Larger, Roomier Browser-Framed Audit Log */}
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
                <Lock size={12} /> getsyncpulse.app/audit-log
              </div>
              <span className="live-pill">Sample data</span>
            </div>

            <div className="preview-bar">
              <div className="preview-bar-left">
                <span className="preview-bar-title">Sync Audit Log</span>
              </div>
              <div className="preview-controls">
                <div className="preview-search">
                  <Search size={14} />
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
                            <ArrowRight size={12} />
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
        </div>
      </div>

      {/* Band 2: Warm Gray — Built for RevOps (Simplified 3 Cards + Checklist) */}
      <section id="features" className="band band-warm">
        <div className="band-inner">
          <div className="section-heading">
            <h3>Built for RevOps &amp; Sales teams</h3>
            <p>The three things native Outlook sync gets wrong, solved cleanly.</p>
          </div>

          <div className="spotlight-grid">
            <div className="spotlight-card">
              <div className="spotlight-icon">
                <RefreshCw size={22} />
              </div>
              <h4>No Outlook Add-In</h4>
              <p>Server-side Microsoft Graph sync across Mac, Windows, Web, and New Outlook.</p>
            </div>

            <div className="spotlight-card">
              <div className="spotlight-icon">
                <Filter size={22} />
              </div>
              <h4>CRM Hygiene Controls</h4>
              <p>Exclude internal domains, skip OOO blocks, and stop junk contact creation.</p>
            </div>

            <div className="spotlight-card">
              <div className="spotlight-icon">
                <ListChecks size={22} />
              </div>
              <h4>Dry-Run &amp; Audit Log</h4>
              <p>Preview every change before syncing and see why any meeting was skipped.</p>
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
        </div>
      </section>

      {/* Band 3: White — How It Works + Email Capture */}
      <section id="how-it-works" className="band band-white">
        <div className="band-inner">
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

          {/* Second Product Visual: Cropped Health & Dry-Run Preview */}
          <div className="secondary-visual-frame" aria-label="Health and Dry-Run Preview product preview">
            <div className="secondary-visual-header">
              <div className="secondary-visual-title">
                <Activity size={15} className="secondary-visual-icon" />
                <span>Health &amp; Dry-Run Preview</span>
                <span className="dryrun-mode-pill">Dry-Run Mode · 0 CRM writes</span>
              </div>
              <span className="dryrun-autosync-pill">
                <Clock size={12} /> Auto-Sync Active (5m)
              </span>
            </div>

            <div className="secondary-health-strip">
              <div className="secondary-health-card">
                <span className="secondary-health-label">HubSpot Portal</span>
                <div className="secondary-health-val">
                  <span className="stat-dot dot-green" />
                  <strong>Healthy</strong>
                </div>
                <span className="secondary-health-sub">OAuth token auto-refreshed · 1m ago</span>
              </div>
              <div className="secondary-health-card">
                <span className="secondary-health-label">Microsoft 365</span>
                <div className="secondary-health-val">
                  <span className="stat-dot dot-green" />
                  <strong>Healthy</strong>
                </div>
                <span className="secondary-health-sub">Read-only · 3 shared calendars</span>
              </div>
              <div className="secondary-health-card">
                <span className="secondary-health-label">Dry-Run Result</span>
                <div className="secondary-health-val">
                  <strong>2 sync · 1 skip</strong>
                </div>
                <span className="secondary-health-sub">0 errors · Auto-create contacts OFF</span>
              </div>
            </div>

            <div className="secondary-dryrun-list">
              {DRY_RUN_PREVIEW_ITEMS.map((item) => (
                <div key={item.id} className="secondary-dryrun-row">
                  <span className={`result-badge result-badge-sm ${item.badgeClass}`}>
                    <span className="result-dot" />
                    {item.action}
                  </span>
                  <div className="secondary-dryrun-body">
                    <strong>{item.title}</strong>
                    <span>{item.detail}</span>
                  </div>
                  <span className="preview-tag">{item.rule}</span>
                </div>
              ))}
            </div>

            <div className="secondary-visual-footer">
              <span>Preview verifies every rule before a single HubSpot record is touched.</span>
              <span className="dryrun-passed-pill">
                <CheckCircle2 size={13} /> Ready for background sync
              </span>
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
                {betaState === "error" && <span className="beta-email-error">{betaMessage}</span>}
              </div>
            )}
          </div>
        </div>
      </section>

      {/* Band 4: Warm Gray — Real Marketplace Pain Quotes */}
      <section className="band band-warm">
        <div className="band-inner">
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
                <div className="quote-card-top">
                  <div className="quote-stars" aria-label={`${q.rating} out of 5 stars`}>
                    <span className="quote-stars-filled">{"★".repeat(q.rating)}</span>
                    <span className="quote-stars-muted">{"★".repeat(5 - q.rating)}</span>
                  </div>
                  <a
                    href={MARKETPLACE_REVIEWS_URL}
                    target="_blank"
                    rel="noreferrer"
                    className="quote-platform-badge"
                    title="View on HubSpot App Marketplace"
                  >
                    <svg width="13" height="13" viewBox="0 0 24 24" fill="none" aria-hidden="true">
                      <circle cx="12" cy="12" r="4" stroke="#e0472f" strokeWidth="2.2" />
                      <circle cx="19" cy="6" r="2.2" fill="#e0472f" />
                      <circle cx="5.5" cy="18" r="2.2" fill="#e0472f" />
                      <circle cx="19" cy="18" r="2.2" fill="#e0472f" />
                      <path
                        d="M14.8 9.2L17.4 7.3M9.2 14.8L7.1 16.6M14.8 14.8L17.4 16.6"
                        stroke="#e0472f"
                        strokeWidth="2"
                        strokeLinecap="round"
                      />
                    </svg>
                    <span>HubSpot Marketplace</span>
                  </a>
                </div>
                <blockquote>&ldquo;{q.quote}&rdquo;</blockquote>
                <figcaption className="quote-author-row">
                  <div className={`quote-avatar ${q.avatarClass}`} aria-hidden="true">
                    {q.initials}
                  </div>
                  <div className="quote-author-meta">
                    <span className="quote-author">{q.author}</span>
                    <span className="quote-meta-sub">Verified Marketplace review · {q.date}</span>
                  </div>
                </figcaption>
                <div className="quote-solved">
                  <CheckCircle2 size={13} /> Fix: {q.fix}
                </div>
              </figure>
            ))}
          </div>
        </div>
      </section>

      {/* Band 5: White — Pricing (Flipped Emphasis to $39 Card) */}
      <section id="pricing" className="band band-white">
        <div className="band-inner">
          <div className="section-heading">
            <h3>Simple, transparent pricing</h3>
            <p>Flat per-portal pricing — never billed per seat.</p>
          </div>
          <div className="pricing-grid">
            <div className="pricing-col">
              <span className="group-label">During Beta</span>
              <div className="pricing-col-price">
                <span className="price-amount">$0</span>
                <span className="price-period">/ month</span>
              </div>
              <div className="price-model-note">Per portal · unlimited users during beta</div>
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

            <div className="pricing-col pricing-col-featured">
              <div className="pricing-badge-row">
                <span className="group-label">After Beta</span>
                <span className="popular-pill">Most popular after beta</span>
              </div>
              <div className="pricing-col-price">
                <span className="price-amount">$39</span>
                <span className="price-period">/ portal / mo</span>
              </div>
              <div className="price-model-note">Flat per portal · unlimited users &amp; calendars</div>
              <p className="pricing-col-desc">
                One predictable rate for your whole team — no per-seat surprises.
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
        </div>
      </section>

      {/* Band 6: Warm Gray — 3-Column Security + FAQ */}
      <section id="security" className="band band-warm">
        <div className="band-inner">
          <div className="section-heading security-heading">
            <span className="security-eyebrow">Security</span>
            <h3>Security &amp; Data Handling</h3>
            <p>Clear answers for RevOps and IT security reviews.</p>
          </div>

          <div className="security-grid">
            <div className="security-col">
              <div className="spotlight-icon security-icon">
                <Lock size={20} strokeWidth={2.25} />
              </div>
              <h4>Encryption</h4>
              <ul className="security-list">
                <li>
                  <strong>AES-256 at rest</strong>, TLS 1.2+ in transit.
                </li>
                <li>
                  <strong>Tokens never logged</strong> in plain text.
                </li>
                <li>
                  <strong>Signed, HttpOnly sessions</strong> enforced.
                </li>
              </ul>
              <div className="security-card-footer">
                <span className="security-tag">No email bodies</span>
              </div>
            </div>
            <div className="security-col">
              <div className="spotlight-icon security-icon">
                <Server size={20} strokeWidth={2.25} />
              </div>
              <h4>Hosting</h4>
              <ul className="security-list">
                <li>
                  <strong>US-East</strong> on Vercel + Neon Postgres.
                </li>
                <li>
                  <strong>Data isolated</strong> per HubSpot portal.
                </li>
                <li>
                  <strong>No shared credentials</strong> across portals.
                </li>
              </ul>
              <div className="security-card-footer">
                <span className="security-tag">Per-portal isolation</span>
              </div>
            </div>
            <div className="security-col">
              <div className="spotlight-icon security-icon">
                <ShieldCheck size={20} strokeWidth={2.25} />
              </div>
              <h4>Retention &amp; Read-Only</h4>
              <ul className="security-list">
                <li>
                  <strong>Read-only</strong> on Outlook.
                </li>
                <li>
                  <strong>Logs hold metadata only:</strong> last 200 entries.
                </li>
                <li>
                  <strong>One-click clear</strong> or disconnect anytime.
                </li>
              </ul>
              <div className="security-card-footer">
                <span className="security-tag">One-click disconnect</span>
              </div>
            </div>
          </div>

          <div className="security-scope-note">
            <ShieldCheck size={16} aria-hidden="true" />
            <span>
              <strong>Minimum Outlook scope:</strong> <code>Calendars.Read.</code> No email
              bodies stored.
            </span>
          </div>

          <div className="security-docs-center">
            <a href="/docs#security" target="_blank" rel="noreferrer">
              Read technical security &amp; OAuth scope documentation →
            </a>
          </div>

          {/* FAQ Accordion */}
          <div id="faq" className="faq-block">
            <div className="section-heading faq-heading">
              <h3>Frequently asked questions</h3>
              <p>Everything to know before you connect Outlook.</p>
            </div>
            <div className="faq-accordion">
              {FAQ_ITEMS.map((item, idx) => {
                const isOpen = openFaq === idx;
                return (
                  <div key={item.q} className={`faq-item${isOpen ? " is-open" : ""}`}>
                    <button
                      type="button"
                      className="faq-trigger"
                      onClick={() => toggleFaq(idx)}
                      aria-expanded={isOpen}
                    >
                      <span className="faq-question">{item.q}</span>
                      <span className="faq-chevron" aria-hidden="true">
                        {isOpen ? <ChevronUp size={18} /> : <ChevronDown size={18} />}
                      </span>
                    </button>
                    {isOpen && <p className="faq-answer">{item.a}</p>}
                  </div>
                );
              })}
              <div className="faq-support">
                Still have a question?{" "}
                <a href="mailto:support@getsyncpulse.app">Contact support</a>.
              </div>
            </div>
          </div>
        </div>
      </section>

      {/* Band 7: Solid Navy Final CTA */}
      <section className="band band-navy">
        <div className="band-inner final-cta-navy">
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
            <a className="btn btn-navy-ghost btn-lg" href="#sample-preview" onClick={scrollToPreview}>
              <Eye size={15} /> See a sample sync
            </a>
          </div>
        </div>
      </section>

      {/* Local Dev Fallback — strictly localhost only */}
      {showLocalDevFallback && (
        <div className="band band-white">
          <div className="band-inner" style={{ paddingTop: 24, paddingBottom: 0 }}>
            <section className="card">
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
          </div>
        </div>
      )}

      {/* Multi-Column B2B Footer */}
      <footer className="band band-white footer-band">
        <div className="band-inner footer-grid">
          <div className="footer-brand-col">
            <div className="brand">
              <div className="brand-icon">
                <PulseLogo size={32} />
              </div>
              <div>
                <h1>SyncPulse</h1>
                <p>Outlook Calendar ↔ HubSpot</p>
              </div>
            </div>
            <p className="footer-tagline">
              Server-side Outlook Calendar sync with CRM hygiene rules and a full audit log.
            </p>
          </div>

          <div className="footer-col">
            <h5>Product</h5>
            <a href="#features">Features</a>
            <a href="#pricing">Pricing</a>
            <a
              href="/guide"
              onClick={(e) => {
                e.preventDefault();
                onOpenGuide();
              }}
            >
              Beta Quick-Start Guide
            </a>
            <a href="/docs" target="_blank" rel="noreferrer">
              Docs
            </a>
            <a href="/docs#changelog" target="_blank" rel="noreferrer">
              Changelog
            </a>
            <a href="/api/health" target="_blank" rel="noreferrer">
              Status
            </a>
          </div>

          <div className="footer-col">
            <h5>Legal</h5>
            <a href="/privacy" target="_blank" rel="noreferrer">
              Privacy Policy
            </a>
            <a href="/terms" target="_blank" rel="noreferrer">
              Terms of Service
            </a>
            <a href="/docs#security" target="_blank" rel="noreferrer">
              Security &amp; Scopes
            </a>
          </div>

          <div className="footer-col">
            <h5>Contact</h5>
            <a href="mailto:support@getsyncpulse.app">support@getsyncpulse.app</a>
            <a href="#how-it-works">Get Beta Access</a>
            <a href="#faq">FAQ</a>
          </div>
        </div>
        <div className="band-inner footer-bottom">
          <span>© {new Date().getFullYear()} SyncPulse. All rights reserved.</span>
          <span>Hosted in US-East · Read-only Outlook sync</span>
        </div>
      </footer>
    </div>
  );
}
