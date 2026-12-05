import React from "react";
import {
  ArrowLeft,
  ArrowRight,
  ExternalLink,
  Link2,
  Mail,
  PlayCircle,
} from "lucide-react";
import PulseLogo from "./PulseLogo";

interface BetaGuidePageProps {
  isConnected: boolean;
  onNavigateHome: () => void;
}

const LOOM_WALKTHROUGH_URL =
  "https://www.loom.com/share/37f754ba75304e899644a40202766bef";

interface GuideStep {
  number: string;
  title: string;
  duration: string;
  body: string;
}

const GUIDE_STEPS: GuideStep[] = [
  {
    number: "1",
    title: "Connect HubSpot",
    duration: "30 sec",
    body: "Sandbox or live portal.",
  },
  {
    number: "2",
    title: "Preview a sample sync",
    duration: "30 sec",
    body: "See exactly what would sync.",
  },
  {
    number: "3",
    title: "Connect calendar and sync",
    duration: "60 sec",
    body: "Preview with your real meetings, then click Sync Now.",
  },
];

const FEEDBACK_MAILTO =
  "mailto:support@getsyncpulse.app?subject=" +
  encodeURIComponent("SyncPulse Early Beta Feedback") +
  "&body=" +
  encodeURIComponent(
    [
      "Hi Joel,",
      "",
      "Here's what was confusing or stood out while testing SyncPulse:",
      "- ",
      "",
    ].join("\n")
  );

export default function BetaGuidePage({
  isConnected,
  onNavigateHome,
}: BetaGuidePageProps) {
  return (
    <div className="guide-page">
      {/* Sticky Top Header */}
      <header className="landing-sticky-header">
        <div className="landing-sticky-inner">
          <a
            href="/"
            className="brand"
            style={{ textDecoration: "none", color: "inherit" }}
            onClick={(e) => {
              e.preventDefault();
              onNavigateHome();
            }}
          >
            <div className="brand-icon">
              <PulseLogo size={32} />
            </div>
            <div>
              <h1>SyncPulse</h1>
              <p>Early Beta Quick-Start Guide</p>
            </div>
          </a>

          <div className="guide-header-actions">
            <button type="button" className="btn" onClick={onNavigateHome}>
              <ArrowLeft size={14} />
              {isConnected ? "Back to Dashboard" : "Back to Home"}
            </button>
          </div>
        </div>
      </header>

      <main className="guide-container">
        {/* Hero */}
        <section className="guide-hero">
          <p className="guide-eyebrow">Early Beta · About 2 minutes total</p>
          <h1 className="guide-title">Test SyncPulse Safely in 3 Quick Steps</h1>

          <div className="guide-hero-cta">
            {isConnected ? (
              <button
                type="button"
                className="btn btn-primary"
                onClick={onNavigateHome}
              >
                Open Your Dashboard
                <ArrowRight size={14} />
              </button>
            ) : (
              <a href="/api/auth/hubspot/start" className="btn btn-primary">
                <Link2 size={14} />
                Connect HubSpot Free
                <ArrowRight size={14} />
              </a>
            )}
          </div>

          <p className="guide-safety-line">
            Read-only calendar, no email access. Preview first, nothing writes until you click Sync
            Now. Encrypted, 1-click disconnect.
          </p>

          {!isConnected && (
            <p className="guide-cta-footnote">
              You&apos;ll see HubSpot&apos;s standard unverified app screen. That&apos;s expected
              in beta.
            </p>
          )}

          <div className="guide-video-row">
            <a
              href={LOOM_WALKTHROUGH_URL}
              target="_blank"
              rel="noreferrer"
              className="guide-video-link"
            >
              <PlayCircle size={14} />
              Or watch the 2-min walkthrough
              <ExternalLink size={12} />
            </a>
          </div>
        </section>

        {/* Simple 3-Step Flow */}
        <section className="guide-steps-section">
          <div className="guide-section-header">
            <h2>How it works</h2>
          </div>

          <ol className="guide-steps-list">
            {GUIDE_STEPS.map((step) => (
              <li key={step.number} className="guide-step-card">
                <div className="guide-step-top">
                  <span className="guide-step-circle" aria-hidden="true">
                    {step.number}
                  </span>
                  <div className="guide-step-body">
                    <div className="guide-step-meta">
                      <h3 className="guide-step-title">{step.title}</h3>
                      <span className="guide-step-time">{step.duration}</span>
                    </div>
                    <p className="guide-step-summary">{step.body}</p>
                  </div>
                </div>
              </li>
            ))}
          </ol>

          <div className="guide-steps-cta">
            {isConnected ? (
              <button
                type="button"
                className="btn btn-primary"
                onClick={onNavigateHome}
              >
                Open Your Dashboard
                <ArrowRight size={14} />
              </button>
            ) : (
              <a href="/api/auth/hubspot/start" className="btn btn-primary">
                <Link2 size={14} />
                Connect HubSpot Free
                <ArrowRight size={14} />
              </a>
            )}
          </div>
        </section>

        {/* Feedback Box */}
        <section className="guide-feedback-card">
          <div className="guide-feedback-copy">
            <h2>Done? Tell us what was confusing.</h2>
          </div>
          <div className="guide-feedback-actions">
            <a href={FEEDBACK_MAILTO} className="btn btn-primary">
              <Mail size={15} />
              Send Quick Beta Feedback
            </a>
            <a href="/docs#security" target="_blank" rel="noreferrer" className="btn">
              Security &amp; Scopes Doc
              <ExternalLink size={13} />
            </a>
          </div>
        </section>
      </main>
    </div>
  );
}
