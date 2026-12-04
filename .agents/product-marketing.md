# Product Marketing Context

**Document version:** v1
**Last updated:** 2026-12-02

## Product Overview
**One-liner:** Server-side Outlook-to-HubSpot calendar sync with CRM hygiene rules, recurring/shared calendar support, Dry-Run Preview, and a full audit log — no Outlook add-in required.
**What it does:** SyncPulse connects to Microsoft 365 (read-only via Microsoft Graph) and HubSpot CRM (OAuth 2.0) in the cloud, automatically logging customer meetings from selected Outlook calendars onto the right HubSpot Contact, Company, open Deal, and Owner every 5 minutes. It handles recurring series, shared team calendars, and cancelled/deleted meetings, while filtering out internal meetings and all-day OOO blocks so the CRM stays clean.
**Product category:** HubSpot ↔ Outlook Calendar Sync / RevOps CRM Hygiene
**Product type:** B2B SaaS (cloud-to-cloud CRM integration)
**Business model:** Free ($0/mo) during Early Beta (no credit card required). Planned pricing after beta: **$39 / portal / month** flat rate (unlimited users & calendars, never billed per seat), with 50% off for 12 months for early beta testers.

## Target Audience
**Target companies:** SMB and mid-market B2B companies (10–250 employees) running sales or customer success on **HubSpot CRM** and **Microsoft 365 / Outlook** — plus **HubSpot Solutions Partners / agencies** managing multiple client portals.
**Decision-makers:** RevOps Managers, Sales Operations Managers, HubSpot Admins, Heads of Sales / Founders at SMBs.
**Primary use case:** Reliably logging Outlook customer meetings into HubSpot for accurate pipeline/KPI reporting without cluttering the CRM with internal meetings or relying on a flaky Outlook add-in.
**Jobs to be done:**
- Keep HubSpot meeting activity and sales KPI reports accurate without reps manually logging calls or fighting Outlook disconnects.
- Keep HubSpot clean by excluding internal company meetings, solo/OOO blocks, and preventing unwanted auto-created junk contacts.
- Troubleshoot sync behavior quickly with a Dry-Run Preview and an Audit Log instead of guessing why a meeting didn't appear.
**Use cases:**
- Sales teams tracking rep meeting volume as a KPI where silent Outlook sync drops break management reporting.
- Teams booking demos on shared or secondary Outlook calendars (e.g., "Enterprise Sales Demos") that need to log to HubSpot Contacts, Companies, and open Deals.
- Customer Success / Account Management teams running weekly recurring check-ins that need every occurrence and cancellation reflected in HubSpot.
- RevOps admins auditing and testing sync rules safely in Dry-Run Mode (0 CRM writes) before enabling background auto-sync.

## Personas
| Persona | Cares about | Challenge | Value we promise |
|---------|-------------|-----------|------------------|
| **RevOps / HubSpot Admin (Champion & Buyer)** | Clean CRM data, reliable reporting, security/IT approval, zero maintenance | Native sync silently drops events, logs internal meetings/junk contacts, and gives zero visibility into why something didn't sync | Full control (domain exclusions, auto-create off by default), Dry-Run Preview before writing, Audit Log for every event, and flat per-portal pricing |
| **Sales Rep / AE (End User)** | Not losing credit for meetings, zero manual CRM entry, no daily re-logins | Outlook add-in disconnects or breaks on Mac/New Outlook; meetings don't show up on deals/KPIs | Connect once in the cloud — zero Outlook add-in, meetings log automatically to the right Contact, Company, and Deal |
| **Sales Leader / VP Sales (Decision Maker)** | Accurate rep activity KPIs and complete deal timelines | Incomplete meeting data makes pipeline reviews and rep KPIs unreliable | Every external customer call (including recurring & shared calendars) is logged and linked to open deals with proactive health alerts if auth ever drops |
| **IT / Security Reviewer (Technical Influencer)** | Least-privilege scopes, data isolation, encryption, easy offboarding | Approving a new third-party OAuth app connected to corporate M365 and CRM | Read-only Outlook access (`Calendars.Read`), no email bodies, AES-256-GCM encrypted tokens, per-portal isolation, 1-click disconnect |

## Problems & Pain Points
**Core problem:** HubSpot's native Outlook integration suffers from silent sync failures, poor visibility when meetings go missing, messy CRM logging (internal meetings and junk contacts), and gaps around shared calendars and recurring series.
**Why alternatives fall short:**
- **HubSpot Native Outlook Calendar Sync:** Black-box behavior ("nobody can figure out why" meetings aren't syncing), weak hygiene controls, limited shared/recurring/cancellation handling, and silent disconnects.
- **HubSpot Outlook Sales Add-in:** Constantly requires re-authentication and breaks across Mac / New Outlook updates (note: many negative Marketplace reviews mix add-in/email complaints with calendar sync complaints).
- **Enterprise sync suites (Cirrus Insight, RevenueGrid, Ebsta):** Heavy, expensive per-seat pricing ($15–$50+/user/mo) built for enterprise Salesforce/Dynamics stacks rather than lean HubSpot portals.
**What it costs them:** Missed meetings on rep KPI dashboards, inaccurate deal/company timelines, hours wasted debugging why events didn't sync, and cluttered HubSpot databases full of internal meetings and junk contacts.
**Emotional tension:** Frustration and embarrassment when a rep's tracked meeting KPIs look wrong or a manager asks why a customer call isn't in HubSpot — plus anxiety about connecting a new tool that might pollute production CRM data.

## Competitive Landscape
**Direct:** HubSpot Native Outlook Calendar Integration (free) — falls short on sync visibility (no audit log or dry-run), proactive disconnect alerts, CRM hygiene defaults, and shared/recurring calendar edge cases.
**Secondary:** Enterprise CRM sync plugins (Cirrus Insight, RevenueGrid, LinkPoint360) — fall short for SMB HubSpot teams because of steep per-seat pricing, bloated feature sets, and Outlook add-in maintenance.
**Indirect:** Manual meeting logging in HubSpot or Zapier/Make DIY workflows — falls short because reps forget to log calls, and DIY zaps break on recurring series, cancellations, and Contact/Company/Deal associations.

## Differentiation
**Key differentiators:**
- **Dry-Run Preview (0 CRM writes):** Preview every meeting that will be created, cancelled, or skipped *before* touching HubSpot.
- **Full Sync Audit Log + Health Alerts:** Every synced, cancelled, or skipped event has a plain-English reason; connection/token failures trigger immediate alerts instead of failing silently.
- **CRM Hygiene by Default:** Excluded company domains, automatic skipping of solo/all-day OOO blocks, and Auto-Create Contacts turned OFF by default.
- **Cloud-to-cloud, read-only on Outlook:** Runs server-side via Microsoft Graph (`Calendars.Read`) — zero Outlook add-in to install or break on Mac/Windows/Web/New Outlook, and never modifies or deletes Outlook events.
- **Flat per-portal pricing ($39/mo):** Never billed per seat.
**How we do it differently:** Instead of an Outlook desktop/web plugin or an opaque native toggle, SyncPulse runs a transparent, rule-driven server-side sync engine with a preview-first workflow built for RevOps admins.
**Why that's better:** Admins can prove the sync is safe on a sandbox or via Dry-Run in 2 minutes, never worry about junk contacts, and debug any missing meeting in seconds.
**Why customers choose us:** Predictable reliability, CRM cleanliness, transparent audit logs, and flat team-wide pricing instead of per-seat fees.

## Objections
| Objection | Response |
|-----------|----------|
| "Why does HubSpot show an 'unverified app' warning?" | HubSpot shows that screen for every new OAuth app until it reaches 3 active installs and passes Marketplace review. You can test SyncPulse safely on a free HubSpot sandbox portal first and run Dry-Run Preview with zero CRM writes. |
| "Doesn't HubSpot already have a free native Outlook sync?" | Yes — and if it's working cleanly for you, keep it! SyncPulse is for teams hitting silent sync drops, shared/recurring calendar gaps, or internal-meeting clutter who want hygiene rules, health alerts, and an audit log showing why every meeting synced or was skipped. |
| "Will this spam my HubSpot with junk contacts or internal meetings?" | No. Auto-Create Contacts is OFF by default, your company's email domain is excluded, and solo/all-day OOO blocks are skipped automatically. You can verify every single rule in Dry-Run Preview before enabling live sync. |
| "Will this mess up my Outlook calendar or read my emails?" | Never. SyncPulse only requests read-only calendar access (`Calendars.Read`) — it never edits/deletes Outlook events and never requests email scopes (`Mail.Read`). |

**Anti-persona:**
- Teams looking for **email tracking, auto-BCC email logging, or an Outlook inbox sidebar** (that's the HubSpot Outlook Sales Extension — SyncPulse is calendar-only right now).
- Teams that need **two-way sync** (writing HubSpot meetings *back* into Outlook) — SyncPulse is currently one-way read-only from Outlook → HubSpot.
- Teams already completely happy with HubSpot's free native calendar sync who don't use shared calendars or care about hygiene/audit logs.

## Switching Dynamics
**Push:** Silent sync failures breaking rep KPI reports, missing shared/recurring calendar events, internal meetings and junk contacts polluting HubSpot, and zero visibility into why meetings didn't sync.
**Pull:** 2-minute setup, Dry-Run Preview (zero risk to test), clear Audit Log, automatic Contact/Company/open-Deal/Owner association, and flat $39/portal pricing.
**Habit:** HubSpot's native sync is free, already turned on, and "mostly works" until someone notices missing KPIs.
**Anxiety:** Fear of breaking production CRM data, creating duplicate meetings/junk contacts, IT pushback on a new OAuth app, and HubSpot's "unverified app" prompt during early beta.

## Customer Language
**How they describe the problem (verbatim from HubSpot App Marketplace `office365-calendar` reviews):**
- "It always disconnects and never lets you know it's not connected."
- "It's not syncing all calendar items and nobody from our team can figure out why."
- "My calendar has [disconnected] multiple times for no reason. This means my meetings end up not being added automatically and I am tracked on my meetings as a KPI with management."
- "Excluded domains are not excluded."
- "Working well however there is a desperate need to support recurring calendar entries."
- "Unable to get the meeting onto a Shared calendar."
- "Having to re-login every single day is annoying."
**How they describe us:**
- `[NEED: Collect verbatim quotes from first 3–10 beta testers & warm lead]`
**Words to use:** silent sync failures, audit log, dry-run preview, CRM hygiene, excluded domains, read-only on Outlook, shared calendars, recurring series, open deals, flat per-portal pricing, sandbox portal.
**Words to avoid:**
- "Outlook Sales Extension replacement" / "email tracking" / "inbox sidebar" (SyncPulse does NOT sync or track emails — over-promising this causes instant mismatch).
- "Two-way sync" (SyncPulse is read-only on Outlook → writes to HubSpot; never claim it edits Outlook).
- "AI-powered" / "revolutionary" / "seamless platform" (generic SaaS fluff; RevOps buyers trust plain, operational specifics).
**Glossary:**
| Term | Meaning |
|------|---------|
| **Dry-Run Preview** | Runs all sync rules against Outlook + HubSpot and shows what *would* be created, cancelled, or skipped with **0 CRM writes**. |
| **Audit Log** | Per-event log showing every created, updated, cancelled, or skipped meeting and the exact rule/reason behind it. |
| **Hygiene Rules** | Controls for Excluded Domains, skipping all-day OOO/solo blocks, and toggling Auto-Create Contacts (off by default). |
| **Sample Outlook Mode** | Built-in demo Outlook dataset so a HubSpot admin can test SyncPulse before connecting Microsoft 365. |

## Brand Voice
| Attribute | Means | Doesn't mean | Example line |
|-----------|-------|--------------|--------------|
| **Plainspoken** | Direct, concrete, short sentences a RevOps admin can scan in 5 seconds | Buzzwords, corporate fluff, or hype | "Connect once, verify with Dry-Run Preview, then close the tab." |
| **Transparent** | Explains edge cases, limits, and the "unverified app" prompt upfront | Hiding caveats or pretending to be bigger than an early beta | "Free during beta while we complete Marketplace verification. Test on a sandbox portal first." |
| **Operational** | Speaks in real CRM terms (portals, scopes, tokens, open deals, excluded domains) | Vague outcomes like "supercharge your sales velocity" | "Read-only on Outlook (`Calendars.Read`). No email bodies. AES-256 at rest." |
| **Respectful of buyer skepticism** | Assumes admins protect their CRM and proves safety before asking for trust | Pushy urgency or fake scarcity | "Preview verifies every rule before a single HubSpot record is touched." |

**Tone by context:**
- Support: Calm, diagnostic, specific (point to exact logs/scopes/steps).
- Launch: Honest builder-in-public, grounded in real Marketplace review data, zero hype.
- Errors: Plain-English cause + exact next action (e.g., reconnect link or missing scope).
- Sales: Consultative — ask what's breaking in their HubSpot/Outlook workflow before pitching.
- Social: Peer-to-peer, question-led or data-backed; never sound like an ad.
**Terms we own:** Dry-Run Preview, Sync Audit Log, CRM Hygiene Controls, Flat per-portal pricing.
**Never use (and why):** "Seamless", "game-changer", "supercharge" (erodes trust with skeptical RevOps admins); "two-way sync" or "email sync" (inaccurate to current product).

## Proof Points
**Metrics:**
- Built from an analysis of **1,545 HubSpot App Marketplace reviews** of the native `office365-calendar` integration (669 negative 1–3★ written reviews, including 281 calendar/sync complaints and 99 explicit Sync Failures).
- Syncs automatically every **5 minutes** in the background (with on-demand Sync Now and Dry-Run Preview).
**Customers:**
- `[NEED: First 3–10 beta portals — goal is 3+ active installs to unlock HubSpot Marketplace verification]`
**Testimonials:**
> "[NEED: First beta tester quote]" — [Beta Tester]
**Value themes:**
| Theme | Proof |
|-------|-------|
| **Zero-risk testing** | Dry-Run Preview (0 CRM writes), Sample Outlook Mode, and HubSpot sandbox support |
| **Security & least privilege** | Read-only `Calendars.Read` on Outlook, no email scopes, AES-256-GCM encrypted tokens, per-portal isolation |
| **Pricing clarity** | $0 during beta; flat $39/portal/mo after beta (unlimited users & calendars) |

## Goals
**Business goal:** Land the first **3–10 active beta portals** to (1) unlock HubSpot App Marketplace verification (requires 3 active installs) and (2) validate willingness to pay ($39/portal/mo) for calendar-only sync vs. demand for expanding into server-side cloud email + calendar sync.
**Conversion action:** Primary: Click **Connect HubSpot Free** (on a sandbox or live portal) and run a **Dry-Run Preview**. Secondary: Submit work email for the sandbox setup guide / beta invite.
**Current metrics:** Early beta (just launched live on `https://getsyncpulse.app`, 1 warm lead, recruiting first beta testers).

## Learnings
*Decisions and tested lessons. Newest first. Keep it to about 20 active entries.*
| Date | Learning | Evidence | Applies to | Status |
|------|----------|----------|------------|--------|
| 2026-12-02 | Separate calendar sync positioning from the Outlook Sales Extension — a large share of negative Marketplace reviews complain about the email/sales add-in, so pitching SyncPulse as an add-in replacement creates false expectations. | Manual audit of 669 negative written reviews in `office365-calendar-reviews.xlsx` (87 extension/email-only vs. 281 calendar/sync complaints). | Landing page, social, community-marketing, sales | active |

## Changelog
*Newest first. One line per revision: what changed and why.*
- v1 (2026-12-02) — Initial context auto-drafted from codebase, landing page, docs, and `office365-calendar-reviews.xlsx`.
