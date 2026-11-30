# SyncPulse — Outlook ↔ HubSpot Calendar Sync Starter

A cloud-first **Outlook Calendar ↔ HubSpot** sync prototype built around the top gaps from 1,545 HubSpot App Marketplace reviews:

- **Zero Outlook add-in required:** Server-side Microsoft Graph API + HubSpot CRM v3 sync (works on Mac, Windows, Web, and New Outlook without daily add-in re-logins).
- **Recurring & shared calendar support:** Uses Microsoft Graph `calendarView` to expand recurring series and sync selected secondary/shared calendars.
- **CRM hygiene controls:** Excludes internal-only meetings by domain and lets you disable automatic junk-contact creation.
- **Sync Health & Audit Log:** Tracks connection health, surfaces auth alerts, and explains exactly why each meeting synced or was skipped.

---

## Quick Start (Test with Your HubSpot Developer Test Account in 2 Minutes)

### 1. Start the app
```bash
cp .env.example .env
npm run dev
```
Open **http://localhost:5175** (API runs on `http://localhost:4555`).

### 2. Connect your HubSpot Developer Test Account (Fastest Way)
1. Open your **HubSpot Developer Test Account** in the browser.
2. Go to **Settings → Integrations → Private Apps → Create a private app**.
3. Under **Scopes** → **CRM**, enable:
   - `crm.objects.contacts.read`
   - `crm.objects.contacts.write`
   *(HubSpot authorizes the `/crm/v3/objects/meetings` Engagements API through the Contacts scopes — separate meeting scopes aren't needed in Private Apps.)*
4. Create the app, copy the **Access Token** (`pat-na1-...`), and paste it into the **HubSpot Portal** card on the dashboard (or add it to `HUBSPOT_ACCESS_TOKEN` in `.env`).

### 3. Test Calendar Sync Immediately (Before Setting Up Microsoft Azure)
1. Click **Use Sample Outlook Events** on the Microsoft 365 card.
2. Click **Preview Sync (Dry Run)** to inspect how recurring, shared, internal, and cancelled events are handled.
3. Click **Sync Now to HubSpot** to create real meetings inside your HubSpot Developer Test Account!

---

## Connecting Live Microsoft 365 / Outlook (Optional)
1. Go to [Microsoft Entra admin center](https://entra.microsoft.com/) → **App registrations → New registration**.
2. Set Redirect URI (Web) to:
   `http://localhost:4000/api/auth/microsoft/callback`
3. Under **API permissions**, add Microsoft Graph delegated permissions:
   - `User.Read`
   - `Calendars.Read`
   - `offline_access`
4. Under **Certificates & secrets**, create a client secret.
5. Add `MICROSOFT_CLIENT_ID` and `MICROSOFT_CLIENT_SECRET` to `.env` and restart `npm run dev`.
