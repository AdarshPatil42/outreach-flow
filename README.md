# OutreachFlow

**Simplify Outreach. Automate Follow-ups.**

OutreachFlow is a Microsoft Outlook Add-in designed to simplify business outreach and automate follow-up communication directly inside Outlook.

> **Current status:** Phase 2 complete (NestJS backend, Microsoft OAuth 2.0 Authorization Code + PKCE via `@azure/msal-node`, per-user in-memory token cache, Microsoft Graph `POST /me/sendMail` test email sending, Swagger docs, and updated Outlook task pane UI). Database persistence (SQLite/Prisma), CSV upload, campaigns, bulk sending, and scheduled follow-ups are out of scope until later phases.

## Project Structure

```text
outreach-flow/
├── outlook-addin/              # React + TypeScript + Fluent UI v9 + Office.js (https://localhost:3000)
│   ├── assets/
│   ├── src/
│   │   ├── auth/               # Office displayDialogAsync OAuth bridge page
│   │   ├── commands/           # Ribbon command runtime
│   │   ├── taskpane/           # Task pane UI, hooks, services, types, tests
│   │   └── test/
│   ├── manifest.xml
│   ├── package.json
│   └── package-lock.json
├── backend/                    # NestJS + TypeScript + MSAL Node + Graph (https://localhost:3001)
│   ├── src/
│   │   ├── auth/               # OAuth PKCE flow, session/handoff, per-user token cache, AuthGuard
│   │   ├── common/             # Exception filter & @CurrentSession decorator
│   │   ├── config/             # Environment config & Graph delegated scopes
│   │   ├── email/              # EmailProvider interface & GraphEmailProvider (/me/sendMail)
│   │   ├── health/             # Health check endpoint
│   │   ├── app.module.ts
│   │   └── main.ts
│   ├── test/                   # Backend integration tests
│   ├── .env.example
│   ├── package.json
│   └── package-lock.json
├── .gitignore
└── README.md
```

## Authentication Approach

**Selected flow:** **OAuth 2.0 Authorization Code + PKCE (Confidential Client)** using `@azure/msal-node` on the NestJS backend, launched from Outlook via `Office.context.ui.displayDialogAsync`.

- **Why not Nested App Authentication (NAA) alone?** NAA is designed for client-side SPA tokens while Outlook is open and does not provide a confidential backend with an `offline_access` refresh token to send scheduled follow-up emails 7 or 15 days later when Outlook is closed.
- **Token storage:** Microsoft tokens stay strictly server-side in a per-user in-memory cache (`TokenCacheService`). No access tokens, refresh tokens, or client secrets are stored in frontend `localStorage`.
- **Restart limitation:** Because Phase 2 uses an in-memory store (no database yet), restarting the backend clears active sessions and cached tokens. SQLite/Prisma persistence will be implemented in Phase 3.

## Microsoft Entra ID App Registration (Manual Setup)

1. Sign in to the [Microsoft Entra admin center](https://entra.microsoft.com/) (or Azure Portal → **Microsoft Entra ID**).
2. Go to **Identity → Applications → App registrations → New registration**.
   - **Name:** `OutreachFlow`
   - **Supported account types:** Choose *Accounts in any organizational directory and personal Microsoft accounts* (if using `MICROSOFT_TENANT_ID=common`), or *Accounts in this organizational directory only* (and set `MICROSOFT_TENANT_ID` to your Directory/tenant ID).
   - **Redirect URI:** Platform **`Web`**, URI **`https://localhost:3001/api/auth/microsoft/callback`**
3. From **Overview**, copy **Application (client) ID** (`MICROSOFT_CLIENT_ID`) and **Directory (tenant) ID** (`MICROSOFT_TENANT_ID`, or keep `common`).
4. Go to **Certificates & secrets → Client secrets → New client secret**, create a secret, and copy its **Value** (`MICROSOFT_CLIENT_SECRET`).
5. Go to **API permissions → Add a permission → Microsoft Graph → Delegated permissions** and add **only**:
   - `openid`
   - `profile`
   - `offline_access`
   - `User.Read`
   - `Mail.Send`
   *(Do **not** add `Mail.Read`, `Mail.ReadWrite`, or application permissions.)*
6. **Consent check:** Leave admin consent ungranted first if you want to verify whether your organization allows user self-consent. If sign-in returns `AADSTS90094` / `AADSTS65001` (*Admin approval required*), your tenant blocks user consent for `Mail.Send` and requires an IT admin or a test tenant where user consent is permitted. Do **not** attempt to bypass organizational policies.

## Environment Configuration

Copy `backend/.env.example` to `backend/.env` and fill in your Entra ID credentials:

```powershell
Copy-Item backend\.env.example backend\.env
```

```env
PORT=3001
FRONTEND_URL=https://localhost:3000

MICROSOFT_CLIENT_ID=<your-client-id>
MICROSOFT_TENANT_ID=common
MICROSOFT_CLIENT_SECRET=<your-client-secret>
MICROSOFT_REDIRECT_URI=https://localhost:3001/api/auth/microsoft/callback

SSL_ENABLED=true
```

When `SSL_ENABLED=true`, the backend automatically reuses the trusted `office-addin-dev-certs` certificate from `~/.office-addin-dev-certs/` so `https://localhost:3000` can communicate with `https://localhost:3001` without mixed-content errors.

## Running Frontend & Backend

### 1. One-time certificate setup (if not already done in Phase 1)

```powershell
cd outlook-addin
npm run certs:install
npm run certs:verify
```

### 2. Start Backend (Terminal 1)

```powershell
cd backend
npm install
npm run start:dev
```

- API base URL: `https://localhost:3001/api`
- Swagger UI: `https://localhost:3001/api/docs`

### 3. Start Outlook Add-in Frontend (Terminal 2)

```powershell
cd outlook-addin
npm install
npm run dev-server
```

- Add-in URL: `https://localhost:3000/taskpane.html`
- Sideload `outlook-addin/manifest.xml` via [https://aka.ms/olksideload](https://aka.ms/olksideload) (same manifest as Phase 1 — **no re-upload needed** for Phase 2).

## Backend API Endpoints

| Method | Endpoint | Auth | Purpose |
| :--- | :--- | :--- | :--- |
| `GET` | `/api/health` | Public | Backend health & Entra ID config readiness |
| `GET` | `/api/auth/microsoft/login` | Public | Start OAuth 2.0 Authorization Code + PKCE flow |
| `GET` | `/api/auth/microsoft/callback` | Public | Handle Microsoft callback & issue one-time handoff code |
| `POST` | `/api/auth/session/exchange` | Public | Exchange one-time handoff code for HttpOnly session cookie |
| `GET` | `/api/auth/status` | Public | Check current Microsoft authentication status |
| `GET` | `/api/auth/profile` | Protected | Fetch authenticated Microsoft Graph user profile |
| `POST` | `/api/auth/logout` | Protected | Clear server-side MSAL token cache & session cookie |
| `POST` | `/api/email/send-test` | Protected | Send a single test email via Graph `POST /me/sendMail` (`202 Accepted`) |

## Quality Checks

```powershell
# Backend
cd backend
npm run typecheck
npm run lint
npm run format:check
npm test
npm run build

# Frontend
cd outlook-addin
npm run typecheck
npm run lint
npm run format:check
npm test
npm run validate
npm run build
```

## Phase 2 Manual Testing Checklist

1. Create the Microsoft Entra ID App Registration using the steps above.
2. Create and populate `backend/.env` with your Client ID, Tenant ID, Client Secret, and Redirect URI.
3. Start the backend (`cd backend && npm run start:dev`) and verify `https://localhost:3001/api/health` and `https://localhost:3001/api/docs`.
4. Start the frontend (`cd outlook-addin && npm run dev-server`) and open OutreachFlow inside Outlook.
5. Verify Phase 1 mailbox details still display under **Outlook Status: Connected to Outlook**.
6. Click **Connect Microsoft Account** under **Microsoft Graph Account** and complete sign-in.
7. Record whether Microsoft prompts for **admin approval** or permits user consent for `Mail.Send`.
8. Confirm the authenticated Graph profile displays (and check for mismatch warning if signed into a different account than the Outlook mailbox).
9. Send a test email to an authorized test recipient via the **Send Test Email** form and confirm HTTP `202 Accepted`.
10. Verify the email appears in your Outlook **Sent Items** and arrives in the recipient's inbox.
11. Close Outlook and confirm backend token renewal + email sending still works via Swagger (`POST /api/email/send-test`) while the backend stays running.
12. Click **Disconnect Account**, verify status returns to **Not Connected**, and reconnect.

## Known Limitations

- **In-memory session & token cache:** Backend restarts clear active sessions and MSAL token caches (persistent encrypted storage arrives in Phase 3).
- **`202 Accepted` is not delivery confirmation:** Microsoft Graph queues the email asynchronously; delivery must be confirmed in Sent Items / recipient inbox.
- **No automated follow-ups yet:** Campaign management, CSV upload, bulk sending, and `@nestjs/schedule` jobs are deferred to Phases 3–5.
- **Popup dialog origin:** OAuth sign-in uses `Office.context.ui.displayDialogAsync` via `https://localhost:3000/auth-callback.html`; opening the task pane directly in a normal browser tab disables the **Connect Microsoft Account** button.
