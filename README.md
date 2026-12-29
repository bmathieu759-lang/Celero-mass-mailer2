# Celero Mass Mailer

Node.js/Express web app for sending individual personalised emails through the signed-in Outlook mailbox using Microsoft Graph delegated permissions.

## Required Excel columns
The first worksheet must contain: `NAME`, `TRACKING NUMBER`, `EMAIL`, `SHIPPER NAME`.

## Render configuration
- Runtime: Node
- Build command: `npm install`
- Start command: `npm start`

Set these Render environment variables:
- `MICROSOFT_CLIENT_ID`: Microsoft Entra application (client) ID
- `MICROSOFT_CLIENT_SECRET`: client secret VALUE
- `MICROSOFT_TENANT_ID`: tenant ID (or `common` if app registration supports the intended account types)
- `REDIRECT_URI`: `https://YOUR-RENDER-SERVICE.onrender.com/auth/callback`
- `SESSION_SECRET`: long random secret
- `NODE_ENV`: `production`

## Microsoft Entra setup
Register a Web application in Microsoft Entra ID. Add the exact redirect URI above. Add Microsoft Graph **delegated** permissions `User.Read` and `Mail.Send`; the app also requests `openid`, `profile`, and `offline_access`. Use the authorization-code flow and grant consent as required by your organisation. See Microsoft's official MSAL Node and Express guidance:
https://learn.microsoft.com/en-us/entra/identity-platform/tutorial-v2-nodejs-webapp-msal

## Notes
- Excel/CSV parsing reads the first worksheet only.
- Every recipient gets an individual message; recipients are not exposed to one another.
- CC and BCC entered in the campaign are included on each individual message.
- Subject format is editable opening + automatic `NAME`, `TRACKING NUMBER`, and `SHIPPER NAME` fields.
- Saved templates are stored in the current browser's local storage, not centrally shared.
- This starter uses Express's in-memory session store. For a production multi-user deployment, replace it with a persistent session/token cache and add user access controls, persistent campaign history, and rate-limit/backoff handling.
- The percentage indicator reflects the send workflow stages, not a precise per-recipient server-side streaming percentage.
