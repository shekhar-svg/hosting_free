DOS ELECTRONICS — ZOHO BOOKS INTEGRATION

WHAT THIS ZIP ADDS
- Imports every existing Zoho Books Estimate (quotation) into the app's Quotations register.
- Imports all line items and available quotation totals, dates, customer details, notes, terms and status.
- Re-syncs quotations every 10 minutes while an administrator is signed in, and provides a Sync Now button.
- Adds only Zoho Books customers created on or after the first successful Zoho connection.
- Never overwrites existing app customers. It skips duplicates using Zoho contact ID, email, phone, or name+address.
- Keeps quotations created inside Dos Electronics separate from Zoho-sourced quotations.
- OAuth client secret and refresh token stay on the Node integration server, not in browser JavaScript.
- Existing Tally integration and app styling are retained.

IMPORTANT LIMITATION / FIRST-TIME SETUP
Automatic Zoho Books access requires a small HTTPS Node.js server. This ZIP includes server.js and package.json. The static browser app cannot safely hold a Zoho client secret or refresh token. The ZIP is source code; it is not connected to your Zoho account until you complete the setup below.

1) CREATE A ZOHO OAUTH CLIENT
- Open https://api-console.zoho.in/ and sign in with the same Zoho account that owns Zoho Books.
- Create a Server-based Application.
- Set the Authorized Redirect URI to the exact URL:
  https://YOUR-BRIDGE-DOMAIN/api/zoho/callback
- Copy the Client ID and Client Secret. Do not share these in chat or put them in the HTML/JS files.

2) DEPLOY THE BRIDGE
- Deploy this folder as a Node.js service on a host that supports Node.js 18+ and HTTPS.
- Set the service start command to: npm start
- Add environment variables from .env.example:
  ZOHO_CLIENT_ID, ZOHO_CLIENT_SECRET, ZOHO_REDIRECT_URI,
  ZOHO_ACCOUNTS_URL=https://accounts.zoho.in,
  FRONTEND_URL=<exact hosted app URL>,
  SUPABASE_URL=<your existing Supabase project URL>,
  SUPABASE_PUBLISHABLE_KEY=<your existing Supabase publishable key>,
  ZOHO_TOKEN_FILE=<path on persistent disk>/zoho-token.json
- Attach persistent disk/storage for the data folder. The refresh token is stored there so the connection survives restarts/redeploys.
- Optional: set ZOHO_ORGANIZATION_ID if you have multiple Zoho Books organizations.
- Confirm https://YOUR-BRIDGE-DOMAIN/api/health returns {"ok":true}.

3) CONNECT FROM DOS ELECTRONICS
- Upload index.html and Dos_Electronics_App_Updated.js from this ZIP to the same folder as your existing app files.
- Sign in as admin.
- Open Quotations → Zoho Server and enter the bridge HTTPS URL (for example https://your-bridge-domain).
- Click Connect Zoho Books and approve access.
- Return to the app and click Sync Now. The first sync imports all estimates/quotations.

SYNC RULES
- First connection timestamp is saved by the bridge. Only customer contacts created at or after that timestamp are imported. Pre-existing Zoho customers are not bulk-imported.
- All Zoho Books estimates are imported, including older estimates. Later syncs update matching Zoho quotations and add new ones.
- Existing local customers are never overwritten. Imported customers are appended only if not already present.
- Zoho-sourced quotation rows are labelled Zoho Books and are not deleted from Zoho when a local user removes or changes other app records.
- The app stores its normal quotation/customer records through the existing storage path. Keep the existing Supabase permissions and backups in place.

SECURITY
- Never publish .env, data/zoho-token.json, client secret, or refresh token.
- Use HTTPS for the bridge and the hosted app.
- Restrict browser access to your own app origin using FRONTEND_URL. Sync requests are also verified against the logged-in Supabase user_roles row and require active admin role.
- This bridge currently exposes read-only Zoho Books scopes for estimates, contacts and organization settings.
