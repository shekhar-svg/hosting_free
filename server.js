'use strict';
require('dotenv').config();
const express = require('express');
const cors = require('cors');
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');

const app = express();
const PORT = Number(process.env.PORT || 3031);
const ACCOUNTS_URL = (process.env.ZOHO_ACCOUNTS_URL || 'https://accounts.zoho.in').replace(/\/$/, '');
const CLIENT_ID = process.env.ZOHO_CLIENT_ID || '';
const CLIENT_SECRET = process.env.ZOHO_CLIENT_SECRET || '';
const REDIRECT_URI = process.env.ZOHO_REDIRECT_URI || `http://localhost:${PORT}/api/zoho/callback`;
const FRONTEND_URL = process.env.FRONTEND_URL || 'http://localhost:5500';
const ORG_ID_CONFIG = process.env.ZOHO_ORGANIZATION_ID || '';
const SUPABASE_URL = (process.env.SUPABASE_URL || '').replace(/\/$/, '');
const SUPABASE_PUBLISHABLE_KEY = process.env.SUPABASE_PUBLISHABLE_KEY || '';
const TOKEN_FILE = process.env.ZOHO_TOKEN_FILE || path.join(__dirname, 'data', 'zoho-token.json');
const SCOPES = 'ZohoBooks.estimates.READ,ZohoBooks.contacts.READ,ZohoBooks.settings.READ';
const pendingStates = new Map();

app.use(cors({ origin: (origin, cb) => {
  if (!origin) return cb(null, true);
  const allowed = [FRONTEND_URL, ...(process.env.EXTRA_ALLOWED_ORIGINS || '').split(',')]
    .map(v => { try { return new URL(v.trim()).origin; } catch { return ''; } }).filter(Boolean);
  cb(null, allowed.includes(origin));
}}));
app.use(express.json({ limit: '1mb' }));

function readToken() { try { return JSON.parse(fs.readFileSync(TOKEN_FILE, 'utf8')); } catch { return null; } }
function writeToken(data) { fs.mkdirSync(path.dirname(TOKEN_FILE), { recursive: true }); fs.writeFileSync(TOKEN_FILE, JSON.stringify(data, null, 2), { mode: 0o600 }); }
function requireCredentials() { if (!CLIENT_ID || !CLIENT_SECRET) throw new Error('Zoho OAuth is not configured. Set ZOHO_CLIENT_ID and ZOHO_CLIENT_SECRET on the integration server.'); }
async function tokenRequest(params) {
  const response = await fetch(`${ACCOUNTS_URL}/oauth/v2/token`, { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body: new URLSearchParams(params) });
  const body = await response.json();
  if (!response.ok || body.error) throw new Error(body.error || body.error_description || `Zoho token request failed (${response.status})`);
  return body;
}

async function requireAdmin(req) {
  if (!SUPABASE_URL || !SUPABASE_PUBLISHABLE_KEY) throw new Error('Supabase authentication is not configured on the Zoho bridge.');
  const authorization = String(req.headers.authorization || '');
  const accessToken = authorization.match(/^Bearer\s+(.+)$/i)?.[1];
  if (!accessToken) throw new Error('Sign in to Dos Electronics as an administrator before syncing Zoho Books.');
  const headers = { apikey: SUPABASE_PUBLISHABLE_KEY, Authorization: `Bearer ${accessToken}` };
  const userResponse = await fetch(`${SUPABASE_URL}/auth/v1/user`, { headers });
  if (!userResponse.ok) throw new Error('Your Dos Electronics login session is invalid or expired. Please sign in again.');
  const user = await userResponse.json();
  const roleUrl = `${SUPABASE_URL}/rest/v1/user_roles?select=role,active&user_id=eq.${encodeURIComponent(user.id)}`;
  const roleResponse = await fetch(roleUrl, { headers });
  if (!roleResponse.ok) throw new Error('Could not verify your Dos Electronics administrator role.');
  const rows = await roleResponse.json();
  if (!Array.isArray(rows) || !rows.some(row => row.role === 'admin' && row.active === true)) throw new Error('Only an active Dos Electronics administrator can sync Zoho Books.');
}

async function getAccessToken() {
  requireCredentials();
  const saved = readToken();
  if (!saved || !saved.refresh_token) throw new Error('Zoho Books is not connected. Click Connect Zoho Books in the application.');
  const fresh = await tokenRequest({ refresh_token: saved.refresh_token, client_id: CLIENT_ID, client_secret: CLIENT_SECRET, grant_type: 'refresh_token' });
  saved.access_token = fresh.access_token;
  saved.api_domain = fresh.api_domain || saved.api_domain || 'https://www.zohoapis.in';
  saved.expires_at = Date.now() + (Number(fresh.expires_in) || 3600) * 1000;
  writeToken(saved);
  return { token: fresh.access_token, saved };
}
async function zohoGet(url, token, retry = true) {
  const response = await fetch(url, { headers: { Authorization: `Zoho-oauthtoken ${token}`, Accept: 'application/json' } });
  const body = await response.json().catch(() => ({}));
  if ((response.status === 401 || body.code === 57) && retry) {
    const renewed = await getAccessToken();
    return zohoGet(url, renewed.token, false);
  }
  if (!response.ok || (body.code && body.code !== 0)) throw new Error(body.message || body.error || `Zoho Books API error (${response.status})`);
  return body;
}
async function getOrganization(token, saved) {
  if (ORG_ID_CONFIG) return ORG_ID_CONFIG;
  if (saved.organization_id) return saved.organization_id;
  const body = await zohoGet(`${saved.api_domain}/books/v3/organizations`, token);
  const org = (body.organizations || [])[0];
  if (!org) throw new Error('No Zoho Books organization was found for this account.');
  saved.organization_id = org.organization_id;
  writeToken(saved);
  return saved.organization_id;
}
async function fetchPaged(resource, token, saved, organizationId, extra = '') {
  const all = []; let page = 1; let more = true;
  while (more) {
    const url = `${saved.api_domain}/books/v3/${resource}?organization_id=${encodeURIComponent(organizationId)}&page=${page}&per_page=200${extra}`;
    const body = await zohoGet(url, token);
    const rows = body[resource] || [];
    all.push(...rows);
    more = Boolean(body.page_context?.has_more_page);
    page++;
    if (page > 500) throw new Error(`Zoho ${resource} pagination exceeded the safety limit.`);
  }
  return all;
}
async function mapEstimateDetails(estimates, token, saved, organizationId) {
  const results = [];
  for (let i = 0; i < estimates.length; i += 5) {
    const batch = estimates.slice(i, i + 5);
    const detail = await Promise.all(batch.map(async estimate => {
      if (Array.isArray(estimate.line_items) && estimate.line_items.length) return estimate;
      const url = `${saved.api_domain}/books/v3/estimates/${encodeURIComponent(estimate.estimate_id)}?organization_id=${encodeURIComponent(organizationId)}`;
      const body = await zohoGet(url, token);
      return body.estimate || estimate;
    }));
    results.push(...detail);
  }
  return results;
}

app.get('/api/health', (_req, res) => res.json({ ok: true, service: 'Dos Electronics Zoho Books bridge' }));
app.get('/api/zoho/status', (_req, res) => {
  const saved = readToken();
  res.json({ connected: Boolean(saved?.refresh_token), organization_id: saved?.organization_id || ORG_ID_CONFIG || null, connected_at: saved?.connected_at || null });
});
app.get('/api/zoho/auth', (req, res) => {
  try {
    requireCredentials();
    const state = crypto.randomBytes(24).toString('hex');
    pendingStates.set(state, Date.now());
    for (const [key, time] of pendingStates) if (Date.now() - time > 10 * 60 * 1000) pendingStates.delete(key);
    const url = new URL(`${ACCOUNTS_URL}/oauth/v2/auth`);
    url.search = new URLSearchParams({ scope: SCOPES, client_id: CLIENT_ID, response_type: 'code', access_type: 'offline', prompt: 'consent', redirect_uri: REDIRECT_URI, state }).toString();
    res.redirect(url.toString());
  } catch (err) { res.status(500).send(`<h2>Zoho connection setup error</h2><p>${String(err.message).replace(/[<>&]/g, '')}</p>`); }
});
app.get('/api/zoho/callback', async (req, res) => {
  try {
    requireCredentials();
    const { code, state, error } = req.query;
    if (error) throw new Error(String(error));
    if (!state || !pendingStates.has(String(state))) throw new Error('Invalid or expired OAuth state. Please try Connect Zoho Books again.');
    pendingStates.delete(String(state));
    if (!code) throw new Error('Zoho did not return an authorization code.');
    const token = await tokenRequest({ code: String(code), client_id: CLIENT_ID, client_secret: CLIENT_SECRET, redirect_uri: REDIRECT_URI, grant_type: 'authorization_code' });
    const old = readToken() || {};
    const saved = { ...old, refresh_token: token.refresh_token || old.refresh_token, api_domain: token.api_domain || old.api_domain || 'https://www.zohoapis.in', connected_at: old.connected_at || new Date().toISOString(), expires_at: Date.now() + (Number(token.expires_in) || 3600) * 1000 };
    if (!saved.refresh_token) throw new Error('Zoho did not return a refresh token. Reconnect and approve offline access.');
    writeToken(saved);
    res.redirect(`${FRONTEND_URL}${FRONTEND_URL.includes('?') ? '&' : '?'}zoho_connected=1`);
  } catch (err) {
    res.status(400).send(`<h2>Zoho Books connection failed</h2><p>${String(err.message).replace(/[<>&]/g, '')}</p><p>Return to Dos Electronics and try Connect Zoho Books again.</p>`);
  }
});
app.get('/api/zoho/sync', async (req, res) => {
  try {
    await requireAdmin(req);
    const { token, saved } = await getAccessToken();
    const organizationId = await getOrganization(token, saved);
    const estimatesSummary = await fetchPaged('estimates', token, saved, organizationId);
    const estimates = await mapEstimateDetails(estimatesSummary, token, saved, organizationId);
    const allContacts = await fetchPaged('contacts', token, saved, organizationId);
    const connectedAt = Date.parse(saved.connected_at || new Date().toISOString());
    const newCustomers = allContacts.filter(c => {
      const type = String(c.contact_type || c.customer_type || '').toLowerCase();
      const created = Date.parse(c.created_time || c.created_date || '');
      return (type === 'customer' || type === 'customers' || c.is_customer === true) && Number.isFinite(created) && created >= connectedAt;
    });
    res.json({ connected: true, organization_id: organizationId, estimates, new_customers: newCustomers, synced_at: new Date().toISOString() });
  } catch (err) { res.status(400).json({ connected: false, error: err.message || 'Zoho Books sync failed' }); }
});

app.listen(PORT, () => console.log(`Dos Electronics Zoho Books bridge listening on ${PORT}`));
