/* Healthium Leads – Microsoft 365 sync (SharePoint lists through Microsoft Graph).
   Shared by index.html (phone app) and dashboard.html.

   IT fills these three values in once (see README, "Microsoft 365 setup"), so the team
   only taps "Sign in with Microsoft". They can also be typed in Settings instead. */
(function () {
"use strict";
const DEFAULTS = {
  tenant: "",   // Directory (tenant) ID, or the company domain, e.g. "healthium.com"
  clientId: "", // Application (client) ID of the app registration
  site: ""      // SharePoint site link, e.g. "https://healthium.sharepoint.com/sites/SalesLeads"
};

const LISTS = { leads: "Healthium Leads", activities: "Healthium Events" };
const SCOPES = "openid profile offline_access User.Read Sites.ReadWrite.All";
const SETUP_SCOPES = SCOPES + " Sites.Manage.All"; // only asked for by "Set up SharePoint lists"
const K = "hl2.m365", PK = "hl2.pkce";

const load = () => { try { return JSON.parse(localStorage.getItem(K)) || {}; } catch (e) { return {}; } };
const store = o => { try { localStorage.setItem(K, JSON.stringify(o)); } catch (e) {} };
const patch = o => { const s = Object.assign(load(), o); store(s); return s; };
const sleep = ms => new Promise(r => setTimeout(r, ms));

function cfg(set) {
  set = set || {};
  return {
    tenant: String(set.msTenant || DEFAULTS.tenant || "").trim(),
    clientId: String(set.msClient || DEFAULTS.clientId || "").trim(),
    site: String(set.msSite || DEFAULTS.site || "").trim().replace(/\/+$/, "")
  };
}
const configured = set => { const c = cfg(set); return !!(c.tenant && c.clientId && /^https:\/\/[^/]+\.sharepoint\.com(\/|$)/i.test(c.site)); };
const hasDefaults = () => !!(DEFAULTS.tenant && DEFAULTS.clientId && DEFAULTS.site);
const signedIn = () => { const s = load(); return !!(s.refresh || (s.access && s.exp > Date.now())); };
const user = () => load().user || null;
const redirectUri = () => location.origin + location.pathname.replace(/index\.html$/, "");

// ------------------------------------------------------------------ sign-in (OAuth 2 code flow with PKCE)
const b64u = buf => btoa(String.fromCharCode.apply(null, new Uint8Array(buf))).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
const rand = n => b64u(crypto.getRandomValues(new Uint8Array(n)));

async function signIn(set, opts) {
  opts = opts || {};
  const c = cfg(set);
  if (!c.tenant || !c.clientId) throw new Error("Microsoft 365 details are missing");
  const verifier = rand(48), state = rand(16), scope = opts.setup ? SETUP_SCOPES : SCOPES;
  const challenge = b64u(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(verifier)));
  // localStorage, not sessionStorage: on Android the sign-in page can come back in a different tab.
  localStorage.setItem(PK, JSON.stringify({ verifier, state, scope, setup: !!opts.setup, tenant: c.tenant, clientId: c.clientId, at: Date.now() }));
  const p = new URLSearchParams({ client_id: c.clientId, response_type: "code", redirect_uri: redirectUri(), response_mode: "query",
    scope, state, code_challenge: challenge, code_challenge_method: "S256", prompt: "select_account" });
  location.assign("https://login.microsoftonline.com/" + encodeURIComponent(c.tenant) + "/oauth2/v2.0/authorize?" + p);
}

function readIdToken(t) {
  try {
    const b = t.split(".")[1].replace(/-/g, "+").replace(/_/g, "/");
    const c = JSON.parse(decodeURIComponent(escape(atob(b + "===".slice((b.length + 3) % 4)))));
    return { name: c.name || "", email: c.preferred_username || c.email || "" };
  } catch (e) { return null; }
}

async function tokenCall(tenant, body) {
  let res, j;
  try {
    res = await fetch("https://login.microsoftonline.com/" + encodeURIComponent(tenant) + "/oauth2/v2.0/token",
      { method: "POST", headers: { "Content-Type": "application/x-www-form-urlencoded" }, body: new URLSearchParams(body) });
    j = await res.json();
  } catch (e) { return { ok: false, offline: true, error: "offline" }; }
  if (!res.ok || !j.access_token) return { ok: false, code: j.error || "", error: (j.error_description || j.error || "Sign-in failed").split(/\r?\n/)[0] };
  const s = { access: j.access_token, exp: Date.now() + (Number(j.expires_in) || 3600) * 1000, scope: j.scope || body.scope, tenant, clientId: body.client_id };
  if (j.refresh_token) s.refresh = j.refresh_token;
  if (j.id_token) { const u = readIdToken(j.id_token); if (u) s.user = u; }
  patch(s);
  return { ok: true };
}

// Call once when the page loads. Returns null when this load isn't a return from Microsoft sign-in.
async function handleRedirect() {
  const q = new URLSearchParams(location.search);
  if (!q.has("state") || !(q.has("code") || q.has("error"))) return null;
  let p = null; try { p = JSON.parse(localStorage.getItem(PK) || "null"); } catch (e) {}
  history.replaceState(null, "", location.pathname + location.hash);
  if (!p || p.state !== q.get("state")) return { ok: false, error: "The sign-in took too long. Please try again." };
  localStorage.removeItem(PK);
  if (q.has("error")) return { ok: false, error: (q.get("error_description") || q.get("error")).split(/\r?\n/)[0] };
  const st = load();
  if (st.clientId && st.clientId !== p.clientId) store({}); // different app registration: start clean
  const r = await tokenCall(p.tenant, { client_id: p.clientId, grant_type: "authorization_code", code: q.get("code"),
    redirect_uri: redirectUri(), code_verifier: p.verifier, scope: p.scope });
  if (!r.ok) return r;
  return { ok: true, setup: p.setup, user: user() };
}

function signOut() { try { localStorage.removeItem(K); localStorage.removeItem(PK); } catch (e) {} }

let refreshing = null;
async function token(set) {
  const c = cfg(set), s = load();
  if (!s.access && !s.refresh) throw { error: "signin" };
  if (s.clientId && s.clientId !== c.clientId) throw { error: "signin" };
  if (s.access && s.exp > Date.now() + 60000) return s.access;
  if (!s.refresh) throw { error: "signin" };
  if (!refreshing) refreshing = tokenCall(c.tenant, { client_id: c.clientId, grant_type: "refresh_token", refresh_token: s.refresh, scope: s.scope || SCOPES })
    .finally(() => { refreshing = null; });
  const r = await refreshing;
  if (!r.ok) {
    if (r.offline) throw { offline: true, error: "offline" };
    if (/invalid_grant|interaction_required|login_required|consent_required/.test(r.code)) { const t = load(); delete t.refresh; delete t.access; store(t); throw { error: "signin" }; }
    throw { error: r.error };
  }
  return load().access;
}

// ------------------------------------------------------------------ Microsoft Graph
async function graph(set, path, opts, tries) {
  opts = opts || {}; tries = tries == null ? 2 : tries;
  const tok = await token(set);
  let res;
  try {
    res = await fetch(/^https:/.test(path) ? path : "https://graph.microsoft.com/v1.0" + path, {
      method: opts.method || "GET",
      headers: { Authorization: "Bearer " + tok, "Content-Type": "application/json", Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly" },
      body: opts.body ? JSON.stringify(opts.body) : undefined
    });
  } catch (e) { throw { offline: true, error: "offline" }; }
  if ((res.status === 429 || res.status === 503 || res.status === 504) && tries > 0) {
    await sleep(Math.min(20, Number(res.headers.get("Retry-After")) || 3) * 1000);
    return graph(set, path, opts, tries - 1);
  }
  if (res.status === 401 && tries > 0) { patch({ exp: 0 }); return graph(set, path, opts, tries - 1); }
  if (res.status === 204) return {};
  const j = await res.json().catch(() => ({}));
  if (!res.ok) throw { status: res.status, error: (j.error && j.error.message) || ("HTTP " + res.status) };
  return j;
}

const COMMON = [
  { name: "RecordId", text: {}, indexed: true },
  { name: "Updated", number: {}, indexed: true },
  { name: "Deleted", boolean: {} },
  { name: "Mode", text: {} }
];
const COLS = {
  leads: ["Mobile", "EmailAddress", "Organisation", "Temperature", "LeadStatus", "EventName", "CapturedBy", "CapturedOn"],
  activities: ["EventType", "StartDate", "EndDate", "Venue", "Team"]
};
function listDef(kind) {
  return {
    displayName: LISTS[kind], list: { template: "genericList" },
    columns: COMMON.concat(COLS[kind].map(n => ({ name: n, text: {} })),
      [{ name: "Data", text: { allowMultipleLines: true, textType: "plain", linesForEditing: 6 } }])
  };
}

async function ensureIds(set, create) {
  const c = cfg(set), s = load();
  if (!create && s.ids && s.ids.site === c.site && s.ids.leads && s.ids.activities) return s.ids;
  const u = new URL(c.site), path = u.pathname.replace(/\/+$/, "");
  let site;
  try { site = await graph(set, "/sites/" + u.hostname + (path ? ":" + path : "") + "?$select=id,displayName"); }
  catch (e) { if (e.status === 404 || e.status === 400) throw { error: "site" }; throw e; }
  const all = [];
  let next = "/sites/" + site.id + "/lists?$select=id,displayName";
  while (next) { const j = await graph(set, next); all.push.apply(all, j.value || []); next = j["@odata.nextLink"] || ""; }
  const ids = { site: c.site, siteId: site.id, siteName: site.displayName || "" };
  for (const kind of ["leads", "activities"]) {
    let l = all.find(x => x.displayName === LISTS[kind]);
    if (!l) {
      if (!create) throw { error: "nolists" };
      l = await graph(set, "/sites/" + site.id + "/lists", { method: "POST", body: listDef(kind) });
    }
    ids[kind] = l.id;
  }
  patch({ ids, map: s.ids && s.ids.site === c.site ? (s.map || {}) : {} });
  return ids;
}

function result(e) {
  if (e && e.offline) return { ok: false, offline: true, error: "offline" };
  if (e && e.error === "signin") return { ok: false, error: "signin" };
  if (e && e.error === "nolists") return { ok: false, error: "nolists" };
  if (e && e.error === "site") return { ok: false, error: "site" };
  if (e && e.status === 403) return { ok: false, error: "denied" };
  return { ok: false, error: (e && e.error) || String(e) };
}

const cut = (v, n) => String(v == null ? "" : Array.isArray(v) ? v.join(", ") : v).slice(0, n || 255);
function toFields(kind, r, extra) {
  const f = { Title: cut(r.name || r.mobile || r.email || "(no name)"), RecordId: String(r.id), Updated: Number(r.updatedAt) || Date.now(),
    Deleted: !!r.deleted, Mode: cut(r.mode || "surgeon"), Data: JSON.stringify(r) };
  if (kind === "activities") Object.assign(f, { EventType: cut(r.type), StartDate: cut(r.startDate), EndDate: cut(r.endDate),
    Venue: cut([r.venue, r.city, r.booth && ("Booth " + r.booth)].filter(Boolean).join(" · ")), Team: cut(r.team) });
  else Object.assign(f, { Mobile: cut(r.mobile), EmailAddress: cut(r.email), Organisation: cut(r.hospital || r.company),
    Temperature: cut(r.temperature), LeadStatus: cut(r.status), EventName: cut((extra && extra.actName && extra.actName(r.activityId)) || r.event),
    CapturedBy: cut(r.attendedBy), CapturedOn: cut(r.date) });
  return f;
}

// Save records. collection: "leads" | "activities". Returns {ok} or {ok:false,error,offline?}.
async function push(set, collection, records, extra) {
  try {
    const ids = await ensureIds(set);
    const listId = ids[collection === "activities" ? "activities" : "leads"];
    const base = "/sites/" + ids.siteId + "/lists/" + listId + "/items";
    for (const r of records) {
      if (!r || !r.id || String(r.id).indexOf("sample-") === 0) continue; // dashboard sample data never leaves the browser
      const fields = toFields(collection === "activities" ? "activities" : "leads", r, extra);
      let itemId = (load().map || {})[r.id] || null;
      if (!itemId) {
        const f = await graph(set, base + "?$select=id&$filter=fields/RecordId eq '" + String(r.id).replace(/'/g, "''") + "'");
        itemId = (f.value && f.value[0] && f.value[0].id) || null;
      }
      if (itemId) {
        try { await graph(set, base + "/" + itemId + "/fields", { method: "PATCH", body: fields }); }
        catch (e) { if (e.status === 404) itemId = null; else throw e; }
      }
      if (!itemId) itemId = (await graph(set, base, { method: "POST", body: { fields } })).id;
      const s = load(); s.map = s.map || {}; s.map[r.id] = itemId; store(s);
    }
    return { ok: true };
  } catch (e) { return result(e); }
}

// Fetch records changed after `since` (ms, 0 = everything). Returns {ok, activities:[], leads:[], now}.
async function pull(set, since) {
  try {
    const ids = await ensureIds(set), now = Date.now(), out = { ok: true, activities: [], leads: [], now }, map = {};
    for (const kind of ["activities", "leads"]) {
      let next = "/sites/" + ids.siteId + "/lists/" + ids[kind] + "/items?$expand=fields($select=RecordId,Updated,Data)&$top=500" +
        (since > 0 ? "&$filter=fields/Updated gt " + Math.floor(since) : "");
      while (next) {
        const j = await graph(set, next);
        (j.value || []).forEach(it => {
          const f = it.fields || {};
          if (!f.Data) return;
          try { const r = JSON.parse(f.Data); if (r && r.id) { out[kind].push(r); map[r.id] = it.id; } } catch (e) {}
        });
        next = j["@odata.nextLink"] || "";
      }
    }
    const s = load(); s.map = Object.assign(s.map || {}, map); store(s);
    return out;
  } catch (e) { return result(e); }
}

// Check the connection: {ok, siteName} or an error.
async function ping(set) { try { const ids = await ensureIds(set); return { ok: true, siteName: ids.siteName }; } catch (e) { return result(e); } }

// Create the two SharePoint lists (needs a site owner / admin, once). Redirects to Microsoft first
// when the extra "manage lists" permission hasn't been granted to this sign-in yet.
async function setupLists(set) {
  const s = load();
  if (!signedIn() || !/Sites\.Manage\.All/i.test(s.scope || "")) { await signIn(set, { setup: true }); return { ok: false, redirecting: true }; }
  try { const ids = await ensureIds(set, true); return { ok: true, siteName: ids.siteName }; } catch (e) { return result(e); }
}

function message(err) {
  return ({ signin: "Sign in with Microsoft to sync", nolists: "SharePoint lists not set up yet",
    site: "SharePoint site not found", denied: "No access to the SharePoint site",
    offline: "Offline · will sync when back" })[err] || ("Sync error: " + err);
}

window.HLM365 = { DEFAULTS, LISTS, cfg, configured, hasDefaults, signedIn, user, redirectUri, signIn, signOut, handleRedirect,
  push, pull, ping, setupLists, message, _toFields: toFields, _listDef: listDef };
})();
