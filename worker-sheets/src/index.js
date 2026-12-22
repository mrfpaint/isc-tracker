// MRF ISC Tracker — Sheets worker v5 (Google Sheets + D1 migration layer)
//
// SAFE FOR A PUBLIC REPO: nothing sensitive is hard-coded. Required dashboard config:
//   Plaintext vars : SHEET_ID, GOOGLE_CLIENT_ID, MODE_DEFAULT ("sheets"|"dual"|"d1"),
//                    MODE_OVERRIDES (JSON, e.g. {"Dealers":"d1"})
//   Secrets        : GOOGLE_CLIENT_SECRET, GOOGLE_REFRESH_TOKEN, ADMIN_TOKEN
//   Bindings       : DB -> D1 database "fieldone"
//
// Read filtering:
//   Plaintext var  : SCOPE_MODE "off" (default) = every read returns the whole table, as before;
//                                "on" = a read carrying &as=<role>:<id> returns only that person's slice.
//
// Sign-in (build 2026-12-22.1-auth):
//   Secrets        : AUTH_SECRET (long random string; signs the login tokens)
//                    SERVICE_KEY (long random string; for scripts and other workers, sent as X-Service-Key)
//   Plaintext var  : AUTH_MODE  "off" (default) = nothing is refused, exactly the old behaviour;
//                                "on" = every data call needs a login token or the service key,
//                                       and the password column is blanked in every read.
//   POST /auth/login            {kind, username, password} -> {ok, token, table, id}
//   POST /auth/change-password  {current, next}  (token) -> {ok}
//   Roll-out: deploy with AUTH_MODE off -> release the app that signs in here -> give the scripts
//   the service key -> only then set AUTH_MODE to "on".
//
// Migration model (see MIGRATION_PLAN_D1.md):
//   sheets : exactly today's behaviour — Google Sheets only (default; deploy is a no-op)
//   dual   : Sheets stays authoritative (sync writes + reads), every write mirrored to D1
//            in the background so the D1 copy warms up under real traffic
//   d1     : D1 authoritative; Sheets untouched
// Mode is resolved per sheet/table, so cutover happens table by table.
//
// Admin endpoints (require ?token=<ADMIN_TOKEN>):
//   POST /admin/backfill?sheet=X   copy one sheet (or all data tables if omitted) into D1
//   GET  /admin/verify             row counts + id-set hash, Sheets vs D1, per table

const CORS = {
  'Access-Control-Allow-Origin': '*',
  'Access-Control-Allow-Methods': 'GET, POST, PUT, DELETE, OPTIONS',
  'Access-Control-Allow-Headers': 'Content-Type, Authorization, X-Service-Key',
  'Access-Control-Max-Age': '86400',   // the token header makes every call ask permission first; let the browser remember the answer for a day
  'Content-Type': 'application/json'
};

// The sheets that /admin/backfill and /admin/verify walk. NOT a routing list — see getMode().
const DATA_TABLES = ['Users','STs','BDOs','ASMs','RSMs','Admins','Entries','Attendance',
  'ST_Visits','BDO_Visits','ASM_Visits','RSM_Visits','Dealers','Influencers','Painters'];

let _cachedToken = null;
let _tokenExpiry = 0;

export default {
  async fetch(request, env, ctx) {
    if (request.method === 'OPTIONS') return new Response(null, { headers: CORS });
    const url = new URL(request.url);
    const path = url.pathname;
    try {
      // BUILD marker: bump the date/tag on EVERY worker change (any chat session), then after
      // pasting to the dashboard confirm /ping shows this exact build — instantly proves the
      // deployed code and worker-sheets/src/index.js in the project folder are the same version.
      if (path === '/ping') return json({ status: 'ok', worker: 'mrf-isc-tracker', v: 5, build: '2026-12-22.1-auth', auth: authOn(env) ? 'on' : 'off', scope: scopeOn(env) ? 'on' : 'off' });

      // ── Sign-in ──────────────────────────────────────────────────────
      if (request.method === 'POST' && path === '/auth/login') return await handleLogin(await request.json(), env);
      const caller = await identifyCaller(request, env);
      const enforce = authOn(env);
      // /admin/* keeps its own ADMIN_TOKEN check below
      if (enforce && !caller && !path.startsWith('/admin/')) return json({ error: 'unauthorized' }, 401);
      if (request.method === 'POST' && path === '/auth/change-password') return await handleChangePassword(await request.json(), caller, env, ctx);

      // ── Core data endpoints (mode-aware) ─────────────────────────────
      if (request.method === 'GET'  && path === '/sheets/read')     return await handleRead(url, env, enforce);
      if (request.method === 'POST' && path === '/sheets/append')   return await handleAppend(await request.json(), env, ctx);
      if (request.method === 'POST' && path === '/sheets/update')   return await handleUpdate(await request.json(), env, ctx);
      if (request.method === 'POST' && path === '/sheets/writerow') return await handleWriteRow(await request.json(), env);
      if (request.method === 'POST' && path === '/sheets/addsheet') return await handleAddSheet(await request.json(), env, ctx);

      // ── Migration admin ──────────────────────────────────────────────
      if (path === '/admin/backfill') return await handleBackfill(url, env);   // GET or POST, token-guarded
      if (request.method === 'GET' && path === '/admin/verify') return await handleVerify(url, env);

      // ── PCM (still Sheets-backed; migrates in a later phase) ─────────
      const pcm = await handlePCM(request, url, path, env);
      if (pcm) return pcm;

      return json({ error: 'Not found', path }, 404);
    } catch (e) {
      return json({ error: e.message }, 500);
    }
  }
};

/* ═══════════ mode resolution ═══════════ */

function getMode(env, sheetName) {
  const name = String(sheetName || '').split('!')[0];
  // EVERY table follows the mode, listed in DATA_TABLES or not. The app keeps adding tables (Expenses,
  // RERALeads, AuditLog, ISC_Visits ...) that exist only in D1. Build 2026-12-21.1 sent any table not in
  // DATA_TABLES to Google Sheets, where there is no such tab — Close Day, Leads and the audit log failed
  // with "Unable to parse range" until it was rolled back. DATA_TABLES is only the backfill / verify list.
  try {
    const o = JSON.parse(env.MODE_OVERRIDES || '{}');
    if (o[name]) return o[name];
  } catch (_) {}
  return env.MODE_DEFAULT || 'sheets';
}

function safeName(name) {
  const n = String(name || '').split('!')[0];
  if (!/^[A-Za-z0-9_\- ]+$/.test(n)) throw new Error('invalid table name');
  return n;
}

/* ═══════════ core handlers ═══════════ */

/* ═══════════ sign-in ═══════════
   The worker checks the password itself and hands back a signed token, so the app never needs the
   password column. With AUTH_MODE "on" the column is blanked in every read. */

function authOn(env) {
  // Without AUTH_SECRET nobody could get a token, so "on" is ignored rather than locking everyone out.
  return String(env.AUTH_MODE || '').toLowerCase() === 'on' && !!env.AUTH_SECRET;
}

const TOKEN_DAYS = 7;
const LOGIN_TABLES = { isc: ['Users'], bdo: ['STs', 'BDOs'], asm: ['ASMs'], rsm: ['RSMs'], admin: ['Admins'] };

const b64u = (bytes) => btoa(String.fromCharCode(...bytes)).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
const unb64u = (s) => Uint8Array.from(atob(s.replace(/-/g, '+').replace(/_/g, '/')), c => c.charCodeAt(0));

async function hmacKey(env) {
  return crypto.subtle.importKey('raw', new TextEncoder().encode(env.AUTH_SECRET), { name: 'HMAC', hash: 'SHA-256' }, false, ['sign', 'verify']);
}

async function makeToken(env, payload) {
  const body = b64u(new TextEncoder().encode(JSON.stringify(payload)));
  const sig = await crypto.subtle.sign('HMAC', await hmacKey(env), new TextEncoder().encode(body));
  return body + '.' + b64u(new Uint8Array(sig));
}

async function readToken(env, token) {
  try {
    const [body, sig] = String(token || '').split('.');
    if (!body || !sig || !env.AUTH_SECRET) return null;
    const ok = await crypto.subtle.verify('HMAC', await hmacKey(env), unb64u(sig), new TextEncoder().encode(body));
    if (!ok) return null;
    const p = JSON.parse(new TextDecoder().decode(unb64u(body)));
    return p && p.exp > Date.now() ? p : null;
  } catch (_) { return null; }
}

function sameText(a, b) {   // comparison that does not stop at the first different character
  a = String(a); b = String(b);
  let diff = a.length ^ b.length;
  for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i % (b.length || 1));
  return diff === 0;
}

async function identifyCaller(request, env) {
  const key = request.headers.get('X-Service-Key');
  if (key && env.SERVICE_KEY && sameText(key, env.SERVICE_KEY)) return { service: true };
  const m = /^Bearer\s+(.+)$/i.exec(request.headers.get('Authorization') || '');
  return m ? await readToken(env, m[1]) : null;
}

// One table as a list of objects, from wherever that table currently lives (D1 or Google Sheets).
async function readRows(env, name) {
  if (getMode(env, name) === 'd1') {
    const rs = await env.DB.prepare(`SELECT * FROM "${safeName(name)}"`).all();
    return rs.results.map(r => { const o = {}; for (const k in r) o[k] = r[k] == null ? '' : String(r[k]); return o; });
  }
  const rows = (await sheetsReadRaw(env, name)).values || [];
  if (rows.length < 2) return [];
  const headers = rows[0];
  return rows.slice(1).map(r => { const o = {}; headers.forEach((h, i) => { if (h) o[h] = String(r[i] ?? ''); }); return o; });
}

// Same rules the app used on the phone: username ignores case; password ignores case for field
// roles and is exact for admins; Purged rows do not exist; Inactive rows cannot sign in.
function passwordMatches(kind, stored, typed) {
  const s = String(stored || '').trim(), t = String(typed || '').trim();
  if (!s || !t) return false;
  return kind === 'admin' ? sameText(s, t) : sameText(s.toLowerCase(), t.toLowerCase());
}

async function handleLogin(body, env) {
  if (!env.AUTH_SECRET) return json({ error: 'sign-in is not set up on this worker' }, 503);
  const kind = String((body && body.kind) || '');
  const u = String((body && body.username) || '').trim().toLowerCase();
  const p = String((body && body.password) || '');
  const tables = LOGIN_TABLES[kind];
  if (!tables || !u || !p.trim()) return json({ error: 'kind, username and password required' }, 400);

  let inactive = false;
  for (const table of tables) {   // STs before BDOs: the same order the app used
    const rows = await readRows(env, table);
    for (const r of rows) {
      if (String(r.username || '').trim().toLowerCase() !== u) continue;
      const status = String(r.status || 'Active').trim().toLowerCase();
      if (status === 'purged' || !passwordMatches(kind, r.password, p)) continue;
      if (status === 'inactive') { inactive = true; continue; }
      const id = String(r.id || r.username || '');
      const exp = Date.now() + TOKEN_DAYS * 86400000;
      const token = await makeToken(env, { k: kind, t: table, id, exp });
      return json({ ok: true, token, table, id, exp });
    }
  }
  return inactive ? json({ error: 'inactive' }, 403) : json({ error: 'invalid' }, 401);
}

async function handleChangePassword(body, caller, env, ctx) {
  if (!caller || caller.service || !caller.t) return json({ error: 'unauthorized' }, 401);
  const next = String((body && body.next) || '').trim();
  if (next.length < 4) return json({ error: 'new password too short' }, 400);
  const row = (await readRows(env, caller.t)).find(r => String(r.id || r.username || '') === String(caller.id));
  if (!row || !passwordMatches(caller.k, row.password, body && body.current)) return json({ error: 'wrong password' }, 403);
  const matchField = row.id ? 'id' : 'username';
  return await handleUpdate({ sheet: caller.t, matchField, matchVal: caller.id, updates: { password: next } }, env, ctx);
}

function blankPasswords(values) {
  if (!values || !values.length) return values;
  const idx = values[0].map((h, i) => String(h).trim().toLowerCase() === 'password' ? i : -1).filter(i => i > -1);
  if (!idx.length) return values;
  return values.map((row, n) => n === 0 ? row : row.map((c, i) => idx.includes(i) ? '' : c));
}

async function handleRead(url, env, enforce) {
  const sheetParam = url.searchParams.get('sheet');
  if (!sheetParam) return json({ error: 'sheet param required' }, 400);
  const name = sheetParam.split('!')[0];
  const range = sheetParam.includes('!') ? sheetParam.split('!')[1] : null;

  if (getMode(env, name) === 'd1') {
    const t = safeName(name);
    const headers = await tableColumns(env, t);
    if (!headers.length) return json({ values: [] });
    if (range === '1:1') return json({ range: `${t}!1:1`, values: [headers] });

    // Server-side scoping (only with SCOPE_MODE "on"): the client sends &as=<role>:<id> and D1 returns
    // only that viewer's slice — an ISC gets their ~40 entries instead of the whole 10k-row table.
    // Scope failures fail OPEN (full table) so a bad scope can never blank someone's app.
    let where = null;
    const asParam = url.searchParams.get('as') || '';
    if (scopeOn(env) && asParam.includes(':')) {
      const role = asParam.slice(0, asParam.indexOf(':'));
      const id = asParam.slice(asParam.indexOf(':') + 1);
      try { where = await scopeWhereClause(env, t, role, id); } catch (_) { where = null; }
    }
    const sql = `SELECT * FROM "${t}"` + (where ? ` WHERE ${where.sql}` : '');
    const stmt = where ? env.DB.prepare(sql).bind(...where.binds) : env.DB.prepare(sql);
    const rs = await stmt.all();
    const rows = rs.results.map(r => headers.map(h => r[h] == null ? '' : String(r[h])));
    const values = [headers, ...rows];
    return json({ range: t, majorDimension: 'ROWS', values: enforce ? blankPasswords(values) : values });
  }
  // sheets / dual: read from Google Sheets (unchanged behaviour)
  const data = await sheetsReadRaw(env, sheetParam);
  // A range that skips row 1 has no header to find the column by, so with sign-in on it is refused for the login tables.
  if (enforce && data && data.values) {
    const isLoginTable = Object.values(LOGIN_TABLES).flat().includes(name);
    if (isLoginTable && range && !/^(A?1:|1:1$)/i.test(range)) return json({ error: 'range reads are not allowed on this sheet' }, 403);
    data.values = blankPasswords(data.values);
  }
  return json(data);
}

/* ═══════════ server-side scoping ═══════════
   Mirrors the app's role model: ISC own rows · ST/SE own rows + ISCs via Users.stId · BDO/BDE own
   rows + ISCs via Users.bdoId · ASM own rows + ISCs / STs / BDOs via asmId · RSM, heads, admin all.
   NOTE: until the auth build, `as` is client-asserted — this is a bandwidth/perf feature first. */

// Off unless the dashboard var SCOPE_MODE is "on": with it off every read returns the whole table and
// the app filters it, exactly as the worker before 2026-12-21 did.
function scopeOn(env) { return String(env.SCOPE_MODE || '').toLowerCase() === 'on'; }

const SCOPED_TABLES = { Entries: 'isc', Attendance: 'isc', ST_Visits: 'emp', BDO_Visits: 'emp', ASM_Visits: 'emp', RSM_Visits: 'emp' };

async function scopeWhereClause(env, table, role, id) {
  const kind = SCOPED_TABLES[table];
  if (!kind || !role || !id || role === 'admin') return null;

  // RSMs and heads read unscoped (build 2026-12-21.2): the app also gives them the people whose ASM
  // seat is vacant, matched by region, and gives NH the east and west regions — rules this SQL cannot
  // mirror, so a scoped read hid those people. The app filters the full table itself, as it always did.
  if (role === 'rsm') return null;

  if (kind === 'isc') {   // tables keyed by iscId
    // "iscId" holds more than ISC ids: in Attendance every ST / BDO / ASM / RSM marks under their own
    // id in the same column. So each viewer gets their own rows, and an ASM also gets the STs and BDOs
    // mapped to them (build 2026-12-21.2 — before this an ASM's Team Attendance showed every ST / BDO
    // as Unmarked, and an ST / BDO / ASM signing in on another phone looked unmarked to themselves).
    if (role === 'isc') return { sql: `"iscId" = ?1`, binds: [id] };
    if (role === 'st')  return { sql: `("iscId" = ?1 OR "iscId" IN (SELECT id FROM "Users" WHERE "stId" = ?1))`, binds: [id] };
    if (role === 'bdo') return { sql: `("iscId" = ?1 OR "iscId" IN (SELECT id FROM "Users" WHERE "bdoId" = ?1))`, binds: [id] };
    if (role === 'asm') return {
      sql: `("iscId" = ?1 OR "iscId" IN (SELECT id FROM "Users" WHERE "asmId" = ?1) OR "iscId" IN (SELECT id FROM "STs" WHERE "asmId" = ?1) OR "iscId" IN (SELECT id FROM "BDOs" WHERE "asmId" = ?1))`,
      binds: [id]
    };
    return null;
  }

  // visit tables keyed by empId — the viewer plus everyone below them
  if (role === 'isc' || role === 'st' || role === 'bdo') return { sql: `"empId" = ?1`, binds: [id] };
  if (role === 'asm') return {
    sql: `("empId" = ?1 OR "empId" IN (SELECT id FROM "STs" WHERE "asmId" = ?1) OR "empId" IN (SELECT id FROM "BDOs" WHERE "asmId" = ?1))`,
    binds: [id]
  };
  return null;
}

async function handleAppend(body, env, ctx) {
  const { sheet, row } = body || {};
  if (!sheet || !row) return json({ error: 'sheet and row required' }, 400);
  const mode = getMode(env, sheet);

  if (mode === 'd1') {
    const t = safeName(sheet);
    const headers = await tableColumns(env, t);
    if (!headers.length) return json({ error: `table ${t} does not exist in D1` }, 400);
    const obj = {}; headers.forEach((h, i) => obj[h] = String(row[i] ?? ''));
    await d1Insert(env, t, obj);
    return json({ ok: true, mode: 'd1' });
  }

  // sheets & dual: Sheets write is synchronous (it stays authoritative for reads in dual)
  const result = await sheetsAppend(env, sheet, row);
  if (mode === 'dual') {
    ctx.waitUntil((async () => {
      try {
        const t = safeName(sheet);
        const h = await sheetsReadRaw(env, sheet + '!1:1');
        const headers = (h.values && h.values[0]) || [];
        if (!headers.length) return;
        await ensureTable(env, t, headers);
        const obj = {}; headers.forEach((hd, i) => { if (hd) obj[hd] = String(row[i] ?? ''); });
        await d1Insert(env, t, obj);
      } catch (_) { /* mirror failures never break the user's save; verify endpoint catches drift */ }
    })());
  }
  return json(result);
}

async function handleUpdate(body, env, ctx) {
  const { sheet, matchField, matchVal, updates } = body || {};
  if (!sheet || !matchField || matchVal === undefined || !updates) return json({ error: 'missing params' }, 400);
  const mode = getMode(env, sheet);

  if (mode === 'd1') {
    await d1Update(env, safeName(sheet), matchField, matchVal, updates);
    return json({ ok: true, mode: 'd1' });
  }
  const result = await sheetsUpdate(env, sheet, matchField, matchVal, updates);
  if (mode === 'dual') {
    ctx.waitUntil(d1Update(env, safeName(sheet), matchField, matchVal, updates).catch(() => {}));
  }
  return json(result.body, result.status);
}

async function handleWriteRow(body, env) {
  // Used by the admin "Fix Sheet Headers" tool — Sheets-specific by nature.
  const { sheet, rowNum, row } = body || {};
  if (!sheet || !rowNum || !row) return json({ error: 'missing params' }, 400);
  if (getMode(env, sheet) === 'd1' && Number(rowNum) === 1) {
    // Header repair against D1 = make sure every named column exists
    const t = safeName(sheet);
    await ensureTable(env, t, row.filter(Boolean));
    return json({ ok: true, mode: 'd1', columns: row.filter(Boolean).length });
  }
  return json(await sheetsWriteRow(env, sheet, rowNum, row));
}

async function handleAddSheet(body, env, ctx) {
  const { title } = body || {};
  if (!title) return json({ error: 'title required' }, 400);
  const mode = getMode(env, title);
  if (mode !== 'sheets') await ensureTable(env, safeName(title), ['id']);
  if (mode === 'd1') return json({ ok: true, mode: 'd1' });
  return json(await sheetsAddSheet(env, title));
}

/* ═══════════ migration admin ═══════════ */

function authed(url, env) { return env.ADMIN_TOKEN && url.searchParams.get('token') === env.ADMIN_TOKEN; }

async function handleBackfill(url, env) {
  if (!authed(url, env)) return json({ error: 'unauthorized' }, 401);
  const one = url.searchParams.get('sheet');
  const reset = url.searchParams.get('reset') === '1';   // wipe each table first -> D1 becomes an exact snapshot of the sheet (also removes rows deleted from the sheet)
  const list = one ? [one] : DATA_TABLES;
  const out = {};
  for (const s of list) {
    try {
      const t = safeName(s);
      const data = await sheetsReadRaw(env, s);
      const rows = data.values || [];
      if (rows.length < 1) { out[s] = 'sheet empty'; continue; }
      if (reset) { try { await env.DB.prepare(`DELETE FROM "${t}"`).run(); } catch (_) {} }
      const headers = rows[0].map(h => String(h || '').trim());
      const named = headers.filter(Boolean);
      if (!named.length) { out[s] = 'no headers'; continue; }
      await ensureTable(env, t, named);
      let imported = 0, skipped = 0;
      const stmts = [];
      for (const r of rows.slice(1)) {
        if (!r || !r.some(c => c !== '' && c != null)) { skipped++; continue; }
        const obj = {}; headers.forEach((h, i) => { if (h) obj[h] = String(r[i] ?? ''); });
        stmts.push(d1InsertStmt(env, t, obj));
        imported++;
      }
      for (let i = 0; i < stmts.length; i += 40) await env.DB.batch(stmts.slice(i, i + 40));
      out[s] = { imported, skippedEmpty: skipped };
    } catch (e) { out[s] = 'error: ' + e.message; }
  }
  return json(out);
}

async function handleVerify(url, env) {
  if (!authed(url, env)) return json({ error: 'unauthorized' }, 401);
  const out = {};
  // Migration progress summary: which mode each table is actually serving reads from
  const modes = {};
  DATA_TABLES.forEach((s) => { modes[s] = getMode(env, s); });
  const onD1 = DATA_TABLES.filter((s) => modes[s] === 'd1').length;
  out._migration = {
    defaultMode: env.MODE_DEFAULT || 'sheets',
    tablesOnD1: `${onD1} of ${DATA_TABLES.length}`,
    complete: onD1 === DATA_TABLES.length,
    modes,
  };
  for (const s of DATA_TABLES) {
    const r = { mode: modes[s], sheets: null, d1: null, match: false };
    let sheetIds = null, d1Ids = null;
    try {
      const data = await sheetsReadRaw(env, s);
      const rows = (data.values || []);
      const hdr = rows[0] || [];
      const body = rows.slice(1).filter(x => x && x.some(c => c !== '' && c != null));
      r.sheets = body.length;
      const idIdx = hdr.indexOf('id');
      if (idIdx > -1) sheetIds = body.map(x => String(x[idIdx] ?? ''));
    } catch (e) { r.sheets = 'error: ' + e.message; }
    try {
      const rs = await env.DB.prepare(`SELECT id FROM "${safeName(s)}"`).all();
      d1Ids = rs.results.map(x => String(x.id ?? ''));
      r.d1 = d1Ids.length;
    } catch (e) { r.d1 = 'no table'; }
    if (typeof r.sheets === 'number' && typeof r.d1 === 'number') {
      r.match = r.sheets === r.d1 && (!sheetIds || !d1Ids || await hashIds(sheetIds) === await hashIds(d1Ids));
    }
    out[s] = r;
  }
  return json(out);
}

async function hashIds(ids) {
  const buf = new TextEncoder().encode([...ids].sort().join('|'));
  const digest = await crypto.subtle.digest('SHA-256', buf);
  return [...new Uint8Array(digest)].map(b => b.toString(16).padStart(2, '0')).join('');
}

/* ═══════════ D1 helpers ═══════════ */

async function tableColumns(env, table) {
  try {
    const rs = await env.DB.prepare(`PRAGMA table_info("${safeName(table)}")`).all();
    return rs.results.map(r => r.name);
  } catch (_) { return []; }
}

async function ensureTable(env, table, headers) {
  const t = safeName(table);
  const named = headers.map(h => String(h || '').trim()).filter(Boolean);
  if (!named.length) throw new Error('no columns for ' + t);
  const existing = await tableColumns(env, t);
  if (!existing.length) {
    const cols = named.map(h => h === 'id' ? `"id" TEXT PRIMARY KEY` : `"${h}" TEXT DEFAULT ''`).join(', ');
    await env.DB.prepare(`CREATE TABLE IF NOT EXISTS "${t}" (${cols})`).run();
    // indexes on the columns the app filters by, where present
    for (const c of ['iscId','empId','asmId','stId','bdoId','date','visitDate','createdAt']) {
      if (named.includes(c)) await env.DB.prepare(`CREATE INDEX IF NOT EXISTS "idx_${t}_${c}" ON "${t}"("${c}")`).run();
    }
    return;
  }
  for (const h of named) {
    if (!existing.includes(h)) await env.DB.prepare(`ALTER TABLE "${t}" ADD COLUMN "${h}" TEXT DEFAULT ''`).run();
  }
}

function d1InsertStmt(env, table, obj) {
  const t = safeName(table);
  const keys = Object.keys(obj);
  const cols = keys.map(k => `"${k}"`).join(', ');
  const marks = keys.map(() => '?').join(', ');
  return env.DB.prepare(`INSERT OR REPLACE INTO "${t}" (${cols}) VALUES (${marks})`).bind(...keys.map(k => obj[k]));
}

async function d1Insert(env, table, obj) {
  await ensureTable(env, table, Object.keys(obj));   // auto-add new columns, like adding a sheet header today
  await d1InsertStmt(env, table, obj).run();
}

async function d1Update(env, table, matchField, matchVal, updates) {
  const t = safeName(table);
  await ensureTable(env, t, [matchField, ...Object.keys(updates)]);
  const keys = Object.keys(updates);
  if (!keys.length) return;
  const set = keys.map(k => `"${k}"=?`).join(', ');
  const res = await env.DB.prepare(`UPDATE "${t}" SET ${set} WHERE "${safeName(matchField)}"=?`)
    .bind(...keys.map(k => String(updates[k] ?? '')), String(matchVal)).run();
  if (!res.meta || res.meta.changes === 0) throw new Error('Row not found in D1: ' + t + ' ' + matchVal);
}

/* ═══════════ Google Sheets primitives (env-driven, no hard-coded secrets) ═══════════ */

async function getAccessToken(env) {
  if (_cachedToken && Date.now() < _tokenExpiry) return _cachedToken;
  const resp = await fetch('https://oauth2.googleapis.com/token', {
    method: 'POST',
    headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
    body: new URLSearchParams({
      client_id: env.GOOGLE_CLIENT_ID,
      client_secret: env.GOOGLE_CLIENT_SECRET,
      refresh_token: env.GOOGLE_REFRESH_TOKEN,
      grant_type: 'refresh_token'
    })
  });
  const data = await resp.json();
  if (!data.access_token) throw new Error('Token refresh failed: ' + JSON.stringify(data));
  _cachedToken = data.access_token;
  _tokenExpiry = Date.now() + (data.expires_in - 60) * 1000;
  return _cachedToken;
}

const gURL = (env, range) => `https://sheets.googleapis.com/v4/spreadsheets/${env.SHEET_ID}/values/${encodeURIComponent(range)}`;

async function sheetsReadRaw(env, sheetParam) {
  const token = await getAccessToken(env);
  const range = sheetParam.includes('!') ? sheetParam : sheetParam + '!A1:ZZ100000';
  const resp = await fetch(gURL(env, range), { headers: { Authorization: 'Bearer ' + token } });
  return await resp.json();
}

async function sheetsAppend(env, sheet, row) {
  const token = await getAccessToken(env);
  const countResp = await fetch(gURL(env, sheet + '!A:A'), { headers: { Authorization: 'Bearer ' + token } });
  const countData = await countResp.json();
  const nextRow = (countData.values?.length || 1) + 1;
  const endCol = colName(row.length);
  const writeResp = await fetch(gURL(env, `${sheet}!A${nextRow}:${endCol}${nextRow}`) + '?valueInputOption=RAW', {
    method: 'PUT',
    headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' },
    body: JSON.stringify({ values: [row] })
  });
  return await writeResp.json();
}

async function sheetsUpdate(env, sheet, matchField, matchVal, updates) {
  const token = await getAccessToken(env);
  const range = sheet.includes('!') ? sheet : sheet + '!A1:AN100000';
  const readResp = await fetch(gURL(env, range), { headers: { Authorization: 'Bearer ' + token } });
  const readData = await readResp.json();
  const rows = readData.values || [];
  if (!rows.length) return { status: 404, body: { error: 'Sheet empty' } };
  const headers = rows[0];
  const matchIdx = headers.indexOf(matchField);
  if (matchIdx === -1) return { status: 404, body: { error: 'matchField not found' } };
  const rowIdx = rows.findIndex((r, i) => i > 0 && String(r[matchIdx] || '') === String(matchVal));
  if (rowIdx === -1) return { status: 404, body: { error: 'Row not found' } };
  const updatedRow = [...rows[rowIdx]];
  while (updatedRow.length < headers.length) updatedRow.push('');
  for (const [key, val] of Object.entries(updates)) {
    const ci = headers.indexOf(key);
    if (ci !== -1) updatedRow[ci] = String(val ?? '');
  }
  const endCol = colName(headers.length);
  const writeResp = await fetch(gURL(env, `${sheet}!A${rowIdx + 1}:${endCol}${rowIdx + 1}`) + '?valueInputOption=RAW', {
    method: 'PUT',
    headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' },
    body: JSON.stringify({ values: [updatedRow] })
  });
  return { status: 200, body: await writeResp.json() };
}

async function sheetsWriteRow(env, sheet, rowNum, row) {
  const token = await getAccessToken(env);
  const endCol = colName(row.length);
  const resp = await fetch(gURL(env, `${sheet}!A${rowNum}:${endCol}${rowNum}`) + '?valueInputOption=RAW', {
    method: 'PUT',
    headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' },
    body: JSON.stringify({ values: [row] })
  });
  return await resp.json();
}

async function sheetsAddSheet(env, title) {
  const token = await getAccessToken(env);
  const resp = await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${env.SHEET_ID}:batchUpdate`, {
    method: 'POST',
    headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' },
    body: JSON.stringify({ requests: [{ addSheet: { properties: { title } } }] })
  });
  return await resp.json();
}

/* ═══════════ PCM endpoints (unchanged behaviour, Sheets-backed) ═══════════ */

async function handlePCM(request, url, path, env) {
  if (!path.startsWith('/api/pcm/')) return null;
  const token = await getAccessToken(env);
  const read = async (range) => (await (await fetch(gURL(env, range), { headers: { Authorization: 'Bearer ' + token } })).json()).values || [];
  const writeCell = (range, values) => fetch(gURL(env, range) + '?valueInputOption=RAW', {
    method: 'PUT', headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' },
    body: JSON.stringify({ values })
  });
  const appendRow = async (sheet, row) => {
    const count = await read(sheet + '!A:A');
    const nextRow = (count.length || 1) + 1;
    await writeCell(`${sheet}!A${nextRow}:${colName(row.length)}${nextRow}`, [row]);
  };

  if (request.method === 'GET' && path === '/api/pcm/plans') {
    const month = url.searchParams.get('month');
    const rows = await read('PCMPlans!A2:K500');
    return json(rows.filter(r => (!month || r[1] === month) && r[10] !== 'Deleted').map(r => ({
      id: r[0], month: r[1], targetDate: r[2], town: r[3], area: r[4], dealerName: r[5],
      expectedAttendees: r[6], remarks: r[7], createdBy: r[8], createdAt: r[9]
    })));
  }
  if (request.method === 'POST' && path === '/api/pcm/plan') {
    const b = await request.json();
    const id = `PCM-${Date.now()}-${Math.random().toString(36).substr(2, 9)}`;
    await appendRow('PCMPlans', [id, b.month, b.targetDate, b.town, b.area, b.dealerName,
      b.expectedAttendees || '', b.remarks || '', b.createdBy || '', b.createdAt || new Date().toISOString(), 'Active']);
    return json({ id, ...b });
  }
  if (request.method === 'DELETE' && path.match(/^\/api\/pcm\/plan\//)) {
    const planId = path.split('/').pop();
    const rows = await read('PCMPlans!A2:K500');
    const i = rows.findIndex(r => r[0] === planId);
    if (i === -1) return json({ error: 'Plan not found' }, 404);
    await writeCell('PCMPlans!K' + (i + 2), [['Deleted']]);
    return json({ success: true });
  }
  if (request.method === 'GET' && path === '/api/pcm/executions') {
    const rows = await read('PCMExecutions!A2:N500');
    return json(rows.filter(r => r[13] !== 'Deleted').map(r => ({
      id: r[0], datetime: r[1], town: r[2], area: r[3], dealerName: r[4], contractor: r[5], objective: r[6],
      attendeesAttended: parseInt(r[7]) || 0, kycEnrolled: parseInt(r[8]) || 0, conversion: r[9],
      remarks: r[10], executedBy: r[11], createdAt: r[12]
    })));
  }
  if (request.method === 'POST' && path === '/api/pcm/execution') {
    const b = await request.json();
    const id = `EXEC-${Date.now()}-${Math.random().toString(36).substr(2, 9)}`;
    await appendRow('PCMExecutions', [id, b.datetime, b.town, b.area, b.dealerName, b.contractor, b.objective,
      b.attendeesAttended || 0, b.kycEnrolled || 0, b.conversion || '', b.remarks || '', b.executedBy || '',
      b.createdAt || new Date().toISOString(), 'Pending']);
    return json({ id, ...b });
  }
  if (request.method === 'GET' && path === '/api/pcm/expenses') {
    const rows = await read('PCMExpenses!A2:I500');
    return json(rows.filter(r => r[8] !== 'Deleted').map(r => ({
      id: r[0], date: r[1], type: r[2], amount: parseFloat(r[3]) || 0,
      description: r[4], remarks: r[5], createdBy: r[6], createdAt: r[7]
    })));
  }
  if (request.method === 'POST' && path === '/api/pcm/expense') {
    const b = await request.json();
    const id = `EXP-${Date.now()}-${Math.random().toString(36).substr(2, 9)}`;
    await appendRow('PCMExpenses', [id, b.date, b.type, b.amount || 0, b.description, b.remarks || '',
      b.createdBy || '', b.createdAt || new Date().toISOString(), 'Pending']);
    return json({ id, ...b });
  }
  if (request.method === 'DELETE' && path.match(/^\/api\/pcm\/expense\//)) {
    const expId = path.split('/').pop();
    const rows = await read('PCMExpenses!A2:I500');
    const i = rows.findIndex(r => r[0] === expId);
    if (i === -1) return json({ error: 'Expense not found' }, 404);
    await writeCell('PCMExpenses!I' + (i + 2), [['Deleted']]);
    return json({ success: true });
  }
  if (request.method === 'GET' && path === '/api/pcm/summary') {
    const period = url.searchParams.get('period') || 'monthly';
    const executions = (await read('PCMExecutions!A2:N500')).filter(r => r[13] !== 'Deleted');
    const expenses = (await read('PCMExpenses!A2:I500')).filter(r => r[8] !== 'Deleted');
    const now = new Date();
    const inPeriod = (dateStr) => {
      if (period === 'monthly') return String(dateStr || '').startsWith(now.toISOString().slice(0, 7));
      const d = new Date(dateStr);
      if (period === 'quarterly') return d.getFullYear() === now.getFullYear() && Math.floor(d.getMonth() / 3) === Math.floor(now.getMonth() / 3);
      if (period === 'ytd') return d.getFullYear() === now.getFullYear();
      return true;
    };
    const fe = executions.filter(e => inPeriod(e[1]));
    const fx = expenses.filter(e => inPeriod(e[1]));
    return json({
      period,
      totalMeets: fe.length,
      totalAttendees: fe.reduce((s, e) => s + (parseInt(e[7]) || 0), 0),
      totalKYC: fe.reduce((s, e) => s + (parseInt(e[8]) || 0), 0),
      conversions: fe.filter(e => e[9]).length,
      totalExpenses: fx.reduce((s, e) => s + (parseFloat(e[3]) || 0), 0),
      pcmCosts: fx.filter(e => e[2] === 'PCM Costs').reduce((s, e) => s + (parseFloat(e[3]) || 0), 0),
      giftDisburse: fx.filter(e => e[2] === 'Gift Disbursement').reduce((s, e) => s + (parseFloat(e[3]) || 0), 0)
    });
  }
  if (request.method === 'GET' && path === '/api/pcm/approvals') {
    const status = url.searchParams.get('status') || 'pending';
    try {
      const rows = await read('PCMApprovals!A2:H500');
      return json(rows.filter(r => r[6] && (status !== 'pending' || r[6] === 'Pending')).map(r => ({
        id: r[0], submittedBy: r[1], dealerName: r[2], amount: parseFloat(r[3]) || 0,
        submittedAt: r[4], status: r[6], approvedBy: r[7] || ''
      })));
    } catch (e) { return json([]); }
  }
  if (request.method === 'PUT' && path.match(/^\/api\/pcm\/approval\//)) {
    const approvalId = path.split('/').pop();
    const b = await request.json();
    const rows = await read('PCMApprovals!A2:H500');
    const i = rows.findIndex(r => r[0] === approvalId);
    if (i === -1) return json({ error: 'Approval not found' }, 404);
    await writeCell('PCMApprovals!G' + (i + 2), [[b.status]]);
    if (b.approvedBy) await writeCell('PCMApprovals!H' + (i + 2), [[b.approvedBy]]);
    return json({ success: true, id: approvalId, status: b.status });
  }
  return null;
}

/* ═══════════ small helpers ═══════════ */

function json(data, status = 200) {
  return new Response(JSON.stringify(data), { status, headers: CORS });
}

function colName(n) {
  let s = '';
  while (n > 0) { s = String.fromCharCode(64 + (n % 26 || 26)) + s; n = Math.floor((n - 1) / 26); }
  return s;
}
