/**
 * ============================================================================
 *  CENTRAL DASHBOARD HUB — Code.gs
 *  Standalone Apps Script project. Reads AUTH_* sheets from the master
 *  spreadsheet and renders a card dashboard that opens each system in iframe.
 * ============================================================================
 */

// ─── CONFIG ───────────────────────────────────────────────────────────────────
// Paste the ID of the spreadsheet that holds the AUTH_* sheets
const AUTH_SS_ID = SpreadsheetApp.getActiveSpreadsheet().getId();
const HUB_TITLE   = 'Vivek Industries — Control Center';
const LOGO_URL    = 'https://vivekindustries.biz/wp-content/uploads/2025/02/vivaan-Logo-2.png';

const A_SHEETS = {
  USERS:       'AUTH_USERS',
  SYSTEMS:     'AUTH_SYSTEMS',
  ROLES:       'AUTH_ROLES',
  ACCESS:      'AUTH_USER_ACCESS',
  PERMISSIONS: 'AUTH_PERMISSIONS',
  LOG:         'AUTH_LOG'
};

const HUB_SYSTEM_ID = 'HUB';
const CACHE_SECS    = 300;

// ─── WEB APP ENTRY ────────────────────────────────────────────────────────────

function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle(HUB_TITLE)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ─── SPREADSHEET ACCESS (cached per execution) ────────────────────────────────

let _AUTH_SS = null;
function _authSS() {
  if (!_AUTH_SS) _AUTH_SS = SpreadsheetApp.openById(AUTH_SS_ID);
  return _AUTH_SS;
}

const _A_CACHE = {};
function _readAuthSheet(name) {
  if (_A_CACHE[name]) return _A_CACHE[name];
  const sh = _authSS().getSheetByName(name);
  if (!sh) { _A_CACHE[name] = { headers: [], rows: [] }; return _A_CACHE[name]; }
  const data = sh.getDataRange().getValues();
  if (data.length < 2) { _A_CACHE[name] = { headers: data[0] || [], rows: [] }; return _A_CACHE[name]; }
  const headers = data.shift().map(h => String(h).trim());
  const rows = data
    .filter(r => r.some(c => c !== '' && c !== null))
    .map(r => { const o = {}; headers.forEach((h, i) => { o[h] = r[i]; }); return o; });
  _A_CACHE[name] = { headers: headers, rows: rows };
  return _A_CACHE[name];
}

function _s(v)      { return String(v == null ? '' : v).trim(); }
function _lc(v)     { return _s(v).toLowerCase(); }
function _isTrue(v) {
  if (v === true) return true;
  if (v === false || v === '' || v == null) return false;
  const s = _lc(v);
  return s === 'true' || s === 'yes' || s === '1' || s === 'y';
}
function _isFalse(v) {
  if (v === false) return true;
  if (v === true || v === '' || v == null) return false;
  const s = _lc(v);
  return s === 'false' || s === 'no' || s === '0' || s === 'n';
}
function _activeNow(from, to) {
  const now = new Date();
  if (from instanceof Date && now < from) return false;
  if (to instanceof Date) { const t = new Date(to); t.setHours(23,59,59,999); if (now > t) return false; }
  return true;
}

// ─── IDENTITY ─────────────────────────────────────────────────────────────────

function _currentEmail() {
  return _lc(Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '');
}

function _findUser(email) {
  const rows = _readAuthSheet(A_SHEETS.USERS).rows;
  for (let i = 0; i < rows.length; i++) {
    if (_lc(rows[i]['EMAIL']) === email) return rows[i];
  }
  return null;
}

// ─── ROLE + PERMISSION RESOLUTION ─────────────────────────────────────────────

function _rolesById() {
  const map = {};
  _readAuthSheet(A_SHEETS.ROLES).rows.forEach(r => {
    const id = _s(r['ROLE_ID']);
    if (!id) return;
    if (_lc(r['STATUS']) === 'inactive') return;
    map[id] = {
      roleId:        id,
      systemId:      _s(r['SYSTEM_ID']),
      roleCode:      _s(r['ROLE_CODE']).toUpperCase(),
      roleName:      _s(r['ROLE_NAME']),
      isSystemAdmin: _isTrue(r['IS_SYSTEM_ADMIN']),
      inheritsFrom:  _s(r['INHERITS_FROM'])
    };
  });
  return map;
}

function _accessFor(email) {
  const out = {};
  _readAuthSheet(A_SHEETS.ACCESS).rows.forEach(r => {
    if (_lc(r['EMAIL']) !== email) return;
    if (_lc(r['STATUS']) !== 'active') return;
    if (!_activeNow(r['VALID_FROM'], r['VALID_TO'])) return;
    const sysId = _s(r['SYSTEM_ID']);
    if (sysId) out[sysId] = _s(r['ROLE_ID']);
  });
  return out;
}

/**
 * Feature permissions for a system + role code.
 * Blank cell → inherit from parent role → default TRUE.
 */
function _permissionsFor(systemId, roleId, roleMap, isAdmin) {
  const rows = _readAuthSheet(A_SHEETS.PERMISSIONS).rows
    .filter(r => _s(r['SYSTEM_ID']) === systemId);
  const out = {};
  rows.forEach(r => { const k = _s(r['FEATURE_KEY']); if (k) out[k] = true; });
  if (isAdmin) return out;

  // Build role chain: self → parent → grandparent …
  const chain = [];
  let cur = roleMap[roleId];
  let guard = 0;
  while (cur && guard++ < 10) {
    chain.push(cur.roleCode);
    cur = cur.inheritsFrom ? roleMap[cur.inheritsFrom] : null;
  }
  if (!chain.length) return out;

  rows.forEach(r => {
    const key = _s(r['FEATURE_KEY']);
    if (!key) return;
    for (let i = 0; i < chain.length; i++) {
      const cell = r[chain[i]];
      if (cell === '' || cell == null) continue;
      out[key] = !_isFalse(cell);
      return;
    }
    out[key] = true;
  });
  return out;
}

/**
 * PUBLIC — shared auth resolver. Every system calls this with its SYSTEM_ID.
 * Returns null-safe context object.
 */
function getAuthContext(systemId) {
  const email = _currentEmail();
  const ctx = {
    email: email, userId: '', fullName: '', designation: '', department: '',
    systemId: systemId || '', roleId: '', roleCode: '', roleName: '',
    isAdmin: false, isSuperAdmin: false, allowed: false,
    permissions: {}, error: ''
  };
  if (!email) { ctx.error = 'Could not identify your Google account.'; return ctx; }

  const user = _findUser(email);
  if (!user) { ctx.error = 'Your email is not registered. Contact the administrator.'; return ctx; }
  if (_lc(user['STATUS']) !== 'active') { ctx.error = 'Your account is ' + _s(user['STATUS']) + '.'; return ctx; }

  ctx.userId      = _s(user['USER_ID']);
  ctx.fullName    = _s(user['FULL_NAME']) || email;
  ctx.designation = _s(user['DESIGNATION']);
  ctx.department  = _s(user['DEPARTMENT']);
  ctx.isSuperAdmin = _isTrue(user['IS_SUPER_ADMIN']);

  if (!systemId || systemId === HUB_SYSTEM_ID) { ctx.allowed = true; return ctx; }

  const roleMap = _rolesById();
  const access  = _accessFor(email);
  const roleId  = access[systemId];

  if (ctx.isSuperAdmin && !roleId) {
    ctx.allowed = true; ctx.isAdmin = true;
    ctx.roleCode = 'ADMIN'; ctx.roleName = 'Super Admin';
    ctx.permissions = _permissionsFor(systemId, '', roleMap, true);
    return ctx;
  }
  if (!roleId || !roleMap[roleId]) { ctx.error = 'You do not have access to this system.'; return ctx; }

  const role = roleMap[roleId];
  ctx.allowed   = true;
  ctx.roleId    = role.roleId;
  ctx.roleCode  = role.roleCode;
  ctx.roleName  = role.roleName;
  ctx.isAdmin   = role.isSystemAdmin || ctx.isSuperAdmin;
  ctx.permissions = _permissionsFor(systemId, roleId, roleMap, ctx.isAdmin);
  return ctx;
}

// ─── HUB BOOTSTRAP ────────────────────────────────────────────────────────────

function getHubBootstrap() {
  const email = _currentEmail();
  const cache = CacheService.getUserCache();
  const key   = 'hub_v1_' + email;
  try {
    const hit = cache.get(key);
    if (hit) return JSON.parse(hit);
  } catch (e) {}

  const me = getAuthContext(HUB_SYSTEM_ID);
  const result = {
    user: {
      email: me.email, fullName: me.fullName, userId: me.userId,
      designation: me.designation, department: me.department,
      isSuperAdmin: me.isSuperAdmin
    },
    systems: [],
    categories: [],
    error: me.error
  };
  if (me.error) return result;

  const roleMap = _rolesById();
  const access  = _accessFor(email);
  const cats    = {};

  _readAuthSheet(A_SHEETS.SYSTEMS).rows.forEach(r => {
    const sysId  = _s(r['SYSTEM_ID']);
    const status = _s(r['STATUS']).toUpperCase();
    if (!sysId || status === 'HIDDEN') return;

    const roleId = access[sysId];
    let roleCode = '', roleName = '', isAdmin = false;
    if (roleId && roleMap[roleId]) {
      roleCode = roleMap[roleId].roleCode;
      roleName = roleMap[roleId].roleName;
      isAdmin  = roleMap[roleId].isSystemAdmin;
    } else if (me.isSuperAdmin) {
      roleCode = 'ADMIN'; roleName = 'Super Admin'; isAdmin = true;
    } else {
      return; // no access → don't show the card at all
    }

    const cat = _s(r['CATEGORY']).toUpperCase() || 'GENERAL';
    cats[cat] = 1;

    result.systems.push({
      systemId:   sysId,
      name:       _s(r['SYSTEM_NAME']) || sysId,
      description:_s(r['DESCRIPTION']),
      icon:       _s(r['ICON']) || '🔧',
      url:        _s(r['WEBAPP_URL']),
      openMode:   (_s(r['OPEN_MODE']).toUpperCase() === 'NEW_TAB') ? 'NEW_TAB' : 'IFRAME',
      sortOrder:  Number(r['SORT_ORDER'] || 999),
      status:     status,
      category:   cat,
      color:      _s(r['COLOR']) || '#00A8E1',
      maintenanceMsg: _s(r['MAINTENANCE_MSG']),
      roleCode:   roleCode,
      roleName:   roleName,
      isAdmin:    isAdmin
    });
  });

  result.systems.sort((a, b) => a.sortOrder - b.sortOrder);
  result.categories = Object.keys(cats).sort();

  try { cache.put(key, JSON.stringify(result), CACHE_SECS); } catch (e) {}
  _touchLastLogin(email);
  _log(email, HUB_SYSTEM_ID, 'LOGIN', 'Systems visible: ' + result.systems.length, 'OK');
  return result;
}

function refreshHub() {
  try { CacheService.getUserCache().remove('hub_v1_' + _currentEmail()); } catch (e) {}
  return getHubBootstrap();
}

/** Called by the client just before opening a system in the iframe. */
function openSystem(systemId) {
  const ctx = getAuthContext(systemId);
  if (!ctx.allowed) {
    _log(ctx.email, systemId, 'OPEN_SYSTEM', ctx.error, 'BLOCKED');
    return { ok: false, error: ctx.error || 'Access denied.' };
  }
  const ssoToken = _createSSOToken(ctx.email, systemId);
  _log(ctx.email, systemId, 'OPEN_SYSTEM', 'Role: ' + (ctx.roleCode || '-'), 'OK');
  return { ok: true, roleCode: ctx.roleCode, roleName: ctx.roleName, isAdmin: ctx.isAdmin, ssoToken: ssoToken };
}

// ─── SSO TOKENS — one-time-use, 60s-valid tokens handed to child systems ─────
function _authSSOSheet() {
  let sh = _authSS().getSheetByName('AUTH_SSO_TOKENS');
  if (!sh) {
    sh = _authSS().insertSheet('AUTH_SSO_TOKENS');
    sh.appendRow(['TOKEN', 'EMAIL', 'SYSTEM_ID', 'CREATED_AT', 'EXPIRES_AT', 'USED']);
    sh.setFrozenRows(1);
  }
  return sh;
}
function _createSSOToken(email, systemId) {
  const sh = _authSSOSheet();
  const token = Utilities.getUuid();
  const now = new Date();
  const exp = new Date(now.getTime() + 60000); // valid 60 seconds — plenty for an iframe load
  sh.appendRow([token, email, systemId, now, exp, false]);
  return token;
}

// ─── LAST LOGIN + AUDIT LOG ───────────────────────────────────────────────────

function _touchLastLogin(email) {
  try {
    const sh = _authSS().getSheetByName(A_SHEETS.USERS);
    if (!sh) return;
    const emails = sh.getRange(2, 2, Math.max(1, sh.getLastRow() - 1), 1).getValues();
    for (let i = 0; i < emails.length; i++) {
      if (_lc(emails[i][0]) === email) { sh.getRange(i + 2, 11).setValue(new Date()); return; }
    }
  } catch (e) {}
}

function _log(email, systemId, action, detail, result) {
  try {
    let sh = _authSS().getSheetByName(A_SHEETS.LOG);
    if (!sh) {
      sh = _authSS().insertSheet(A_SHEETS.LOG);
      sh.appendRow(['TIMESTAMP','EMAIL','SYSTEM_ID','ACTION','DETAIL','RESULT']);
      sh.setFrozenRows(1);
    }
    sh.appendRow([new Date(), email, systemId, action, detail || '', result || 'OK']);
  } catch (e) {}
}

function trimAuthLog() {
  const sh = _authSS().getSheetByName(A_SHEETS.LOG);
  if (!sh) return;
  const keep = 5000;
  const last = sh.getLastRow();
  if (last > keep + 1) sh.deleteRows(2, last - keep - 1);
}

// ─── DIAGNOSTICS ──────────────────────────────────────────────────────────────

function DIAG_hub() {
  const out = { email: _currentEmail() };
  try {
    out.spreadsheet = _authSS().getName();
    out.sheetsFound = Object.keys(A_SHEETS).map(k =>
      A_SHEETS[k] + ': ' + (_authSS().getSheetByName(A_SHEETS[k]) ? 'OK' : 'MISSING'));
    out.userRow  = _findUser(out.email) ? 'FOUND' : 'NOT REGISTERED';
    out.access   = _accessFor(out.email);
    out.bootstrap = getHubBootstrap();
  } catch (e) { out.ERROR = e.message + ' | ' + e.stack; }
  Logger.log(JSON.stringify(out, null, 2));
  return out;
}