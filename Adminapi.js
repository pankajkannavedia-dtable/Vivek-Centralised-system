/**
 * ============================================================================
 *  ADMIN CONSOLE — AdminApi.gs
 *  Super-admin CRUD for AUTH_USERS, AUTH_USER_ACCESS, AUTH_SYSTEMS,
 *  AUTH_ROLES, AUTH_PERMISSIONS + log / token maintenance.
 *  Depends on helpers in Code.gs (_authSS, _readAuthSheet, _A_CACHE, _s, _lc,
 *  _isTrue, _isFalse, _log, getAuthContext, trimAuthLog, HUB_SYSTEM_ID).
 * ============================================================================
 */

const ADM_COLS = {
  USERS:   ['USER_ID','EMAIL','FULL_NAME','MOBILE','DESIGNATION','DEPARTMENT','IS_SUPER_ADMIN','STATUS','CREATED_ON','LAST_LOGIN','REMARKS','PASSWORD'],
  SYSTEMS: ['SYSTEM_ID','SYSTEM_NAME','DESCRIPTION','ICON','WEBAPP_URL','OPEN_MODE','SORT_ORDER','STATUS','CATEGORY','COLOR','MAINTENANCE_MSG','REMARKS'],
  ROLES:   ['ROLE_ID','SYSTEM_ID','ROLE_CODE','ROLE_NAME','IS_SYSTEM_ADMIN','INHERITS_FROM','STATUS','REMARKS'],
  ACCESS:  ['ACCESS_ID','USER_ID','EMAIL','SYSTEM_ID','ROLE_ID','STATUS','VALID_FROM','VALID_TO','GRANTED_BY','GRANTED_ON','REMARKS'],
  PERM:    ['SYSTEM_ID','FEATURE_KEY','FEATURE_LABEL','FEATURE_GROUP']
};
const ADM_USER_STATUS   = ['ACTIVE','INACTIVE','SUSPENDED'];
const ADM_SYSTEM_STATUS = ['ACTIVE','MAINTENANCE','HIDDEN'];
const ADM_DATE_ONLY     = ['VALID_FROM','VALID_TO'];

// ─── GUARD + LOCK ─────────────────────────────────────────────────────────────

function _admGuard() {
  const ctx = getAuthContext(HUB_SYSTEM_ID);
  if (ctx.error || !ctx.isSuperAdmin) throw new Error('Admin access required.');
  return ctx.email;
}

function _admWrite(fn) {
  const me = _admGuard();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('System is busy. Please try again.');
  try {
    const res = fn(me);
    SpreadsheetApp.flush();
    return res;
  } finally {
    lock.releaseLock();
    _admClearCache();
    try { CacheService.getUserCache().remove('hub_v1_' + me); } catch (e) {}
  }
}

function _admClearCache() { Object.keys(_A_CACHE).forEach(k => { delete _A_CACHE[k]; }); }

// ─── SHEET HELPERS ────────────────────────────────────────────────────────────

function _admSheet(name, cols) {
  let sh = _authSS().getSheetByName(name);
  if (!sh) {
    sh = _authSS().insertSheet(name);
    sh.getRange(1, 1, 1, cols.length).setValues([cols]);
    sh.setFrozenRows(1);
  }
  return sh;
}

/** Returns header row; appends any missing `required` columns at the end. */
function _admHeaders(sh, required) {
  const lc = Math.max(1, sh.getLastColumn());
  const h = sh.getRange(1, 1, 1, lc).getValues()[0].map(x => _s(x));
  while (h.length && !h[h.length - 1]) h.pop();
  let changed = false;
  (required || []).forEach(c => { if (h.indexOf(c) < 0) { h.push(c); changed = true; } });
  if (changed) sh.getRange(1, 1, 1, h.length).setValues([h]);
  return h;
}

function _admBody(sh, width) {
  const last = sh.getLastRow();
  if (last < 2 || !width) return [];
  return sh.getRange(2, 1, last - 1, width).getValues();
}

function _admBlank(row) { return row.every(v => v === '' || v === null); }

function _admRowObj(headers, row) { const o = {}; headers.forEach((h, i) => { o[h] = row[i]; }); return o; }

/** Insert (isNew) or update a row matched by keyCol. Only keys present in obj are written. */
function _admUpsert(sheetName, cols, keyCol, obj, isNew) {
  const sh = _admSheet(sheetName, cols);
  const headers = _admHeaders(sh, cols);
  const body = _admBody(sh, headers.length);
  const kc = headers.indexOf(keyCol);
  const key = _s(obj[keyCol]);
  if (!key) throw new Error(keyCol + ' is required.');

  let rowNum = -1;
  for (let i = 0; i < body.length; i++) if (_s(body[i][kc]) === key) { rowNum = i + 2; break; }
  if (isNew && rowNum > 0) throw new Error(keyCol + ' "' + key + '" already exists.');
  if (!isNew && rowNum < 0) throw new Error('Record not found: ' + key);

  let cur;
  if (rowNum < 0) {
    rowNum = body.length + 2;
    for (let i = 0; i < body.length; i++) if (_admBlank(body[i])) { rowNum = i + 2; break; }
    cur = headers.map(() => '');
  } else {
    cur = body[rowNum - 2].slice();
  }
  headers.forEach((h, i) => { if (Object.prototype.hasOwnProperty.call(obj, h)) cur[i] = obj[h]; });
  sh.getRange(rowNum, 1, 1, headers.length).setValues([cur]);
  _admClearCache();
  return rowNum;
}

/** Patch columns on every row matching pred. */
function _admUpdateWhere(sheetName, pred, patch) {
  const sh = _authSS().getSheetByName(sheetName);
  if (!sh) return 0;
  const headers = _admHeaders(sh);
  const body = _admBody(sh, headers.length);
  let n = 0;
  body.forEach((row, i) => {
    if (_admBlank(row) || !pred(_admRowObj(headers, row))) return;
    Object.keys(patch).forEach(k => { const c = headers.indexOf(k); if (c > -1) row[c] = patch[k]; });
    sh.getRange(i + 2, 1, 1, headers.length).setValues([row]);
    n++;
  });
  if (n) _admClearCache();
  return n;
}

/** Keep only rows where keep(obj) is true (blank rows dropped). Returns removed count. */
function _admRewrite(sheetName, keep) {
  const sh = _authSS().getSheetByName(sheetName);
  if (!sh) return 0;
  const headers = _admHeaders(sh);
  const body = _admBody(sh, headers.length);
  const kept = body.filter(r => !_admBlank(r) && keep(_admRowObj(headers, r)));
  const removed = body.filter(r => !_admBlank(r)).length - kept.length;
  if (!removed) return 0;
  sh.getRange(2, 1, body.length, headers.length).clearContent();
  if (kept.length) sh.getRange(2, 1, kept.length, headers.length).setValues(kept);
  _admClearCache();
  return removed;
}

function _admNextId(sheetName, col, prefix, pad) {
  const re = new RegExp('^' + prefix + '(\\d+)$');
  let max = 0;
  _readAuthSheet(sheetName).rows.forEach(r => {
    const m = _s(r[col]).match(re);
    if (m) max = Math.max(max, Number(m[1]));
  });
  return prefix + String(max + 1).padStart(pad, '0');
}

// ─── VALUE CONVERTERS ─────────────────────────────────────────────────────────

function _admOut(v, fmt) {
  if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), fmt || 'yyyy-MM-dd HH:mm');
  return v == null ? '' : v;
}

function _admPlain(rows) {
  return rows.map(r => {
    const o = {};
    Object.keys(r).forEach(k => { o[k] = _admOut(r[k], ADM_DATE_ONLY.indexOf(k) > -1 ? 'yyyy-MM-dd' : null); });
    return o;
  });
}

function _admDateIn(v) {
  const s = _s(v);
  if (!s) return '';
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) throw new Error('Invalid date: ' + s);
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
}

function _admBool(v) { return v === true || _isTrue(v); }

function _admTri(v) {
  if (v === true || v === 'TRUE') return true;
  if (v === false || v === 'FALSE') return false;
  return '';
}

// ─── READ ALL ─────────────────────────────────────────────────────────────────

function admin_getAll() {
  const me = _admGuard();
  const permSheet = _authSS().getSheetByName(A_SHEETS.PERMISSIONS);
  const permHeaders = permSheet ? _admHeaders(permSheet) : ADM_COLS.PERM.slice();
  return {
    me:      me,
    users:   _admPlain(_readAuthSheet(A_SHEETS.USERS).rows.filter(r => _s(r['USER_ID']))),
    systems: _admPlain(_readAuthSheet(A_SHEETS.SYSTEMS).rows.filter(r => _s(r['SYSTEM_ID']))),
    roles:   _admPlain(_readAuthSheet(A_SHEETS.ROLES).rows.filter(r => _s(r['ROLE_ID']))),
    access:  _admPlain(_readAuthSheet(A_SHEETS.ACCESS).rows.filter(r => _s(r['ACCESS_ID']) || _s(r['USER_ID']))),
    perm: {
      roleCols: permHeaders.filter(h => h && ADM_COLS.PERM.indexOf(h) < 0),
      rows:     _admPlain(_readAuthSheet(A_SHEETS.PERMISSIONS).rows.filter(r => _s(r['SYSTEM_ID']) && _s(r['FEATURE_KEY'])))
    }
  };
}

// ─── EMPLOYEES (AUTH_USERS + AUTH_USER_ACCESS) ────────────────────────────────

function _admAssertSuperAdminLeft(users) {
  const ok = users.some(u => _admBool(u['IS_SUPER_ADMIN']) && _lc(u['STATUS']) === 'active');
  if (!ok) throw new Error('At least one ACTIVE Super Admin must remain.');
}

function admin_saveUser(p) {
  _admWrite(me => {
    const u = (p && p.user) || {};
    const isNew = !_s(u.USER_ID);
    const email = _lc(u.EMAIL);
    const name  = _s(u.FULL_NAME);
    const status = _s(u.STATUS).toUpperCase() || 'ACTIVE';
    if (!name) throw new Error('Full name is required.');
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('A valid email is required.');
    if (ADM_USER_STATUS.indexOf(status) < 0) throw new Error('Invalid status.');

    const users = _readAuthSheet(A_SHEETS.USERS).rows.filter(r => _s(r['USER_ID']));
    const userId = isNew ? _admNextId(A_SHEETS.USERS, 'USER_ID', 'U', 3) : _s(u.USER_ID);
    const old = users.find(r => _s(r['USER_ID']) === userId);
    if (!isNew && !old) throw new Error('Employee not found: ' + userId);

    const dup = users.find(r => _s(r['USER_ID']) !== userId && _lc(r['EMAIL']) === email && _lc(r['FULL_NAME']) === _lc(name));
    if (dup) throw new Error('Employee "' + name + '" with this email already exists (' + _s(dup['USER_ID']) + ').');

    const rec = {
      USER_ID: userId, EMAIL: email, FULL_NAME: name,
      MOBILE: _s(u.MOBILE), DESIGNATION: _s(u.DESIGNATION), DEPARTMENT: _s(u.DEPARTMENT),
      IS_SUPER_ADMIN: _admBool(u.IS_SUPER_ADMIN), STATUS: status,
      REMARKS: _s(u.REMARKS), PASSWORD: _s(u.PASSWORD)
    };
    if (isNew) rec.CREATED_ON = new Date();

    _admAssertSuperAdminLeft(users.filter(r => _s(r['USER_ID']) !== userId).concat([rec]));
    _admUpsert(A_SHEETS.USERS, ADM_COLS.USERS, 'USER_ID', rec, isNew);

    if (!isNew && _lc(old['EMAIL']) !== email) {
      _admUpdateWhere(A_SHEETS.ACCESS, r => _s(r['USER_ID']) === userId, { EMAIL: email });
    }
    if (p && Array.isArray(p.access)) _admSyncAccess(userId, email, p.access, me);

    _log(me, HUB_SYSTEM_ID, isNew ? 'ADMIN_ADD_USER' : 'ADMIN_EDIT_USER', userId + ' ' + name, 'OK');
  });
  return admin_getAll();
}

function _admSyncAccess(userId, email, list, me) {
  const roles = _readAuthSheet(A_SHEETS.ROLES).rows;
  list.forEach(a => {
    const sysId  = _s(a.SYSTEM_ID);
    const roleId = _s(a.ROLE_ID);
    if (!sysId) return;
    const same = r => _s(r['USER_ID']) === userId && _s(r['SYSTEM_ID']) === sysId;
    const cur = _readAuthSheet(A_SHEETS.ACCESS).rows.filter(same);

    if (!roleId) { if (cur.length) _admRewrite(A_SHEETS.ACCESS, r => !same(r)); return; }

    const role = roles.find(r => _s(r['ROLE_ID']) === roleId);
    if (!role || _s(role['SYSTEM_ID']) !== sysId) throw new Error('Role ' + roleId + ' is not valid for ' + sysId + '.');
    const vf = _admDateIn(a.VALID_FROM), vt = _admDateIn(a.VALID_TO);
    if (vf && vt && vt < vf) throw new Error(sysId + ': Valid To is before Valid From.');

    const rec = {
      USER_ID: userId, EMAIL: email, SYSTEM_ID: sysId, ROLE_ID: roleId,
      STATUS: _s(a.STATUS).toUpperCase() === 'INACTIVE' ? 'INACTIVE' : 'ACTIVE',
      VALID_FROM: vf, VALID_TO: vt
    };
    const keepId = cur.length ? _s(cur[0]['ACCESS_ID']) : '';
    if (keepId) {
      if (cur.length > 1) _admRewrite(A_SHEETS.ACCESS, r => !(same(r) && _s(r['ACCESS_ID']) !== keepId));
      if (_s(cur[0]['ROLE_ID']) !== roleId) { rec.GRANTED_BY = me; rec.GRANTED_ON = new Date(); }
      rec.ACCESS_ID = keepId;
      _admUpsert(A_SHEETS.ACCESS, ADM_COLS.ACCESS, 'ACCESS_ID', rec, false);
    } else {
      if (cur.length) _admRewrite(A_SHEETS.ACCESS, r => !same(r));
      rec.ACCESS_ID  = _admNextId(A_SHEETS.ACCESS, 'ACCESS_ID', 'A', 4);
      rec.GRANTED_BY = me; rec.GRANTED_ON = new Date();
      _admUpsert(A_SHEETS.ACCESS, ADM_COLS.ACCESS, 'ACCESS_ID', rec, true);
    }
  });
}

function admin_deleteUser(userId) {
  _admWrite(me => {
    userId = _s(userId);
    const users = _readAuthSheet(A_SHEETS.USERS).rows.filter(r => _s(r['USER_ID']));
    const u = users.find(r => _s(r['USER_ID']) === userId);
    if (!u) throw new Error('Employee not found: ' + userId);
    _admAssertSuperAdminLeft(users.filter(r => _s(r['USER_ID']) !== userId));
    const n = _admRewrite(A_SHEETS.ACCESS, r => _s(r['USER_ID']) !== userId);
    _admRewrite(A_SHEETS.USERS, r => _s(r['USER_ID']) !== userId);
    _log(me, HUB_SYSTEM_ID, 'ADMIN_DELETE_USER', userId + ' ' + _s(u['FULL_NAME']) + ' (access rows: ' + n + ')', 'OK');
  });
  return admin_getAll();
}

// ─── SYSTEMS ──────────────────────────────────────────────────────────────────

function admin_saveSystem(s, isNew) {
  _admWrite(me => {
    s = s || {};
    const id = _s(s.SYSTEM_ID).toUpperCase();
    if (!/^[A-Z0-9_]{2,40}$/.test(id)) throw new Error('System ID: 2–40 chars, A–Z, 0–9, _ only.');
    if (id === HUB_SYSTEM_ID) throw new Error('"' + HUB_SYSTEM_ID + '" is reserved.');
    const name = _s(s.SYSTEM_NAME);
    if (!name) throw new Error('System name is required.');
    const status = _s(s.STATUS).toUpperCase() || 'ACTIVE';
    if (ADM_SYSTEM_STATUS.indexOf(status) < 0) throw new Error('Invalid status.');
    const url = _s(s.WEBAPP_URL);
    if (url && !/^https:\/\//i.test(url)) throw new Error('Web app URL must start with https://');
    const color = _s(s.COLOR) || '#00A8E1';
    if (!/^#[0-9a-f]{6}$/i.test(color)) throw new Error('Color must be a 6-digit hex like #00A8E1.');

    _admUpsert(A_SHEETS.SYSTEMS, ADM_COLS.SYSTEMS, 'SYSTEM_ID', {
      SYSTEM_ID: id, SYSTEM_NAME: name, DESCRIPTION: _s(s.DESCRIPTION),
      ICON: _s(s.ICON) || '🔧', WEBAPP_URL: url,
      OPEN_MODE: _s(s.OPEN_MODE).toUpperCase() === 'NEW_TAB' ? 'NEW_TAB' : 'IFRAME',
      SORT_ORDER: Number(s.SORT_ORDER) || 999, STATUS: status,
      CATEGORY: _s(s.CATEGORY).toUpperCase() || 'GENERAL', COLOR: color,
      MAINTENANCE_MSG: _s(s.MAINTENANCE_MSG), REMARKS: _s(s.REMARKS)
    }, !!isNew);
    _log(me, HUB_SYSTEM_ID, isNew ? 'ADMIN_ADD_SYSTEM' : 'ADMIN_EDIT_SYSTEM', id, 'OK');
  });
  return admin_getAll();
}

/** Cascade: removes the system's roles, access rows and permission rows. */
function admin_deleteSystem(systemId) {
  _admWrite(me => {
    const id = _s(systemId);
    if (!_readAuthSheet(A_SHEETS.SYSTEMS).rows.some(r => _s(r['SYSTEM_ID']) === id)) throw new Error('System not found: ' + id);
    const nA = _admRewrite(A_SHEETS.ACCESS,      r => _s(r['SYSTEM_ID']) !== id);
    const nR = _admRewrite(A_SHEETS.ROLES,       r => _s(r['SYSTEM_ID']) !== id);
    const nP = _admRewrite(A_SHEETS.PERMISSIONS, r => _s(r['SYSTEM_ID']) !== id);
    _admRewrite(A_SHEETS.SYSTEMS, r => _s(r['SYSTEM_ID']) !== id);
    _log(me, HUB_SYSTEM_ID, 'ADMIN_DELETE_SYSTEM', id + ' (roles ' + nR + ', access ' + nA + ', perms ' + nP + ')', 'OK');
  });
  return admin_getAll();
}

// ─── ROLES ────────────────────────────────────────────────────────────────────

function admin_saveRole(r, isNew) {
  _admWrite(me => {
    r = r || {};
    const roles = _readAuthSheet(A_SHEETS.ROLES).rows.filter(x => _s(x['ROLE_ID']));
    let sysId, code, roleId;
    if (isNew) {
      sysId = _s(r.SYSTEM_ID);
      code  = _s(r.ROLE_CODE).toUpperCase();
      if (!_readAuthSheet(A_SHEETS.SYSTEMS).rows.some(x => _s(x['SYSTEM_ID']) === sysId)) throw new Error('Select a valid system.');
      if (!/^[A-Z0-9_]{1,30}$/.test(code)) throw new Error('Role code: A–Z, 0–9, _ only.');
      if (ADM_COLS.PERM.indexOf(code) > -1) throw new Error('Role code "' + code + '" is reserved.');
      roleId = sysId + '_' + code;
    } else {
      roleId = _s(r.ROLE_ID);
      const old = roles.find(x => _s(x['ROLE_ID']) === roleId);
      if (!old) throw new Error('Role not found: ' + roleId);
      sysId = _s(old['SYSTEM_ID']);
      code  = _s(old['ROLE_CODE']).toUpperCase();
    }
    const name = _s(r.ROLE_NAME);
    if (!name) throw new Error('Role name is required.');

    const inherits = _s(r.INHERITS_FROM);
    if (inherits) {
      const map = {};
      roles.forEach(x => { map[_s(x['ROLE_ID'])] = x; });
      if (!map[inherits] || _s(map[inherits]['SYSTEM_ID']) !== sysId) throw new Error('Inherits-from must be a role of the same system.');
      let cur = inherits, guard = 0;
      while (cur && guard++ < 20) {
        if (cur === roleId) throw new Error('Inheritance loop detected.');
        cur = map[cur] ? _s(map[cur]['INHERITS_FROM']) : '';
      }
    }

    _admUpsert(A_SHEETS.ROLES, ADM_COLS.ROLES, 'ROLE_ID', {
      ROLE_ID: roleId, SYSTEM_ID: sysId, ROLE_CODE: code, ROLE_NAME: name,
      IS_SYSTEM_ADMIN: _admBool(r.IS_SYSTEM_ADMIN), INHERITS_FROM: inherits,
      STATUS: _s(r.STATUS).toUpperCase() === 'INACTIVE' ? 'INACTIVE' : 'ACTIVE',
      REMARKS: _s(r.REMARKS)
    }, !!isNew);

    _admHeaders(_admSheet(A_SHEETS.PERMISSIONS, ADM_COLS.PERM), [code]); // ensure matrix column
    _log(me, HUB_SYSTEM_ID, isNew ? 'ADMIN_ADD_ROLE' : 'ADMIN_EDIT_ROLE', roleId, 'OK');
  });
  return admin_getAll();
}

function admin_deleteRole(roleId) {
  _admWrite(me => {
    roleId = _s(roleId);
    const used = _readAuthSheet(A_SHEETS.ACCESS).rows.filter(r => _s(r['ROLE_ID']) === roleId).length;
    if (used) throw new Error('Role is assigned to ' + used + ' employee(s). Reassign them first.');
    const kids = _readAuthSheet(A_SHEETS.ROLES).rows.filter(r => _s(r['INHERITS_FROM']) === roleId).map(r => _s(r['ROLE_ID']));
    if (kids.length) throw new Error('Role is inherited by: ' + kids.join(', ') + '. Change them first.');
    if (!_admRewrite(A_SHEETS.ROLES, r => _s(r['ROLE_ID']) !== roleId)) throw new Error('Role not found: ' + roleId);
    _log(me, HUB_SYSTEM_ID, 'ADMIN_DELETE_ROLE', roleId, 'OK');
  });
  return admin_getAll();
}

// ─── PERMISSIONS MATRIX ───────────────────────────────────────────────────────

/**
 * Replaces all AUTH_PERMISSIONS rows of one system.
 * features: [{FEATURE_KEY, FEATURE_LABEL, FEATURE_GROUP, values:{ROLE_CODE:'TRUE'|'FALSE'|''}}]
 */
function admin_savePermissions(systemId, features) {
  _admWrite(me => {
    const sysId = _s(systemId);
    if (!_readAuthSheet(A_SHEETS.SYSTEMS).rows.some(r => _s(r['SYSTEM_ID']) === sysId)) throw new Error('System not found: ' + sysId);
    const codes = [];
    _readAuthSheet(A_SHEETS.ROLES).rows.forEach(r => {
      const c = _s(r['ROLE_CODE']).toUpperCase();
      if (_s(r['SYSTEM_ID']) === sysId && c && codes.indexOf(c) < 0) codes.push(c);
    });

    const sh = _admSheet(A_SHEETS.PERMISSIONS, ADM_COLS.PERM);
    const headers = _admHeaders(sh, ADM_COLS.PERM.concat(codes));
    const body = _admBody(sh, headers.length);
    const ix = h => headers.indexOf(h);
    const keep = body.filter(r => !_admBlank(r) && _s(r[ix('SYSTEM_ID')]) !== sysId);

    const seen = {};
    const fresh = (features || []).map(f => {
      const key = _s(f.FEATURE_KEY);
      if (!/^[a-z0-9_]{1,60}$/.test(key)) throw new Error('Invalid feature key "' + key + '" (use a–z, 0–9, _).');
      if (seen[key]) throw new Error('Duplicate feature key: ' + key);
      seen[key] = 1;
      const row = headers.map(() => '');
      row[ix('SYSTEM_ID')]     = sysId;
      row[ix('FEATURE_KEY')]   = key;
      row[ix('FEATURE_LABEL')] = _s(f.FEATURE_LABEL);
      row[ix('FEATURE_GROUP')] = _s(f.FEATURE_GROUP).toUpperCase();
      codes.forEach(c => { row[ix(c)] = _admTri(f.values ? f.values[c] : ''); });
      return row;
    });

    const all = keep.concat(fresh);
    if (body.length) sh.getRange(2, 1, body.length, headers.length).clearContent();
    if (all.length) sh.getRange(2, 1, all.length, headers.length).setValues(all);
    _admClearCache();
    _log(me, HUB_SYSTEM_ID, 'ADMIN_SAVE_PERMISSIONS', sysId + ' (' + fresh.length + ' features)', 'OK');
  });
  return admin_getAll();
}

// ─── LOGS + MAINTENANCE ───────────────────────────────────────────────────────

function admin_getLogs(f) {
  _admGuard();
  f = f || {};
  const sh = _authSS().getSheetByName(A_SHEETS.LOG);
  if (!sh || sh.getLastRow() < 2) return { rows: [], total: 0 };
  const last = sh.getLastRow();
  const scan = Math.min(last - 1, 5000);
  const data = sh.getRange(last - scan + 1, 1, scan, 6).getValues();
  const q = _lc(f.q), sys = _s(f.systemId), res = _s(f.result).toUpperCase();
  const limit = Math.min(Number(f.limit) || 300, 1000);
  const out = [];
  for (let i = data.length - 1; i >= 0 && out.length < limit; i--) {
    const r = data[i];
    if (sys && _s(r[2]) !== sys) continue;
    if (res && _s(r[5]).toUpperCase() !== res) continue;
    if (q && (_lc(r[1]) + ' ' + _lc(r[3]) + ' ' + _lc(r[4])).indexOf(q) < 0) continue;
    out.push({ ts: _admOut(r[0], 'yyyy-MM-dd HH:mm:ss'), email: _s(r[1]), systemId: _s(r[2]), action: _s(r[3]), detail: _s(r[4]), result: _s(r[5]) });
  }
  return { rows: out, total: last - 1 };
}

function admin_trimLog() {
  _admWrite(me => { trimAuthLog(); _log(me, HUB_SYSTEM_ID, 'ADMIN_TRIM_LOG', 'Kept last 5000', 'OK'); });
  return true;
}

function admin_purgeTokens() {
  return _admWrite(me => {
    const now = new Date();
    const n = _admRewrite('AUTH_SSO_TOKENS', r => !_admBool(r['USED']) && r['EXPIRES_AT'] instanceof Date && r['EXPIRES_AT'] > now);
    _log(me, HUB_SYSTEM_ID, 'ADMIN_PURGE_TOKENS', 'Removed ' + n, 'OK');
    return n;
  });
}