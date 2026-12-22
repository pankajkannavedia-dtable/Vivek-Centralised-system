const PURCHASE_SYSTEM_ID = 'PURCHASE_FMS';

/*** RUN ONCE — makes sure PURCHASE_FMS exists in AUTH_SYSTEMS, adds its 2 roles, adds PASSWORD col ***/
function setupPurchaseAuth() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1) PASSWORD column in AUTH_USERS (used by the standalone Purchase FMS login link)
  const usersSh = ss.getSheetByName('AUTH_USERS');
  const hdr = usersSh.getRange(1, 1, 1, usersSh.getLastColumn()).getValues()[0];
  if (hdr.indexOf('PASSWORD') === -1) usersSh.getRange(1, hdr.length + 1).setValue('PASSWORD');

  // 2) System row — you already added it; only create it if it is missing
  const sysSh = ss.getSheetByName('AUTH_SYSTEMS');
  const sysVals = sysSh.getDataRange().getValues();
  if (!sysVals.slice(1).some(r => r[0] === PURCHASE_SYSTEM_ID)) {
    sysSh.appendRow([PURCHASE_SYSTEM_ID, 'Purchase FMS', 'Purchase related everything will be here',
      '🛒', '', 'IFRAME', sysVals.length, 'ACTIVE', 'SALES', '#00e004', '', 'Paste /exec URL']);
    Logger.log('PURCHASE_FMS row was missing — added. Paste the web app URL in WEBAPP_URL.');
  }

  // 3) Roles — Admin sees every menu, Staff sees only the menus ticked inside Purchase FMS
  const rolesSh = ss.getSheetByName('AUTH_ROLES');
  const existing = new Set(rolesSh.getDataRange().getValues().slice(1).map(r => r[0]));
  [
    ['PURCHASE_FMS_ADMIN', PURCHASE_SYSTEM_ID, 'ADMIN', 'Administrator', true,  null, 'ACTIVE', 'Full access — every menu, Users & Permissions'],
    ['PURCHASE_FMS_STAFF', PURCHASE_SYSTEM_ID, 'STAFF', 'Staff',         false, null, 'ACTIVE', 'Only the menus ticked for this person in Purchase FMS'],
  ].forEach(r => { if (!existing.has(r[0])) rolesSh.appendRow(r); });

  Logger.log('Purchase FMS auth setup complete.');
}

/*** Grant one user access to Purchase FMS — roleCode: 'ADMIN' | 'STAFF'. Password is optional (for the standalone link). ***/
function grantPurchaseAccess(email, roleCode, password) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const usersSh = ss.getSheetByName('AUTH_USERS');
  const uVals = usersSh.getDataRange().getValues();
  const uHdr = uVals[0];
  const emailCol = uHdr.indexOf('EMAIL'), idCol = uHdr.indexOf('USER_ID'), passCol = uHdr.indexOf('PASSWORD');

  const uRow = uVals.findIndex((r, i) => i > 0 && String(r[emailCol]).toLowerCase() === String(email).toLowerCase());
  if (uRow === -1) throw new Error('User not found in AUTH_USERS: ' + email);
  const userId = uVals[uRow][idCol];
  if (password) {
    if (passCol === -1) throw new Error('Run setupPurchaseAuth() first (PASSWORD column missing)');
    usersSh.getRange(uRow + 1, passCol + 1).setValue(password);
  }

  const roleId = PURCHASE_SYSTEM_ID + '_' + String(roleCode).toUpperCase();
  const accessSh = ss.getSheetByName('AUTH_USER_ACCESS');
  const aVals = accessSh.getDataRange().getValues();
  if (aVals.slice(1).some(r => r[1] === userId && r[3] === PURCHASE_SYSTEM_ID)) { Logger.log('Access already exists for ' + email); return; }

  const nextId = 'A' + String(aVals.length).padStart(4, '0');
  accessSh.appendRow([nextId, userId, email, PURCHASE_SYSTEM_ID, roleId, 'ACTIVE', '', '', '', new Date().toISOString(), '']);
  Logger.log('Granted ' + roleCode + ' access to ' + email);
}
