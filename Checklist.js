const CHECKLIST_SYSTEM_ID = 'CHECKLIST';

/*** RUN ONCE — registers Checklist as a system + its 3 roles, adds PASSWORD col ***/
function setupClapAuth() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1) Add PASSWORD column to AUTH_USERS if missing
  const usersSh = ss.getSheetByName('AUTH_USERS');
  const hdr = usersSh.getRange(1, 1, 1, usersSh.getLastColumn()).getValues()[0];
  if (hdr.indexOf('PASSWORD') === -1) {
    usersSh.getRange(1, hdr.length + 1).setValue('PASSWORD');
  }

  // 2) Register Checklist in AUTH_SYSTEMS (skip if already there)
  const sysSh = ss.getSheetByName('AUTH_SYSTEMS');
  const sysVals = sysSh.getDataRange().getValues();
  const sysExists = sysVals.slice(1).some(r => r[0] === CHECKLIST_SYSTEM_ID);
  if (!sysExists) {
    sysSh.appendRow([
      CHECKLIST_SYSTEM_ID, 'Checklist', 'Task accountability & checklist tracking',
      '✅', '', 'IFRAME', sysVals.length, 'ACTIVE', 'OPS', '#1a4a6e', '', ''
    ]);
  }

  // 3) Register Checklist roles in AUTH_ROLES (skip duplicates)
  const rolesSh = ss.getSheetByName('AUTH_ROLES');
  const roleVals = rolesSh.getDataRange().getValues();
  const existingRoleIds = new Set(roleVals.slice(1).map(r => r[0]));
  const rolesToAdd = [
    ['CHECKLIST_ADMIN', CHECKLIST_SYSTEM_ID, 'ADMIN', 'Administrator', true, null, 'ACTIVE', 'Full access — employees, tasks, reports, settings'],
    ['CHECKLIST_PC',    CHECKLIST_SYSTEM_ID, 'PC',    'Process Coordinator', false, null, 'ACTIVE', 'Can view & mark all tasks done'],
    ['CHECKLIST_STAFF', CHECKLIST_SYSTEM_ID, 'STAFF', 'Staff', false, null, 'ACTIVE', 'Sees only own tasks'],
  ];
  rolesToAdd.forEach(r => { if (!existingRoleIds.has(r[0])) rolesSh.appendRow(r); });

  Logger.log('Checklist auth setup complete.');
}

/*** Grant one user access to Checklist with a role — call per person ***/
function grantClapAccess(email, roleCode, password) {
  // roleCode: 'ADMIN' | 'PC' | 'STAFF'
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const usersSh = ss.getSheetByName('AUTH_USERS');
  const uVals = usersSh.getDataRange().getValues();
  const uHdr = uVals[0];
  const emailCol = uHdr.indexOf('EMAIL');
  const idCol = uHdr.indexOf('USER_ID');
  const passCol = uHdr.indexOf('PASSWORD');

  const uRow = uVals.findIndex((r, i) => i > 0 && String(r[emailCol]).toLowerCase() === email.toLowerCase());
  if (uRow === -1) throw new Error('User not found in AUTH_USERS: ' + email);
  const userId = uVals[uRow][idCol];

  if (password) usersSh.getRange(uRow + 1, passCol + 1).setValue(password);

  const roleId = 'CHECKLIST_' + roleCode.toUpperCase();
  const accessSh = ss.getSheetByName('AUTH_USER_ACCESS');
  const aVals = accessSh.getDataRange().getValues();
  const already = aVals.slice(1).some(r => r[1] === userId && r[3] === CHECKLIST_SYSTEM_ID);
  if (already) { Logger.log('Access already exists for ' + email); return; }

  const nextId = 'A' + String(aVals.length).padStart(4, '0');
  accessSh.appendRow([nextId, userId, email, CHECKLIST_SYSTEM_ID, roleId, 'ACTIVE', '', '', '', new Date().toISOString(), '']);
  Logger.log('Granted ' + roleCode + ' access to ' + email);
}

/*** Bulk helper — e.g. grantClapAccessBulk([{email:'a@x.com',role:'STAFF',password:'Pass123'}, ...]) ***/
function grantClapAccessBulk(list) {
  list = [
    {email: 'pankajkannavedia@dtableanalytics.com', role: 'STAFF', password: 'a1234'}, 
    {email: 'radhaverma@dtableanalytics.com', role: 'PC',password: 'a1234'}, 
    {email: "samarth@vivekindustries.biz", role: 'ADMIN',password: 'a1234'  }
  ];

  list.forEach(u => grantClapAccess(u.email, u.role, u.password));
}