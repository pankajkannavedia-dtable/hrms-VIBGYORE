/** VIBGYOR Control Center: IDs and passwords are checked there, not in this app's sheet. */
const HUB_URL = 'https://script.google.com/macros/s/AKfycbxTx2q9ri1BFTnKXEW17euSr-3dNHCzfzRh9zZgbRRZS4qHa2bMRDJyEeMOOzQSAbde/exec';
const HUB_SYSTEM_ID = 'HRMS';

function hubCall_(body) {
  body.systemId = HUB_SYSTEM_ID;
  const res = UrlFetchApp.fetch(HUB_URL, {
    method: 'post', contentType: 'application/json', payload: JSON.stringify(body), muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) throw new Error('Control Center is not reachable (' + res.getResponseCode() + ').');
  return JSON.parse(res.getContentText());
}

/** Run ONCE from the editor to allow this project to call the Control Center. */
function authorizeHub() {
  Logger.log(UrlFetchApp.fetch(HUB_URL, { method: 'post', contentType: 'application/json', payload: '{"action":"ping"}' }).getContentText());
}

/** HRMS login screen: Control Center username / email + password. */
function processLogin(email, password) {
  try {
    const r = hubCall_({ action: 'login', identifier: String(email || '').trim(), password: String(password || '') });
    if (!r.ok) return { success: false, message: r.error };
    return startHrmsSession_(r.user);
  } catch (e) {
    return { success: false, message: 'Server Error: ' + e.message };
  }
}

/** Opened from the Control Center with ?sso=... */
function verifyHubSso(p) {
  try {
    const r = hubCall_({ action: 'sso_verify', sso: String((p && p.sso) || '') });
    if (!r.ok) return { success: false, message: r.error };
    return startHrmsSession_(r.user);
  } catch (e) {
    Logger.log('Hub SSO Error: ' + e.message);
    return { success: false, message: e.message };
  }
}

/** Name and role come from the HRMS USERS sheet when the email is listed there, otherwise from the Control Center. */
function startHrmsSession_(hubUser) {
  const email = String(hubUser.email || hubUser.username).trim().toLowerCase();
  let name = hubUser.fullName;
  let role = hubUser.isAdmin ? 'Admin' : (hubUser.roleName || 'HR');

  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('USERS');
  if (sh) {
    const d = sh.getDataRange().getValues(), h = d[0].map(x => String(x).trim());
    const ei = h.indexOf('Email'), ni = h.indexOf('Name'), ri = h.indexOf('Role'), si = h.indexOf('Status');
    for (let i = 1; i < d.length; i++) {
      if (ei < 0 || String(d[i][ei]).trim().toLowerCase() !== email) continue;
      if (si > -1 && String(d[i][si]).trim() && String(d[i][si]).trim() !== 'Active') return { success: false, message: 'Your HRMS account is inactive.' };
      if (ni > -1 && d[i][ni]) name = String(d[i][ni]).trim();
      if (ri > -1 && d[i][ri]) role = String(d[i][ri]).trim();
      break;
    }
  }
  const user = { email: email, name: name, role: role };
  const exp = Date.now() + 8 * 60 * 60 * 1000; // 8 hours
  return { success: true, user: user, exp: exp, sig: hrmsSessionSig_(user, exp) };
}
