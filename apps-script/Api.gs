/**
 * Routing board API for the GitHub Pages front end (https://cascadetropicals.github.io/routing/).
 *
 * The page cannot call google.script.run, so it POSTs here instead (doPost):
 *   { a: 'login', idToken }          -> Google ID token checked, email must be ticked in the
 *                                       "Routing" column of tab APP ACCESS (Sheet Tab Index workbook)
 *                                       -> { ok, token, email, name, role }
 *   { a: 'rpc', s: token, fn, args } -> runs ONE of the whitelisted functions below as that person
 * Every call re-checks the tick (cached 2 minutes), so removing the tick cuts a person off fast.
 * Fails closed: if the allow-list cannot be read and there is no last-good copy, nobody gets in.
 *
 * Deploy this as a NEW web app deployment (Execute as: Me, Who has access: Anyone). The old
 * deployment (the Apps Script link) keeps working unchanged because lp_user_() falls back to
 * Session.getActiveUser() when no API call is running.
 */
var LP_API = {
  accessWb: '1AXuyYBAw2yviN_e6IwaQrdhB5KOu4ubrdN9ti7MW9HU', // Sheet Tab Index workbook
  accessTab: 'APP ACCESS',
  accessHeaderRow: 7,
  app: 'Routing',                                           // EXACT header text of this app's column
  logTab: 'APP ACCESS log',
  clientId: '796335216653-im30hq9jmqe028l7fsjapeqnu5ptrqt6.apps.googleusercontent.com',
  sessionDays: 7
};

/** Only these functions can be called from the page (a function, so load order between files never matters). */
function lp_apiFuncs_() {
  return {
    lp_getBoard: lp_getBoard,
    lp_buildRoute: lp_buildRoute,
    lp_savePlan: lp_savePlan,
    lp_driveTimes: lp_driveTimes,
    lp_getPrompt: lp_getPrompt,
    lp_savePrompt: lp_savePrompt,
    lp_addFeedback: lp_addFeedback,
    lp_submitFeedback: lp_submitFeedback
  };
}

/** Who is calling right now (set by doPost); the old web app falls back to the Google session. */
var LP_CTX_ = { email: '' };
function lp_user_() {
  return LP_CTX_.email || Session.getActiveUser().getEmail() || '';
}

function doPost(e) {
  var out;
  try {
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.a === 'login') out = lp_apiLogin_(body);
    else if (body.a === 'rpc') out = lp_apiRpc_(body);
    else out = { ok: false, error: 'Unknown request.' };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function lp_apiLogin_(body) {
  var g = lp_apiVerifyGoogle_(body.idToken);
  if (!g) return { ok: false, error: 'Google sign-in could not be verified. Try again.' };
  var list = lp_apiAccessList_();
  if (!list) return { ok: false, error: 'No connection to the access list. Try again.' };
  var entry = list[g.email];
  if (!entry) {
    lp_apiLogDenied_(g.email, 'not ticked in column ' + LP_API.app);
    return { ok: false, error: 'This Google account is not allowed to use the app. Ask Mika to add it.' };
  }
  var exp = Date.now() + LP_API.sessionDays * 24 * 3600 * 1000;
  return { ok: true, token: lp_apiSign_(g.email, exp), exp: exp, email: g.email, name: entry.name || '', role: entry.role || 'user' };
}

function lp_apiRpc_(body) {
  var who = lp_apiCheck_(body.s);
  if (!who) return { ok: false, error: 'SESSION_EXPIRED' };
  var fn = lp_apiFuncs_()[String(body.fn || '')];
  if (!fn) return { ok: false, error: 'Unknown function.' };
  LP_CTX_.email = who.email;
  try {
    var args = Array.isArray(body.args) ? body.args : [];
    return { ok: true, result: fn.apply(null, args) };
  } catch (err) {
    return { ok: false, error: String((err && err.message) || err) };
  } finally {
    LP_CTX_.email = '';
  }
}

/** Google ID token -> { email } or null (audience, issuer, expiry and verified email are all checked). */
function lp_apiVerifyGoogle_(idToken) {
  if (!idToken || String(idToken).length < 100) return null;
  var r = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(idToken), { muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) return null;
  var t = JSON.parse(r.getContentText());
  var okIss = t.iss === 'accounts.google.com' || t.iss === 'https://accounts.google.com';
  if (t.aud !== LP_API.clientId || !okIss || String(t.email_verified) !== 'true' || Number(t.exp) * 1000 < Date.now() || !t.email) return null;
  return { email: String(t.email).trim().toLowerCase() };
}

/** Own session token: base64url(JSON {e,x}) + '.' + HMAC. Secret lives in Script Properties (made on first use). */
function lp_apiSecret_() {
  var p = PropertiesService.getScriptProperties();
  var s = p.getProperty('LP_API_SECRET');
  if (!s) {
    s = Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid();
    p.setProperty('LP_API_SECRET', s);
  }
  return s;
}
function lp_apiSign_(email, exp) {
  var payload = Utilities.base64EncodeWebSafe(JSON.stringify({ e: email, x: exp }));
  var sig = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(payload, lp_apiSecret_()));
  return payload + '.' + sig;
}
/** Valid token AND email still ticked -> { email }, else null. */
function lp_apiCheck_(token) {
  var parts = String(token || '').split('.');
  if (parts.length !== 2) return null;
  var sig = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(parts[0], lp_apiSecret_()));
  if (sig !== parts[1]) return null;
  var d;
  try { d = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString()); } catch (err) { return null; }
  if (!d || !d.e || Number(d.x) < Date.now()) return null;
  var list = lp_apiAccessList_();
  if (!list || !list[d.e]) return null;
  return { email: d.e };
}

/** { email: {name, role} } for rows with this app's box ticked. Cached 2 min plus a 6 h last-good copy; null when unreadable and no copy. */
function lp_apiAccessList_() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('lp_acl');
  if (hit) return JSON.parse(hit);
  try {
    var sh = SpreadsheetApp.openById(LP_API.accessWb).getSheetByName(LP_API.accessTab);
    var v = sh.getDataRange().getValues();
    var head = (v[LP_API.accessHeaderRow - 1] || []).map(function (x) { return String(x).trim(); });
    var cEmail = head.indexOf('Email'), cName = head.indexOf('Name'), cRole = head.indexOf('Role'), cApp = head.indexOf(LP_API.app);
    if (cEmail < 0 || cApp < 0) throw new Error('APP ACCESS header not found');
    var out = {};
    for (var r = LP_API.accessHeaderRow; r < v.length; r++) {
      var em = String(v[r][cEmail] || '').trim().toLowerCase();
      if (em && v[r][cApp] === true) out[em] = { name: cName >= 0 ? String(v[r][cName] || '') : '', role: cRole >= 0 ? String(v[r][cRole] || 'user') : 'user' };
    }
    var s = JSON.stringify(out);
    cache.put('lp_acl', s, 120);
    cache.put('lp_acl_last', s, 21600);
    return out;
  } catch (err) {
    var last = cache.get('lp_acl_last');
    return last ? JSON.parse(last) : null;
  }
}

/** One log line per person per 5 minutes in tab APP ACCESS log (Time | App | Email | Why refused). */
function lp_apiLogDenied_(email, why) {
  try {
    var cache = CacheService.getScriptCache();
    var key = 'lp_denied_' + email;
    if (cache.get(key)) return;
    cache.put(key, '1', 300);
    var sh = SpreadsheetApp.openById(LP_API.accessWb).getSheetByName(LP_API.logTab);
    if (sh) sh.appendRow([Utilities.formatDate(new Date(), 'America/Los_Angeles', 'yyyy-MM-dd HH:mm:ss'), LP_API.app, email, why]);
  } catch (err) { /* logging must never block a refusal */ }
}
