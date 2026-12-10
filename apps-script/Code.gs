/**
 * Briticana Internship Pulse: Google Sheets backend.
 * Paste into Extensions → Apps Script of your Google Sheet, then Deploy → New deployment → Web app
 * (Execute as: Me, Who has access: Anyone). Copy the /exec URL into CONFIG.SCRIPT_URL in index.html.
 *
 * Each student gets ONE row. It is created when they enter their details (Stage = Lead)
 * and updated with their answers and profile when they finish (Stage = Completed).
 * Personal data stays in the sheet; the public stats endpoint returns only aggregate counts.
 */
const SHEET_NAME = 'Responses';
const QIDS = ['stage', 'experience', 'goal', 'evidence', 'blockers', 'workType', 'support', 'mustHave', 'duration', 'price', 'studentOffer'];
const HEADERS = [
  'Created', 'Updated', 'ID', 'Stage', 'Name', 'Email', 'WhatsApp', 'Country', 'University', 'College email', 'LinkedIn', 'Internship field', 'Consent',
  'Q1 Journey stage', 'Q2 Experience', 'Q3 Main goal', 'Q4 Can prove skills', 'Q5 Blockers', 'Q6 Preferred work', 'Q7 Support style',
  'Q8 Must-haves', 'Q9 Duration', 'Q10 €149/month fair?', 'Q11 Student offer',
  'Profile', 'Readiness', 'Lead tier', 'Invite code', 'Referred by', 'Duplicate email', 'Language', 'Timezone', 'User agent'
];
const COL = name => HEADERS.indexOf(name);

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#0b1f47').setFontColor('#ffffff');
  }
  return sh;
}

// Stops spreadsheet formula injection (values starting with = + - @).
function clean_(v) {
  if (Array.isArray(v)) v = v.join(' | ');
  v = String(v == null ? '' : v).slice(0, 500);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function norm_(u) { return String(u || '').trim().replace(/\s+/g, ' ').toLowerCase(); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (!d.id || !d.name || !d.email || !d.whatsapp || !d.university || !d.country || !d.consent) {
      return json_({ ok: false, error: 'Missing required fields' });
    }
    const sh = sheet_();
    const last = sh.getLastRow();
    const data = last > 1 ? sh.getRange(2, 1, last - 1, HEADERS.length).getValues() : [];
    let rowIndex = data.findIndex(r => String(r[COL('ID')]) === String(d.id));
    const dup = data.some(r => String(r[COL('Email')]).toLowerCase() === String(d.email).toLowerCase() && String(r[COL('ID')]) !== String(d.id));
    const a = d.answers || {};
    const now = new Date();

    const row = HEADERS.map(() => '');
    row[COL('Created')] = rowIndex >= 0 ? data[rowIndex][COL('Created')] : now;
    row[COL('Updated')] = now;
    row[COL('ID')] = clean_(d.id);
    row[COL('Stage')] = d.stage === 'completed' ? 'Completed' : (rowIndex >= 0 ? data[rowIndex][COL('Stage')] || 'Lead' : 'Lead');
    [['Name', 'name'], ['Email', 'email'], ['WhatsApp', 'whatsapp'], ['Country', 'country'], ['University', 'university'],
     ['College email', 'uniEmail'], ['LinkedIn', 'linkedin'], ['Internship field', 'domain'], ['Profile', 'profile'],
     ['Readiness', 'readiness'], ['Lead tier', 'leadTier'], ['Invite code', 'ref'], ['Referred by', 'referredBy'],
     ['Language', 'lang'], ['Timezone', 'tz'], ['User agent', 'userAgent']].forEach(([h, k]) => row[COL(h)] = clean_(d[k]));
    row[COL('Consent')] = 'Yes';
    row[COL('Duplicate email')] = dup ? 'YES' : '';
    QIDS.forEach((q, i) => row[COL(HEADERS[13 + i])] = clean_(a[q]));
    // keep earlier answers if a later "lead" save comes in without them
    if (rowIndex >= 0 && d.stage !== 'completed') {
      for (let c = 13; c < HEADERS.length; c++) if (row[c] === '' && data[rowIndex][c] !== '') row[c] = data[rowIndex][c];
    }

    if (rowIndex >= 0) sh.getRange(rowIndex + 2, 1, 1, HEADERS.length).setValues([row]);
    else { sh.appendRow(row); rowIndex = data.length; }
    CacheService.getScriptCache().remove('stats');

    const stats = buildStats_();
    stats.you = {
      rank: rowIndex + 1,
      uniRank: stats._uniCounts[norm_(d.university)] || 1,
      refCount: stats._refs[String(d.ref).toUpperCase()] || 0
    };
    delete stats._uniCounts; delete stats._refs;
    return json_({ ok: true, stats });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  const cache = CacheService.getScriptCache();
  let out = cache.get('stats');
  if (!out) {
    const s = buildStats_();
    delete s._uniCounts; delete s._refs;
    out = JSON.stringify(s);
    cache.put('stats', out, 60); // refresh at most every 60s
  }
  return ContentService.createTextOutput(out).setMimeType(ContentService.MimeType.JSON);
}

function buildStats_() {
  const sh = sheet_();
  const last = sh.getLastRow();
  const rows = last > 1 ? sh.getRange(2, 1, last - 1, HEADERS.length).getValues() : [];
  const byCountry = {}, uniCounts = {}, uniLabel = {}, uniDom = {}, refs = {}, answers = {};
  QIDS.forEach(q => answers[q] = {});
  rows.forEach(r => {
    const cc = String(r[COL('Country')] || '');
    if (cc) byCountry[cc] = (byCountry[cc] || 0) + 1;
    const key = norm_(r[COL('University')]);
    if (key) {
      uniCounts[key] = (uniCounts[key] || 0) + 1;
      uniLabel[key] = uniLabel[key] || String(r[COL('University')]).trim();
      const em = String(r[COL('College email')] || '');
      if (em.indexOf('@') > 0 && !uniDom[key]) uniDom[key] = em.split('@')[1].toLowerCase().replace(/^(student|students|mail|stu|live|my)\./, '');
    }
    QIDS.forEach((q, i) => String(r[13 + i] || '').split(' | ').filter(String)
      .forEach(v => answers[q][v] = (answers[q][v] || 0) + 1));
    const rb = String(r[COL('Referred by')] || '').toUpperCase();
    if (rb) refs[rb] = (refs[rb] || 0) + 1;
  });
  const byUni = {}, uniDomains = {};
  Object.keys(uniCounts).sort((a, b) => uniCounts[b] - uniCounts[a]).slice(0, 50).forEach(k => {
    byUni[uniLabel[k]] = uniCounts[k];
    if (uniDom[k]) uniDomains[uniLabel[k]] = uniDom[k];
  });
  return {
    total: rows.length, byCountry, byUni, uniDomains, uniCount: Object.keys(uniCounts).length,
    answers, _uniCounts: uniCounts, _refs: refs
  };
}
