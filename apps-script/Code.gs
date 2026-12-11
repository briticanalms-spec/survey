/**
 * @OnlyCurrentDoc
 * (Limits this script to the one sheet it is attached to: it gets no access to the rest of your Google Drive.)
 *
 * Briticana Internship Pulse: Google Sheets backend.
 * Paste into Extensions → Apps Script of your Google Sheet, then Deploy → New deployment → Web app
 * (Execute as: Me, Who has access: Anyone). Copy the /exec URL into CONFIG.SCRIPT_URL in index.html.
 *
 * Each student gets ONE row. It is created when they enter their details (Stage = Lead)
 * and updated with their answers and profile when they finish (Stage = Completed).
 * Personal data stays in the sheet; the public stats endpoint returns only aggregate counts.
 *
 * Security notes:
 *  - The sheet itself is never shared. This script runs as you and only answers with totals.
 *  - Nothing here can read a student's row back out: no names, emails or numbers are ever returned.
 *  - Answers are checked against the real options, so nobody can inject their own text into the stats.
 *  - Universities appear in the public stats only once MIN_PUBLIC_UNI students have named them.
 *  - Bots are filtered with a hidden trap field, a minimum time on the form, and a cap per email.
 *  - Lead tier is worked out here, not in the page, so students can't see or change it.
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
const MIN_PUBLIC_UNI = 3;      // a university NOT in KNOWN_UNIS shows publicly only once this many students name it
// Universities listed on the survey page (UNI_DOMAINS in index.html). These always show their real count, even 0 or 1.
const KNOWN_UNIS = ["University of Manchester","University College London","King's College London","University of Leeds","University of Birmingham","Coventry University","University of Hertfordshire","Ulster University","University of Glasgow","University of Edinburgh","University of Bristol","University of Nottingham","University of Greenwich","Middlesex University","University of East London","Trinity College Dublin","University College Dublin","Dublin City University","University of Galway","University College Cork","University of Limerick","Maynooth University","TU Dublin","Technical University of Munich","LMU Munich","Heidelberg University","Humboldt University of Berlin","Free University of Berlin","TU Berlin","RWTH Aachen University","Karlsruhe Institute of Technology","University of Hamburg","University of Helsinki","Aalto University","Tampere University","University of Turku","University of Oulu","Lund University","Uppsala University","Stockholm University","Chalmers University of Technology"];
const MAX_ROWS_PER_EMAIL = 3;  // stop one email filling the sheet with fake rows
const MIN_FORM_MS = 3000;      // humans take longer than this to fill in the details form
// Allowed answers, copied from QUESTIONS in index.html. Update both if you change an option.
const ALLOWED = {"stage":["First or second-year student","Final-year student","Master's / postgraduate","Recent graduate (0–2 years)","Switching careers"],"experience":["None yet","Part-time jobs, but not in my field","One internship or placement","Two or more internships","I'm interning right now"],"goal":["Real experience for my CV","A chance to try a career before committing","Practical skills I don't get at university","Contacts and a strong reference","A route to a job offer","Work I can show in a portfolio"],"evidence":["Very easily, I have real evidence","Fairly easily","I'm not sure","Only with difficulty","I couldn't yet"],"blockers":["No replies to my applications","They all want experience already","I don't know where to look","Visa or location limits","Unpaid or too costly to relocate","Hard to fit around my studies","Not sure which field to choose","Nothing yet, I haven't tried"],"workType":["A live project for a real company","A case study or simulation","Shadowing people at work","My own project with guidance","Not sure yet"],"support":["A clear step-by-step procedure","A support team or mentor to ask","Freedom to work it out my own way","Examples of how others did it"],"mustHave":["Every piece of work graded","A portfolio link I can share with recruiters","Employers can verify my internship","A reference letter when I need one","Working on a real company's project","Flexibility around my studies"],"duration":["1 month, to test a role","2–3 months","3–6 months, to build a strong portfolio","Not sure yet"],"price":["Yes, that's fair","A little high","Too high for me","Not sure"],"studentOffer":["€134 a month for 3+ months works for me","€141 for one month works for me","Maybe, I'd need to know more","Still too much for me"]};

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
  return /^[=+\-@\t\r]/.test(v) ? "'" + v : v;
}
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function norm_(u) { return String(u || '').trim().replace(/\s+/g, ' ').toLowerCase(); }
const RE_EMAIL = /^[^\s@]{1,64}@[^\s@]{1,190}\.[a-z]{2,}$/i;

// Keep only answers that match a real option.
function answers_(a) {
  const out = {};
  QIDS.forEach(q => {
    const ok = ALLOWED[q] || [];
    const v = a && a[q];
    if (Array.isArray(v)) out[q] = v.filter(x => ok.indexOf(x) >= 0).slice(0, 3);
    else if (ok.indexOf(v) >= 0) out[q] = v;
  });
  return out;
}

// Internal lead score: Hot / Warm / Cold. Students never see it.
function leadTier_(a, readiness) {
  let lead = 0;
  lead += ({ "Yes, that's fair": 4, 'A little high': 2, 'Not sure': 1 })[a.price] || 0;
  lead += ({ '€134 a month for 3+ months works for me': 4, '€141 for one month works for me': 3, "Maybe, I'd need to know more": 1 })[a.studentOffer] || 0;
  if (['2–3 months', '3–6 months, to build a strong portfolio'].indexOf(a.duration) >= 0) lead += 2;
  if (a.workType === 'A live project for a real company') lead += 1;
  if (Number(readiness) < 50) lead += 1;
  return lead >= 6 ? 'Hot' : lead >= 3 ? 'Warm' : 'Cold';
}

// Basic checks a real submission always passes.
function valid_(d) {
  return d && /^[a-z0-9]{8,24}$/.test(String(d.id)) &&
    String(d.name || '').trim().length >= 2 && String(d.name).length <= 100 &&
    RE_EMAIL.test(String(d.email || '')) &&
    /^\+?[\d\s\-()]{8,18}$/.test(String(d.whatsapp || '')) &&
    /^[A-Z]{2}$/.test(String(d.country || '')) &&
    String(d.university || '').trim().length >= 3 && String(d.university).length <= 120 &&
    d.consent === true &&
    (!d.uniEmail || RE_EMAIL.test(String(d.uniEmail)));
}
function publicStats_() {
  const s = buildStats_();
  delete s._uniCounts; delete s._refs;
  return s;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const body = e && e.postData && e.postData.contents || '';
    if (body.length > 8000) return json_({ ok: false, error: 'Invalid request' });
    const d = JSON.parse(body);
    if (!valid_(d)) return json_({ ok: false, error: 'Invalid request' });
    // Bot trap: hidden field filled in, or the form was filled in impossibly fast.
    // Pretend it worked so the bot learns nothing, but save nothing.
    if (d.hp || (d.stage !== 'completed' && Number(d.t) < MIN_FORM_MS)) return json_({ ok: true, stats: publicStats_() });

    const sh = sheet_();
    const last = sh.getLastRow();
    const data = last > 1 ? sh.getRange(2, 1, last - 1, HEADERS.length).getValues() : [];
    let rowIndex = data.findIndex(r => String(r[COL('ID')]) === String(d.id));
    const email = String(d.email).toLowerCase();
    const sameEmail = data.filter(r => String(r[COL('Email')]).toLowerCase() === email && String(r[COL('ID')]) !== String(d.id)).length;
    if (rowIndex < 0 && sameEmail >= MAX_ROWS_PER_EMAIL) return json_({ ok: true, stats: publicStats_() });
    const dup = sameEmail > 0;
    const a = answers_(d.answers);
    d.leadTier = d.stage === 'completed' ? leadTier_(a, d.readiness) : '';
    d.readiness = Math.max(0, Math.min(100, Number(d.readiness) || 0)) || '';
    if (!/^[A-Z0-9]{4,10}$/i.test(String(d.ref || ''))) d.ref = '';
    if (!/^[A-Z0-9]{4,10}$/i.test(String(d.referredBy || ''))) d.referredBy = '';
    if (d.linkedin && !/^(https?:\/\/)?([a-z]{2,3}\.)?linkedin\.com\//i.test(String(d.linkedin))) d.linkedin = '';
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
    console.error(err);
    return json_({ ok: false, error: 'Something went wrong' });
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  const cache = CacheService.getScriptCache();
  let out = cache.get('stats');
  if (!out) {
    out = JSON.stringify(publicStats_());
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
    QIDS.forEach((q, i) => String(r[13 + i] || '').split(' | ')
      .filter(v => (ALLOWED[q] || []).indexOf(v) >= 0)
      .forEach(v => answers[q][v] = (answers[q][v] || 0) + 1));
    const rb = String(r[COL('Referred by')] || '').toUpperCase();
    if (rb) refs[rb] = (refs[rb] || 0) + 1;
  });
  const byUni = {}, uniDomains = {};
  const known = {};
  KNOWN_UNIS.forEach(u => { known[norm_(u)] = u; });
  Object.keys(known).forEach(k => { if (!uniCounts[k]) uniCounts[k] = 0; uniLabel[k] = known[k]; });
  Object.keys(uniCounts).filter(k => known[k] || uniCounts[k] >= MIN_PUBLIC_UNI)
    .sort((a, b) => uniCounts[b] - uniCounts[a]).slice(0, 80).forEach(k => {
    byUni[uniLabel[k]] = uniCounts[k];
    if (uniDom[k]) uniDomains[uniLabel[k]] = uniDom[k];
  });
  return {
    total: rows.length, byCountry, byUni, uniDomains, uniCount: Object.keys(uniCounts).filter(k => uniCounts[k] > 0).length,
    answers, _uniCounts: uniCounts, _refs: refs
  };
}
