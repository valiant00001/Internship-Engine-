/**
 * Internship Engine v0.1.4
 * Paste this whole file into the sheet's Extensions -> Apps Script editor (replace Code.gs), save,
 * then run `setup` once. Everything else is in the sheet's "Engine" menu.
 * Rules: never logs in to job sites, never submits anything, never invents resume text.
 */

const ENGINE_VERSION = '0.1.4';

const HEADERS = {
  Settings: ['key', 'value'],
  Companies: ['company', 'ats', 'slug', 'seed_source', 'active', 'hires_in_india', 'last_checked', 'shortlisted_total'],
  Jobs: ['job_id', 'found_at', 'source', 'company', 'title', 'url', 'dedupe_key', 'region', 'type', 'location_text',
    'pay_text', 'pay_inr_month', 'description', 'score', 'learn', 'network', 'fit', 'pay_pts', 'novelty', 'confidence',
    'reasons', 'red_flags', 'status', 'resume_pdf', 'resume_version', 'note', 'note_version', 'answers', 'applied_on',
    'linkedin_note_on', 'outcome', 'possible_reply'],
  Archive: ['job_id', 'dedupe_key', 'found_at', 'source', 'company', 'title', 'url', 'reason'],
  Programs: ['name', 'url', 'opens', 'closes', 'stipend', 'eligibility', 'status', 'mode', 'last_hash', 'last_checked', 'changed_on', 'notes'],
  AnswerBank: ['question_pattern', 'answer', 'last_checked'],
  Founders: ['company', 'founder_name', 'public_source_url', 'channel', 'draft_link', 'sent_on', 'followed_up_on', 'reply'],
  Log: ['run_at', 'function', 'items_in', 'items_out', 'errors', 'seconds']
};

const DEFAULTS = [
  ['MIN_STIPEND_INR', 10000], ['USD_INR', 88], ['TOP_N', 3], ['SCORE_MIN', 55], ['FAST_LANE_SCORE', 80],
  ['MAX_AGE_DAYS', 14], ['GEMINI_MODEL', 'gemini-flash-latest'], ['DIGEST_EMAIL', ''], ['CAREER_BANK_FILE_ID', ''],
  ['RESUME_TEMPLATE_DOC_ID', ''], ['PDF_FOLDER_ID', ''], ['RESUME_VERSION', 'v2'], ['NOTE_VERSION', 'n1'],
  ['PAUSED', 'no'], ['RESUME_CHAR_BUDGET', '']
];

const GOV_PROGRAMS = [
  ['PM Internship Scheme (PMIS)', 'https://pminternship.mca.gov.in', 'Mostly in-office at companies', 'About 9,000/month + 6,000 joining grant (check portal)', 'Age 18-25; final-year UG/PG students now eligible (Apr 2026); not in full-time job', 'Rounds open on the portal; register and watch for new rounds'],
  ['Digital India Internship (MeitY / NIC)', 'https://dii.nic.in', 'Check each batch', '10,000/month token stipend', 'Degree students with 60%+ in last exam; course list varies by batch', 'Summer and winter batches'],
  ['NeGD internships (MeitY)', 'https://negd.gov.in', 'Mostly offline, Delhi/Noida', 'Technical about 20,000/month; non-technical about 15,000/month (2025-26 notices)', 'See each announcement', 'Announcements posted as PDFs'],
  ['AICTE National Internship Portal', 'https://internship.aicte-india.org', 'Many virtual (remote) and in-office', 'Varies; many paid and unpaid', 'Students; register once', 'Large portal with company and government listings'],
  ['India Science & Technology internships list', 'https://www.indiascienceandtechnology.gov.in/internships', 'Varies', 'Varies', 'Varies', 'Government directory of science and tech internships with open/closed status']
];

const STATUSES = ['New', 'Shortlisted', 'Needs you', 'Applied', 'Interview', 'Offer', 'Skipped', 'Rejected'];
const FEED_SOURCES = ['greenhouse', 'lever', 'ashby', 'remoteok', 'wwr'];
const ALERT_SOURCES = ['linkedin', 'internshala', 'unstop', 'wellfound'];
const UA = { 'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0 Safari/537.36' };
const ALERT_QUERY = '(label:job-alerts OR from:jobalerts-noreply@linkedin.com OR from:jobs-noreply@linkedin.com OR from:internshala.com OR from:wellfound.com OR from:unstop.com)';

/* ======================= Menu and setup ======================= */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Engine')
    .addItem('1. Setup tabs and settings', 'setup')
    .addItem('2. Set Gemini API key', 'setGeminiKey')
    .addSeparator()
    .addItem('Test feeds and settings', 'pingFeeds')
    .addItem('Run morning pipeline now', 'runMorning')
    .addItem('Tailor this row', 'tailorSelectedRow')
    .addItem('Check replies now', 'checkReplies')
    .addItem('Check government programs now', 'watchPrograms')
    .addItem('Send digest now', 'sendDigest')
    .addSeparator()
    .addItem('Install daily schedule', 'installTriggers')
    .addItem('Pause / resume', 'togglePause')
    .addToUi();
}

function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(HEADERS).forEach(function (name) {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    const h = HEADERS[name];
    const width = Math.max(1, sh.getLastColumn());
    const cur = sh.getRange(1, 1, 1, width).getValues()[0].filter(String);
    if (!cur.length) sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold');
    else h.filter(function (k) { return cur.indexOf(k) < 0; }).forEach(function (k, i) {
      sh.getRange(1, cur.length + i + 1).setValue(k).setFontWeight('bold');
    });
    sh.setFrozenRows(1);
  });
  const st = ss.getSheetByName('Settings');
  const have = rows_('Settings').map(function (r) { return r.key; });
  const add = DEFAULTS.filter(function (d) { return have.indexOf(d[0]) < 0; }).map(function (d) {
    return [d[0], d[0] === 'DIGEST_EMAIL' ? Session.getActiveUser().getEmail() : d[1]];
  });
  if (add.length) st.getRange(st.getLastRow() + 1, 1, add.length, 2).setValues(add);
  if (!rows_('Programs').length) append_('Programs', GOV_PROGRAMS.map(function (p) {
    return { name: p[0], url: p[1], mode: p[2], stipend: p[3], eligibility: p[4], notes: p[5], status: 'Watching' };
  }));
  const jobs = tab_('Jobs');
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).setAllowInvalid(false).build();
  jobs.sh.getRange(2, jobs.col('status'), 3000, 1).setDataValidation(rule);
  const blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);
  onOpen();
  ss.toast('Setup done. Fill the 3 IDs in Settings, then Engine -> Set Gemini API key.', 'Engine', 15);
}

/** Run this from the Apps Script editor if any permission is missing. On Google's screen, tick "Select all". */
function authorize() {
  if (ScriptApp.requireAllScopes) ScriptApp.requireAllScopes(ScriptApp.AuthMode.FULL);
  DriveApp.getRootFolder().getName();
  GmailApp.getAliases();
  MailApp.getRemainingDailyQuota();
  UrlFetchApp.fetch('https://www.google.com', { muteHttpExceptions: true });
  SpreadsheetApp.getActive().getName();
  Logger.log('All permissions granted. Go back to the sheet and run Engine -> Test feeds and settings.');
}

function setGeminiKey() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('Gemini API key', 'Paste your key from Google AI Studio. It is stored privately in Script Properties, not in the sheet.', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  PropertiesService.getScriptProperties().setProperty('GEMINI_KEY', r.getResponseText().trim());
  SpreadsheetApp.getActive().toast('Gemini key saved privately. Now run Engine -> Test feeds and settings.', 'Engine', 10);
}

function togglePause() {
  const now = isPaused_() ? 'no' : 'yes';
  setSetting_('PAUSED', now);
  SpreadsheetApp.getActive().toast(now === 'yes' ? 'Engine paused' : 'Engine running', 'Engine', 5);
}

function installTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  [['watchPrograms', 5, 30], ['fetchFeeds', 6, 0], ['parseAlerts', 6, 20], ['filterJobs', 6, 40], ['scoreJobs', 7, 0], ['tailorTop', 7, 30],
    ['checkReplies', 7, 45], ['sendDigest', 8, 0], ['eveningRun', 18, 0]].forEach(function (t) {
    ScriptApp.newTrigger(t[0]).timeBased().everyDays(1).atHour(t[1]).nearMinute(t[2]).inTimezone('Asia/Kolkata').create();
  });
  SpreadsheetApp.getActive().toast('9 daily runs installed (05:30 to 18:00 IST).', 'Engine', 8);
}

/* ======================= Pipeline ======================= */

function runMorning() {
  fetchFeeds(); parseAlerts(); filterJobs(); scoreJobs(); tailorTop(); checkReplies(); sendDigest();
}

function eveningRun() {
  return run_('eveningRun', function () {
    const before = Date.now();
    parseAlertsCore_(12); filterCore_(); scoreCore_();
    const s = S_();
    const hot = rows_('Jobs').filter(function (r) {
      return r.status === 'Shortlisted' && Number(r.score) >= s.FAST_LANE_SCORE && new Date(r.found_at).getTime() > before - 13 * 3600e3;
    });
    if (hot.length) {
      MailApp.sendEmail({ to: s.DIGEST_EMAIL, subject: 'Fast lane: ' + hot.length + ' strong new role(s)',
        htmlBody: '<p>Fresh roles scoring ' + s.FAST_LANE_SCORE + '+:</p>' + hot.map(cardHtml_).join('') + sheetLink_() });
    }
    return { in: 0, out: hot.length, errors: [] };
  });
}

/* ---------- 1. Feeds ---------- */

function fetchFeeds() {
  return run_('fetchFeeds', function () {
    const errs = [];
    const cos = rows_('Companies').filter(function (c) {
      return String(c.active).toLowerCase() === 'yes' && FEED_SOURCES.indexOf(String(c.ats).toLowerCase()) >= 0 && c.slug;
    });
    let jobs = [];
    for (let i = 0; i < cos.length; i += 30) {
      const batch = cos.slice(i, i + 30);
      const res = UrlFetchApp.fetchAll(batch.map(function (c) { return { url: atsUrl_(c), muteHttpExceptions: true, headers: UA }; }));
      res.forEach(function (r, k) {
        const c = batch[k];
        if (r.getResponseCode() !== 200) { errs.push(c.company + ' ' + r.getResponseCode()); return; }
        try { jobs = jobs.concat(parseAts_(c, JSON.parse(r.getContentText()))); } catch (e) { errs.push(c.company + ' parse'); }
      });
    }
    jobs = jobs.concat(fetchRemoteOk_(errs), fetchWwr_(errs));
    return { in: jobs.length, out: appendJobs_(jobs), errors: errs };
  });
}

function atsUrl_(c) {
  const ats = String(c.ats).toLowerCase(), slug = encodeURIComponent(String(c.slug).trim());
  if (ats === 'greenhouse') return 'https://boards-api.greenhouse.io/v1/boards/' + slug + '/jobs?content=true';
  if (ats === 'lever') return 'https://api.lever.co/v0/postings/' + slug + '?mode=json';
  return 'https://api.ashbyhq.com/posting-api/job-board/' + slug + '?includeCompensation=true';
}

function parseAts_(c, d) {
  const ats = String(c.ats).toLowerCase();
  if (ats === 'greenhouse') return (d.jobs || []).map(function (j) {
    return job_('greenhouse', c.company, j.title, j.absolute_url, (j.location || {}).name || '', '', j.updated_at, text_(j.content));
  });
  if (ats === 'lever') return (d || []).map(function (j) {
    const cat = j.categories || {}, sr = j.salaryRange;
    const pay = sr ? (sr.currency || '') + ' ' + sr.min + ' - ' + sr.max + ' per ' + (sr.interval || '') : '';
    return job_('lever', c.company, j.text, j.hostedUrl, [cat.location, j.workplaceType, cat.commitment].join(' '), pay,
      j.createdAt ? new Date(j.createdAt).toISOString() : '', j.descriptionPlain || text_(j.description));
  });
  return (d.jobs || []).map(function (j) {
    return job_('ashby', c.company, j.title, j.jobUrl, [j.location, j.isRemote ? 'remote' : '', j.employmentType].join(' '),
      (j.compensation || {}).compensationTierSummary || '', j.publishedAt, j.descriptionPlain || '');
  });
}

function fetchRemoteOk_(errs) {
  const r = UrlFetchApp.fetch('https://remoteok.com/api', { muteHttpExceptions: true, headers: UA });
  if (r.getResponseCode() !== 200) { errs.push('remoteok ' + r.getResponseCode()); return []; }
  try {
    return JSON.parse(r.getContentText()).slice(1).map(function (j) {
      const pay = j.salary_min ? '$' + j.salary_min + ' - ' + j.salary_max + ' per year' : '';
      return job_('remoteok', j.company, j.position, j.url, (j.location || 'remote') + ' remote', pay, j.date, text_(j.description));
    });
  } catch (e) { errs.push('remoteok parse'); return []; }
}

function fetchWwr_(errs) {
  const r = UrlFetchApp.fetch('https://weworkremotely.com/remote-jobs.rss', { muteHttpExceptions: true, headers: UA });
  if (r.getResponseCode() !== 200) { errs.push('wwr ' + r.getResponseCode()); return []; }
  try {
    const items = XmlService.parse(r.getContentText()).getRootElement().getChild('channel').getChildren('item');
    return items.map(function (it) {
      const t = it.getChildText('title') || '', cut = t.indexOf(':');
      const company = cut > 0 ? t.slice(0, cut).trim() : '', title = cut > 0 ? t.slice(cut + 1).trim() : t;
      const pub = it.getChildText('pubDate');
      return job_('wwr', company, title, it.getChildText('link'), (it.getChildText('region') || '') + ' remote', '',
        pub ? new Date(pub).toISOString() : '', text_(it.getChildText('description')));
    });
  } catch (e) { errs.push('wwr parse'); return []; }
}

/* ---------- 2. Alert emails ---------- */

function parseAlerts(hours) {
  const h = typeof hours === 'number' ? hours : 24;
  return run_('parseAlerts', function () { return parseAlertsCore_(h); });
}

function parseAlertsCore_(hours) {
  const cutoff = Date.now() - hours * 3600e3;
  const threads = GmailApp.search(ALERT_QUERY + ' newer_than:' + Math.max(1, Math.ceil(hours / 24)) + 'd', 0, 60);
  let jobs = [];
  const errs = [];
  threads.forEach(function (t) {
    t.getMessages().forEach(function (m) {
      if (m.getDate().getTime() < cutoff) return;
      const from = m.getFrom().toLowerCase(), html = m.getBody();
      let got = [];
      if (from.indexOf('linkedin') >= 0) got = parseLinkedIn_(html);
      else if (from.indexOf('internshala') >= 0) got = parseInternshala_(html);
      else if (from.indexOf('wellfound') >= 0) got = parseGeneric_(html, 'wellfound', /wellfound\.com\/(jobs|l|company)\//i);
      else if (from.indexOf('unstop') >= 0) got = parseGeneric_(html, 'unstop', /unstop\.com\/(internships|jobs|o)\//i);
      if (!got.length && /alert|internship|job/i.test(m.getSubject())) errs.push('0 roles read from "' + m.getSubject().slice(0, 50) + '"');
      jobs = jobs.concat(got);
    });
  });
  return { in: jobs.length, out: appendJobs_(jobs), errors: errs };
}

function anchors_(html) {
  const out = [], re = /<a\b[^>]*href=["']([^"']+)["'][^>]*>([\s\S]*?)<\/a>/gi;
  let m;
  while ((m = re.exec(html))) out.push({ href: decode_(m[1]), text: text_(m[2]), at: m.index });
  return out;
}

function near_(html, at) { return text_(html.slice(at, at + 1500)); }

function payFrom_(s) {
  const m = String(s).match(/(₹|rs\.?|inr|\$)\s?[\d,]+(\s?(-|to)\s?(₹|rs\.?|inr|\$)?\s?[\d,]+)?\s?(\/|per)?\s?(month|week|year|lump ?sum)?|unpaid|performance[- ]based/i);
  return m ? m[0] : '';
}

function parseInternshala_(html) {
  const seen = {}, out = [];
  anchors_(html).forEach(function (a) {
    const m = a.href.match(/internshala\.com\/(internship|job)\/details?\/([a-z0-9-]+?)(\d{6,})/i);
    if (!m) return;
    const url = 'https://internshala.com/' + m[1] + '/detail/' + m[2] + m[3];
    if (seen[url]) return; seen[url] = 1;
    const slug = m[2].replace(/^(work-from-home-)?(part-time-)?/, '');
    const parts = slug.split(/-(?:internship|job)-(?:in-[a-z-]+-)?at-/);
    const title = titleCase_(parts[0].replace(/-/g, ' '));
    const company = titleCase_((parts[1] || '').replace(/-$/, '').replace(/-/g, ' '));
    const city = (m[2].match(/-in-([a-z-]+?)-at-/) || [])[1];
    const where = /^work-from-home/.test(m[2]) ? 'work from home' : 'in-office ' + (city || '').replace(/-/g, ' ');
    out.push(job_('internshala', company, a.text && a.text.length > 3 ? a.text : title, url, where, payFrom_(near_(html, a.at)), '', near_(html, a.at)));
  });
  return out;
}

function parseLinkedIn_(html) {
  const by = {};
  anchors_(html).forEach(function (a) {
    const m = a.href.match(/linkedin\.com\/(?:comm\/)?jobs\/view\/(\d+)/i);
    if (!m) return;
    const id = m[1];
    by[id] = by[id] || { at: a.at, text: '' };
    if (a.text.length > by[id].text.length && !/^(view|apply|see)/i.test(a.text)) by[id].text = a.text;
  });
  return Object.keys(by).map(function (id) {
    const ctx = near_(html, by[id].at);
    const after = ctx.replace(by[id].text, '').trim();
    const bits = after.split(/\s·\s|\s\|\s/);
    return job_('linkedin', (bits[0] || '').slice(0, 80), by[id].text, 'https://www.linkedin.com/jobs/view/' + id + '/',
      (bits[1] || '').slice(0, 80), payFrom_(ctx), '', ctx);
  });
}

function parseGeneric_(html, source, re) {
  const seen = {}, out = [];
  anchors_(html).forEach(function (a) {
    if (!re.test(a.href) || !a.text || a.text.length < 4 || seen[a.href]) return;
    seen[a.href] = 1;
    out.push(job_(source, '', a.text, a.href.split('?')[0], 'remote', payFrom_(near_(html, a.at)), '', near_(html, a.at)));
  });
  return out;
}

/* ---------- 3. Hard rules ---------- */

function filterJobs() { return run_('filterJobs', filterCore_); }

function filterCore_() {
  const s = S_(), t = tab_('Jobs');
  const cos = {};
  rows_('Companies').forEach(function (c) { cos[String(c.company).toLowerCase()] = String(c.hires_in_india).toLowerCase() === 'yes'; });
  const fresh = rows_('Jobs').filter(function (r) { return r.status === 'New' && !r.region; });
  const archive = [], drop = [];
  fresh.forEach(function (r) {
    const why = rules_(r, s, cos);
    if (why.reason) { archive.push(archiveRow_(r, why.reason)); drop.push(r._row); return; }
    set_(t, r._row, { region: why.region, type: why.type, pay_inr_month: why.pay === null ? '' : why.pay,
      red_flags: why.flags.join('; ') });
  });
  append_('Archive', archive);
  drop.sort(function (a, b) { return b - a; }).forEach(function (n) { t.sh.deleteRow(n); });
  return { in: fresh.length, out: fresh.length - drop.length, errors: [] };
}

function rules_(r, s, cos) {
  const title = String(r.title || ''), all = (title + ' ' + r.location_text + ' ' + r.description).toLowerCase();
  const src = String(r.source), alert = ALERT_SOURCES.indexOf(src) >= 0, flags = [];
  const out = { reason: '', region: '', type: 'internship', pay: null, flags: flags };
  if (!alert && !/\b(intern|internship|fellow|fellowship|apprentice|trainee|part[- ]time)\b/i.test(title)) out.reason = 'Type: not an internship or fellowship';
  else if (/\b(senior|sr\.?|lead|manager|director|staff|principal|head of)\b/i.test(title) || /\b[3-9]\+?\s*years/.test(all)) out.reason = 'Type: senior role';
  else if (/\b(on-?site|in-office|hybrid|work from office)\b/.test(all) && !/remote|work from home|wfh/.test(String(r.location_text).toLowerCase())) out.reason = 'Remote: on-site or hybrid';
  else if (!alert && !/remote|anywhere|worldwide|work from home|wfh/.test(all)) out.reason = 'Remote: not stated as remote';
  else if (/(us|u\.s\.|united states|eu|europe|uk)[- ]only|must (reside|be located|live) in|authori[sz]ed to work in the (us|united states)|us citizens?|w-?2\b/.test(all)) out.reason = 'Region: limited to another country';
  if (out.reason) return out;
  out.region = (src === 'internshala' || src === 'unstop' || /india|asia|apac|worldwide|anywhere|global/.test(all) || cos[String(r.company).toLowerCase()]) ? 'india_ok' : 'unclear';
  if (/fellow/i.test(title)) out.type = 'fellowship'; else if (/part[- ]time/i.test(title + ' ' + r.location_text)) out.type = 'part-time';
  const p = payToInrMonth_(r.pay_text || payFrom_(r.description), s.USD_INR);
  if (p.why === 'unpaid') { out.reason = 'Pay: unpaid, certificate or commission only'; return out; }
  if (p.v !== null && p.v < s.MIN_STIPEND_INR) { out.reason = 'Pay: below ' + s.MIN_STIPEND_INR + ' a month (' + p.v + ')'; return out; }
  out.pay = p.v;
  if (p.v === null) flags.push('pay unknown');
  if (/(us|est|pst|cet|uk) (hours|time ?zone)|overlap with/.test(all)) flags.push('timezone overlap needed');
  if (/(registration|joining|training|security) (fee|deposit)|pay to (join|apply)/.test(all)) flags.push('asks for a fee');
  return out;
}

function payToInrMonth_(text, usd) {
  let t = String(text || '').toLowerCase().replace(/,/g, '');
  if (!t.trim()) return { v: null, why: 'unknown' };
  if (/unpaid|no stipend|volunteer|certificate only|commission only|only (a )?ppo/.test(t)) return { v: 0, why: 'unpaid' };
  const perf = /performance[- ]based/.test(t), isUsd = /\$|usd/.test(t);
  const nums = (t.match(/\d+(\.\d+)?\s*k\b|\d+(\.\d+)?/g) || []).map(function (x) {
    return /k/.test(x) ? parseFloat(x) * 1000 : parseFloat(x);
  }).filter(function (n) { return n >= 50; });
  if (!nums.length) return perf ? { v: 0, why: 'unpaid' } : { v: null, why: 'unknown' };
  let v = Math.min.apply(null, nums);
  if (/week/.test(t)) v *= 4.3;
  else if (/lump ?sum|one[- ]time|total/.test(t)) { const mo = t.match(/(\d+)\s*months?/); v = v / (mo ? Number(mo[1]) : 3); }
  else if (/year|annum|annual/.test(t)) v /= 12;
  else if (/hour|\/hr/.test(t)) v *= 160;
  if (isUsd) v *= Number(usd || 88);
  return { v: Math.round(v), why: '' };
}

/* ---------- 4. AI scoring ---------- */

function scoreJobs() { return run_('scoreJobs', scoreCore_); }

function scoreCore_() {
  const s = S_(), t = tab_('Jobs'), cb = cb_();
  const todo = rows_('Jobs').filter(function (r) { return r.status === 'New' && r.region && r.score === ''; }).slice(0, 60);
  let done = 0;
  const errs = [];
  for (let i = 0; i < todo.length; i += 10) {
    const batch = todo.slice(i, i + 10);
    let res;
    try { res = callGemini_(scorePrompt_(cb, batch)); } catch (e) { errs.push(String(e).slice(0, 200)); break; }
    (Array.isArray(res) ? res : []).forEach(function (x) {
      const r = batch.filter(function (b) { return b.job_id === x.job_id; })[0];
      if (!r) return;
      const parts = [clamp_(x.learn, 30), clamp_(x.network, 25), clamp_(x.fit, 20), clamp_(x.pay, 15), clamp_(x.novelty, 10)];
      const total = parts.reduce(function (a, b) { return a + b; }, 0);
      const conf = ['high', 'medium', 'low'].indexOf(x.confidence) >= 0 ? x.confidence : 'low';
      const flags = [r.red_flags].concat(x.red_flags || []).filter(String).join('; ');
      let status = 'Skipped', reasons = (x.reasons || []).join(' / ');
      if (/fee/.test(flags)) status = 'Needs you';
      else if (total >= s.SCORE_MIN && conf !== 'low') status = 'Shortlisted';
      else if (total >= s.SCORE_MIN - 15 && conf === 'low') { status = 'Needs you'; reasons = 'Quick look: ' + reasons; }
      set_(t, r._row, { score: total, learn: parts[0], network: parts[1], fit: parts[2], pay_pts: parts[3], novelty: parts[4],
        confidence: conf, reasons: reasons, red_flags: flags, status: status });
      done++;
    });
  }
  return { in: todo.length, out: done, errors: errs };
}

function scorePrompt_(cb, jobs) {
  return [
    'You score remote internships for one candidate. Use only the candidate facts given; never assume skills he does not list.',
    'Score only on what the posting says. If the posting does not mention something, give 0 for that item; never guess.',
    'For each role return JSON: {"job_id", "learn" (0-30), "network" (0-25), "fit" (0-20), "pay" (0-15), "novelty" (0-10), "confidence" ("high"|"medium"|"low"), "reasons" (max 2 short strings, each naming the words in the posting it is based on), "red_flags" (array of strings, may be empty)}.',
    'Learning: specific project described 10, mentor or manager named 10, tools new to the candidate 10.',
    'Network: team of 50 or fewer or written by a founder 10, cohort or community 8, known organisation or named backers 7.',
    'Pay points: INR 10k+/month = 8, 25k+ = 12, 50k+ = 15, not stated = 5. pay_inr_month is given when known.',
    'Confidence: low if the posting text is under 80 words or lists no tasks.',
    'Red flags: any fee to join, commission only, unpaid promotion, vague tasks, documents requested before interview.',
    'Return a JSON array only.',
    '', 'CANDIDATE FACTS:', facts_(cb),
    '', 'ROLES:', JSON.stringify(jobs.map(function (r) {
      return { job_id: r.job_id, title: r.title, company: r.company, location: r.location_text, pay_inr_month: r.pay_inr_month,
        posting: String(r.description).slice(0, 1500) };
    }))
  ].join('\n');
}

/* ---------- 5. Tailoring ---------- */

function tailorTop() {
  return run_('tailorTop', function () {
    const s = S_(), t = tab_('Jobs');
    const rank = { high: 0, medium: 1, low: 2 };
    const picks = rows_('Jobs').filter(function (r) { return r.status === 'Shortlisted' && !r.resume_pdf; })
      .sort(function (a, b) { return (rank[a.confidence] - rank[b.confidence]) || (b.score - a.score); });
    let made = 0;
    const errs = [];
    for (let i = 0; i < picks.length && made < s.TOP_N; i++) {
      const r = picks[i];
      if (!stillOpen_(r)) { set_(t, r._row, { status: 'Skipped', outcome: 'closed before tailoring' }); continue; }
      try { tailorRow_(r); made++; } catch (e) { errs.push(r.company + ': ' + String(e).slice(0, 150)); }
    }
    return { in: picks.length, out: made, errors: errs };
  });
}

function tailorSelectedRow() {
  const sh = SpreadsheetApp.getActiveSheet();
  if (sh.getName() !== 'Jobs') { SpreadsheetApp.getUi().alert('Select a row in the Jobs tab first.'); return; }
  const n = sh.getActiveRange().getRow();
  const r = rows_('Jobs').filter(function (x) { return x._row === n; })[0];
  if (!r) return;
  if (!String(r.description).trim()) { SpreadsheetApp.getUi().alert('Paste the posting text into this row\'s description cell first.'); return; }
  const t = tab_('Jobs');
  if (!r.region) set_(t, n, { region: 'unclear' });
  r.region = r.region || 'unclear';
  set_(t, n, { score: '' }); r.score = '';
  const res = callGemini_(scorePrompt_(cb_(), [r]));
  const x = (Array.isArray(res) ? res : [])[0] || {};
  const total = clamp_(x.learn, 30) + clamp_(x.network, 25) + clamp_(x.fit, 20) + clamp_(x.pay, 15) + clamp_(x.novelty, 10);
  set_(t, n, { score: total, confidence: x.confidence || '', reasons: (x.reasons || []).join(' / '), status: 'Shortlisted' });
  tailorRow_(r);
  SpreadsheetApp.getActive().toast('Tailored: ' + r.company + ' - ' + r.title, 'Engine', 8);
}

function tailorRow_(r) {
  const s = S_(), cb = cb_(), t = tab_('Jobs');
  const exp = (cb.experiences.filter(function (e) { return e.primary === true; })[0] || cb.experiences[0]).bullets.map(function (b) { return b.text; });
  const proj = [];
  cb.projects.forEach(function (p) { p.bullets.forEach(function (b) { proj.push(b.text); }); });
  const prompt = [
    'You tailor a resume for one job. Choose ONLY by index from the lists below. Never write new resume text.',
    'Return JSON: {"summary": i, "exp": [i,i,i,i], "proj": [i,i,i], "note": "..."}',
    'exp: 4 different indexes from EXPERIENCE, most relevant first. proj: 3 different indexes from PROJECTS, most relevant first, avoid repeating the same project twice when possible.',
    'note: under 80 words, first person, plain English. One specific fact about the company or role taken from the job text, one proof taken from the candidate facts, and a clear ask. Use only listed facts. No "Dear Hiring Manager".',
    '', 'SUMMARIES:', numbered_(cb.summaries), '', 'EXPERIENCE:', numbered_(exp), '', 'PROJECTS:', numbered_(proj),
    '', 'CANDIDATE FACTS:', facts_(cb),
    '', 'JOB:', JSON.stringify({ title: r.title, company: r.company, posting: String(r.description).slice(0, 3000) })
  ].join('\n');
  const x = callGemini_(prompt) || {};
  const pick = {
    summary: idx_([x.summary], cb.summaries.length, [0])[0],
    exp: idx_(x.exp, exp.length, [0, 1, 2, 3]).slice(0, 4),
    proj: idx_(x.proj, proj.length, [0, 1, 2]).slice(0, 3)
  };
  const texts = { SUMMARY: cb.summaries[pick.summary], SKILLS: cb.skills_line || '' };
  pick.exp.forEach(function (k, i) { texts['EXP_' + (i + 1)] = exp[k]; });
  pick.proj.forEach(function (k, i) { texts['PROJ_' + (i + 1)] = proj[k]; });
  const budget = Number(s.RESUME_CHAR_BUDGET) || 0;
  const len = function () { return Object.keys(texts).filter(function (k) { return k !== 'SKILLS'; }).reduce(function (a, k) { return a + String(texts[k]).length; }, 0); };
  for (let k = 3; budget && len() > budget && k > 1; k--) delete texts['PROJ_' + k];
  const url = makeResumePdf_(texts, (cb.name || 'Resume') + ' - ' + r.company + ' - ' + r.title);
  set_(t, r._row, { resume_pdf: url, resume_version: s.RESUME_VERSION, note: String(x.note || '').slice(0, 900),
    note_version: s.NOTE_VERSION, answers: answers_(cb) });
}

function makeResumePdf_(texts, name) {
  const s = S_();
  const folder = DriveApp.getFolderById(s.PDF_FOLDER_ID);
  const copy = DriveApp.getFileById(s.RESUME_TEMPLATE_DOC_ID).makeCopy(name, folder);
  const doc = DocumentApp.openById(copy.getId()), body = doc.getBody();
  ['SUMMARY', 'EXP_1', 'EXP_2', 'EXP_3', 'EXP_4', 'PROJ_1', 'PROJ_2', 'PROJ_3', 'SKILLS'].forEach(function (k) {
    const pat = '\\{\\{' + k + '\\}\\}';
    if (texts[k]) { body.replaceText(pat, String(texts[k]).replace(/\$/g, '\\$')); return; }
    const hit = body.findText(pat);
    if (hit) { try { hit.getElement().getParent().removeFromParent(); } catch (e) { body.replaceText(pat, ''); } }
  });
  doc.saveAndClose();
  const pdf = folder.createFile(copy.getAs('application/pdf')).setName(safe_(name) + '.pdf');
  copy.setTrashed(true);
  return pdf.getUrl();
}

function stillOpen_(r) {
  if (FEED_SOURCES.indexOf(String(r.source)) < 0) return true;
  try {
    const res = UrlFetchApp.fetch(r.url, { muteHttpExceptions: true, headers: UA, followRedirects: true });
    if ([404, 410].indexOf(res.getResponseCode()) >= 0) return false;
    return !/no longer accepting|position (has been )?filled|job (is )?(closed|no longer available)|this job has expired/i.test(res.getContentText().slice(0, 200000));
  } catch (e) { return true; }
}

/* ---------- 5b. Government programs watcher ---------- */

function watchPrograms() {
  return run_('watchPrograms', function () {
    const t = tab_('Programs'), list = rows_('Programs').filter(function (p) { return p.url; });
    const errs = [];
    let changed = 0;
    list.forEach(function (p) {
      let body;
      try {
        const r = UrlFetchApp.fetch(p.url, { muteHttpExceptions: true, headers: UA, followRedirects: true });
        if (r.getResponseCode() !== 200) { errs.push(p.name + ' ' + r.getResponseCode()); return; }
        body = text_(r.getContentText()).replace(/\d{1,2}:\d{2}(:\d{2})?/g, '').slice(0, 200000);
      } catch (e) { errs.push(p.name + ' unreachable'); return; }
      const h = hash_(body), now = new Date();
      if (p.last_hash && p.last_hash !== h) { set_(t, p._row, { changed_on: now, status: 'Changed: check' }); changed++; }
      set_(t, p._row, { last_hash: h, last_checked: now });
    });
    return { in: list.length, out: changed, errors: errs };
  });
}

function programsHtml_() {
  const soon = Date.now() + 14 * 864e5, recent = Date.now() - 36 * 3600e3;
  const rows = rows_('Programs').filter(function (p) {
    const ch = p.changed_on ? new Date(p.changed_on).getTime() : 0, cl = p.closes ? new Date(p.closes).getTime() : 0;
    return ch > recent || (cl && cl > Date.now() && cl < soon);
  });
  if (!rows.length) return '';
  return '<h3>Government and programs</h3><ul>' + rows.map(function (p) {
    const cl = p.closes ? ' · closes ' + Utilities.formatDate(new Date(p.closes), 'Asia/Kolkata', 'd MMM') : '';
    return '<li><a href="' + esc_(p.url) + '">' + esc_(p.name) + '</a>' + (p.changed_on && new Date(p.changed_on).getTime() > recent ? ' · <b>page changed, check for a new round</b>' : '') + cl +
      ' · ' + esc_(p.mode) + ' · ' + esc_(p.stipend) + '</li>';
  }).join('') + '</ul>';
}

function newsHtml_() {
  const items = [];
  GmailApp.search('from:googlealerts-noreply@google.com newer_than:1d', 0, 10).forEach(function (th) {
    th.getMessages().forEach(function (m) {
      anchors_(m.getBody()).forEach(function (a) {
        const u = a.href.match(/[?&]url=([^&]+)/);
        if (u && a.text.length > 15 && items.length < 12) items.push('<li><a href="' + esc_(decodeURIComponent(u[1])) + '">' + esc_(a.text) + '</a></li>');
      });
    });
  });
  return items.length ? '<h3>Internship news (Google Alerts)</h3><ul>' + items.join('') + '</ul>' : '';
}

/* ---------- 6. Replies, digest ---------- */

function checkReplies() {
  return run_('checkReplies', function () {
    const t = tab_('Jobs');
    const applied = rows_('Jobs').filter(function (r) { return r.status === 'Applied' && r.company; });
    if (!applied.length) return { in: 0, out: 0, errors: [] };
    const msgs = [];
    GmailApp.search('newer_than:2d -in:sent -in:chats -label:job-alerts', 0, 100).forEach(function (th) {
      th.getMessages().forEach(function (m) { msgs.push({ hay: (m.getFrom() + ' ' + m.getSubject()).toLowerCase(), line: m.getFrom() + ' | ' + m.getSubject() }); });
    });
    let hits = 0;
    applied.forEach(function (r) {
      const name = String(r.company).toLowerCase().replace(/\b(private|pvt|limited|ltd|llp|inc|technologies|solutions|india)\b/g, '').replace(/[^a-z0-9 ]/g, ' ').trim();
      if (name.length < 3) return;
      const m = msgs.filter(function (x) { return x.hay.indexOf(name) >= 0 || x.hay.indexOf(name.replace(/\s+/g, '')) >= 0; })[0];
      if (m && String(r.possible_reply).indexOf(m.line) < 0) { set_(t, r._row, { possible_reply: m.line }); hits++; }
    });
    return { in: applied.length, out: hits, errors: [] };
  });
}

function sendDigest() {
  return run_('sendDigest', function () {
    const s = S_(), all = rows_('Jobs');
    const picks = all.filter(function (r) { return r.status === 'Shortlisted' && r.resume_pdf && !r.applied_on; })
      .sort(function (a, b) { return b.score - a.score; }).slice(0, 10);
    const look = all.filter(function (r) { return r.status === 'Needs you'; }).slice(0, 10);
    const replies = all.filter(function (r) { return r.possible_reply && !r.outcome; });
    const health = rows_('Log').slice(-30).filter(function (l) { return l.errors && l.function !== 'pingFeeds' && !/busy, skipped|^paused$/.test(l.errors); }).map(function (l) { return l.function + ': ' + l.errors; });
    let html = '<h2>' + picks.length + ' application(s) ready</h2>' + picks.map(cardHtml_).join('');
    if (look.length) html += '<h3>Needs you / quick look</h3><ul>' + look.map(function (r) {
      return '<li><a href="' + esc_(r.url) + '">' + esc_(r.title) + '</a> · ' + esc_(r.company) + ' · ' + esc_(r.reasons || r.red_flags) + '</li>';
    }).join('') + '</ul>';
    if (replies.length) html += '<h3>Possible replies</h3><ul>' + replies.map(function (r) {
      return '<li>' + esc_(r.company) + ': ' + esc_(r.possible_reply) + '</li>';
    }).join('') + '</ul>';
    html += programsHtml_() + newsHtml_();
    if (health.length) html += '<h3>Source health</h3><ul>' + health.map(function (h) { return '<li>' + esc_(h) + '</li>'; }).join('') + '</ul>';
    html += sheetLink_() + '<p style="color:#777">Remote OK and We Work Remotely listings come from their public feeds.</p>';
    MailApp.sendEmail({ to: s.DIGEST_EMAIL, subject: 'Internship engine: ' + picks.length + ' ready, ' + look.length + ' to look at', htmlBody: html });
    return { in: all.length, out: picks.length, errors: [] };
  });
}

function cardHtml_(r) {
  return '<div style="border:1px solid #ddd;border-radius:8px;padding:12px;margin:10px 0">' +
    '<b>' + esc_(r.title) + '</b> · ' + esc_(r.company) + ' · ' + esc_(r.source) + '<br>' +
    'Score ' + r.score + ' (' + esc_(r.confidence) + ') · Pay ' + esc_(r.pay_text || 'not stated') + (r.region === 'unclear' ? ' · <b>check region</b>' : '') + '<br>' +
    '<i>' + esc_(r.reasons) + '</i><br>' +
    '<a href="' + esc_(r.url) + '">Open listing</a>' + (r.resume_pdf ? ' · <a href="' + esc_(r.resume_pdf) + '">Tailored resume</a>' : '') +
    (r.note ? '<p style="background:#f3f7f5;padding:8px">' + esc_(r.note) + '</p>' : '') + '</div>';
}

/* ---------- Tests ---------- */

function pingFeeds() {
  const s = S_(), lines = [];
  ['CAREER_BANK_FILE_ID', 'RESUME_TEMPLATE_DOC_ID', 'PDF_FOLDER_ID'].forEach(function (k) { if (!s[k]) lines.push('Missing setting ' + k); });
  try { cb_(); lines.push('Career bank: OK'); } catch (e) { lines.push('Career bank: ' + e); }
  lines.push(checkGemini_());
  [['remoteok', 'https://remoteok.com/api'], ['wwr', 'https://weworkremotely.com/remote-jobs.rss']].forEach(function (f) {
    lines.push(f[0] + ': ' + UrlFetchApp.fetch(f[1], { muteHttpExceptions: true, headers: UA }).getResponseCode());
  });
  const seen = {};
  rows_('Companies').forEach(function (c) {
    const a = String(c.ats).toLowerCase();
    if (seen[a] || ['greenhouse', 'lever', 'ashby'].indexOf(a) < 0 || !c.slug) return;
    seen[a] = 1;
    lines.push(a + ' (' + c.company + '): ' + UrlFetchApp.fetch(atsUrl_(c), { muteHttpExceptions: true, headers: UA }).getResponseCode());
  });
  lines.push('Alert emails in the last 2 days: ' + GmailApp.search(ALERT_QUERY + ' newer_than:2d', 0, 50).length);
  logRow_('pingFeeds', 0, 0, lines.filter(function (l) { return /exception|missing|failed|rejected|no working|: (?!200)\d{3}$/i.test(l); }).join(' | '), 0);
  SpreadsheetApp.getUi().alert(lines.join('\n'));
}


function checkGemini_() {
  const key = PropertiesService.getScriptProperties().getProperty('GEMINI_KEY');
  if (!key) return 'Gemini key: MISSING (Engine -> Set Gemini API key)';
  const base = 'https://generativelanguage.googleapis.com/v1beta/';
  const tryModel = function (m) {
    const r = UrlFetchApp.fetch(base + 'models/' + m + ':generateContent', { method: 'post', contentType: 'application/json',
      headers: { 'x-goog-api-key': key }, muteHttpExceptions: true,
      payload: JSON.stringify({ contents: [{ parts: [{ text: 'Reply with the JSON {"ok": true}' }] }], generationConfig: { responseMimeType: 'application/json' } }) });
    return r.getResponseCode();
  };
  const now = String(S_().GEMINI_MODEL);
  let code = tryModel(now);
  if (code === 200) return 'Gemini: OK (' + now + ')';
  if (code === 400 || code === 401 || code === 403) return 'Gemini key rejected (' + code + '). Create a new key in AI Studio and set it again.';
  const list = UrlFetchApp.fetch(base + 'models?pageSize=200', { headers: { 'x-goog-api-key': key }, muteHttpExceptions: true });
  if (list.getResponseCode() !== 200) return 'Gemini: model ' + now + ' failed (' + code + ') and models list failed (' + list.getResponseCode() + ')';
  const names = (JSON.parse(list.getContentText()).models || []).filter(function (m) {
    return (m.supportedGenerationMethods || []).indexOf('generateContent') >= 0 && /flash/i.test(m.name) && !/image|tts|audio|live|embed|thinking/i.test(m.name);
  }).map(function (m) { return m.name.replace('models/', ''); })
    .sort(function (a, b) { return (/preview|exp/.test(a) ? 1 : 0) - (/preview|exp/.test(b) ? 1 : 0); });
  for (let i = 0; i < names.length && i < 6; i++) {
    if (tryModel(names[i]) === 200) { setSetting_('GEMINI_MODEL', names[i]); return 'Gemini: OK. Switched GEMINI_MODEL to ' + names[i]; }
  }
  return 'Gemini: no working Flash model found (' + code + '). Flash models seen: ' + names.slice(0, 5).join(', ');
}

/* ======================= Helpers ======================= */

let CB = null, SET = null, HOLD = false;

function run_(name, fn) {
  if (isPaused_()) { logRow_(name, 0, 0, 'paused', 0); return null; }
  if (HOLD) return fn();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(60000)) { logRow_(name, 0, 0, 'busy, skipped', 0); return null; }
  HOLD = true;
  const t0 = Date.now();
  let res = { in: 0, out: 0, errors: [] };
  try { res = fn() || res; } catch (e) { res.errors = [String(e).slice(0, 300)]; }
  finally { HOLD = false; lock.releaseLock(); }
  logRow_(name, res.in, res.out, (res.errors || []).join('; ').slice(0, 1000), Math.round((Date.now() - t0) / 1000));
  return res;
}

function logRow_(fn, i, o, e, sec) { append_('Log', [{ run_at: new Date(), function: fn, items_in: i, items_out: o, errors: e, seconds: sec }]); }

function tab_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('Missing tab ' + name + '. Run Engine -> Setup.');
  const h = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0];
  return { sh: sh, h: h, col: function (k) { return h.indexOf(k) + 1; } };
}

function rows_(name) {
  const t = tab_(name), n = t.sh.getLastRow();
  if (n < 2) return [];
  return t.sh.getRange(2, 1, n - 1, t.h.length).getValues().map(function (r, i) {
    const o = { _row: i + 2 };
    t.h.forEach(function (k, j) { o[k] = r[j]; });
    return o;
  });
}

function set_(t, row, obj) {
  Object.keys(obj).forEach(function (k) { const c = t.col(k); if (c) t.sh.getRange(row, c).setValue(obj[k]); });
}

function append_(name, objs) {
  if (!objs.length) return;
  const t = tab_(name);
  const vals = objs.map(function (o) { return t.h.map(function (k) { return o[k] === undefined ? '' : o[k]; }); });
  t.sh.getRange(t.sh.getLastRow() + 1, 1, vals.length, t.h.length).setValues(vals);
}

function S_() {
  if (SET) return SET;
  SET = {};
  rows_('Settings').forEach(function (r) {
    const v = r.value;
    SET[r.key] = (v !== '' && !isNaN(Number(v)) && !/_ID$/.test(r.key)) ? Number(v) : String(v).trim();
  });
  return SET;
}

function setSetting_(key, value) {
  const t = tab_('Settings');
  const r = rows_('Settings').filter(function (x) { return x.key === key; })[0];
  if (r) set_(t, r._row, { value: value }); else append_('Settings', [{ key: key, value: value }]);
  SET = null;
}

function isPaused_() { return String(S_().PAUSED).toLowerCase() === 'yes'; }

function cb_() {
  if (CB) return CB;
  CB = JSON.parse(DriveApp.getFileById(S_().CAREER_BANK_FILE_ID).getBlob().getDataAsString());
  return CB;
}

function facts_(cb) {
  const lines = [cb.summaries[0], 'Skills: ' + cb.skills_line];
  cb.experiences.forEach(function (e) { lines.push(e.role + ', ' + e.org + ' (' + e.dates + '): ' + e.bullets.map(function (b) { return b.text; }).join(' / ')); });
  cb.projects.forEach(function (p) { lines.push(p.name + ': ' + p.bullets.map(function (b) { return b.text; }).join(' / ')); });
  (cb.education || []).forEach(function (e) { lines.push(e.degree + ', ' + e.school + ' ' + e.years + ' ' + e.score); });
  (cb.certifications || []).forEach(function (c) { lines.push(c.name + ' (' + c.dates + '): ' + c.topics); });
  return lines.join('\n');
}

function answers_(cb) {
  const a = cb.answers || {};
  const lines = Object.keys(a).map(function (k) { return k.replace(/_/g, ' ') + ': ' + a[k]; });
  rows_('AnswerBank').forEach(function (r) { if (r.question_pattern) lines.push(r.question_pattern + ': ' + r.answer); });
  return lines.join('\n').slice(0, 45000);
}

function callGemini_(prompt) {
  const s = S_(), key = PropertiesService.getScriptProperties().getProperty('GEMINI_KEY');
  if (!key) throw new Error('No Gemini key. Engine -> Set Gemini API key.');
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + s.GEMINI_MODEL + ':generateContent';
  const body = { contents: [{ parts: [{ text: prompt }] }], generationConfig: { responseMimeType: 'application/json', temperature: 0.2 } };
  const waits = [10, 30, 60];
  for (let i = 0; i <= waits.length; i++) {
    const r = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key },
      payload: JSON.stringify(body), muteHttpExceptions: true });
    const code = r.getResponseCode();
    if (code === 200) {
      const d = JSON.parse(r.getContentText());
      const txt = (((d.candidates || [])[0] || {}).content || { parts: [{}] }).parts[0].text || '';
      return JSON.parse(txt.replace(/^```(json)?|```$/g, '').trim());
    }
    if ((code === 429 || code >= 500) && i < waits.length) { Utilities.sleep(waits[i] * 1000); continue; }
    throw new Error('Gemini ' + code + ': ' + r.getContentText().slice(0, 200));
  }
}

function job_(source, company, title, url, location, pay, posted, desc) {
  const u = cleanUrl_(url);
  return { job_id: hash_(u), found_at: new Date().toISOString(), source: source, company: String(company || '').trim(),
    title: String(title || '').trim(), url: u, dedupe_key: dedupeKey_(company, title), location_text: String(location || '').trim(),
    pay_text: String(pay || '').trim(), posted_at: posted || '', description: String(desc || '').slice(0, 4000), status: 'New' };
}

function appendJobs_(jobs) {
  const s = S_();
  const ids = {}, keys = {};
  rows_('Jobs').concat(rows_('Archive')).forEach(function (r) { ids[r.job_id] = 1; keys[r.dedupe_key] = 1; });
  const maxAge = Date.now() - s.MAX_AGE_DAYS * 864e5;
  const fresh = jobs.filter(function (j) {
    if (!j.url || !j.title || ids[j.job_id] || (j.dedupe_key.length > 4 && keys[j.dedupe_key])) return false;
    if (j.posted_at && new Date(j.posted_at).getTime() < maxAge) return false;
    if (FEED_SOURCES.indexOf(j.source) >= 0 && !/\b(intern|internship|fellow|fellowship|apprentice|trainee)\b/i.test(j.title)) return false;
    ids[j.job_id] = 1; keys[j.dedupe_key] = 1;
    return true;
  });
  append_('Jobs', fresh);
  return fresh.length;
}

function archiveRow_(r, reason) {
  return { job_id: r.job_id, dedupe_key: r.dedupe_key, found_at: r.found_at, source: r.source, company: r.company, title: r.title, url: r.url, reason: reason };
}

function cleanUrl_(u) {
  u = decode_(String(u || '').trim());
  const q = u.indexOf('?');
  if (q < 0) return u;
  const keep = u.slice(q + 1).split('&').filter(function (p) {
    return p && !/^(utm_|trk|ref|refid|trackingid|lipi|midtoken|midsig|eid|otptoken|ssid|fbclid|gclid|mcid|alertaction|savedsearchid|source|src)/i.test(p);
  });
  return u.slice(0, q) + (keep.length ? '?' + keep.join('&') : '');
}

function dedupeKey_(company, title) {
  return (String(company || '') + '|' + String(title || '')).toLowerCase()
    .replace(/\b(19|20)\d\d\b/g, ' ')
    .replace(/\b(remote|intern|internship|wfh|work from home|part[- ]time|full[- ]time|india)\b/g, ' ')
    .replace(/[^a-z0-9|]+/g, ' ').replace(/\s+/g, ' ').trim();
}

function hash_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, s).map(function (b) {
    return ((b + 256) % 256).toString(16).padStart(2, '0');
  }).join('').slice(0, 16);
}

function decode_(s) {
  return String(s || '').replace(/&amp;/g, '&').replace(/&nbsp;/g, ' ').replace(/&quot;/g, '"').replace(/&#39;|&#x27;/g, "'")
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&#8377;/g, '₹').replace(/&#(\d+);/g, function (m, n) { return String.fromCharCode(n); });
}

function text_(html) {
  return decode_(String(html || '').replace(/<style[\s\S]*?<\/style>|<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<br\s*\/?>|<\/p>|<\/li>|<\/div>|<\/tr>/gi, '\n').replace(/<[^>]+>/g, ' '))
    .replace(/[ \t]+/g, ' ').replace(/\n\s*\n+/g, '\n').trim();
}

function titleCase_(s) { return String(s).replace(/\b\w/g, function (c) { return c.toUpperCase(); }).trim(); }
function numbered_(arr) { return arr.map(function (x, i) { return i + ') ' + x; }).join('\n'); }
function clamp_(v, max) { v = Math.round(Number(v) || 0); return Math.max(0, Math.min(max, v)); }
function safe_(s) { return String(s).replace(/[\\/:*?"<>|]/g, ' ').replace(/\s+/g, ' ').slice(0, 120).trim(); }
function esc_(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function sheetLink_() { return '<p><a href="' + SpreadsheetApp.getActive().getUrl() + '">Open the Apply Desk</a></p>'; }

function idx_(arr, n, fallback) {
  const out = [];
  (Array.isArray(arr) ? arr : []).forEach(function (v) {
    const k = Math.round(Number(v));
    if (k >= 0 && k < n && out.indexOf(k) < 0) out.push(k);
  });
  fallback.forEach(function (k) { if (out.length < fallback.length && k < n && out.indexOf(k) < 0) out.push(k); });
  return out;
}
