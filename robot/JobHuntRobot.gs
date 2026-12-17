/**
 * The Auto Hunt — Job Hunt Robot for Google Sheets
 * ------------------------------------------------
 * Runs on Google's servers every morning, so your computer can be off.
 *
 *  1. Reads the LinkedIn (or Indeed, Glassdoor...) job-alert emails you labelled "job-alerts" in Gmail.
 *  2. Asks Claude to pull out every job and score it against your brief and CV.
 *  3. Adds new jobs to the "Jobs" tab (no duplicates) and emails you a short digest.
 *  4. For any row whose Status you set to "Tailor", writes a Google Doc with a tailored
 *     summary, CV bullets, cover letter and recruiter note.
 *
 * It never applies, messages or logs in to LinkedIn. You stay in control.
 *
 * SET-UP (about 10 minutes):
 *  a. Make a new Google Sheet, then Extensions > Apps Script. Delete what's there and paste this file.
 *  b. Project Settings (gear icon) > Script properties > Add property:
 *       ANTHROPIC_API_KEY = your key from the Claude Console (platform.claude.com)
 *  c. Back in the editor choose the function "setup" and press Run. Allow the permissions.
 *  d. Fill in the "Profile" tab of your sheet (brief + CV). Then choose "runNow" and press Run to test.
 *
 * Licence: MIT. Source: https://github.com/BireshwarChakravarty/The-Auto-Hunt
 */

// ======================= YOUR SETTINGS =======================
const CONFIG = {
  ALERT_LABEL: 'job-alerts',       // Gmail label on your job-alert emails
  DONE_LABEL: 'job-alerts-done',   // added after an email is processed
  DIGEST_TO: '',                   // leave blank to send the digest to yourself
  MIN_SCORE: 70,                   // jobs scoring at least this go in the digest email
  RUN_HOUR: 7,                     // hour of day (your Google account's time zone) for the daily run
  MAX_EMAILS_PER_RUN: 10,          // keeps each run well inside Google's 6-minute limit
  MAX_TAILOR_PER_RUN: 3,
  // Claude model. 'claude-opus-5-5' gives the best judgement (about $4 / $20 per million tokens in/out).
  // For the lowest cost, use 'claude-haiku-5-5' ($0.10 / $0.50).
  MODEL: 'claude-opus-5-5',
  EFFORT: 'low',                   // 'low' keeps each call fast; try 'medium' for deeper scoring
};
// =============================================================

const API_URL = 'https://api.anthropic.com/v1/messages';
const API_VERSION = '2026-10-21';
const FALLBACK_MODELS = ['claude-opus-5-5', 'claude-opus-5', 'claude-sonnet-5-5', 'claude-fable-5-1', 'claude-fable-5-2'];
const HEADERS = ['Found', 'Score', 'Verdict', 'Title', 'Company', 'Location', 'Link', 'Why it fits',
  'Red flags', 'Status', 'Job description (optional paste)', 'Tailored doc', 'Source email'];
const COL = Object.fromEntries(HEADERS.map((h, i) => [h, i + 1]));
const TIME_BUDGET_MS = 4.5 * 60 * 1000;

/** Adds a "Job Hunt" menu when the sheet is opened. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Job Hunt')
    .addItem('Run now', 'runNow')
    .addItem('Tailor rows marked "Tailor"', 'tailorNow')
    .addSeparator()
    .addItem('Set up / repair', 'setup')
    .addToUi();
}

/** Run once. Creates the tabs, the Gmail labels and the daily schedule. Safe to run again. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  let jobs = ss.getSheetByName('Jobs');
  if (!jobs) jobs = ss.insertSheet('Jobs', 0);
  if (jobs.getLastRow() === 0) {
    jobs.appendRow(HEADERS);
    jobs.setFrozenRows(1);
    jobs.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#00463c').setFontColor('#ffffff');
    jobs.setColumnWidth(COL['Why it fits'], 320);
    jobs.setColumnWidth(COL['Job description (optional paste)'], 260);
    const rule = SpreadsheetApp.newDataValidation()
      .requireValueInList(['New', 'Tailor', 'Ready to apply', 'Applied', 'Interview', 'Offer', 'Rejected', 'Skip'], true)
      .build();
    jobs.getRange(2, COL['Status'], 999, 1).setDataValidation(rule);
  }

  let profile = ss.getSheetByName('Profile');
  if (!profile) {
    profile = ss.insertSheet('Profile');
    profile.getRange('A1:A2').setValues([['My job hunt brief'], ['My CV (plain text)']]).setFontWeight('bold');
    profile.getRange('B1').setValue(
      'Target roles: \nSeniority: \nLocations / remote: \nMinimum salary: \nMust-haves: \nDeal-breakers: \nIndustries I like / avoid: ');
    profile.getRange('B2').setValue('Paste your whole CV here as plain text.');
    profile.setColumnWidth(1, 180);
    profile.setColumnWidth(2, 700);
    profile.getRange('B1:B2').setWrap(true).setVerticalAlignment('top');
  }

  GmailApp.getUserLabelByName(CONFIG.ALERT_LABEL) || GmailApp.createLabel(CONFIG.ALERT_LABEL);
  GmailApp.getUserLabelByName(CONFIG.DONE_LABEL) || GmailApp.createLabel(CONFIG.DONE_LABEL);

  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'runDaily')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('runDaily').timeBased().everyDays(1).atHour(CONFIG.RUN_HOUR).create();

  if (!getApiKey_(false)) {
    Logger.log('Almost done: add ANTHROPIC_API_KEY under Project Settings > Script properties.');
  }
  Logger.log('Set-up complete. The robot will run every day around ' + CONFIG.RUN_HOUR + ':00.');
}

/** Called by the daily trigger. */
function runDaily() {
  const started = Date.now();
  const found = scanAlerts_(started);
  const tailored = tailorMarked_(started);
  if (found.length) sendDigest_(found);
  Logger.log('Run finished: ' + found.length + ' new jobs, ' + tailored + ' tailored docs.');
}

/** Same as the daily run, for testing from the editor or the menu. */
function runNow() { runDaily(); }

function tailorNow() {
  const n = tailorMarked_(Date.now());
  Logger.log(n + ' tailored docs created.');
}

// ---------------------------------------------------------------- scanning

function scanAlerts_(started) {
  const ss = SpreadsheetApp.getActive();
  const jobs = ss.getSheetByName('Jobs');
  if (!jobs) throw new Error('Run "setup" first.');
  const { brief, cv } = readProfile_();
  const doneLabel = GmailApp.getUserLabelByName(CONFIG.DONE_LABEL) || GmailApp.createLabel(CONFIG.DONE_LABEL);
  const seen = existingKeys_(jobs);
  const query = 'label:' + CONFIG.ALERT_LABEL + ' -label:' + CONFIG.DONE_LABEL + ' newer_than:7d';
  const threads = GmailApp.search(query, 0, CONFIG.MAX_EMAILS_PER_RUN);
  const added = [];

  for (const thread of threads) {
    if (Date.now() - started > TIME_BUDGET_MS) break;
    for (const msg of thread.getMessages()) {
      const text = cleanEmail_(msg.getPlainBody() || stripHtml_(msg.getBody()));
      const result = callClaude_(
        scoringSystem_(brief, cv),
        'Job-alert email received ' + msg.getDate() + '\nSubject: ' + msg.getSubject() + '\n\n' + text,
        JOBS_SCHEMA,
        8000
      );
      if (!result) continue;
      for (const j of result.jobs || []) {
        const key = jobKey_(j);
        if (!j.title || seen.has(key)) continue;
        seen.add(key);
        const row = new Array(HEADERS.length).fill('');
        row[COL['Found'] - 1] = new Date();
        row[COL['Score'] - 1] = j.score;
        row[COL['Verdict'] - 1] = j.verdict;
        row[COL['Title'] - 1] = j.title;
        row[COL['Company'] - 1] = j.company;
        row[COL['Location'] - 1] = j.location;
        row[COL['Link'] - 1] = j.url;
        row[COL['Why it fits'] - 1] = j.why;
        row[COL['Red flags'] - 1] = j.red_flags;
        row[COL['Status'] - 1] = 'New';
        row[COL['Source email'] - 1] = msg.getSubject();
        jobs.appendRow(row);
        added.push(j);
      }
    }
    thread.addLabel(doneLabel);
  }
  if (added.length) {
    // Highest score first, header stays on top.
    jobs.getRange(2, 1, jobs.getLastRow() - 1, HEADERS.length).sort({ column: COL['Score'], ascending: false });
  }
  return added;
}

const JOBS_SCHEMA = {
  type: 'object',
  properties: {
    jobs: {
      type: 'array',
      items: {
        type: 'object',
        properties: {
          title: { type: 'string' },
          company: { type: 'string' },
          location: { type: 'string' },
          url: { type: 'string', description: 'Direct link to the job posting exactly as it appears in the email, or empty' },
          score: { type: 'integer', description: '0-100 fit against the brief and CV' },
          verdict: { type: 'string', enum: ['apply', 'maybe', 'skip'] },
          why: { type: 'string', description: 'One or two sentences on the fit' },
          red_flags: { type: 'string', description: 'Deal-breakers or concerns, or empty' },
        },
        required: ['title', 'company', 'location', 'url', 'score', 'verdict', 'why', 'red_flags'],
        additionalProperties: false,
      },
    },
  },
  required: ['jobs'],
  additionalProperties: false,
};

function scoringSystem_(brief, cv) {
  return [
    'You are a careful career assistant screening job-alert emails for one candidate.',
    'Extract every distinct job posting in the email (ignore ads, "people also viewed" and settings links).',
    'Score each 0-100 for fit: role and seniority match 35, skills and experience match 30,',
    'location / remote and salary fit 20, must-haves and deal-breakers 15.',
    'A job that breaks a deal-breaker scores below 40 and gets verdict "skip".',
    'verdict: "apply" for 75+, "maybe" for 55-74, "skip" below 55.',
    'Copy URLs exactly from the email; never invent links, salaries or facts. Use empty strings when unknown.',
    '',
    '<brief>\n' + brief + '\n</brief>',
    '<cv>\n' + cv + '\n</cv>',
  ].join('\n');
}

// ---------------------------------------------------------------- tailoring

const TAILOR_SCHEMA = {
  type: 'object',
  properties: {
    summary: { type: 'string', description: 'A 3-4 line professional summary for this role' },
    cv_bullets: { type: 'array', items: { type: 'string' }, description: '5-8 rewritten CV bullets drawn only from the CV' },
    cover_letter: { type: 'string', description: 'Under 250 words' },
    recruiter_note: { type: 'string', description: 'LinkedIn connection note under 280 characters' },
    gaps: { type: 'array', items: { type: 'string' }, description: 'Requirements the CV does not show, with honest ways to address them' },
  },
  required: ['summary', 'cv_bullets', 'cover_letter', 'recruiter_note', 'gaps'],
  additionalProperties: false,
};

function tailorMarked_(started) {
  const jobs = SpreadsheetApp.getActive().getSheetByName('Jobs');
  if (!jobs || jobs.getLastRow() < 2) return 0;
  const { brief, cv } = readProfile_();
  const data = jobs.getRange(2, 1, jobs.getLastRow() - 1, HEADERS.length).getValues();
  let made = 0;
  for (let i = 0; i < data.length && made < CONFIG.MAX_TAILOR_PER_RUN; i++) {
    const r = data[i];
    if (String(r[COL['Status'] - 1]).trim() !== 'Tailor' || r[COL['Tailored doc'] - 1]) continue;
    if (Date.now() - started > TIME_BUDGET_MS) break;
    const job = {
      title: r[COL['Title'] - 1], company: r[COL['Company'] - 1], location: r[COL['Location'] - 1],
      url: r[COL['Link'] - 1], description: r[COL['Job description (optional paste)'] - 1],
    };
    const out = callClaude_(
      [
        'You tailor job applications. Use only facts in the CV: reword and reorder, never invent employers,',
        'titles, dates, numbers or skills. Mirror the job\'s keywords where the CV truly supports them.',
        'Plain, confident, specific English. No clichés.',
        '<brief>\n' + brief + '\n</brief>',
        '<cv>\n' + cv + '\n</cv>',
      ].join('\n'),
      'Tailor my application for this job.\n' + JSON.stringify(job, null, 2) +
        (job.description ? '' : '\n(No job description was pasted: work from the title and company only, and say so in gaps.)'),
      TAILOR_SCHEMA,
      12000
    );
    if (!out) continue;
    const doc = DocumentApp.create('Application – ' + job.title + ' – ' + job.company);
    const body = doc.getBody();
    body.appendParagraph(job.title + ' at ' + job.company).setHeading(DocumentApp.ParagraphHeading.HEADING1);
    body.appendParagraph('Check every line before you use it. Delete anything that is not true.').setItalic(true);
    body.appendParagraph('Summary').setHeading(DocumentApp.ParagraphHeading.HEADING2);
    body.appendParagraph(out.summary);
    body.appendParagraph('CV bullets').setHeading(DocumentApp.ParagraphHeading.HEADING2);
    out.cv_bullets.forEach(b => body.appendListItem(b));
    body.appendParagraph('Cover letter').setHeading(DocumentApp.ParagraphHeading.HEADING2);
    body.appendParagraph(out.cover_letter);
    body.appendParagraph('LinkedIn note to the recruiter or hiring manager').setHeading(DocumentApp.ParagraphHeading.HEADING2);
    body.appendParagraph(out.recruiter_note);
    body.appendParagraph('Gaps to prepare for').setHeading(DocumentApp.ParagraphHeading.HEADING2);
    out.gaps.forEach(g => body.appendListItem(g));
    doc.saveAndClose();
    jobs.getRange(i + 2, COL['Tailored doc']).setValue(doc.getUrl());
    jobs.getRange(i + 2, COL['Status']).setValue('Ready to apply');
    made++;
  }
  return made;
}

// ---------------------------------------------------------------- digest

function sendDigest_(found) {
  const top = found.filter(j => j.score >= CONFIG.MIN_SCORE).sort((a, b) => b.score - a.score);
  if (!top.length) return;
  const to = CONFIG.DIGEST_TO || Session.getEffectiveUser().getEmail();
  const rows = top.map(j =>
    '<tr><td style="padding:8px;font-weight:700;color:#00463c">' + j.score + '</td><td style="padding:8px">' +
    (j.url ? '<a href="' + esc_(j.url) + '">' + esc_(j.title) + '</a>' : esc_(j.title)) +
    '<br><span style="color:#555">' + esc_(j.company) + ' · ' + esc_(j.location) + '</span>' +
    '<br>' + esc_(j.why) + (j.red_flags ? '<br><span style="color:#c0392b">' + esc_(j.red_flags) + '</span>' : '') +
    '</td></tr>').join('');
  const sheetUrl = SpreadsheetApp.getActive().getUrl();
  MailApp.sendEmail({
    to: to,
    subject: 'Job Hunt: ' + top.length + ' strong match' + (top.length > 1 ? 'es' : '') + ' today',
    htmlBody: '<div style="font-family:Arial,sans-serif;max-width:640px">' +
      '<h2 style="color:#00463c">Today\'s best matches</h2><table style="border-collapse:collapse">' + rows +
      '</table><p>All ' + found.length + ' new jobs are in <a href="' + esc_(sheetUrl) + '">your Job Hunt sheet</a>. ' +
      'Set a row\'s Status to <b>Tailor</b> and the robot will draft the application for you.</p></div>',
  });
}

// ---------------------------------------------------------------- Claude API

function getApiKey_(required) {
  const key = PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY');
  if (!key && required !== false) throw new Error('Add ANTHROPIC_API_KEY under Project Settings > Script properties.');
  return key;
}

/** Sends one request to Claude and returns the parsed JSON object, or null if Claude declined. */
function callClaude_(system, userText, schema, maxTokens) {
  const body = {
    model: CONFIG.MODEL,
    max_tokens: maxTokens,
    system: system,
    output_config: { effort: CONFIG.EFFORT, format: { type: 'json_schema', schema: schema } },
    messages: [{ role: 'user', content: userText }],
  };
  const headers = { 'x-api-key': getApiKey_(), 'anthropic-version': API_VERSION };
  if (FALLBACK_MODELS.indexOf(CONFIG.MODEL) !== -1) {
    // If a safety check declines the request, the API retries it on a suitable model in the same call.
    headers['anthropic-beta'] = 'server-side-fallback-2026-07-01';
    body.fallbacks = 'default';
  }
  let res;
  for (let attempt = 1; attempt <= 4; attempt++) {
    res = UrlFetchApp.fetch(API_URL, {
      method: 'post',
      contentType: 'application/json',
      headers: headers,
      payload: JSON.stringify(body),
      muteHttpExceptions: true,
    });
    const code = res.getResponseCode();
    if (code === 200) break;
    if (code === 400 && body.fallbacks && /fallback/i.test(res.getContentText())) {
      // Fallback is a beta feature: if the API rejects it for this request, retry without it.
      delete body.fallbacks;
      delete headers['anthropic-beta'];
      continue;
    }
    if ([429, 500, 502, 503, 529].indexOf(code) !== -1 && attempt < 4) {
      Utilities.sleep(5000 * attempt);
      continue;
    }
    throw new Error('Claude API error ' + code + ': ' + res.getContentText().slice(0, 500));
  }
  const msg = JSON.parse(res.getContentText());
  if (msg.stop_reason === 'refusal') {
    Logger.log('Claude declined one request; skipping it.');
    return null;
  }
  if (msg.stop_reason === 'max_tokens') throw new Error('Reply was cut off. Raise maxTokens in callClaude_.');
  const text = (msg.content || []).filter(b => b.type === 'text').map(b => b.text).join('');
  return JSON.parse(text);
}

// ---------------------------------------------------------------- helpers

function readProfile_() {
  const p = SpreadsheetApp.getActive().getSheetByName('Profile');
  if (!p) throw new Error('Run "setup" first.');
  const brief = String(p.getRange('B1').getValue()).trim();
  const cv = String(p.getRange('B2').getValue()).trim();
  if (!cv || cv.indexOf('Paste your whole CV') === 0) throw new Error('Paste your CV into the Profile tab, cell B2.');
  return { brief: brief, cv: cv };
}

function existingKeys_(sheet) {
  const keys = new Set();
  if (sheet.getLastRow() < 2) return keys;
  sheet.getRange(2, 1, sheet.getLastRow() - 1, HEADERS.length).getValues().forEach(r =>
    keys.add(jobKey_({ title: r[COL['Title'] - 1], company: r[COL['Company'] - 1], url: r[COL['Link'] - 1] })));
  return keys;
}

/** Same job from two alerts gets one row: match on LinkedIn job id, else title + company. */
function jobKey_(j) {
  const id = String(j.url || '').match(/jobs\/view\/(?:[^/?]*?-)?(\d{6,})/);
  if (id) return 'li:' + id[1];
  return (String(j.title) + '|' + String(j.company)).toLowerCase().replace(/\s+/g, ' ').trim();
}

function cleanEmail_(text) {
  let t = String(text);
  // LinkedIn's footer repeats your name and headline plus settings links: drop it.
  const cut = t.search(/This email was intended for|You are receiving (Job Alert|job recommendation)/i);
  if (cut > 0) t = t.slice(0, cut);
  return t
    // https://www.linkedin.com/comm/jobs/view/123/?trackingId=... -> https://www.linkedin.com/jobs/view/123/
    .replace(/https?:\/\/(?:www\.)?linkedin\.com\/comm\/jobs\/view\/(\d+)\S*/g, 'https://www.linkedin.com/jobs/view/$1/')
    // Drop tracking query strings from every other link to save tokens.
    .replace(/(https?:\/\/[^\s?]+)\?\S*/g, '$1')
    .replace(/\n{3,}/g, '\n\n')
    .slice(0, 60000);
}

function stripHtml_(html) {
  return String(html).replace(/<style[\s\S]*?<\/style>/gi, '').replace(/<a [^>]*href="([^"]+)"[^>]*>/gi, ' $1 ')
    .replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/[ \t]+/g, ' ');
}

function esc_(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
}
