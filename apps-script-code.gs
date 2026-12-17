/**
 * BRYC Senior Portal -- backend for bryc-senior-portal.html and bryc-admin.html.
 *
 * IMPORTANT: deploy this as a STANDALONE Apps Script project, NOT bound to the
 * tracker spreadsheet. The tracker already has its own bound script (the
 * "Request Router" menu and the _RoutingLog tab); pasting this into that
 * project would collide with it. This script reaches the tracker with
 * SpreadsheetApp.openById(TRACKER_SHEET_ID) instead, so the two never touch.
 *
 * Setup:
 * 1. script.google.com > New project. Paste this file in. Name it
 *    "BRYC Senior Portal Backend".
 * 2. Deploy > New deployment > Web app.
 *      - Execute as: Me
 *      - Who has access: Anyone
 * 3. Paste the Web App URL into APPS_SCRIPT_URL in BOTH bryc-senior-portal.html
 *    and bryc-admin.html, and set PORTAL_URL below.
 * 4. Run diagnoseColumns() once from the editor and read the Execution log --
 *    it confirms every response column was found. Then run diagnoseAttendance().
 *
 * The first run will ask for authorization (it reads two spreadsheets, sends
 * mail, and calls Google's userinfo endpoint to check who an admin is).
 * ---------------------------------------------------------------------------
 * WHERE THE DATA LIVES
 *   Tracker  "PY27_BRYC Senior Request Form Tracker" (TRACKER_SHEET_ID)
 *     "Form Responses"      -- raw Google Form submissions, one row per request
 *     "Fee Payment Balance" -- one row per fellow: Starting Balance, Additional
 *                              Funds, Total, Current Balance, then repeating
 *                              [Type of Fee | Amount | Date Paid] triplets
 *   Attendance "PY27 Fall Fellow Attendance" (ATTENDANCE_SHEET_ID), tab
 *     "Grade 12" -- weekly P / A / HP marks and a Total % column
 *
 * COLUMNS ARE RESOLVED BY HEADER TEXT, never by position. The response layout
 * has already changed once between program years; RESPONSE_FIELDS below claims
 * headers in form order, so repeated headers ("Certification", "What is your
 * Username and Password?") still land on the right keys, and re-ordering or
 * inserting a question does not silently shift everybody's data.
 *
 * TRACKING COLUMNS appended after the form's own columns, created automatically
 * by bryc-admin.html: Fulfilled | Notes | Stage | Message to Student.
 *   "Notes" is internal and is NEVER sent to a student.
 *   "Message to Student" is written expressly to be read by them.
 * ---------------------------------------------------------------------------
 */

const TRACKER_SHEET_ID = '1J56K1q9DrIUC4YiLx_5R9vC3e2uq2KExcl6t1-0VhKw';
const RESPONSE_SHEET = 'Form Responses';
const FEE_BALANCE_SHEET = 'Fee Payment Balance';

// Where student emails send people to check their status. Blank omits the link.
//
// Deliberately the GitHub Pages address rather than thebryc.org/request: that
// short link is served as a 301 (permanent) redirect, so any browser that hit
// it while it pointed at the Class of 2026 form has that destination cached and
// will keep going there, ignoring the server. Linking the real address means
// nobody's cache can send them to the wrong year's form.
const PORTAL_URL = 'https://thebryc.github.io/senior-requests/';

// Display name students see in the "From" line. Mail still sends from whoever
// owns this script; this only changes the name shown next to the address.
const SENDER_NAME = 'Ms. Jakia';

// Who may trigger a student email. Any verified BRYC Google account qualifies,
// which matches what the dashboard already allows: the Staff tab opens for any
// @thebryc.org sign-in, so a stricter list here only meant shared accounts like
// college@thebryc.org could read every student's data but never send anything.
//
// The check is on the domain AFTER the @, never a plain "ends with", so an
// address like someone@notthebryc.org cannot slip through.
const ADMIN_EMAIL_DOMAIN = 'thebryc.org';

// $150 for the ACADEMIC YEAR, the same for every fellow -- not per semester,
// and no spring reset.
//
// This deliberately OVERRIDES the Fee Payment Balance tab, whose Starting
// Balance column still reads $100 from last year. Because that tab's
// "Current Balance" formula is derived from the stale $100, honouring it would
// show every fellow $50 short -- so the balance here is computed as
// DEFAULT_STARTING_FUNDS + Additional Funds - payments instead. Once the sheet's
// Starting Balance column is updated to 150, the two agree and this override
// stops mattering.
const DEFAULT_STARTING_FUNDS = 150;

// Values for the "Stage" tracking column, in order.
// Two more values end a request WITHOUT completing it. "Unable to fulfill" is
// shown to the student with the counselor's reason; "Removed" hides the request
// everywhere (queue, student portal) and never emails anybody.
const STAGE_DECLINED = 'Unable to fulfill';
const STAGE_REMOVED = 'Removed';
// The fellow asked for the application fee to be paid, but the counselor has
// them complete a NACAC fee waiver instead. Closed out like "Unable to fulfill"
// (nothing is paid), but worded as a next step rather than a refusal.
const STAGE_NACAC = 'NACAC fee waiver';
const PORTAL_STAGES = ['Received', 'In progress', 'Complete', STAGE_DECLINED, STAGE_NACAC, STAGE_REMOVED];

// "In review" and "Approved" used to be separate steps. Rows saved before they
// were merged still carry the old words, so they are read as "In progress".
function normalizeStage_(stage) {
  const s = String(stage || '').trim();
  return (s === 'In review' || s === 'Approved') ? 'In progress' : s;
}

const STAGE_COLUMNS = ['Fulfilled', 'Notes', 'Stage', 'Message to Student'];

/* ---- Live attendance (separate spreadsheet, updated weekly) ----
 * "PY27 Fall Fellow Attendance". Layout confirmed 2026-08-19:
 *   header row 5, data from row 6
 *   B "First Name", C "Last Name", F "Grade"
 *   G "Startup Aug 10", then H..X = "Week 1" .. "Week 17"
 *   Y "Total %"  <- the percentage the portal shows seniors
 * Marks are P (present), A (absent), HP (half present).
 * Columns are located BY HEADER TEXT, so adding weeks won't break the lookup.
 * NOTE: this is the FALL sheet -- spring will need a new id/tab. */
const ATTENDANCE_SHEET_ID = '13j0yKuyPdOx_zdQgzyegD0yiAiuu3BQEVtKEWlJ20yU';
const ATTENDANCE_TAB = 'Grade 12';       // seniors; other grades have their own tabs
// The header row is DETECTED, not assumed -- this is only how far down to look
// for it. The layout has already shifted once (row 5 -> row 6 in Fall 2026).
const ATTENDANCE_HEADER_SCAN_ROWS = 15;
const ATTENDANCE_MIN_PERCENT = 80;       // BRYC's 80% requirement
// The student portal caches the attendance index this long. It is deliberately
// NOT tiny: rebuilding it opens an external 477-row workbook, and doing that on
// every sign-in pushed the portal request past its execution limit, which the
// browser sees as "we couldn't reach the BRYC server". Counselors who need
// live figures use the dashboard, which never caches and has a Refresh button.
const ATTENDANCE_CACHE_SECONDS = 900;

/* ---- Sign-in security ---- */
const PIN_TTL_SECONDS = 600;             // one-time PIN lifetime: 10 minutes
const SESSION_TTL_SECONDS = 1800;        // signed-in session: 30 minutes
const MAX_PIN_ATTEMPTS = 5;              // wrong PINs before lockout
const LOCKOUT_SECONDS = 900;             // lockout length: 15 minutes
const MAX_PIN_REQUESTS_PER_HOUR = 5;     // anti inbox-spam throttle

/* ---------------------------------------------------------------------------
 * RESPONSE_FIELDS -- the whole column map, in the order the questions appear.
 *
 * `m` matches a header that CONTAINS the string; `eq` matches exactly. Each
 * entry claims the leftmost header not already claimed, so the duplicated
 * headers resolve in form order.
 *
 * `safe: true` means the value may be shown back to the senior in the portal.
 * Anything without it is withheld -- deliberately an allowlist, so a question
 * added to the form stays hidden until somebody marks it safe here. Every
 * credential field and the date of birth are withheld on purpose.
 * ------------------------------------------------------------------------ */
const RESPONSE_FIELDS = [
  { k: 'name',            m: 'first and last name' },
  { k: 'email',           m: 'professional (non-school) email' },
  { k: 'counselor',       m: 'who is your counselor',                     safe: true, label: 'Counselor/Advisor' },
  { k: 'role',            m: 'choose which one best applies to you' },
  { k: 'fellowSupport',   m: 'which type of support are you requesting? (bryc fellows' },
  { k: 'adviseeSupport',  m: 'which type of support are you requesting? (bryc advisees' },
  { k: 'capWho',          m: 'choose which one best applies to you',      safe: true, label: 'College Aid Pro: requested by' },
  { k: 'guardianName',    m: 'guardian first and last name',              safe: true, label: 'Guardian name' },
  { k: 'capHighSchool',   m: 'student high school',                       safe: true, label: 'High school' },
  { k: 'capCounselor',    m: "school counselor's full name",              safe: true, label: 'School counselor' },
  { k: 'cert1',           eq: 'certification',                            safe: true, label: 'Certification' },
  { k: 'cert2',           eq: 'certification',                            safe: true, label: 'Certification' },
  { k: 'writingProject',  m: 'which writing project',                     safe: true, label: 'Writing project' },
  { k: 'writingDetail',   m: 'detail as possible about the writing',      safe: true, label: 'About the writing' },
  { k: 'writingStage',    m: 'where are you in your writing process',     safe: true, label: 'Writing stage' },
  { k: 'writingSupport',  m: 'what type of support do you need right now', safe: true, label: 'Support needed' },
  { k: 'writingDocLink',  m: 'link to your writing document',             safe: true, label: 'Writing document' },
  { k: 'writingExtra',    m: 'additional information that will help your writing coach', safe: true, label: 'Additional info' },
  { k: 'partnerApplied',  m: 'have you completed an application to a bryc partner school', safe: true, label: 'Applied to a partner school?' },
  { k: 'partnerSchool',   m: 'which bryc partner school have you applied to', safe: true, label: 'Partner school' },
  { k: 'partnerCreds',    eq: 'username and password' },                  // withheld
  { k: 'dob',             m: 'what is your date of birth' },              // withheld
  { k: 'highSchool',      m: 'which high school do you attend',           safe: true, label: 'High school' },
  { k: 'waiverAck',       m: 'fee waiver process for partner schools',    safe: true, label: 'Fee waiver process' },
  { k: 'feeType',         m: 'which type of fee are you requesting your senior funds for', safe: true, label: 'Fee type' },
  { k: 'feeOther',        m: 'explain what you are requesting your senior funds for', safe: true, label: 'What it is for' },
  { k: 'college',         eq: 'college',                                  safe: true, label: 'College' },
  { k: 'loginPageUrl',    m: 'login page: copy and paste the url' },      // withheld
  { k: 'appFeeCreds',     m: 'what is your username and password' },      // withheld
  { k: 'appFeeAmount',    m: 'how much is the application fee',           safe: true, label: 'Application fee' },
  { k: 'appFeeDeadline',  m: 'when is the deadline for the fee to be paid', safe: true, label: 'Fee deadline' },
  { k: 'actTestDate',     m: 'date of the test you are requesting to take', safe: true, label: 'ACT test date' },
  { k: 'actTestLocation', m: 'where would you like to take the act',      safe: true, label: 'ACT test location' },
  { k: 'actScoreFour',    m: 'which four colleges do you want your score sent to', safe: true, label: 'Colleges for scores' },
  { k: 'actCreds1',       m: 'what is your act username and password' },  // withheld
  { k: 'actTestsToSend',  m: 'which test(s) do you want to send scores from', safe: true, label: 'Tests to send' },
  { k: 'actScoreColleges', m: 'which college(s) do you want your score sent to', safe: true, label: 'Colleges for score report' },
  { k: 'actCreds2',       m: 'what is your act username and password' },  // withheld
  { k: 'depositType',     m: 'which type of deposit do you want paid',    safe: true, label: 'Deposit type' },
  { k: 'depositAmount',   m: 'how much is the deposit',                   safe: true, label: 'Deposit amount' },
  { k: 'depositDueDate',  m: 'what is the due date',                      safe: true, label: 'Deposit due' },
  { k: 'depositSite',     m: 'what is the login website' },               // withheld
  { k: 'depositCreds',    m: 'what is your username and password' },      // withheld
  { k: 'masteryActRetake', m: 'i plan to take at least one more act test', safe: true, label: 'Plans to retake the ACT' },
  { k: 'masteryRequest',  m: 'requesting a login for masteryprep',        safe: true, label: 'MasteryPrep login requested' },
  { k: 'uworldActRetake', m: 'i plan to take at least one more act test', safe: true, label: 'Plans to retake the ACT' },
  { k: 'uworldRequest',   m: 'requesting access to a uworld account',     safe: true, label: 'UWorld account requested' }
];

// Exact option strings the form writes, used for routing. If the form's
// wording changes these must change with it.
const ROLE_FELLOW = 'I am a Fellow at a BRYC campus';
const ROLE_ADVISEE = 'I am an Advisee';
const TYPE_SENIOR_FUNDS = 'I am requesting to use my senior funds';
const TYPE_WRITING = 'I am requesting writing coach support';
const TYPE_CAP = 'I am requesting College Aid Pro access';
const TYPE_UWORLD = 'I am requesting a UWorld account';
const TYPE_MASTERYPREP = 'I am requesting a MasteryPrep login for ACT support';
const TYPE_PARTNER_WAIVER = 'I am requesting a college application fee waiver for a BRYC partner school';

/* ---------------------------------------------------------------------------
 * Column resolution
 * ------------------------------------------------------------------------ */

function tracker_() {
  return SpreadsheetApp.openById(TRACKER_SHEET_ID);
}

function normHeader_(h) {
  return String(h == null ? '' : h).replace(/\s+/g, ' ').trim().toLowerCase();
}

/**
 * headers -> { key: columnIndex }. Claims left to right in RESPONSE_FIELDS
 * order so repeated headers map to successive keys. Missing keys are simply
 * absent, which every caller tolerates.
 */
function resolveColumns_(headers) {
  const norm = headers.map(normHeader_);
  const taken = {};
  const map = {};
  RESPONSE_FIELDS.forEach(function (f) {
    for (let i = 0; i < norm.length; i++) {
      if (taken[i] || !norm[i]) continue;
      const hit = f.eq ? (norm[i] === f.eq) : (norm[i].indexOf(f.m) > -1);
      if (!hit) continue;
      taken[i] = true;
      map[f.k] = i;
      return;
    }
  });
  // The tracking columns the admin dashboard appends.
  STAGE_COLUMNS.forEach(function (name) {
    const i = norm.indexOf(name.toLowerCase());
    if (i > -1) map['_' + name.replace(/\s+/g, '')] = i;
  });
  return map;
}

function cell_(row, map, key) {
  const i = map[key];
  if (i === undefined || i === null) return '';
  const v = row[i];
  return v === null || v === undefined ? '' : v;
}

function str_(row, map, key) {
  return String(cell_(row, map, key)).trim();
}

/** Which support type this row represents, whichever branch it came down. */
function requestTypeOf_(row, map) {
  const role = str_(row, map, 'role');
  const t = role === ROLE_ADVISEE ? str_(row, map, 'adviseeSupport') : str_(row, map, 'fellowSupport');
  const type = t || str_(row, map, 'fellowSupport') || str_(row, map, 'adviseeSupport');
  // The form files a partner-school fee waiver under "use my senior funds" (the
  // separate waiver option is never picked), so tell them apart by the answer to
  // "Have you completed an application to a BRYC partner school?".
  if (type === TYPE_SENIOR_FUNDS && isPartnerWaiverAnswer_(row, map)) return TYPE_PARTNER_WAIVER;
  return type;
}

function isPartnerWaiverAnswer_(row, map) {
  if (/^yes\b/i.test(str_(row, map, 'partnerApplied'))) return true;
  return str_(row, map, 'partnerSchool') !== '' && str_(row, map, 'feeType') === '';
}

/** True when BRYC actually pays money for this request. */
function isPaymentRequest_(row, map) {
  if (requestTypeOf_(row, map) !== TYPE_SENIOR_FUNDS) return false;
  return str_(row, map, 'feeType') !== '';
}

/**
 * Run from the editor after deploying. Confirms every response column was
 * located, without printing anybody's data.
 */
function diagnoseColumns() {
  const sheet = tracker_().getSheetByName(RESPONSE_SHEET);
  if (!sheet) { console.log('FAILED: no tab named "' + RESPONSE_SHEET + '".'); return; }
  const headers = sheet.getDataRange().getValues()[0] || [];
  const map = resolveColumns_(headers);
  const missing = RESPONSE_FIELDS.filter(function (f) { return map[f.k] === undefined; }).map(function (f) { return f.k; });
  console.log('Header columns found: ' + headers.filter(String).length);
  console.log('Mapped ' + (RESPONSE_FIELDS.length - missing.length) + ' of ' + RESPONSE_FIELDS.length + ' fields.');
  if (missing.length) {
    console.log('NOT FOUND (check the question wording in the form): ' + missing.join(', '));
  } else {
    console.log('All response fields resolved.');
  }
  STAGE_COLUMNS.forEach(function (n) {
    console.log('Tracking column "' + n + '": ' + (map['_' + n.replace(/\s+/g, '')] !== undefined ? 'present' : 'not created yet (open bryc-admin.html once)'));
  });
}

/* ---------------------------------------------------------------------------
 * FEE PAYMENT BALANCE
 * ---------------------------------------------------------------------------
 * One row per fellow. Fixed columns then repeating [Type of Fee | Amount |
 * Date Paid] triplets running rightwards. "Current Balance" is BRYC's own
 * formula -- this script reads it and never writes to it.
 * ------------------------------------------------------------------------ */

function feeBalanceLayout_(headers) {
  const norm = headers.map(normHeader_);
  const layout = {
    name: norm.indexOf('fellow name'),
    email: norm.indexOf('email'),
    starting: norm.indexOf('starting balance'),
    additional: norm.indexOf('additional funds'),
    total: norm.indexOf('total'),
    current: norm.indexOf('current balance'),
    triplets: []
  };
  // Every "Type of Fee" starts a triplet; Amount and Date Paid follow it.
  for (let i = 0; i < norm.length; i++) {
    if (norm[i] !== 'type of fee') continue;
    layout.triplets.push({
      type: i,
      amount: (norm[i + 1] === 'amount') ? i + 1 : -1,
      date: (norm[i + 2] === 'date paid') ? i + 2 : -1
    });
  }
  return layout;
}

function moneyNumber_(v) {
  if (v === '' || v === null || v === undefined) return null;
  if (typeof v === 'number') return v;
  const n = parseFloat(String(v).replace(/[^0-9.\-]/g, ''));
  return isNaN(n) ? null : n;
}

/** Reads one fellow's funds row into the shape the portal renders. */
const FUNDS_STATUS_SHEET = 'Funds Status';

/**
 * True when counselors have put this senior's funds "On hold". The tab is
 * written by the staff dashboard: Fellow Name | Email | Status | Internal note |
 * Updated. ONLY this yes/no ever leaves the server -- the internal note is for
 * counselors, is never sent to a student, and nothing here says how a hold
 * might be lifted. A missing tab just means nobody is on hold.
 */
function fundsHoldFor_(email, displayName) {
  try {
    const sheet = tracker_().getSheetByName(FUNDS_STATUS_SHEET);
    if (!sheet) return false;
    const rows = sheet.getDataRange().getValues();
    if (rows.length < 2) return false;
    const head = rows[0].map(function (h) { return String(h || '').trim().toLowerCase(); });
    const iName = head.indexOf('fellow name'), iMail = head.indexOf('email'), iStatus = head.indexOf('status');
    if (iStatus === -1) return false;

    const wantEmail = normalizeEmail_(email);
    const wantName = nameKey_(displayName);
    for (let i = 1; i < rows.length; i++) {
      const rowMail = iMail > -1 ? normalizeEmail_(rows[i][iMail]) : '';
      const rowName = iName > -1 ? nameKey_(rows[i][iName]) : '';
      // An email on the row is authoritative; a row with none (a roster senior
      // who hasn't submitted anything) is matched by name instead.
      const same = (rowMail && wantEmail) ? rowMail === wantEmail
                                          : (rowName && wantName && rowName === wantName);
      if (same) return String(rows[i][iStatus] || '').trim().toLowerCase() === 'on hold';
    }
    return false;
  } catch (err) {
    console.error('Funds hold lookup failed: ' + err);
    return false;
  }
}

/**
 * Extra senior funds BRYC has granted a fellow on top of the usual $150 (30% of
 * what their family paid BRYC). Kept on its own name-keyed tab rather than typed
 * into Fee Payment Balance, whose rows shift whenever the roster changes.
 *   Fellow Name | Email | Additional Funds | Status | Updated | Note
 * "Applied" amounts count toward the balance; "On hold" amounts are only reported
 * as a held total, with nothing said about how they might be released. The note
 * is internal and never leaves the server.
 */
const ADDITIONAL_FUNDS_SHEET = 'Additional Funds';

function additionalGrantsFor_(email, displayName) {
  const out = { applied: 0, held: 0 };
  try {
    const sheet = tracker_().getSheetByName(ADDITIONAL_FUNDS_SHEET);
    if (!sheet) return out;
    const rows = sheet.getDataRange().getValues();
    if (rows.length < 2) return out;
    const head = rows[0].map(function (h) { return String(h || '').trim().toLowerCase(); });
    const iName = head.indexOf('fellow name'), iMail = head.indexOf('email'),
          iAmt = head.indexOf('additional funds'), iStatus = head.indexOf('status');
    if (iAmt === -1 || iStatus === -1) return out;

    const wantEmail = normalizeEmail_(email);
    const wantName = nameKey_(displayName);
    for (let i = 1; i < rows.length; i++) {
      const rowMail = iMail > -1 ? normalizeEmail_(rows[i][iMail]) : '';
      const rowName = iName > -1 ? nameKey_(rows[i][iName]) : '';
      const same = (rowMail && wantEmail) ? rowMail === wantEmail
                                          : (rowName && wantName && rowName === wantName);
      if (!same) continue;
      const amt = moneyNumber_(rows[i][iAmt]) || 0;
      const status = String(rows[i][iStatus] || '').trim().toLowerCase();
      if (status === 'applied') out.applied += amt;
      else if (status === 'on hold') out.held += amt;
    }
  } catch (err) {
    console.error('Additional funds lookup failed: ' + err);
  }
  return out;
}

function fundsFor_(email, displayName) {
  const sheet = tracker_().getSheetByName(FEE_BALANCE_SHEET);
  if (!sheet) return null;

  const rows = sheet.getDataRange().getValues();
  if (rows.length < 2) return null;
  const layout = feeBalanceLayout_(rows[0]);
  if (layout.name === -1) return null;

  const wantEmail = normalizeEmail_(email);
  const wantName = nameKey_(displayName);

  let match = null;
  if (layout.email > -1 && wantEmail) {
    for (let i = 1; i < rows.length; i++) {
      if (normalizeEmail_(rows[i][layout.email]) === wantEmail) { match = rows[i]; break; }
    }
  }
  if (!match && wantName) {
    for (let i = 1; i < rows.length; i++) {
      if (nameKey_(rows[i][layout.name]) === wantName) { match = rows[i]; break; }
    }
  }
  if (!match) return null;

  // Everyone gets the same annual amount; only Additional Funds varies.
  const grants = additionalGrantsFor_(email, displayName);
  const additional = (layout.additional > -1 ? (moneyNumber_(match[layout.additional]) || 0) : 0) + grants.applied;
  const startingFunds = DEFAULT_STARTING_FUNDS + additional;

  const spending = [];
  let totalSpent = 0;
  layout.triplets.forEach(function (t) {
    const type = String(match[t.type] || '').trim();
    const amt = t.amount > -1 ? moneyNumber_(match[t.amount]) : null;
    if (!type && amt === null) return;
    if (amt !== null) totalSpent += amt;
    const rawDate = t.date > -1 ? match[t.date] : '';
    spending.push({
      description: type || 'Senior funds payment',
      amount: amt === null ? 0 : amt,
      date: rawDate instanceof Date
        ? Utilities.formatDate(rawDate, Session.getScriptTimeZone(), 'MMM d, yyyy')
        : String(rawDate || '')
    });
  });

  // Computed here rather than read from the sheet's Current Balance, which is
  // still derived from the stale $100 starting figure (see DEFAULT_STARTING_FUNDS).
  const remaining = startingFunds - totalSpent;

  return {
    startingFunds: startingFunds,
    totalSpent: totalSpent,
    remainingFunds: remaining,
    additionalFunds: additional,
    additionalOnHold: grants.held,
    spending: spending
  };
}

/* ---------------------------------------------------------------------------
 * PORTAL DATA
 * ------------------------------------------------------------------------ */

/** True if this email appears on any submitted request. */
function portalEmailIsKnown_(email) {
  const sheet = tracker_().getSheetByName(RESPONSE_SHEET);
  if (!sheet) return false;
  const rows = sheet.getDataRange().getValues();
  if (!rows.length) return false;
  const map = resolveColumns_(rows[0]);
  if (map.email === undefined) return false;
  for (let i = 1; i < rows.length; i++) {
    if (normalizeEmail_(rows[i][map.email]) === email) return true;
  }
  return false;
}

function buildPortalData_(email) {
  const tz = Session.getScriptTimeZone();
  const sheet = tracker_().getSheetByName(RESPONSE_SHEET);

  const requests = [];
  const roles = {};
  let displayName = '';

  if (sheet) {
    const rows = sheet.getDataRange().getValues();
    const map = rows.length ? resolveColumns_(rows[0]) : {};

    for (let i = 1; i < rows.length; i++) {
      const row = rows[i];
      if (map.email === undefined || normalizeEmail_(row[map.email]) !== email) continue;

      // A removed request is gone as far as the student is concerned.
      if (String(cell_(row, map, '_Stage') || '').trim() === STAGE_REMOVED) continue;

      if (!displayName) displayName = str_(row, map, 'name');
      const role = str_(row, map, 'role');
      if (role) roles[role] = true;

      const type = requestTypeOf_(row, map);

      // Only fields explicitly marked safe are ever sent to the browser.
      const details = [];
      RESPONSE_FIELDS.forEach(function (f) {
        if (!f.safe) return;
        const raw = f.k === 'counselor' ? effectiveCounselorLabel_(row, map) : cell_(row, map, f.k);
        if (raw === '' ) return;
        details.push({
          label: f.label || f.k,
          value: raw instanceof Date ? Utilities.formatDate(raw, tz, 'MMM d, yyyy') : String(raw)
        });
      });

      const fulfilled = String(cell_(row, map, '_Fulfilled') || '').toUpperCase() === 'TRUE';
      const rawStage = String(cell_(row, map, '_Stage') || '').trim();
      const normStage = normalizeStage_(rawStage);
      const stage = PORTAL_STAGES.indexOf(normStage) > -1 ? normStage : (fulfilled ? 'Complete' : 'Received');

      const ts = row[0];
      requests.push({
        submitted: ts instanceof Date ? Utilities.formatDate(ts, tz, 'MMM d, yyyy') : String(ts || ''),
        submittedLong: ts instanceof Date ? Utilities.formatDate(ts, tz, "MMM d, yyyy 'at' h:mm a") : String(ts || ''),
        sortKey: ts instanceof Date ? ts.getTime() : 0,
        type: type || 'BRYC support request',
        friendlyType: friendlyType_(type),
        role: role,
        fulfilled: fulfilled,
        stage: stage,
        // "Notes" is internal and is never included here.
        message: String(cell_(row, map, '_MessagetoStudent') || '').trim(),
        isPayment: isPaymentRequest_(row, map),
        details: details
      });
      // The NACAC steps and email template, so the student can see them in the
      // portal as well as in the email.
      if (stage === STAGE_NACAC && !fulfilled) requests[requests.length - 1].nacac = nacacPlan_(row, map);
    }
  }

  requests.sort(function (a, b) { return b.sortKey - a.sortKey; });
  requests.forEach(function (r) { delete r.sortKey; });

  // Advisees are not eligible for senior funds and are not on the Fellow
  // Attendance sheet, so they get neither panel. Anyone with even one Fellow
  // request counts as a Fellow.
  const isFellow = !!roles[ROLE_FELLOW];
  const isAdviseeOnly = !isFellow && !!roles[ROLE_ADVISEE];

  const funds = isAdviseeOnly ? null : fundsFor_(email, displayName);
  const attendance = isAdviseeOnly ? null : attendanceFor_(displayName);

  return {
    status: 'ok',
    name: displayName,
    firstName: (displayName || '').split(/\s+/)[0] || '',
    role: isAdviseeOnly ? 'advisee' : 'fellow',
    funds: funds,
    fundsOnHold: isAdviseeOnly ? false : fundsHoldFor_(email, displayName),
    attendance: attendance,
    requests: requests,
    comms: commsForStudent_(email)
  };
}

/**
 * The emails BRYC has sent this one student, newest first, for their portal.
 * Filtered server-side by address -- a student is never sent anybody else's
 * history. Only the date and what it was about go out; the "Sent By" column
 * stays internal, so staff addresses are not exposed to students.
 */
function commsForStudent_(email) {
  const want = normalizeEmail_(email);
  if (!want) return [];
  try {
    const sheet = tracker_().getSheetByName(COMMS_SHEET);
    if (!sheet) return [];               // nothing sent yet; tab not created
    const last = sheet.getLastRow();
    if (last < 2) return [];
    const rows = sheet.getRange(1, 1, last, COMMS_HEADERS.length).getValues();
    const head = rows[0].map(function (h) { return String(h || '').trim().toLowerCase(); });
    const iWhen = head.indexOf('when'), iMail = head.indexOf('email'),
          iKind = head.indexOf('notification'), iSubj = head.indexOf('subject');
    if (iMail === -1) return [];
    const tz = Session.getScriptTimeZone();
    const out = [];
    for (let i = 1; i < rows.length; i++) {
      if (normalizeEmail_(rows[i][iMail]) !== want) continue;
      const raw = iWhen > -1 ? rows[i][iWhen] : '';
      out.push({
        when: raw instanceof Date ? Utilities.formatDate(raw, tz, 'MMM d, yyyy') : String(raw || ''),
        whenLong: raw instanceof Date ? Utilities.formatDate(raw, tz, "MMM d, yyyy 'at' h:mm a") : String(raw || ''),
        kind: iKind > -1 ? String(rows[i][iKind] || '').trim() : '',
        subject: iSubj > -1 ? String(rows[i][iSubj] || '').trim() : ''
      });
    }
    return out.reverse();               // newest first
  } catch (err) {
    console.error('Could not read the comms log for the portal: ' + err);
    return [];                          // never let this break a sign-in
  }
}

/* ---------------------------------------------------------------------------
 * ROUTER
 * ------------------------------------------------------------------------ */

function doGet(e) {
  const callback = e.parameter.callback;
  const action = String(e.parameter.action || '').trim();
  let result;

  try {
    ensureSweepInstalled_();
    if (action === 'requestPin') {
      result = handleRequestPin(e.parameter.email);
    } else if (action === 'verifyPin') {
      result = handleVerifyPin(e.parameter.email, e.parameter.pin);
    } else if (action === 'portal') {
      result = handlePortal(e.parameter.token);
    } else if (action === 'signOut') {
      result = handleSignOut(e.parameter.token);
    } else if (action === 'notifyStudent') {
      result = handleNotifyStudent(e);
    } else {
      result = { status: 'error', message: 'Unknown action.' };
    }
  } catch (err) {
    // Never leak a stack trace or sheet internals to an unauthenticated caller.
    console.error('doGet failed (action=' + action + '): ' + err);
    result = { status: 'error', message: 'Something went wrong. Please try again.' };
  }

  const json = JSON.stringify(result);
  if (callback) {
    return ContentService.createTextOutput(callback + '(' + json + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

/**
 * POST endpoint, used only to send a student email WITH attachments (files are too big for a
 * GET). Same admin verification as the GET version. The body is JSON sent as text/plain so the
 * browser makes a simple cross-origin request.
 */
function doPost(e) {
  let result;
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (String(body.action || '') === 'notifyStudent') {
      result = handleNotifyStudent_({ adminToken: body.adminToken, row: body.row, kind: body.kind }, body.attachments);
    } else {
      result = { status: 'error', message: 'Unknown action.' };
    }
  } catch (err) {
    console.error('doPost failed: ' + err);
    result = { status: 'error', message: 'Something went wrong. Please try again.' };
  }
  return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
}

/* ===========================================================================
 * STUDENT NOTIFICATIONS (triggered by bryc-admin.html)
 * ---------------------------------------------------------------------------
 * The admin dashboard writes to the sheet with the Sheets API, which this
 * script never sees, so an onEdit trigger would not fire -- the dashboard
 * calls this endpoint after a successful save instead. Because the Web App is
 * public, the caller is verified here: their live Google OAuth token is checked
 * against Google's own userinfo endpoint and the resulting email must be in
 * a verified @thebryc.org account. The message body is composed from sheet
 * data, never from
 * anything the caller sends, so this cannot be used to mail arbitrary text.
 * ======================================================================== */

function friendlyType_(type) {
  const map = {};
  map[TYPE_SENIOR_FUNDS]    = 'senior funds request';
  map[TYPE_WRITING]         = 'writing coach request';
  map[TYPE_CAP]             = 'College Aid Pro request';
  map[TYPE_UWORLD]          = 'UWorld account request';
  map[TYPE_MASTERYPREP]     = 'MasteryPrep login request';
  map[TYPE_PARTNER_WAIVER]  = 'partner school fee waiver request';
  return map[String(type || '').trim()] || 'BRYC support request';
}
/** Is this token still valid with Google, regardless of who it belongs to? */
function googleTokenLive_(accessToken) {
  const token = String(accessToken || '').trim();
  if (!token) return false;
  try {
    return UrlFetchApp.fetch('https://www.googleapis.com/oauth2/v3/userinfo', {
      headers: { Authorization: 'Bearer ' + token },
      muteHttpExceptions: true
    }).getResponseCode() === 200;
  } catch (err) { return false; }
}

function verifyAdmin_(accessToken) {
  const token = String(accessToken || '').trim();
  if (!token) return null;
  try {
    const res = UrlFetchApp.fetch('https://www.googleapis.com/oauth2/v3/userinfo', {
      headers: { Authorization: 'Bearer ' + token },
      muteHttpExceptions: true
    });
    if (res.getResponseCode() !== 200) return null;
    const info = JSON.parse(res.getContentText());
    if (!info.email || String(info.email_verified) !== 'true') return null;
    const email = normalizeEmail_(info.email);
    const suffix = '@' + ADMIN_EMAIL_DOMAIN;
    const at = email.length - suffix.length;
    // at > 0 keeps out both "@thebryc.org" (no local part) and a bare
    // "thebryc.org" with no @ at all.
    return at > 0 && email.slice(at) === suffix ? email : null;
  } catch (err) {
    console.error('Admin verification failed: ' + err);
    return null;
  }
}

/* ---------------------------------------------------------------------------
 * EMAIL FORMATTING
 * ---------------------------------------------------------------------------
 * Every student email is described once, as a list of blocks, and rendered twice:
 * as a styled HTML email (what almost everyone sees) and as clean plain text (the
 * fallback, and what is kept in the Comms Log and shown in the portal).
 *   {p}      a paragraph        {h}     a small section heading
 *   {quote}  an indented note   {ol}    a numbered list of steps
 *   {box}    text to copy and paste        {code}  a sign-in code
 *   {button} {label, url}       {portal} the "open your portal" button, if a URL is set
 *   {sign}   the closing name
 * ------------------------------------------------------------------------ */
const EMAIL_TEAL = '#007f81';
const EMAIL_DARK = '#2a6465';

function emailEsc_(s) {
  return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

/** Escapes text, turns bare links into links, and keeps line breaks. */
function emailInline_(s) {
  return emailEsc_(s)
    .replace(/(https?:\/\/[^\s<]+)/g, '<a href="$1" style="color:' + EMAIL_TEAL + ';">$1</a>')
    .replace(/\n/g, '<br>');
}

function emailButton_(label, url) {
  return '<p style="margin:0 0 18px;"><a href="' + emailEsc_(url) + '" style="display:inline-block;background:' + EMAIL_TEAL
    + ';color:#ffffff;text-decoration:none;font-weight:700;font-size:15px;padding:11px 22px;border-radius:8px;">'
    + emailEsc_(label) + '</a></p>';
}

function renderEmail_(blocks) {
  const text = [];
  const html = [];
  const indent = function (t, pad) {
    return String(t).split('\n').map(function (l) { return l ? pad + l : l; }).join('\n');
  };

  blocks.forEach(function (b) {
    if (b.p !== undefined) {
      text.push(b.p);
      html.push('<p style="margin:0 0 14px;">' + emailInline_(b.p) + '</p>');

    } else if (b.h !== undefined) {
      text.push(String(b.h).toUpperCase());
      html.push('<p style="margin:22px 0 8px;font-size:12px;font-weight:700;letter-spacing:0.8px;text-transform:uppercase;color:'
        + EMAIL_TEAL + ';">' + emailEsc_(b.h) + '</p>');

    } else if (b.quote !== undefined) {
      text.push(indent(b.quote, '    '));
      html.push('<div style="margin:0 0 16px;padding:12px 16px;background:#f4faf9;border-left:4px solid #00adad;border-radius:4px;">'
        + emailInline_(b.quote) + '</div>');

    } else if (b.ol !== undefined) {
      text.push(b.ol.map(function (item, i) {
        return (i + 1) + '. ' + String(item).replace(/\n/g, '\n   ');
      }).join('\n\n'));
      html.push('<ol style="margin:0 0 14px;padding-left:22px;">' + b.ol.map(function (item) {
        return '<li style="margin:0 0 10px;">' + emailInline_(item) + '</li>';
      }).join('') + '</ol>');

    } else if (b.box !== undefined) {
      text.push('--------------------\n' + b.box + '\n--------------------');
      // The To / CC / Subject lines read better with bold labels.
      const lines = String(b.box).split('\n').map(function (l) {
        const m = l.match(/^(To|CC|Subject):(.*)$/);
        return m ? '<b>' + m[1] + ':</b>' + emailInline_(m[2]) : emailInline_(l);
      });
      html.push('<div style="margin:0 0 16px;padding:14px 16px;background:#ffffff;border:1px solid #cfe3e1;border-radius:8px;font-size:14px;line-height:1.55;">'
        + lines.join('<br>') + '</div>');

    } else if (b.code !== undefined) {
      text.push('    ' + b.code);
      html.push('<div style="margin:0 0 16px;padding:16px;background:#f4faf9;border:1px solid #dfeceb;border-radius:8px;text-align:center;'
        + 'font-size:32px;font-weight:700;letter-spacing:8px;color:' + EMAIL_DARK + ';">' + emailEsc_(b.code) + '</div>');

    } else if (b.button !== undefined) {
      text.push(b.button.label + ':\n' + b.button.url);
      html.push(emailButton_(b.button.label, b.button.url));

    } else if (b.portal) {
      if (!PORTAL_URL) return;
      text.push('You can see the details anytime in your BRYC Senior Portal:\n' + PORTAL_URL);
      html.push(emailButton_('Open your BRYC Senior Portal', PORTAL_URL));

    } else if (b.sign !== undefined) {
      text.push(b.sign);
      html.push('<p style="margin:22px 0 0;">' + emailEsc_(b.sign) + '</p>');
    }
  });

  const page = '<div style="background:#f4faf9;padding:24px 12px;font-family:Arial,Helvetica,sans-serif;">'
    + '<div style="max-width:600px;margin:0 auto;background:#ffffff;border:1px solid #dfeceb;border-radius:10px;overflow:hidden;">'
    + '<div style="background:' + EMAIL_DARK + ';padding:16px 24px;color:#ffffff;font-size:20px;font-weight:700;letter-spacing:1px;">BRYC'
    + '<span style="font-weight:400;font-size:13px;letter-spacing:0;margin-left:10px;opacity:0.85;">Senior Portal</span></div>'
    + '<div style="padding:24px;color:#1c2b2b;font-size:15px;line-height:1.6;">' + html.join('') + '</div>'
    + '<div style="padding:14px 24px;background:#f4faf9;border-top:1px solid #dfeceb;color:#5b7573;font-size:12px;">Baton Rouge Youth Coalition</div>'
    + '</div></div>';

  return { text: text.join('\n\n'), html: page };
}


function handleNotifyStudent(e) {
  return handleNotifyStudent_(e.parameter, null);
}

const MAX_ATTACHMENTS = 5;
const MAX_ATTACHMENT_BYTES = 10 * 1024 * 1024;       // each file
const MAX_ATTACHMENTS_TOTAL_BYTES = 15 * 1024 * 1024; // all files on one email (email itself caps near 25 MB)

/** Turns the dashboard's [{name, type, data(base64)}] into email blobs, or returns {error}. */
function attachmentBlobs_(list) {
  if (!list || !list.length) return { blobs: [] };
  if (!Array.isArray(list) || list.length > MAX_ATTACHMENTS) return { error: 'Attach at most ' + MAX_ATTACHMENTS + ' files.' };
  const blobs = [];
  let total = 0;
  for (let i = 0; i < list.length; i++) {
    const a = list[i] || {};
    const name = String(a.name || ('attachment-' + (i + 1))).replace(/[\\\/:*?"<>|\u0000-\u001f]/g, '_').slice(0, 120);
    let bytes;
    try { bytes = Utilities.base64Decode(String(a.data || '')); } catch (err) { return { error: 'One of the files could not be read.' }; }
    if (!bytes.length) return { error: name + ' is empty.' };
    if (bytes.length > MAX_ATTACHMENT_BYTES) return { error: name + ' is larger than 10 MB.' };
    total += bytes.length;
    if (total > MAX_ATTACHMENTS_TOTAL_BYTES) return { error: 'The files add up to more than 15 MB.' };
    blobs.push(Utilities.newBlob(bytes, String(a.type || 'application/octet-stream'), name));
  }
  return { blobs: blobs };
}

/**
 * Sends one student email for a request row. `params` is {adminToken, row, kind};
 * `attachments` (optional) is the dashboard's list of files to attach. Shared by the
 * GET endpoint (no files) and doPost (with files).
 */
function handleNotifyStudent_(params, attachments) {
  const admin = verifyAdmin_(params.adminToken);
  if (!admin) {
    // Two very different causes, and telling them apart saves a support round
    // trip: an expired sign-in just needs a refresh, a non-BRYC account never
    // will work. The sweep delivers the email either way.
    return { status: 'forbidden', message: googleTokenLive_(params.adminToken)
      ? 'That account is not a BRYC account.'
      : 'Your sign-in has expired.' };
  }

  const sheetRow = Number(params.row || 0);
  const kind = String(params.kind || '').trim();
  if (!sheetRow || sheetRow < 2) return { status: 'error', message: 'Bad row number.' };

  const sheet = tracker_().getSheetByName(RESPONSE_SHEET);
  if (!sheet) return { status: 'error', message: 'Response tab not found.' };

  const rows = sheet.getDataRange().getValues();
  if (sheetRow > rows.length) return { status: 'error', message: 'Row not found.' };
  const map = resolveColumns_(rows[0]);
  const row = rows[sheetRow - 1];

  const att = attachmentBlobs_(attachments);
  if (att.error) return { status: 'error', message: att.error };

  const res = sendNotification_(row, map, kind, admin, sheetRow, att.blobs);
  // Record what went out so the background sweep does not repeat it.
  if (res.status === 'ok') {
    try { markNotified_(sheet, rows[0], sheetRow, notificationSignature_(row, map)); }
    catch (err) { console.error('Could not record Notified: ' + err); }
  }
  return res;
}

/**
 * Builds the email for one row. Shared by the dashboard's immediate send and by
 * the background sweep, so both always word things identically.
 * Returns {to, subject, body}, or {error} when this row/kind sends nothing.
 */
/**
 * College Aid Pro and MasteryPrep requests already send the fellow an automatic
 * email with their instructions the moment they submit, so BRYC's own status
 * emails (the "we got your request" confirmation and the completion email) would
 * only be a second, redundant message. A counselor's deliberate "Can't fulfill"
 * or typed note still goes out.
 */
function sendsOwnInstructions_(row, map) {
  const t = requestTypeOf_(row, map);
  return t === TYPE_CAP || t === TYPE_MASTERYPREP;
}

/**
 * For requests that are fulfilled by BRYC sending the fellow something (a coach,
 * a login) or by passing their information on (a partner school waiver), the
 * completed message says so and points them to their inbox. '' for the requests
 * it doesn't apply to, which keep the standard "taken care of" wording.
 * hasNote: the counselor wrote a note on the row (e.g. a partner fee waiver code),
 * which the email shows below this line.
 */
function completionLine_(row, map, hasNote) {
  const DASH = '\u2014';
  const type = requestTypeOf_(row, map);
  if (type === TYPE_WRITING)     return 'You have been connected with your Writing Coach. Check your email ' + DASH + ' they will be reaching out to you.';
  if (type === TYPE_UWORLD)      return 'Your UWorld login information has been shared with you. Check your email.';
  if (type === TYPE_CAP)         return 'Your College Aid Pro access has been set up. Check your email for your login information.';
  if (type === TYPE_MASTERYPREP) return 'Your MasteryPrep login information has been shared with you. Check your email.';
  if (type === TYPE_PARTNER_WAIVER) {
    // Either BRYC passed their information to the school, or the counselor is
    // handing them the school's fee waiver code directly (in the note).
    if (hasNote) return 'Your partner school fee waiver information is below.';
    const school = str_(row, map, 'partnerSchool');
    return 'Your information has been shared with ' + (school || 'your partner school') + '. Check your email for next steps from the school.';
  }
  return '';
}

/**
 * One sentence on what a fellow has left in their senior funds, for the email that tells
 * them a fee was paid. Read from the same place as their portal, so the two always agree.
 * '' when they have no funds row yet (the email then just points to the portal).
 */
function fundsLeftLine_(row, map) {
  try {
    const f = fundsFor_(str_(row, map, 'email'), str_(row, map, 'name'));
    if (!f) return '';
    const left = Number(f.remainingFunds) || 0;
    if (left >= 0) {
      return 'You now have $' + left.toFixed(2) + ' left of your $' + Number(f.startingFunds).toFixed(2) + ' in senior funds.';
    }
    return 'You have gone over your senior funds by $' + Math.abs(left).toFixed(2)
      + '. Please talk with your BRYC counselor about what happens next.';
  } catch (err) {
    console.error('Funds-left line failed: ' + err);
    return '';
  }
}

function composeNotification_(row, map, kind, attachNames) {
  const to = normalizeEmail_(cell_(row, map, 'email'));
  if (!isEmailShaped_(to)) return { error: 'That row has no usable student email.' };

  const first = str_(row, map, 'name').split(/\s+/)[0] || 'there';
  const kindOf = friendlyType_(requestTypeOf_(row, map));
  const DASH = '—';
  const isPay = isPaymentRequest_(row, map);

  // No status emails for requests that email their own instructions.
  if (kind === 'fulfilled' && sendsOwnInstructions_(row, map)) {
    return { skip: true, message: 'No email is sent for this request type \u2014 the fellow already received their instructions automatically.' };
  }

  let subject;
  let sign = 'The BRYC Team';
  let extraCc = '';   // anyone besides the counselor who is copied on this kind
  const blocks = [{ p: 'Hi ' + first + ',' }];

  if (kind === 'fulfilled') {
    // A note typed while marking done must not be lost: completion is the one
    // email that goes out, so it carries the note (e.g. a partner fee waiver code).
    const note = String(cell_(row, map, '_MessagetoStudent') || '').trim();
    const checkEmail = completionLine_(row, map, !!note);
    const pointsToInbox = /check your email/i.test(checkEmail);
    subject = 'Your BRYC ' + kindOf + ' is complete' + (pointsToInbox ? ': check your email' : '');
    if (checkEmail) {
      blocks.push({ p: 'Good news ' + DASH + ' your ' + kindOf + ' is complete.' });
      blocks.push({ p: checkEmail + (pointsToInbox ? ' If you do not see it, check your spam folder.' : '') });
    } else {
      const left = isPay ? fundsLeftLine_(row, map) : '';
      blocks.push({ p: isPay
        ? 'Good news ' + DASH + ' BRYC has paid the fee for your ' + kindOf + '. It has come out of your senior funds.'
            + (left ? '' : ' Your updated balance is in your portal.')
        : 'Good news ' + DASH + ' your ' + kindOf + ' has been taken care of.' });
      if (left) blocks.push({ p: left });
    }
    if (note) { blocks.push({ h: 'A note from your counselor' }); blocks.push({ quote: note }); }
    blocks.push({ portal: true });
    blocks.push({ p: 'If something does not look right, please talk with your BRYC counselor or advisor.' });

  } else if (kind === 'declined') {
    const reason = String(cell_(row, map, '_MessagetoStudent') || '').trim();
    if (!reason) return { error: 'Add a reason for the student before sending this.' };
    subject = 'An update on your BRYC ' + kindOf + ': we were not able to complete it';
    blocks.push({ p: 'Thank you for submitting your ' + kindOf + '. We are sorry ' + DASH + ' BRYC was not able to fulfill it.' });
    blocks.push({ h: 'Why' });
    blocks.push({ quote: reason });
    if (isPay) blocks.push({ p: 'Nothing has been taken out of your senior funds for this request.' });
    blocks.push({ portal: true });
    blocks.push({ p: 'If you still need this, please talk with your BRYC counselor or advisor about next steps. You are always welcome to submit a new request.' });

  } else if (kind === 'nacac') {
    // Written in Ms. Jakia's own voice: she is the one sending it and she signed the form.
    const note = String(cell_(row, map, '_MessagetoStudent') || '').trim();
    const plan = nacacPlan_(row, map);
    extraCc = 'jakia@' + ADMIN_EMAIL_DOMAIN;   // Ms. Jakia is copied on every NACAC email
    const collegeOr = plan.college || 'the name of your college';
    const where = plan.college ? 'the admissions office at ' + plan.college : 'the college\'s admissions office';
    sign = SENDER_NAME;
    subject = 'An update on your BRYC ' + kindOf + ': please complete a NACAC fee waiver';
    blocks.push({ p: 'Thank you for submitting your ' + kindOf + '. '
      + (plan.college ? 'For your application to ' + plan.college : 'For this application')
      + ', you will complete a NACAC fee waiver instead of using your senior funds to pay the application fee. '
      + 'I have already filled in and signed my part, so you only have a few steps.' });
    if (note) { blocks.push({ h: 'A note from your counselor' }); blocks.push({ quote: note }); }
    blocks.push({ button: { label: 'Open the waiver form', url: plan.waiverUrl } });
    blocks.push({ h: 'What to do' });
    blocks.push({ ol: [
      'Download the waiver form using the "Open the waiver form" link above.',
      'Fill in your part and sign it. Write ' + collegeOr + ' on the "To: Dean/Director of Admission at" line, '
        + 'then add your name, address, city, state and ZIP, and sign the student certification statement. '
        + 'You can type into the PDF, or print it, sign it and take a clear scan or photo. Please do not change anything else on the form.',
      'Email the completed form to ' + where + ' as an attachment. Look on the college\'s admissions website for the right email address. '
        + 'Send it directly to the college yourself. Do not send it to BRYC to forward.',
      'CC ' + plan.cc.join(' and ') + ' on that email so we can follow up with the school.'
    ] });
    blocks.push({ h: 'Email to copy and paste' });
    blocks.push({ box: 'To: [the admissions office email address]\n'
      + 'CC: ' + plan.cc.join(', ') + '\n'
      + 'Subject: ' + plan.templateSubject + '\n\n'
      + plan.templateBody });
    blocks.push({ p: 'Remember to attach the completed form, and fill in the details in [brackets].' });
    blocks.push({ p: 'Nothing has been taken out of your senior funds for this request.' });
    blocks.push({ portal: true });
    blocks.push({ p: 'If you have any questions, talk with your BRYC counselor or advisor. You are always welcome to submit a new request.' });

  } else if (kind === 'message') {
    const message = String(cell_(row, map, '_MessagetoStudent') || '').trim();
    if (!message) return { error: 'There is no message on that row to send.' };
    subject = 'An update on your BRYC ' + kindOf;
    blocks.push({ p: 'Your BRYC counselor left you a note about your ' + kindOf + ':' });
    blocks.push({ quote: message });
    blocks.push({ portal: true });

  } else if (kind === 'stage') {
    // Progress updates ("In progress", "Received") are deliberately NOT emailed any
    // more -- fellows were getting an email for every status change. The portal still
    // shows where each request stands. Kept as an explicit refusal so a dashboard
    // page left open from before this change can't send one.
    return { error: 'Progress updates are not emailed. The student sees them in their portal.' };

  } else {
    return { error: 'Unknown notification type.' };
  }

  if (attachNames && attachNames.length) blocks.push({ p: 'Attached: ' + attachNames.join(', ') });
  blocks.push({ sign: sign });
  const mail = renderEmail_(blocks);

  // Counselor first, then anyone extra, each once, and never the recipient.
  const ccList = [ccFor_(row, map, to), extraCc].filter(function (a, i, all) {
    return a && a !== to && all.indexOf(a) === i;
  });
  return { to: to, cc: ccList.join(','), subject: subject, body: mail.text, html: mail.html };
}

/**
 * The student's BRYC counselor, to copy on anything the student is emailed.
 * Built from the first name in the form's counselor answer ("Ms. Rachel
 * (counselor)" -> rachel@thebryc.org), and only for staff who can be picked on
 * the form -- an unrecognised answer is skipped rather than guessed at.
 */
const CC_STAFF = ['catherine', 'kirsten', 'rhonda', 'tavidee', 'tim', 'richard', 'jakia', 'aareena'];

/**
 * Counselors who have left BRYC, and who covers their fellows. The fellow's own
 * form answer ("Ms. Rachel (counselor)") and their Program Manager on the attendance
 * roster are both checked, then the day they attend picks the new counselor. Add a
 * name here when someone else leaves.
 */
const DEPARTED_COUNSELORS = {
  rachel: { monday: 'Ms. Catherine', wednesday: 'Ms. Jakia', fallback: 'Ms. Jakia' }
};
const STAFF_HONORIFIC = {
  catherine: 'Ms. Catherine', tim: 'Mr. Tim', jakia: 'Ms. Jakia', rhonda: 'Ms. Rhonda',
  kirsten: 'Ms. Kirsten', tavidee: 'Mr. Tavidee', richard: 'Mr. Richard', aareena: 'Ms. Aareena'
};

function firstNameOfLabel_(label) {
  const m = String(label || '').match(/^(?:Ms\.|Mr\.|Mrs\.|Dr\.)?\s*([A-Za-z]+)/);
  return m ? m[1].toLowerCase() : '';
}

/** The counselor label to use for this request, after covering for anyone who has left. */
function effectiveCounselorLabel_(row, map) {
  const label = str_(row, map, 'counselor');
  let rec = null;
  try { rec = matchAttendanceName_(attendanceIndex_(), str_(row, map, 'name')); } catch (err) { rec = null; }
  const pm = rec ? String(rec.pm || '').trim().toLowerCase() : '';
  const departed = DEPARTED_COUNSELORS[pm] || DEPARTED_COUNSELORS[firstNameOfLabel_(label)];
  if (!departed) return label;
  // The roster names a different, current Program Manager: they cover this fellow.
  if (pm && !DEPARTED_COUNSELORS[pm] && STAFF_HONORIFIC[pm]) return STAFF_HONORIFIC[pm] + ' (counselor)';
  const day = rec ? String(rec.day || '').trim().toLowerCase() : '';
  return (departed[day] || departed.fallback) + ' (counselor)';
}

function counselorEmail_(row, map) {
  const first = firstNameOfLabel_(effectiveCounselorLabel_(row, map));
  return CC_STAFF.indexOf(first) > -1 ? first + '@' + ADMIN_EMAIL_DOMAIN : '';
}

/**
 * The NACAC fee waiver BRYC hands out. Ms. Jakia's information and signature are
 * already on it; the fellow adds the college, their own details and signature,
 * then emails it straight to that college's admissions office.
 * Drive file "NACAC Fee Waiver_PY26_Blank.pdf" (link-viewable so fellows without
 * a BRYC account can open it). Point this at the new file when the form is renewed.
 */
const NACAC_WAIVER_URL = 'https://drive.google.com/file/d/1HiP1FEri5VA5oct78q6nUelE5wpCQIfA/view?usp=sharing';

/** "Ms. Rachel (counselor)" -> "Ms. Rachel", for copy a student reads. */
function counselorName_(row, map) {
  const label = effectiveCounselorLabel_(row, map).replace(/\s*\(.*\)\s*$/, '').trim();
  return label || 'your BRYC counselor';
}

/**
 * Everything a fellow needs to send their NACAC waiver: the college, who to
 * copy, and the email to the admissions office, already filled in with what we
 * know. Shared by the email and the student portal so the two never differ.
 */
function nacacPlan_(row, map) {
  const college = str_(row, map, 'college');
  const fullName = str_(row, map, 'name');
  const counselor = counselorName_(row, map);
  const jakia = 'jakia@' + ADMIN_EMAIL_DOMAIN;
  const counselorEmail = counselorEmail_(row, map);
  const cc = [jakia];
  if (counselorEmail && counselorEmail !== jakia) cc.push(counselorEmail);
  const jakiaIsCounselor = !counselorEmail || counselorEmail === jakia;

  const subject = 'Application Fee Waiver Request - ' + (fullName || '[Your full name]');
  const body = 'Dear Dean/Director of Admission,\n\n'
    + 'My name is ' + (fullName || '[Your full name]') + ', and I am a senior applying to ' + (college || '[College name]') + '. '
    + 'I am a Fellow with the Baton Rouge Youth Coalition (BRYC) and I am requesting an application fee waiver.\n\n'
    + 'Attached is a completed application fee waiver form (the NACAC Request for Admission Application Fee Waiver). '
    + 'It has been completed and signed by Ms. Jakia, the Director of Senior Counseling at BRYC, and by me.\n\n'
    + 'Please let me know if you need anything else to process the waiver. '
    + (jakiaIsCounselor
        ? 'I have copied Ms. Jakia, who is happy to answer any questions.'
        : 'I have copied Ms. Jakia and my BRYC counselor, ' + counselor + ', who are happy to answer any questions.')
    + '\n\nThank you for your time,\n'
    + (fullName || '[Your full name]') + '\n[Your phone number]\n[Your personal email]';

  return {
    waiverUrl: NACAC_WAIVER_URL,
    college: college,
    counselorName: counselor,
    cc: cc,
    templateSubject: subject,
    templateBody: body
  };
}

/** The CC address for a message, unless it would just duplicate the recipient. */
function ccFor_(row, map, to) {
  const cc = counselorEmail_(row, map);
  return cc && cc !== normalizeEmail_(to) ? cc : '';
}

function sendNotification_(row, map, kind, sentBy, sheetRow, blobs) {
  const msg = composeNotification_(row, map, kind, (blobs || []).map(function (b) { return b.getName(); }));
  if (msg.skip) return { status: 'skipped', message: msg.message };
  if (msg.error) return { status: 'error', message: msg.error };
  try {
    const mail = { to: msg.to, name: SENDER_NAME, subject: msg.subject, body: msg.body, htmlBody: msg.html };
    if (msg.cc) mail.cc = msg.cc;
    if (blobs && blobs.length) mail.attachments = blobs;
    MailApp.sendEmail(mail);
  } catch (err) {
    console.error('Student notification failed: ' + err);
    return { status: 'error', message: blobs && blobs.length
      ? 'The email could not be sent with the attachments (some file types, like programs, are not allowed).'
      : 'The email could not be sent.' };
  }
  // Every outbound message is logged, so there is always a record of what BRYC
  // told a student and when. Logging must never break the send itself.
  try { logComm_(row, map, kind, msg, sentBy); }
  catch (err) { console.error('Comms log write failed: ' + err); }
  // Everyone handed a NACAC waiver is also tracked on the NACAC Waivers tab.
  if (kind === 'nacac') {
    try { logNacac_(row, map, sheetRow); }
    catch (err) { console.error('NACAC log write failed: ' + err); }
  }
  return { status: 'ok', sentTo: msg.to };
}

/* ---------------------------------------------------------------------------
 * BACKGROUND NOTIFICATION SWEEP
 * ---------------------------------------------------------------------------
 * Why this exists: emails used to be sent by the counselor's browser, using the
 * Google token from their sign-in. That token expires after about an hour, the
 * dashboard has to stay open, and nothing at all was sent when somebody edited
 * the tracker sheet by hand -- which is how a lot of updates actually happen.
 *
 * Instead a timer compares each row's current Stage / Message / Fulfilled to a
 * "Notified" column holding whatever was last emailed. Anything that differs
 * gets the right email and the column is updated. Change a stage anywhere --
 * dashboard or straight in the sheet -- and the student hears about it.
 *
 * Rows seen for the first time are recorded WITHOUT sending, so switching this
 * on cannot blast the whole back catalogue at everybody.
 * ------------------------------------------------------------------------ */
const NOTIFIED_HEADER = 'Notified';

/** What the student has been told, as one comparable string. */
function notificationSignature_(row, map) {
  const fulfilled = String(cell_(row, map, '_Fulfilled') || '').toUpperCase() === 'TRUE';
  const stage = normalizeStage_(cell_(row, map, '_Stage'));
  const message = String(cell_(row, map, '_MessagetoStudent') || '').trim();
  return (fulfilled ? 'FULFILLED' : (stage || 'Received')) + '||' + message;
}

/** Which single email a change deserves, or null for one not worth sending. */
function kindForChange_(prev, next) {
  const p = String(prev).split('||');
  const n = String(next).split('||');
  // Compare merged stage names, so a row still saying "Approved" is not
  // treated as changed once that step became "In progress".
  const pState = normalizeStage_(p[0]), nState = normalizeStage_(n[0]);
  const pMsg = p.slice(1).join('||'), nMsg = n.slice(1).join('||');
  // Removing a request, or putting one back, never emails anybody.
  if (nState === STAGE_REMOVED || pState === STAGE_REMOVED) return null;
  // Completion supersedes a stage bump, and a counselor's note supersedes a
  // bare stage change, so one save never produces two emails.
  if (nState === 'FULFILLED' && pState !== 'FULFILLED') return 'fulfilled';
  if (nState === STAGE_DECLINED) {
    // The reason IS the email, so without one there is nothing to send yet.
    // Adding or changing it later sends the email then.
    if (!nMsg) return null;
    return (pState !== STAGE_DECLINED || nMsg !== pMsg) ? 'declined' : null;
  }
  if (nState === STAGE_NACAC) {
    // Unlike "Unable to fulfill", the note is optional -- the instruction to
    // complete a NACAC waiver is the email. A changed note re-sends it.
    return (pState !== STAGE_NACAC || nMsg !== pMsg) ? 'nacac' : null;
  }
  if (nMsg && nMsg !== pMsg) return 'message';
  // A plain stage change (Received / In progress) sends nothing.
  return null;
}

function ensureNotifiedColumn_(sheet, headers) {
  for (let i = 0; i < headers.length; i++) {
    if (String(headers[i]).trim().toLowerCase() === NOTIFIED_HEADER.toLowerCase()) return i;
  }
  sheet.getRange(1, headers.length + 1).setValue(NOTIFIED_HEADER);
  return headers.length;
}

function markNotified_(sheet, headers, sheetRow, signature) {
  const col = ensureNotifiedColumn_(sheet, headers) + 1;
  sheet.getRange(sheetRow, col).setValue(signature);
}

/** Runs on a timer. Safe to run by hand from the editor too. */
function sweepNotifications() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;   // a slow sweep must never overlap itself
  try {
    const sheet = tracker_().getSheetByName(RESPONSE_SHEET);
    if (!sheet) { console.log('No "' + RESPONSE_SHEET + '" tab.'); return; }

    const rows = sheet.getDataRange().getValues();
    if (rows.length < 2) return;

    const headers = rows[0];
    const map = resolveColumns_(headers);
    const nCol = ensureNotifiedColumn_(sheet, headers);

    let sent = 0, seeded = 0, skipped = 0;
    for (let i = 1; i < rows.length; i++) {
      const row = rows[i];
      if (!isEmailShaped_(normalizeEmail_(cell_(row, map, 'email')))) continue;

      const sig = notificationSignature_(row, map);
      const cur = row[nCol];
      const prev = String(cur === undefined || cur === null ? '' : cur).trim();
      if (prev === sig) continue;

      if (!prev) {
        // First time this row is seen: remember where it stands, stay quiet.
        sheet.getRange(i + 1, nCol + 1).setValue(sig);
        seeded++;
        continue;
      }

      const kind = kindForChange_(prev, sig);
      if (kind) {
        const res = sendNotification_(row, map, kind, 'Automatic', i + 1);
        if (res.status === 'ok') sent++;
        else { skipped++; console.log('Row ' + (i + 1) + ': ' + (res.message || res.status)); }
      }
      sheet.getRange(i + 1, nCol + 1).setValue(sig);
    }
    console.log('Sweep done -- ' + sent + ' emailed, ' + seeded + ' newly tracked, ' + skipped + ' skipped.');
  } finally {
    lock.releaseLock();
  }
}

/**
 * Turns automatic sending on by itself the first time anybody uses the site,
 * so nobody has to hunt for the Run dropdown in the editor. The result is
 * remembered in script properties, so this costs one cheap lookup, once.
 */
function ensureSweepInstalled_() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('sweep_installed') === 'yes') return;
  try {
    const exists = ScriptApp.getProjectTriggers().some(function (t) {
      return t.getHandlerFunction() === 'sweepNotifications';
    });
    if (!exists) {
      ScriptApp.newTrigger('sweepNotifications').timeBased().everyMinutes(5).create();
      console.log('Automatic student emails switched on automatically.');
    }
    props.setProperty('sweep_installed', 'yes');
  } catch (err) {
    // Never let this stop a student signing in -- the editor function below
    // is still there as a manual fallback.
    console.error('Could not auto-install the sweep: ' + err);
  }
}

/** Manual fallback: run once from the editor if the automatic install fails. */
function installNotificationSweep() {
  removeNotificationSweep();
  ScriptApp.newTrigger('sweepNotifications').timeBased().everyMinutes(5).create();
  console.log('Automatic student emails are ON (every 5 minutes).');
}

function removeNotificationSweep() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'sweepNotifications') ScriptApp.deleteTrigger(t);
  });
}

/* ---------------------------------------------------------------------------
 * COMMS LOG -- an append-only record of every email BRYC sends a student.
 * ------------------------------------------------------------------------ */
const COMMS_SHEET = 'Comms Log';
const COMMS_HEADERS = ['When', 'Student', 'Email', 'Request Type', 'Notification',
                       'Subject', 'Sent By', 'Message', 'CC'];

function commsSheet_() {
  const ss = tracker_();
  let sheet = ss.getSheetByName(COMMS_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(COMMS_SHEET);
    sheet.appendRow(COMMS_HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, COMMS_HEADERS.length).setFontWeight('bold');
    return sheet;
  }
  // A log created by an earlier version may be missing newer columns. Widen the
  // header row rather than silently appending values nothing knows how to read.
  const width = sheet.getLastColumn();
  if (width < COMMS_HEADERS.length) {
    sheet.getRange(1, 1, 1, COMMS_HEADERS.length).setValues([COMMS_HEADERS]).setFontWeight('bold');
  }
  return sheet;
}

/* ---------------------------------------------------------------------------
 * NACAC WAIVERS -- who has been handed a NACAC fee waiver, and where it stands.
 * One row per request, added the first time that fellow is emailed the waiver
 * (from the dashboard OR from the background sweep). Sending again only refreshes
 * the date; Status and Notes are filled in by staff and never overwritten here.
 * ------------------------------------------------------------------------ */
const NACAC_SHEET = 'NACAC Waivers';
const NACAC_HEADERS = ['Date Sent', 'Fellow', 'Email', 'College', 'Counselor', 'Request Row', 'Status', 'Notes'];
const NACAC_STATUSES = ['Sent to fellow', 'Fellow emailed the school', 'Fee waived', 'Not waived'];

function nacacSheet_() {
  const ss = tracker_();
  let sheet = ss.getSheetByName(NACAC_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(NACAC_SHEET);
    sheet.appendRow(NACAC_HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, NACAC_HEADERS.length).setFontWeight('bold');
  }
  return sheet;
}

function logNacac_(row, map, sheetRow) {
  const sheet = nacacSheet_();
  const email = normalizeEmail_(cell_(row, map, 'email'));
  const college = str_(row, map, 'college');
  const entry = [new Date(), str_(row, map, 'name'), email, college, counselorName_(row, map), sheetRow || ''];

  const last = sheet.getLastRow();
  const existing = last > 1 ? sheet.getRange(2, 1, last - 1, NACAC_HEADERS.length).getValues() : [];
  for (let i = 0; i < existing.length; i++) {
    const same = sheetRow
      ? Number(existing[i][5]) === Number(sheetRow)
      : (normalizeEmail_(existing[i][2]) === email && String(existing[i][3]) === college);
    if (same) {
      sheet.getRange(i + 2, 1, 1, entry.length).setValues([entry]);   // refresh; keep Status / Notes
      return;
    }
  }
  sheet.appendRow(entry.concat([NACAC_STATUSES[0], '']));
}

const COMMS_LABELS = {
  fulfilled: 'Request complete',
  declined:  'Unable to fulfill',
  nacac:     'NACAC fee waiver',
  message:   'Counselor note',
  stage:     'Stage update',
  received:  'Request received'
};

function logComm_(row, map, kind, msg, sentBy) {
  const sheet = commsSheet_();
  sheet.appendRow([
    new Date(),
    str_(row, map, 'name'),
    msg.to,
    friendlyType_(requestTypeOf_(row, map)),
    COMMS_LABELS[kind] || kind,
    msg.subject,
    sentBy || 'Automatic',
    msg.body,                // exactly what the student received, word for word
    msg.cc || ''             // the counselor copied on it
  ]);
}

function portalSecret_() {
  const props = PropertiesService.getScriptProperties();
  let secret = props.getProperty('PORTAL_SECRET');
  if (!secret) {
    secret = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('PORTAL_SECRET', secret);
  }
  return secret;
}

function normalizeEmail_(raw) {
  return String(raw || '').trim().toLowerCase();
}

function isEmailShaped_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email);
}

function sha256_(text) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8);
  return bytes.map(function (b) {
    return ('0' + (b & 0xff).toString(16)).slice(-2);
  }).join('');
}

// Cache keys are hashed so a raw email address is never sitting in the cache.
function emailKey_(email) {
  return sha256_(normalizeEmail_(email) + '|' + portalSecret_()).slice(0, 32);
}

function hashPin_(pin, email) {
  return sha256_(String(pin) + '|' + normalizeEmail_(email) + '|' + portalSecret_());
}

// Length-independent comparison so response timing doesn't leak the PIN.
function safeEquals_(a, b) {
  a = String(a);
  b = String(b);
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

function randomToken_() {
  // 256 bits from Apps Script's CSPRNG-backed UUIDs, hashed into hex.
  return sha256_(Utilities.getUuid() + Utilities.getUuid() + portalSecret_());
}

function randomPin_() {
  const n = Math.floor(Math.random() * 900000) + 100000; // 100000-999999
  return String(n);
}

/* --------------------------- sign-in: step 1 --------------------------- */

function handleRequestPin(rawEmail) {
  const email = normalizeEmail_(rawEmail);

  // Same response no matter what, so nobody can probe which emails exist.
  const genericOk = {
    status: 'ok',
    message: 'If that email is on file with BRYC, a 6-digit code is on its way. It expires in 10 minutes.'
  };

  if (!isEmailShaped_(email)) {
    return { status: 'error', message: 'That does not look like an email address.' };
  }

  const cache = CacheService.getScriptCache();
  const key = emailKey_(email);

  if (cache.get('lock:' + key)) {
    return {
      status: 'locked',
      message: 'Too many attempts. For your security this email is locked for 15 minutes. Try again later or contact your counselor.'
    };
  }

  const reqCount = Number(cache.get('req:' + key) || 0);
  if (reqCount >= MAX_PIN_REQUESTS_PER_HOUR) {
    return {
      status: 'throttled',
      message: 'You have requested several codes recently. Please wait an hour before requesting another, or contact your counselor.'
    };
  }
  cache.put('req:' + key, String(reqCount + 1), 3600);

  if (!portalEmailIsKnown_(email)) return genericOk; // silent no-op

  const pin = randomPin_();
  cache.put('pin:' + key, hashPin_(pin, email), PIN_TTL_SECONDS);
  cache.remove('att:' + key);

  try {
    // Deliberately never copied to anyone: the code is a credential.
    const pinMail = renderEmail_([
      { p: 'Your one-time BRYC Senior Portal sign-in code is:' },
      { code: pin },
      { p: 'It expires in 10 minutes and can only be used once.' },
      { p: 'If you did not try to sign in, you can ignore this email \u2014 nobody can see your information without this code. '
           + 'Let your BRYC counselor or advisor know if you keep getting codes you did not ask for.' },
      { sign: 'The BRYC Team' }
    ]);
    MailApp.sendEmail({
      to: email,
      name: SENDER_NAME,
      subject: 'Your BRYC sign-in code: ' + pin,
      body: pinMail.text,
      htmlBody: pinMail.html
    });
  } catch (err) {
    console.error('PIN email failed: ' + err);
    return { status: 'error', message: 'We could not send your code right now. Please try again in a minute.' };
  }

  return genericOk;
}

/* --------------------------- sign-in: step 2 --------------------------- */

function handleVerifyPin(rawEmail, rawPin) {
  const email = normalizeEmail_(rawEmail);
  const pin = String(rawPin || '').trim();
  const cache = CacheService.getScriptCache();
  const key = emailKey_(email);

  if (cache.get('lock:' + key)) {
    return { status: 'locked', message: 'Too many incorrect codes. This email is locked for 15 minutes.' };
  }

  const stored = cache.get('pin:' + key);
  const bad = { status: 'bad_pin', message: 'That code is not right, or it has expired. Request a new one.' };

  if (!stored || !/^\d{6}$/.test(pin)) {
    registerFailedPin_(cache, key);
    return bad;
  }

  if (!safeEquals_(stored, hashPin_(pin, email))) {
    registerFailedPin_(cache, key);
    return bad;
  }

  // Correct: burn the PIN and its attempt counter, then issue a session.
  cache.remove('pin:' + key);
  cache.remove('att:' + key);

  const token = randomToken_();
  cache.put('sess:' + token, email, SESSION_TTL_SECONDS);

  return { status: 'ok', token: token, expiresInSeconds: SESSION_TTL_SECONDS };
}

function registerFailedPin_(cache, key) {
  const attempts = Number(cache.get('att:' + key) || 0) + 1;
  if (attempts >= MAX_PIN_ATTEMPTS) {
    cache.put('lock:' + key, '1', LOCKOUT_SECONDS);
    cache.remove('att:' + key);
    cache.remove('pin:' + key);
  } else {
    cache.put('att:' + key, String(attempts), LOCKOUT_SECONDS);
  }
}

function handleSignOut(token) {
  if (token) CacheService.getScriptCache().remove('sess:' + String(token).trim());
  return { status: 'ok' };
}

/* ------------------------------ the data ------------------------------ */

function handlePortal(rawToken) {
  const token = String(rawToken || '').trim();
  if (!token) return { status: 'unauthorized' };

  const cache = CacheService.getScriptCache();
  const email = cache.get('sess:' + token);
  if (!email) return { status: 'unauthorized' };

  // Sliding expiry: staying active keeps you signed in, idling signs you out.
  cache.put('sess:' + token, email, SESSION_TTL_SECONDS);

  return buildPortalData_(email);
}

/**
 * True if this email appears anywhere we'd let someone sign in from:
 * a submitted request row, or a Fellow Status row.
 */
/* ===========================================================================
 * LIVE ATTENDANCE LOOKUP
 * ---------------------------------------------------------------------------
 * Reads the weekly "PY27 Fall Fellow Attendance" spreadsheet directly, so
 * nobody has to retype absences into the Fellow Status tab. The whole tab is
 * parsed once and cached; a senior's own row is then picked out of it.
 *
 * The attendance sheet splits names into First Name / Last Name, while the
 * request form collects a single "Name" field -- matchAttendanceName_ bridges
 * that, exact-match first, then a first-token + last-token fallback so
 * middle names and suffixes ("Lanieu, Jr") still line up.
 * ======================================================================== */

/** Strips punctuation/extra spaces and lowercases, for name comparison. */
function nameKey_(s) {
  return String(s || '')
    .toLowerCase()
    .replace(/[.,'`\u2019-]/g, ' ')
    .replace(/\b(jr|sr|ii|iii|iv)\b/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

/** "92.5%" / 0.925 / 92.5 -> 92.5. Returns null when there's nothing usable. */
function toPercent_(raw) {
  if (raw === '' || raw === null || raw === undefined) return null;
  if (typeof raw === 'number') {
    if (isNaN(raw)) return null;
    // Percent-formatted cells come back as a fraction (0.925), plain numbers don't.
    return raw <= 1 ? raw * 100 : raw;
  }
  const txt = String(raw).trim();
  if (!txt) return null;
  const n = parseFloat(txt.replace('%', ''));
  if (isNaN(n)) return null;
  return (txt.indexOf('%') === -1 && n <= 1) ? n * 100 : n;
}

/**
 * Parses the attendance tab into { key: {...} } keyed by normalized name.
 * Cached, because every portal sign-in would otherwise re-read the sheet.
 */
function attendanceIndex_() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get('attendance_index');
  if (cached) {
    try { return JSON.parse(cached); } catch (err) { /* fall through and rebuild */ }
  }

  let sheet;
  try {
    const ss = SpreadsheetApp.openById(ATTENDANCE_SHEET_ID);
    sheet = ss.getSheetByName(ATTENDANCE_TAB);
  } catch (err) {
    console.error('Could not open the attendance spreadsheet: ' + err);
    return null;
  }
  if (!sheet) {
    console.error('Attendance tab "' + ATTENDANCE_TAB + '" not found.');
    return null;
  }

  // Bounded read rather than getDataRange(): that tab carries many weeks of
  // columns and a lot of formatting, and pulling all of it is the slowest thing
  // the portal does. Everything needed sits within the first 30 columns.
  const lastRow = sheet.getLastRow();
  const lastCol = Math.min(sheet.getLastColumn(), 30);
  if (lastRow < 2 || lastCol < 1) return null;
  const rows = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  if (rows.length < 2) return null;

  // FIND the header row rather than trusting a fixed number. This workbook is
  // rebuilt every year: in Fall 2026 a "Program Manager" column was added and
  // the header moved from row 5 to row 6, which silently blanked attendance for
  // every student -- the lookup found no "First Name" column and gave up.
  // Scanning means next year's rebuild cannot break it the same way.
  let headerRow = -1;
  const scanTo = Math.min(rows.length, ATTENDANCE_HEADER_SCAN_ROWS);
  for (let r = 0; r < scanTo; r++) {
    const low = rows[r].map(function (h) { return String(h).trim().toLowerCase(); });
    if (low.indexOf('first name') > -1 && low.indexOf('last name') > -1) { headerRow = r; break; }
  }
  if (headerRow === -1) {
    console.error('Attendance tab: no row in the first ' + scanTo +
      ' has both "First Name" and "Last Name". Check the tab layout.');
    return null;
  }

  const headers = rows[headerRow].map(function (h) { return String(h).trim(); });
  const lower = headers.map(function (h) { return h.toLowerCase(); });

  const firstIdx = lower.indexOf('first name');
  const lastIdx = lower.indexOf('last name');
  const totalIdx = lower.indexOf('total %');
  const pmIdx = lower.indexOf('program manager');
  const dayIdx = lower.indexOf('day');

  // Session columns: anything headed "Startup ..." or "Week N ...".
  const sessionCols = [];
  for (let c = 0; c < headers.length; c++) {
    if (/^(startup|week)\b/i.test(headers[c])) sessionCols.push(c);
  }

  const index = {};
  for (let r = headerRow + 1; r < rows.length; r++) {
    const row = rows[r];
    const full = String(row[firstIdx] || '').trim() + ' ' + String(row[lastIdx] || '').trim();
    const key = nameKey_(full);
    if (!key) continue;

    let present = 0, absent = 0, half = 0, asOf = '';
    const absentSessions = [], halfSessions = [];
    for (let i = 0; i < sessionCols.length; i++) {
      const c = sessionCols[i];
      const mark = String(row[c] || '').trim().toUpperCase();
      if (!mark) continue;
      if (mark === 'P') present++;
      else if (mark === 'A') { absent++; absentSessions.push(headers[c]); }
      else if (mark === 'HP') { half++; halfSessions.push(headers[c]); }
      else continue;
      asOf = headers[c];
    }

    const recorded = present + absent + half;
    let percent = totalIdx > -1 ? toPercent_(row[totalIdx]) : null;
    // Fall back to computing it ourselves if the Total % cell is empty,
    // counting a half-present session as half a session attended.
    if (percent === null && recorded > 0) percent = ((present + half * 0.5) / recorded) * 100;

    index[key] = {
      pm: pmIdx > -1 ? String(row[pmIdx] || '').trim() : '',
      day: dayIdx > -1 ? String(row[dayIdx] || '').trim() : '',
      percent: percent,
      present: present,
      absent: absent,
      halfPresent: half,
      sessionsRecorded: recorded,
      asOf: asOf,
      absentSessions: absentSessions,
      halfSessions: halfSessions
    };
  }

  try { cache.put('attendance_index', JSON.stringify(index), ATTENDANCE_CACHE_SECONDS); }
  catch (err) { /* index too big to cache; just don't cache it */ }

  return index;
}

/** Finds one senior's attendance row by their single-field name. */
function matchAttendanceName_(index, fellowName) {
  if (!index) return null;
  const key = nameKey_(fellowName);
  if (!key) return null;
  if (index[key]) return index[key];

  // Fallback: match on first token + last token, so a middle name on one side
  // and not the other doesn't cause a miss.
  const parts = key.split(' ');
  if (parts.length < 2) return null;
  const wanted = parts[0] + ' ' + parts[parts.length - 1];
  const keys = Object.keys(index);
  for (let i = 0; i < keys.length; i++) {
    const p = keys[i].split(' ');
    if (p.length >= 2 && (p[0] + ' ' + p[p.length - 1]) === wanted) return index[keys[i]];
  }
  return null;
}

/** The attendance object handed to the portal, or null if nothing is known. */
function attendanceFor_(fellowName) {
  let rec = null;
  const started = new Date().getTime();
  try { rec = matchAttendanceName_(attendanceIndex_(), fellowName); }
  catch (err) { console.error('Attendance lookup failed: ' + err); }
  // Attendance is a nice-to-have on the portal; funds and request status are
  // not. If the workbook is slow today, show "not recorded yet" rather than
  // letting the whole sign-in fail.
  if (new Date().getTime() - started > 15000) {
    console.error('Attendance lookup took too long; skipping it for this request.');
    return null;
  }
  if (!rec || rec.sessionsRecorded === 0 || rec.percent === null) return null;

  const percent = Math.round(rec.percent * 10) / 10;
  return {
    percent: percent,
    present: rec.present,
    absent: rec.absent,
    halfPresent: rec.halfPresent,
    sessionsRecorded: rec.sessionsRecorded,
    minPercent: ATTENDANCE_MIN_PERCENT,
    meetsRequirement: percent >= ATTENDANCE_MIN_PERCENT,
    asOf: rec.asOf,
    // The exact sessions missed, so a senior below the line knows which days
    // to actually ask their counselor about.
    absentSessions: rec.absentSessions || [],
    halfSessions: rec.halfSessions || [],
    source: 'sheet'
  };
}

/**
 * Run this once from the Apps Script editor (Run > diagnoseAttendance) after
 * deploying, and read the Execution log. It confirms the tab was found, which
 * columns were detected, and how many fellows were indexed -- without printing
 * anybody's attendance record.
 */
function diagnoseAttendance() {
  const index = attendanceIndex_();
  if (!index) {
    console.log('FAILED: could not read "' + ATTENDANCE_TAB + '" in the attendance spreadsheet. '
      + 'Check ATTENDANCE_SHEET_ID / ATTENDANCE_TAB, and that this script is authorized.');
    return;
  }
  const keys = Object.keys(index);
  console.log('OK: indexed ' + keys.length + ' fellows from tab "' + ATTENDANCE_TAB + '".');
  if (keys.length) {
    const sample = index[keys[0]];
    console.log('Session columns detected per fellow: ' + sample.sessionsRecorded
      + ' recorded so far, most recent column header "' + sample.asOf + '".');
  }
  console.log('If the count looks wrong, check that some row in the first '
    + ATTENDANCE_HEADER_SCAN_ROWS + ' has both "First Name" and "Last Name" headers.');
}


/**
 * Run from the editor if the counselor dashboard ever says it can't load data.
 * The dashboard reads through the Sheets REST API using A1 ranges, which is a
 * different path from the getSheetByName() calls above -- this checks whether
 * the API accepts the range strings it builds. Every tab here has a space in
 * its name, and A1 notation requires those to be single-quoted.
 */
function diagnoseSheetsApi() {
  const token = ScriptApp.getOAuthToken();
  const cases = [
    ['UNQUOTED Form Responses',      'Form Responses!A1:B3'],
    ['QUOTED   Form Responses',      "'Form Responses'!A1:B3"],
    ['UNQUOTED Fee Payment Balance', 'Fee Payment Balance!A1:B3'],
    ['QUOTED   Fee Payment Balance', "'Fee Payment Balance'!A1:B3"]
  ];
  cases.forEach(function (c) {
    const url = 'https://sheets.googleapis.com/v4/spreadsheets/' + TRACKER_SHEET_ID
      + '/values/' + encodeURIComponent(c[1]);
    const res = UrlFetchApp.fetch(url, {
      headers: { Authorization: 'Bearer ' + token },
      muteHttpExceptions: true
    });
    const code = res.getResponseCode();
    let note;
    if (code === 200) {
      note = 'OK, ' + ((JSON.parse(res.getContentText()).values || []).length) + ' rows';
    } else {
      try { note = JSON.parse(res.getContentText()).error.message; }
      catch (e) { note = res.getContentText().slice(0, 90); }
    }
    console.log(code + '  ' + c[0] + '  ->  ' + note);
  });
}


/* ===========================================================================
 * SUBMISSION ACKNOWLEDGEMENT
 * ---------------------------------------------------------------------------
 * Emails the student the moment their form response lands, so they know it
 * arrived rather than wondering for a day.
 *
 * Deliberately NOT using the Google Forms "send responders a copy" setting:
 * this form collects portal logins and passwords, and that setting would mail
 * them straight back in plaintext. This writes its own message and never
 * includes any answer that could be a credential.
 *
 * Run installFormSubmitTrigger() ONCE from the editor to switch it on.
 * ======================================================================== */

/**
 * Who on staff is emailed when a new request of each type comes in. Writing
 * coach requests used to go to Ms. Rachel; they now come to Ms. Jakia. (Other
 * request types are not routed from here.) Add an entry to route another type.
 */
const STAFF_NEW_REQUEST_ROUTING = [
  { type: TYPE_WRITING, to: ['jakia@' + ADMIN_EMAIL_DOMAIN] }
];

/** A short heads-up to staff that a new request needs them. Never includes credentials. */
function notifyStaffOfRequest_(row, map) {
  const type = requestTypeOf_(row, map);
  const route = STAFF_NEW_REQUEST_ROUTING.filter(function (r) { return r.type === type; })[0];
  if (!route || !route.to.length) return;

  const name = str_(row, map, 'name') || 'A fellow';
  const kindOf = friendlyType_(type);
  const lines = [
    'From: ' + name + (str_(row, map, 'role') === ROLE_ADVISEE ? ' (Advisee)' : ''),
    'Counselor/advisor: ' + effectiveCounselorLabel_(row, map).replace(/\s*\(.*\)\s*$/, ''),
    'Email: ' + str_(row, map, 'email')
  ];
  if (type === TYPE_WRITING) {
    [['Writing project', 'writingProject'], ['Where they are', 'writingStage'], ['Support needed', 'writingSupport']]
      .forEach(function (pair) { const v = str_(row, map, pair[1]); if (v) lines.push(pair[0] + ': ' + v); });
  }
  const blocks = [
    { p: 'A new ' + kindOf + ' just came in.' },
    { p: lines.join('\n') }
  ];
  if (type === TYPE_WRITING) {
    const about = str_(row, map, 'writingDetail');
    if (about) { blocks.push({ h: 'About the writing' }); blocks.push({ quote: about }); }
    const extra = str_(row, map, 'writingExtra');
    if (extra) { blocks.push({ h: 'Anything else they shared' }); blocks.push({ quote: extra }); }
    const doc = str_(row, map, 'writingDocLink');
    if (/^https?:\/\//i.test(doc)) blocks.push({ button: { label: 'Open their writing', url: doc } });
  }
  if (PORTAL_URL) blocks.push({ button: { label: 'Open the Staff dashboard', url: PORTAL_URL + '#staff' } });
  const mail = renderEmail_(blocks);
  MailApp.sendEmail({ to: route.to.join(','), name: SENDER_NAME, subject: 'New ' + kindOf + ': ' + name,
                      body: mail.text, htmlBody: mail.html });
}

function onFormSubmit(e) {
  try {
    const sheet = tracker_().getSheetByName(RESPONSE_SHEET);
    if (!sheet) return;

    const rowNum = (e && e.range && e.range.getRow) ? e.range.getRow() : sheet.getLastRow();
    if (rowNum < 2) return;

    const header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const map = resolveColumns_(header);
    const row = sheet.getRange(rowNum, 1, 1, sheet.getLastColumn()).getValues()[0];

    // Tell the right staff member first; this must not depend on the fellow's own email being usable.
    try { notifyStaffOfRequest_(row, map); }
    catch (err) { console.error('Staff notification failed: ' + err); }

    const to = normalizeEmail_(cell_(row, map, 'email'));
    if (!isEmailShaped_(to)) return;

    // College Aid Pro / MasteryPrep send their own instructions email on submit.
    if (sendsOwnInstructions_(row, map)) return;

    const first = str_(row, map, 'name').split(/\s+/)[0] || 'there';
    const kindOf = friendlyType_(requestTypeOf_(row, map));

    const subject = 'We got your BRYC ' + kindOf;
    const rendered = renderEmail_([
      { p: 'Hi ' + first + ',' },
      { p: 'We have your ' + kindOf + ' \u2014 it is in the queue and your BRYC counselor or advisor '
           + 'will review it shortly. You do not need to do anything else right now.' },
      { portal: true },
      { p: 'You will hear from us again as it moves along.' },
      { sign: 'The BRYC Team' }
    ]);
    const body = rendered.text;

    const cc = ccFor_(row, map, to);
    const mail = { to: to, name: SENDER_NAME, subject: subject, body: body, htmlBody: rendered.html };
    if (cc) mail.cc = cc;
    MailApp.sendEmail(mail);
    // This one used to send straight through MailApp and skip the log entirely,
    // so a student's very first email was missing from both the Comms Log and
    // their own "Messages From BRYC" panel. Log it like every other send.
    try { logComm_(row, map, 'received', { to: to, cc: cc, subject: subject, body: body }, 'Automatic'); }
    catch (err) { console.error('Comms log write failed: ' + err); }
  } catch (err) {
    // Never let a failed acknowledgement interfere with the submission itself.
    console.error('Submission acknowledgement failed: ' + err);
  }
}

/**
 * Run once from the editor. Creates the trigger that calls onFormSubmit when a
 * response reaches the tracker. Safe to run again -- it won't add a duplicate.
 */
function installFormSubmitTrigger() {
  const existing = ScriptApp.getProjectTriggers().filter(function (t) {
    return t.getHandlerFunction() === 'onFormSubmit';
  });
  if (existing.length) {
    console.log('Already installed — ' + existing.length + ' trigger(s) calling onFormSubmit. Nothing to do.');
    return;
  }
  ScriptApp.newTrigger('onFormSubmit')
    .forSpreadsheet(TRACKER_SHEET_ID)
    .onFormSubmit()
    .create();
  console.log('Installed. Students will now get an acknowledgement the moment they submit.');
}

/** Undo the above, if the acknowledgement is ever not wanted. */
function removeFormSubmitTrigger() {
  let n = 0;
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'onFormSubmit') { ScriptApp.deleteTrigger(t); n++; }
  });
  console.log('Removed ' + n + ' trigger(s).');
}
