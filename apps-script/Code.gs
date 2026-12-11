/**
 * TUSU Budget Pitching — Feedback. Apps Script web app; runs as the account that deployed it (needs edit access to
 * our Sheet and Drive folder, view access to the Submissions Sheet).
 *
 * Reads  the pitching site's Sheet "TUSU Budget Pitching — Submissions" (tabs Organization, Project, Submission_Log),
 *        written by github.com/pppainkiller/budget-pitching-form-submission. Read only: never written here.
 * Writes our own Sheet (FEEDBACK_SHEET_ID):
 *        Users         Email | Role (Admin / Chief / Staff) | Org Refs (persons in charge) | Updated At | Updated By | Name
 *                      | Email 2 (v2.11, optional second Gmail: signs in as the same person)
 * Reads  the pitching scheduling site's Sheet (script property SCHEDULE_SHEET_ID, optional), tab "Schedule":
 *        Project Ref | Date | Start | End | Room | Meeting Link (optional). One row per project; shown on the Pitching
 *        tab and My projects. Read only.
 *        PrePitch      one row per project: approval + feedback (latest)
 *        PrePitch_Log  append-only: one row per changed field on every Pre-pitch save (Admins only)
 *        Pitching      one row per project: summary, final approved budget, Noted documents
 *        Pitching_Log  append-only: one row per changed field on every Pitching save (v2.7); the organization's
 *                      Correct Excel file is logged with an empty Project Ref (v2.9)
 *        OrgPitching   one row per organization: its Correct Excel file (v2.9; one per organization, no longer per
 *                      project: purgeProjectExcel() trashed the per-project files)
 *        OrgPrePitch   one row per organization: note + feedback file on its Budget proposal form (v2.7; logged in
 *                      PrePitch_Log with an empty Project Ref)
 *        Export_Log    append-only: who exported data, when, which parts and format (v2.7; exports are Admin-only)
 *        Resubmission  one row per project: Approved / Not Approved for the resubmitted project
 *        Resubmission_Log  append-only: every decision change and case close / open (Admins and Data team staff)
 *        Settings      Key | Value: site-wide values (Allocated Budget; Required = the required questions, JSON; Phases;
 *                      External Link = { label, url } of the extra top tab; Restored Orgs = organizations removed on
 *                      the pitching site that Admins / Chiefs put back on our list, JSON list)
 *        OrgStatus     Org Ref | Status (Closed / Unclosed) | ...: a closed organization's data cannot be changed
 *        Texts         Key (built-in English line) | EN | TH | ...: the Owner's replacements for site text
 *        MasterData    Kind (Campus / Category / Organization) | Code | EN | TH | Type | Campus | Category | Active | ...:
 *                      the campuses, categories and organizations the site lists (v2.20, F4). Edited in Control by the
 *                      Owner and Data team staff; while it is empty the site uses its built-in copy (masterdata.js)
 *   and uploaded files into DRIVE_FOLDER_ID / <Org Ref> / "<Project Ref> <purpose> — <file name>".
 *   Files inherit the folder's sharing; they are never deleted (old log rows still point at them).
 *   In the Sheet a file cell shows the file name linked to the file in Drive (one per line for Noted Documents).
 *
 * Every request carries a Firebase ID token (Google sign-in on the website). The email's role comes from the Users tab;
 * a second Gmail (Email 2) is read as the person's main Email, so roles, names, persons in charge and logs follow it;
 * the script owner is always Admin, so the first Admin can sign in before the tab has any rows.
 *
 * Speed: each Sheet is opened once per request (memo_), and answers are kept in the script cache (cached_) under a
 * version stamp that every write bumps, so a write is seen at once and outside changes within CACHE_SECONDS.
 * Cached answers are gzipped and split into pieces, so large ones (dashboard, boot) stay cached.
 * File cells have a hidden "<column> JSON" twin holding the same files as text, so reads skip the slow rich-text
 * read. A file cell edited by hand in the Sheet leaves its twin stale: change files through the site.
 * Each Sheet access costs ~0.3-0.5 s whatever its size (load test, v2.6.2), so reads avoid the Sheets entirely when
 * they can: each of our tabs is cached on its own (tabRows_) under a per-tab stamp that only writes to that tab
 * change, and the Submissions rows are cached apart (our writes never change them). A save then rebuilds pages from
 * cache plus one read of the tab it wrote.
 * Saves (v2.6.3): updating a project's existing row is one write and needs no lock; only adding a new row takes the
 * script lock (saveRow_), so saves no longer queue behind each other. Log rows are added with appendRow (atomic).
 * Save conflicts (v2.8): a save carries the Updated At its page loaded (base); when the row changed since, the save is
 * refused (fresh_) instead of silently overwriting. Save users does the same with a Users version (usersVer_). Right
 * before writing, the case is checked again in the Sheet itself (stillOpen_).
 * Uploads (v2.9): 12 MB since v2.12. The page asks uploadStart for a Drive resumable-upload session in the organization folder
 * and sends the file straight to Google (no base64, no Apps Script in between), then uploadDone checks where it
 * landed. When that fails the page falls back to upload_ (base64 through this script).
 *
 * Setup: README.md. After changing this file: clasp push, then update the existing deployment (same /exec URL).
 */

// Script properties with the same names override these.
const DEFAULTS = {
  FIREBASE_API_KEY: 'AIzaSyCSpl4GTgkYvlSWFIqnkUABioPS-GZZOHE', // public web key (same as firebaseConfig.apiKey)
  SUBMISSIONS_SHEET_ID: '18R4b2MfUqUNe8cl9TtxknH1SJlTY6Ut4s_b6m2jo6XE', // the pitching site's "TUSU Budget Pitching — Submissions" Sheet
};
const FEEDBACK_SHEET_ID = '1tDak_LDOEvLEuMMa3Wri9Ej3tWjwLcEDS4tvFb-0N0k';
const DRIVE_FOLDER_ID = '191_2g6tBQwxIJrmUmWMuwECPiRd1Oy2o';
// Apps Script request bodies top out around 50 MB and base64 adds a third.
const MAX_BYTES = 12 * 1024 * 1024; // v2.12: 12 MB (marked files; was 10)
// v2.11: answers are keyed by the outside Sheets' last-updated times (stamp_), so these are only backstops.
const CACHE_SECONDS = 300; // composed answers and the Submissions / Schedule rows
const ROWS_SECONDS = 600; // our own tabs (writes through the site change their stamp at once; hand edits wait this long)
const STAMP_SECONDS = 30; // how often an outside Sheet's last-updated time is asked from Drive
// Part of every cached answer's key: a deployment never reads answers cached by another code version (both share the
// script cache). Change it whenever an answer's shape changes.
const CODE_VERSION = 'v2.22';
const KINDS = {
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  pdf: 'application/pdf',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  xls: 'application/vnd.ms-excel',
  doc: 'application/msword', // v2.15: Noted documents only (the old Word format)
};
const EXCEL = ['xlsx', 'xls'];
// Staff: edit organization data. Data team staff: Staff + Control (with the Owner) + the edit log.
// Chief: + admin console (users, persons in charge, removed organizations), no edit log.
// Admin: everything. A role not listed here (e.g. the retired Viewer) gives no access.
const DATA_TEAM = 'Data team staff';
const RANK = { Staff: 1, 'Data team staff': 1, Chief: 2, Admin: 3 };
const RENAMED = { Reviewer: 'Staff' }; // roles from earlier versions
const ORG_REF = /^[A-Z]{2}-[A-Z]{3}-\d{2,}$/;
const PROJECT_REF = /^[A-Z]{2}-[A-Z]{3}-\d{2,}-P\d{2}$/;

const TABS = {
  // Name and Email 2 were added later, so they sit last: older Users tabs get the header added by tab_().
  Users: ['Email', 'Role', 'Org Refs', 'Updated At', 'Updated By', 'Name', 'Email 2'],
  PrePitch: ['Project Ref', 'Org Ref', 'Project Name', 'Approved Budget', 'Docx Approved', 'Docx Feedback File',
    'PDF Approved', 'PDF Feedback File', 'Feedback Note', 'Updated At', 'Updated By',
    'Docx Feedback File JSON', 'PDF Feedback File JSON', 'Documents', 'Documents JSON',
    'Discretion Adjustment', 'Finished At', 'Finished By'], // v2.22: note section 2; "Mark as done" (setPreFinished_)
  PrePitch_Log: ['Logged At', 'By', 'Project Ref', 'Org Ref', 'Field', 'Old', 'New'],
  Pitching: ['Project Ref', 'Org Ref', 'Project Name', 'Summary', 'Final Approved Budget', 'Noted Documents',
    'Updated At', 'Updated By', 'Correct Excel File', 'Noted Documents JSON', 'Correct Excel File JSON',
    'Finished At', 'Finished By', 'Discretion Adjustment'], // Finished (v2.16): "Mark as finished" on the card (setFinished_)
  Pitching_Log: ['Logged At', 'By', 'Project Ref', 'Org Ref', 'Field', 'Old', 'New'],
  OrgPrePitch: ['Org Ref', 'Feedback Note', 'Budget Form Feedback File', 'Updated At', 'Updated By', 'Budget Form Feedback File JSON'],
  OrgPitching: ['Org Ref', 'Correct Excel File', 'Updated At', 'Updated By', 'Correct Excel File JSON',
    'Finished At', 'Finished By'], // Finished (v2.21): "Mark as finished" on the Correct Excel box (setOrgFinished_)
  Export_Log: ['Logged At', 'By', 'Parts', 'Format'],
  Resubmission: ['Project Ref', 'Org Ref', 'Project Name', 'Decision', 'Updated At', 'Updated By', 'Feedback', 'Discretion Adjustment'], // Feedback (v2.10): Not Approved needs it or section 2 (v2.22)
  Resubmission_Log: ['Logged At', 'By', 'Project Ref', 'Org Ref', 'Field', 'Old', 'New'],
  Settings: ['Key', 'Value', 'Updated At', 'Updated By'],
  OrgStatus: ['Org Ref', 'Status', 'Updated At', 'Updated By'],
  Texts: ['Key', 'EN', 'TH', 'Updated At', 'Updated By'],
  MasterData: ['Kind', 'Code', 'EN', 'TH', 'Type', 'Campus', 'Category', 'Active', 'Updated At', 'Updated By'],
};
// Feedback questions the Owner can mark Required / Not required, with their defaults (= the rules before v2).
// Keep in step with QUESTIONS in public/js/project.js.
// v2.22: Pre-pitch is tracked again: its note (section 1 or 2) and "Mark as done".
const QUESTIONS = {
  'pre.note': true, 'pre.finished': false,
  'pitch.summary': false, 'pitch.finalBudget': true, 'pitch.noted': false, 'resub.decision': true,
  // v2.21: the project marked finished; the organization's Correct Excel file marked finished (counts for each project)
  'pitch.finished': false, 'pitch.excelFinished': false,
};
// Cells that hold files: written as file names linked to Drive, read back from those links (filesIn_).
const FILE_COLS = ['Docx Feedback File', 'PDF Feedback File', 'Noted Documents', 'Correct Excel File', 'Budget Form Feedback File', 'Documents'];
const TWIN = ' JSON'; // hidden text twin of a file column (see Speed above)
// Pre-pitch fields that are logged.
const PRE_FIELDS = ['Approved Budget', 'Docx Approved', 'Docx Feedback File', 'PDF Approved', 'PDF Feedback File', 'Feedback Note', 'Discretion Adjustment', 'Documents'];
// Pitching fields that are logged (v2.7).
const PITCH_FIELDS = ['Summary', 'Discretion Adjustment', 'Final Approved Budget', 'Noted Documents']; // Correct Excel file: per organization (v2.9)
// Budget-form feedback (Pre-pitch, one per organization): sheet column -> log field name.
const FORM_FIELDS = { 'Feedback Note': 'Budget form note', 'Budget Form Feedback File': 'Budget form file' };

/* ---------- PILOT DEMO ----------
 * Sample submission for RS-ACA-01 (ชุมนุม TEDxThammasatU) so the pilot can be tested before real submissions exist.
 * Used only while the Submissions Sheet has no row for RS-ACA-01; saved Pre-pitch / Pitching rows replace the samples.
 * To remove: set DEMO = null.
 */
const DEMO = null; // removed 31 Oct 2026: the sample RS-ACA-01 submission is gone

const ACTIONS = {
  boot: boot_, org: org_, upload: upload_, savePrePitch: savePrePitch_, savePitching: savePitching_,
  admin: admin_, saveUsers: saveUsers_, setInCharge: setInCharge_, saveResubmit: saveResubmit_,
  dashboard: dashboard_, saveAllocated: saveAllocated_,
  setOrgStatus: setOrgStatus_, saveTexts: saveTexts_, saveRequired: saveRequired_, savePhases: savePhases_,
  exportData: exportData_, printData: printData_, saveExternalLink: saveExternalLink_,
  saveOrgPrePitch: saveOrgPrePitch_, myProjects: myProjects_, setRestored: setRestored_,
  saveOrgPitching: saveOrgPitching_, setOrgFinished: setOrgFinished_, renameFile: renameFile_, uploadStart: uploadStart_, uploadDone: uploadDone_, mailData: mailData_,
  savePhaseDates: savePhaseDates_, saveMarkupDefaults: saveMarkupDefaults_, saveRoundKinds: saveRoundKinds_, markupOpen: markupOpen_, saveMarkupDraft: saveMarkupDraft_, markupCopy: markupCopy_, markupExport: markupExport_,
  presence: presence_, saveMarked: saveMarked_, setFinished: setFinished_, saveMasterData: saveMasterData_, carryToPitching: carryToPitching_,
  carryNotesToPitching: carryNotesToPitching_, setPreFinished: setPreFinished_,
};

function doPost(e) {
  MEMO_ = {};
  try {
    dummyAfter_(); // 31 Oct 2026 18:00 Bangkok: the site starts again empty (once)
    const req = JSON.parse(e.postData.contents);
    const fn = ACTIONS[req.action];
    if (!fn) throw new Error('Unknown action');
    const user = verifyUser_(req.idToken);
    user.login = user.email; // the Gmail actually signed in (Google copies are shared with it)
    user.email = mainEmail_(user.email);
    user.role = roleOf_(user.email);
    if (!user.role) throw new Error('NO_ACCESS');
    return json_(Object.assign({ ok: true }, fn(req, user)));
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function doGet(e) {
  MEMO_ = {};
  try { dummyAfter_(); } catch (err) { /* the next request tries again */ }
  // Dummy budget forms (v2.13.1): ?dummy=<DUMMY_KEY> (DummyData.gs) builds the next batch until it answers done.
  const key = e && e.parameter && e.parameter.dummy;
  if (key && typeof DUMMY_KEY !== 'undefined' && key === DUMMY_KEY && dummyOn_()) {
    try { return json_(Object.assign({ ok: true }, dummySetup_())); } catch (err) { return json_({ ok: false, error: String(err && err.message || err) }); }
  }
  return json_({ ok: true, service: 'TUSU Budget Pitching — Feedback' });
}

/* ---------- reads ---------- */

// List page: per-organization summary, unfinished approvals, persons in charge, removed organizations.
// Admins also get the user list (for the person-in-charge dropdowns).
function boot_(req, user) {
  const core = cached_('boot', function () {
    const s = subs_();
    const pitch = byKey_(feedbackRows_('Pitching'), 'Project Ref');
    const xlRows = byKey_(tabRows_('OrgPitching'), 'Org Ref'); // v2.21: Correct Excel finished (pitchDone_)
    const resub = byKey_(tabRows_('Resubmission'), 'Project Ref');
    const ph = phases_();
    const orgs = {};
    // pending = projects unfinished on Pitching or Re-submission; proposed / approved = budget totals (approved:
    // the Pitching tab's final approved budgets, null while none is set).
    // v2.10 adds: est = Estimated Approved budget (Pre-pitch approved budget, the proposed budget where empty),
    // pp / rp = projects unfinished on Pitching / Re-submission, ok = projects Approved at Re-submission, fin = their
    // pitched budgets (the final budget), ver / vers = submission versions (with their round code),
    // slots = the pitching slots of its projects.
    // v2.13: rounds = the Re-Submission round codes it submitted in, rs = how many.
    const pre = byKey_(feedbackRows_('PrePitch'), 'Project Ref');
    const org = function (ref) {
      return orgs[ref] || (orgs[ref] = { count: 0, pending: 0, at: '', people: [], proposed: 0, approved: null, est: 0, pp: 0, rp: 0, ok: 0, fin: null,
        ver: null, vers: [], rs: 0, rounds: [], slots: [], pr: 0 });
    };
    s.orgs.forEach(function (o) {
      const x = org(o['Org Ref']);
      x.count = Number(o['Project Count']) || 0;
      x.at = iso_(o['Submitted At']);
      x.ver = Number(o['Version']) || null;
    });
    s.log.forEach(function (r) {
      const a = r['Action']; const ref = r['Org Ref'];
      if ((a !== 'submit' && a !== 'resubmit') || !ORG_REF.test(String(ref))) return;
      const x = org(ref);
      x.vers.push({ round: roundOf_(r), v: Number(r['Version']) || null, at: iso_(r['Submitted At'] || r['Logged At'] || r['Timestamp'] || r['At']), kind: a,
        total: num_(r['Total Proposed Budget'] != null ? r['Total Proposed Budget'] : r['Total Budget']), n: Number(r['Project Count']) || null });
    });
    s.resubOrgs.forEach(function (o) {
      const x = org(o['Org Ref']); const c = roundOf_(o);
      if (x.rounds.indexOf(c) < 0) { x.rounds.push(c); x.rs = x.rounds.length; }
    });
    s.projects.forEach(function (p) {
      const x = org(p['Org Ref']); const ref = p['Project Ref'];
      const pendP = ph.pitching && !pitchDone_(pitch[ref], xlRows[p['Org Ref']]);
      const pendR = ph.resubmit && !resubDone_(resub[ref]);
      const pendPre = ph.prepitch && !preDone_(pre[ref]); // v2.22: pr = projects unfinished on Pre-pitch
      if (pendP || pendR || pendPre) x.pending++;
      if (pendPre) x.pr++;
      if (pendP) x.pp++;
      if (pendR) x.rp++;
      const prop = num_(p['Budget']) || 0;
      x.proposed += prop;
      const est = pre[ref] ? num_(pre[ref]['Approved Budget']) : null;
      x.est += est != null ? est : prop;
      const fin = pitch[ref] ? num_(pitch[ref]['Final Approved Budget']) : null;
      if (fin != null) x.approved = (x.approved || 0) + fin;
      if (resub[ref] && resub[ref]['Decision'] === 'Approved') { x.ok++; if (fin != null) x.fin = (x.fin || 0) + fin; }
    });
    schedule_().forEach(function (r) {
      const ref = String(r.ref).replace(/-P\d+$/, '');
      if (orgs[ref] && r.date) orgs[ref].slots.push([r.date, r.start, r.end]);
    });
    users_().forEach(function (u) { u.orgs.forEach(function (ref) { org(ref).people.push(u.email); }); });
    return { orgs: orgs, removed: hidden_(s.log), closed: closed_(), texts: texts_(), required: required_(), phases: phases_(), dates: phaseDates_(), link: externalLink_(), rounds: rounds_(), master: masterData_() };
  });
  // names: display name per email (set in the admin console); the site shows the email where none is set.
  const names = {};
  users_().forEach(function (u) { if (u.name) names[u.email] = u.name; });
  const out = { me: { email: user.email, role: user.role, owner: user.email === owner_(), control: canControl_(user), log: canLog_(user), case: canCase_(user) },
    orgs: core.orgs, removed: core.removed, closed: core.closed, texts: core.texts, required: core.required, phases: core.phases,
    dates: core.dates, link: core.link, rounds: core.rounds, master: core.master, names: names };
  // The person-in-charge picker (v2.10: Staff too).
  out.users = users_().filter(function (u) { return u.role; }).map(function (u) { return u.email; });
  return out;
}

// Detail page: everything the three tabs need, in one call.
function org_(req, user) {
  const ref = String(req.ref || '');
  if (!ORG_REF.test(ref)) throw new Error('Bad organization code');
  return cached_('org:' + ref, function () {
    const s = subs_();
    const o = s.orgs.filter(function (x) { return x['Org Ref'] === ref; })[0];
    const projects = s.projects.filter(function (p) { return p['Org Ref'] === ref; })
      .sort(function (a, b) { return Number(a['Project No']) - Number(b['Project No']); })
      .map(function (p) {
        return {
          ref: p['Project Ref'], name: p['Project Name'], budget: num_(p['Budget']),
          dates: String(p['Project Dates'] || '').split(/[,\s]+/).filter(function (d) { return /^\d{4}-\d{2}-\d{2}$/.test(d); }),
          docx: p['Proposal .docx'] || '', pdf: p['Proposal .pdf'] || '',
        };
      });
    const refs = projects.map(function (p) { return p.ref; });
    const pre = {};
    feedbackRows_('PrePitch').forEach(function (r) { if (refs.indexOf(r['Project Ref']) >= 0) pre[r['Project Ref']] = preOut_(r); });
    const pitch = {};
    feedbackRows_('Pitching').forEach(function (r) { if (refs.indexOf(r['Project Ref']) >= 0) pitch[r['Project Ref']] = pitchOut_(r); });
    const resub = {};
    resubRows_().forEach(function (r) { if (refs.indexOf(r['Project Ref']) >= 0) resub[r['Project Ref']] = resubOut_(r); });
    const slots = {};
    schedule_().forEach(function (r) { if (refs.indexOf(r.ref) >= 0) slots[r.ref] = r; });
    // Re-submitted data (v2.13): the organization's latest Re-Submission round and its projects, by Project Ref.
    const ro = s.resubOrgs.filter(function (x) { return x['Org Ref'] === ref; })
      .sort(function (a, b) { return orgKey_(a) < orgKey_(b) ? 1 : -1; })[0];
    const resubmitted = ro ? {
      round: roundOf_(ro), version: ro['Version'], at: iso_(ro['Submitted At']), total: num_(ro['Total Proposed Budget']), projects: {},
    } : null;
    if (ro) s.resubProjects.forEach(function (p) {
      if (orgKey_(p) !== orgKey_(ro)) return;
      resubmitted.projects[p['Project Ref']] = {
        name: p['Project Name'], budget: num_(p['Budget']), docx: p['Proposal .docx'] || '', pdf: p['Proposal .pdf'] || '',
        dates: String(p['Project Dates'] || '').split(/[,\s]+/).filter(function (d) { return /^\d{4}-\d{2}-\d{2}$/.test(d); }),
      };
    });
    return {
      org: o ? {
        at: iso_(o['Submitted At']), version: o['Version'], total: num_(o['Total Proposed Budget']),
        name: o['Submitted By'], position: o['Submitter Position'], phone: String(o['Telegram Phone'] || ''),
        emName: o['Emergency Contact'], emPosition: o['Emergency Position'], emPhone: String(o['Emergency Phone'] || ''),
        budgetForm: String(o['Budget Proposal Form (.xlsx)'] || ''), // Drive link, one per organization
        emails: emails_(o),
      } : null,
      projects: projects, pre: pre, pitch: pitch, resub: resub, resubmitted: resubmitted, slots: slots, orgPre: orgPreOut_(orgPreRow_(ref)),
      orgPitch: orgPitchOut_(orgPitchRow_(ref)),
      closed: closed_()[ref] || null, required: required_(), phases: phases_(),
      people: users_().filter(function (u) { return u.orgs.indexOf(ref) >= 0; }).map(function (u) { return u.email; }),
    };
  });
}

/* ---------- writes ---------- */

// One file into DRIVE_FOLDER_ID/<Org Ref>/ through this script (base64). Returns { file: { id, name } } for a
// following save. Since v2.9 the page uses it only when the direct upload (uploadStart_) fails.
function upload_(req, user) {
  const u = uploadCheck_(req, user);
  const bytes = Utilities.base64Decode(req.data || '');
  if (!bytes.length) throw new Error('Empty file');
  if (bytes.length > MAX_BYTES) throw new Error('File larger than 12 MB');
  const f = u.folder.createFile(Utilities.newBlob(bytes, KINDS[u.kind], u.driveName));
  return intoCard_(req, user, { file: { id: f.getId(), name: u.name } });
}

// Who may upload what, where: role, organization / project, case, phase, type. Returns the target folder, the type
// and the names. purpose 'form' (budget-form feedback) and 'excel' (Correct Excel file, v2.9) belong to an
// organization, 'feedback' and 'noted' to a project.
function uploadCheck_(req, user) {
  need_(user, 'Staff');
  const purpose = { feedback: 'feedback', noted: 'noted', excel: 'excel', form: 'form', docs: 'docs' }[req.purpose];
  if (!purpose) throw new Error('Bad purpose');
  const p = purpose === 'form' || purpose === 'excel' ? org__(req.org) : project_(req.ref);
  open_(p.org);
  const name = cleanName_(req.name);
  const kind = ((name.match(/\.([a-z0-9]+)$/i) || [])[1] || '').toLowerCase();
  if (!KINDS[kind] || req.mime !== KINDS[kind]) throw new Error('Only .docx, .pdf, .xlsx or .xls files');
  if (purpose !== 'form' && (purpose === 'excel' ? EXCEL.indexOf(kind) < 0 : EXCEL.indexOf(kind) >= 0)) throw new Error(purpose === 'excel' ? 'Only an Excel file (.xlsx or .xls) can go here' : 'Only .docx or .pdf files');
  if (kind === 'doc' && purpose !== 'noted') throw new Error('Only .docx or .pdf files');
  // only 'word' (v2.15, Noted documents) = .docx or .doc
  if (req.only && req.only !== 'excel' && (req.only === 'word' ? kind !== 'docx' && kind !== 'doc' : req.only !== kind)) {
    throw new Error(req.only === 'word' ? 'Only a Word file (.docx or .doc) can go here' : 'Only a .' + req.only + ' file can go here');
  }
  phaseOn_(purpose === 'feedback' || purpose === 'form' || purpose === 'docs' ? 'prepitch' : 'pitching');
  return { org: p.org, kind: kind, name: name, folder: child_(DriveApp.getFolderById(DRIVE_FOLDER_ID), p.org),
    driveName: (p.ref || p.org) + ' ' + purpose + ' — ' + name };
}

// Direct upload, step 1 (v2.9): a Drive resumable-upload session for one file, opened with this script's own token in
// the organization's folder. The page then PUTs the raw file to the returned URL (Drive allows it from the page's
// origin) and calls uploadDone. The session is for this one file and size only.
function uploadStart_(req, user) {
  const u = uploadCheck_(req, user);
  const size = Number(req.size);
  if (!(size > 0)) throw new Error('Empty file');
  if (size > MAX_BYTES) throw new Error('File larger than 12 MB');
  const origin = String(req.origin || '');
  if (!/^https:\/\/[\w.-]+$/.test(origin)) throw new Error('Bad origin');
  // Any failure here reads 'Drive upload could not start': the page then sends the file the old way (upload_).
  let res;
  try {
    res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&fields=id,name', {
      method: 'post', contentType: 'application/json; charset=UTF-8', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'X-Upload-Content-Type': KINDS[u.kind],
        'X-Upload-Content-Length': String(size), Origin: origin },
      payload: JSON.stringify({ name: u.driveName, parents: [u.folder.getId()], mimeType: KINDS[u.kind] }),
    });
  } catch (e) {
    throw new Error('Drive upload could not start (' + (e && e.message || e) + ')');
  }
  const h = res.getAllHeaders();
  const url = h.Location || h.location;
  if (res.getResponseCode() !== 200 || !url) throw new Error('Drive upload could not start (' + res.getResponseCode() + ')');
  return { url: url, name: u.name };
}

// Direct upload, step 2: the file the page sent. It must sit in the organization's folder (as every save checks again).
function uploadDone_(req, user) {
  need_(user, 'Staff');
  const p = req.purpose === 'form' || req.purpose === 'excel' ? org__(req.org) : project_(req.ref);
  const f = file_({ id: req.id, name: req.name }, p.org);
  if (DriveApp.getFileById(f.id).getSize() > MAX_BYTES) { DriveApp.getFileById(f.id).setTrashed(true); throw new Error('File larger than 12 MB'); }
  return intoCard_(req, user, { file: f });
}
// The editor's Save (v2.17): with card (its slot) and cardOrg, the uploaded file also goes into its card in this same
// call (saveMarked_, which checks the slot belongs to that organization), so Save needs one server call fewer.
function intoCard_(req, user, out) {
  const done = req.card ? Object.assign(out, saveMarked_({ org: req.cardOrg, slot: req.card, file: out.file }, user)) : out;
  logUnlocked_(req, user);
  return done;
}
// v2.19: the Excel editor's "Unlock cells". The page sends the cells unlocked for that edit (unlocked: "Summary!D12:D14,
// Notes!B5"); the saved file has them locked again. One row in the edit log of the organization's Excel box: the Correct
// Excel file (purpose 'excel') in Pitching_Log, the budget form (purpose 'form') in PrePitch_Log. Append only; a page
// from before v2.19 sends nothing, and nothing is written. Never fails the save: the file is already in place.
function logUnlocked_(req, user) {
  const lg = req.purpose === 'excel' ? 'Pitching_Log' : req.purpose === 'form' ? 'PrePitch_Log' : '';
  const list = text_(String(req.unlocked == null ? '' : req.unlocked).trim().replace(/[^A-Za-z0-9!:,' _\-.()&฀-๿]/g, '?'), 2000);
  if (!lg || !list) return;
  try {
    tab_(lg).appendRow([new Date(), user.email, '', org__(req.org).org, 'Unlocked cells', '', cell_(list)]);
    bump_(lg);
  } catch (e) { console.warn('logUnlocked_', e); }
}

function savePrePitch_(req, user) {
  need_(user, 'Staff');
  const p = project_(req.ref);
  open_(p.org);
  phaseOn_('prepitch');
  const d = req.data || {};
  const docxOk = yesNo_(d.docxOk);
  const pdfOk = yesNo_(d.pdfOk);
  const sh = tab_('PrePitch');
  const at = rowOf_(sh, p.ref);
  const old = (at && rowAt_(sh, at)) || demoRow_('PrePitch', p.ref) || {};
  const now = new Date();
  const row = {
    'Discretion Adjustment': keep_(d.disc, old['Discretion Adjustment'], 5000),
    'Finished At': old['Finished At'] || '', 'Finished By': old['Finished By'] || '',
    'Project Ref': p.ref, 'Org Ref': p.org, 'Project Name': p.name,
    'Approved Budget': money_(d.approvedBudget),
    'Docx Approved': docxOk, 'Docx Feedback File': docxOk === 'No' ? one_(file_(d.docxFile, p.org, 'docx')) : [],
    'PDF Approved': pdfOk, 'PDF Feedback File': pdfOk === 'No' ? one_(file_(d.pdfFile, p.org, 'pdf')) : [],
    'Feedback Note': text_(d.note, 5000), 'Updated At': now, 'Updated By': user.email,
    'Documents': (Array.isArray(d.docs) ? d.docs : []).slice(0, 30).map(function (f) { return file_(f, p.org); }).filter(Boolean),
  };
  const log = PRE_FIELDS.filter(function (k) { return logText_(old[k]) !== logText_(row[k]); })
    .map(function (k) { return [now, user.email, p.ref, p.org, k, cell_(logText_(old[k])), cell_(logText_(row[k]))]; });
  if (log.length) {
    fresh_(at && old, req.base);
    stillOpen_(p.org);
    saveRow_(sh, TABS.PrePitch, row, at);
    const lg = tab_('PrePitch_Log');
    log.forEach(function (r) { lg.appendRow(r); });
    bump_('PrePitch', 'PrePitch_Log');
  }
  return { pre: preOut_(log.length ? row : old), changed: log.length };
}

// Budget-form feedback (Pre-pitch, v2.7): one note + one file per organization. Each changed field is logged in
// PrePitch_Log with an empty Project Ref.
function saveOrgPrePitch_(req, user) {
  need_(user, 'Staff');
  const o = org__(req.org);
  open_(o.org);
  phaseOn_('prepitch');
  const d = req.data || {};
  const sh = tab_('OrgPrePitch');
  const at = rowOf_(sh, o.org);
  const old = (at && rowAt_(sh, at)) || {};
  const now = new Date();
  const row = {
    'Org Ref': o.org, 'Feedback Note': text_(d.note, 5000), 'Budget Form Feedback File': one_(file_(d.file, o.org)),
    'Updated At': now, 'Updated By': user.email,
  };
  const log = Object.keys(FORM_FIELDS).filter(function (k) { return logText_(old[k]) !== logText_(row[k]); })
    .map(function (k) { return [now, user.email, '', o.org, FORM_FIELDS[k], cell_(logText_(old[k])), cell_(logText_(row[k]))]; });
  if (log.length) {
    fresh_(at && old, req.base);
    stillOpen_(o.org);
    saveRow_(sh, TABS.OrgPrePitch, row, at);
    const lg = tab_('PrePitch_Log');
    log.forEach(function (r) { lg.appendRow(r); });
    bump_('OrgPrePitch', 'PrePitch_Log');
  }
  return { orgPre: orgPreOut_(log.length ? row : old), changed: log.length };
}

function savePitching_(req, user) {
  need_(user, 'Staff');
  const p = project_(req.ref);
  open_(p.org);
  phaseOn_('pitching');
  const d = req.data || {};
  // v2.15: at most one Word file (.docx / .doc) and one PDF; the newest of each kind wins.
  const noted = notedPair_((Array.isArray(d.noted) ? d.noted : []).slice(0, 30).map(function (f) {
    const k = notedKind_(f && f.name);
    return k ? file_(f, p.org, k) : null;
  }).filter(Boolean));
  // Correct Excel File stays empty on project rows since v2.9 (one per organization: saveOrgPitching_).
  const row = {
    'Project Ref': p.ref, 'Org Ref': p.org, 'Project Name': p.name, 'Summary': text_(d.summary, 20000),
    'Final Approved Budget': money_(d.finalBudget), 'Noted Documents': noted,
    'Updated At': new Date(), 'Updated By': user.email, 'Correct Excel File': [],
  };
  const sh = tab_('Pitching');
  const at = rowOf_(sh, p.ref);
  const old = (at && rowAt_(sh, at)) || demoRow_('Pitching', p.ref) || {};
  row['Finished At'] = old['Finished At'] || ''; row['Finished By'] = old['Finished By'] || '';
  row['Discretion Adjustment'] = keep_(d.disc, old['Discretion Adjustment'], 20000);
  const log = PITCH_FIELDS.filter(function (k) { return logText_(old[k]) !== logText_(row[k]); })
    .map(function (k) { return [row['Updated At'], user.email, p.ref, p.org, k, cell_(logText_(old[k])), cell_(logText_(row[k]))]; });
  if (!log.length) return { pitch: pitchOut_(old), changed: 0 };
  fresh_(at && old, req.base);
  stillOpen_(p.org);
  saveRow_(sh, TABS.Pitching, row, at);
  const lg = tab_('Pitching_Log');
  log.forEach(function (r) { lg.appendRow(r); });
  bump_('Pitching', 'Pitching_Log');
  return { pitch: pitchOut_(row), changed: log.length };
}

// Save in the editor (v2.16): the file saved from the editor goes straight into its card, with the card's other
// answers as saved on the site (a card's unsaved edits in an open organization tab stay unsaved there).
// slot 'xl' = the Correct Excel file; 'noted:<ref>[:pdf|docx]' = that project's Noted Word file or PDF.
function saveMarked_(req, user) {
  const slot = String(req.slot || '');
  if (slot === 'xl') return saveOrgPitching_({ org: req.org, data: { excel: req.file } }, user);
  // Pre-pitch (v2.21): the budget-form feedback file (its note kept), or a card's .docx / PDF feedback file. A
  // feedback file sits under a No, so the answer becomes No; the card's other answers stay as saved.
  if (slot === 'form') return saveOrgPrePitch_({ org: req.org, data: { note: orgPreOut_(orgPreRow_(org__(req.org).org)).note, file: req.file } }, user);
  const pm = slot.match(/^pre:([^:]+):(pdf|docx)$/);
  if (pm) {
    const pp = project_(pm[1]);
    if (pp.org !== String(req.org || '')) throw new Error('Bad slot');
    const psh = tab_('PrePitch'); const pat = rowOf_(psh, pp.ref);
    const w = preOut_((pat && rowAt_(psh, pat)) || demoRow_('PrePitch', pp.ref) || {});
    const d = { approvedBudget: w.approvedBudget, docxOk: w.docxOk, docxFile: w.docxFile, pdfOk: w.pdfOk, pdfFile: w.pdfFile, note: w.note, docs: w.docs };
    if (pm[2] === 'pdf') { d.pdfOk = 'No'; d.pdfFile = req.file; } else { d.docxOk = 'No'; d.docxFile = req.file; }
    return savePrePitch_({ ref: pp.ref, data: d }, user);
  }
  // v2.21: 'doc:<ref>:<id>' = a file in a card's Documents, edited: the edited file is added right after it as
  // "<name> - edited.<ext>" (the original stays); the card's other answers stay as saved.
  const dm = slot.match(/^doc:([^:]+):([\w-]{10,})$/);
  if (dm) {
    const dp = project_(dm[1]);
    if (dp.org !== String(req.org || '')) throw new Error('Bad slot');
    const dsh = tab_('PrePitch'); const dat = rowOf_(dsh, dp.ref);
    const dw = preOut_((dat && rowAt_(dsh, dat)) || demoRow_('PrePitch', dp.ref) || {});
    const i = dw.docs.map(function (f) { return f.id; }).indexOf(dm[2]);
    if (i < 0) throw new Error('That document is no longer in this project’s Documents');
    if (!req.file || !req.file.id) throw new Error('No file');
    const orig = dw.docs[i].name; const ext = (orig.match(/\.[a-z0-9]+$/i) || [''])[0];
    const kind = (String(req.file.name || '').match(/\.[a-z0-9]+$/i) || [''])[0];
    const added = { id: req.file.id, name: cleanName_(orig.slice(0, orig.length - ext.length) + ' - edited' + (kind || ext)) };
    const docs = dw.docs.slice(0, i + 1).concat([added], dw.docs.slice(i + 1).filter(function (f) { return f.id !== added.id; }));
    return savePrePitch_({ ref: dp.ref, data: { approvedBudget: dw.approvedBudget, docxOk: dw.docxOk, docxFile: dw.docxFile, pdfOk: dw.pdfOk, pdfFile: dw.pdfFile, note: dw.note, docs: docs } }, user);
  }
  const m = slot.match(/^noted:([^:]+)(?::(pdf|docx))?$/);
  if (!m) throw new Error('Bad slot');
  const p = project_(m[1]);
  if (p.org !== String(req.org || '')) throw new Error('Bad slot');
  const sh = tab_('Pitching');
  const at = rowOf_(sh, p.ref);
  const was = pitchOut_((at && rowAt_(sh, at)) || demoRow_('Pitching', p.ref) || {});
  const k = notedKind_(req.file && req.file.name);
  if (!k) throw new Error('Noted documents must be Word or PDF files');
  const noted = was.noted.filter(function (f) { return notedKind_(f.name) !== k; }).concat([req.file]);
  return savePitching_({ ref: p.ref, data: { summary: was.summary, finalBudget: was.finalBudget, noted: noted } }, user);
}

// Carry on to Pitching (v2.21): a saved Pre-pitch file is copied into the Pitching slot of the same kind, where it can
// be marked up further. kind 'docx' / 'pdf' (project card): the project's Docx / PDF feedback file, else the newest
// file of that kind in its Documents; kind 'xlsx' (org): the budget-form feedback file when it is .xlsx / .xls, into
// the organization's Correct Excel file. The source comes from the Sheet, never from the page, and is not changed: the
// copy is a new Drive file (a PDF's marks are kept per file id, so the two phases don't share them). Replaces the
// slot's file (the page asks first); the old one stays in Drive. Same checks as an upload into Pitching.
function carryToPitching_(req, user) {
  need_(user, 'Staff');
  const kind = { docx: 'word', pdf: 'pdf', xlsx: 'excel' }[req.kind];
  if (!kind) throw new Error('Bad file kind');
  const p = kind === 'excel' ? org__(req.org) : project_(req.ref);
  open_(p.org);
  phaseOn_('pitching');
  // The files that may be carried (v2.21: the page picks one of them by id, src; without src, the last one).
  let list = [];
  if (kind === 'excel') {
    const f = orgPreOut_(orgPreRow_(p.org)).file;
    if (f && /\.xlsx?$/i.test(f.name)) list = [f];
  } else {
    const sh = tab_('PrePitch'); const at = rowOf_(sh, p.ref);
    const pre = preOut_((at && rowAt_(sh, at)) || {});
    const own = kind === 'pdf' ? pre.pdfFile : pre.docxFile;
    list = [own].concat(pre.docs).filter(function (f) { return f && f.id && notedKind_(f.name) === kind; });
  }
  const src = req.src ? list.filter(function (f) { return f.id === String(req.src); })[0] : list[list.length - 1];
  if (!src) throw new Error(req.src ? 'That file is not a saved Pre-pitch file of this project' : 'No saved Pre-pitch file of this kind to carry on');
  const checked = file_(src, p.org, kind === 'excel' ? null : kind);
  const it = DriveApp.getFileById(checked.id);
  if (it.getSize() > MAX_BYTES) throw new Error('This file is over 12 MB, so it cannot be carried on. Upload it in Pitching instead.');
  const folder = child_(DriveApp.getFolderById(DRIVE_FOLDER_ID), p.org);
  // v2.21: a name the site made earlier ("<ref> noted — …") loses that prefix, so prefixes don't pile up.
  const name = siteName_(checked.name);
  const copy = it.makeCopy((p.ref || p.org) + ' ' + (kind === 'excel' ? 'excel' : 'noted') + ' — ' + name, folder);
  const file = { id: copy.getId(), name: name };
  const slot = kind === 'excel' ? 'xl' : 'noted:' + p.ref + ':' + (kind === 'pdf' ? 'pdf' : 'docx');
  return Object.assign({ file: file, slot: slot }, saveMarked_({ org: p.org, slot: slot, file: file }, user));
}

// Carry notes to Pitching (v2.22): the saved Pre-pitch note's sections 1 / 2 go into the Pitching Summary's sections
// 1 / 2, read from the Sheet (never from the page). mode 'append' adds after a blank line, 'replace' overwrites; an
// empty Pre-pitch section leaves its Pitching section as it is. Saved through savePitching_ (logged, same checks).
function carryNotesToPitching_(req, user) {
  need_(user, 'Staff');
  if (req.mode !== 'append' && req.mode !== 'replace') throw new Error('Bad mode');
  const p = project_(req.ref);
  if (p.org !== String(req.org || '')) throw new Error('Bad project');
  open_(p.org);
  phaseOn_('pitching');
  const psh = tab_('PrePitch'); const pat = rowOf_(psh, p.ref);
  const pre = preOut_((pat && rowAt_(psh, pat)) || {});
  if (!noted_(pre.note, pre.disc)) throw new Error('No saved Pre-pitch note to carry on');
  const sh = tab_('Pitching'); const at = rowOf_(sh, p.ref);
  const was = pitchOut_((at && rowAt_(sh, at)) || demoRow_('Pitching', p.ref) || {});
  const join = function (old, add) {
    if (!String(add).trim()) return old;
    return text_(req.mode === 'append' && String(old).trim() ? old + '\n\n' + add : add, 20000);
  };
  return savePitching_({ ref: p.ref, data: { summary: join(was.summary, pre.note), disc: join(was.disc, pre.disc),
    finalBudget: was.finalBudget, noted: was.noted } }, user);
}

// "Mark as finished" on a Pitching card (v2.16): the staff confirm the project is finished; finished = false undoes it.
// The card's answers and its Updated At stay as they are; the change is logged in Pitching_Log.
function setFinished_(req, user) {
  need_(user, 'Staff');
  const p = project_(req.ref);
  open_(p.org);
  phaseOn_('pitching');
  const sh = tab_('Pitching');
  const at = rowOf_(sh, p.ref);
  const old = (at && rowAt_(sh, at)) || demoRow_('Pitching', p.ref) || {};
  const now = new Date();
  const was = old['Finished At'] ? 'Yes' : '';
  const is = req.finished === true ? 'Yes' : '';
  if (was === is) return { pitch: pitchOut_(old), changed: 0 };
  if (is && pitchMissing_(old)) throw new Error('Save the required answers first'); // v2.22: the page checks too
  const row = {
    'Project Ref': p.ref, 'Org Ref': p.org, 'Project Name': p.name, 'Summary': old['Summary'] || '',
    'Final Approved Budget': old['Final Approved Budget'] == null ? '' : old['Final Approved Budget'], 'Noted Documents': files_(old['Noted Documents']),
    'Updated At': old['Updated At'] || '', 'Updated By': old['Updated By'] || '', 'Correct Excel File': [],
    'Finished At': is ? now : '', 'Finished By': is ? user.email : '', 'Discretion Adjustment': old['Discretion Adjustment'] || '',
  };
  stillOpen_(p.org);
  saveRow_(sh, TABS.Pitching, row, at);
  tab_('Pitching_Log').appendRow([now, user.email, p.ref, p.org, 'Finished', was, is]);
  bump_('Pitching', 'Pitching_Log');
  return { pitch: pitchOut_(row), changed: 1 };
}

// "Mark as done" on a Pre-pitch card (v2.22), as setFinished_ for Pitching: logged in PrePitch_Log.
function setPreFinished_(req, user) {
  need_(user, 'Staff');
  const p = project_(req.ref);
  open_(p.org);
  phaseOn_('prepitch');
  const sh = tab_('PrePitch');
  const at = rowOf_(sh, p.ref);
  const old = (at && rowAt_(sh, at)) || demoRow_('PrePitch', p.ref) || {};
  const now = new Date();
  const was = old['Finished At'] ? 'Yes' : '';
  const is = req.finished === true ? 'Yes' : '';
  if (was === is) return { pre: preOut_(old), changed: 0 };
  if (is && preMissing_(old)) throw new Error('Save the required answers first');
  const row = Object.assign({}, old, {
    'Project Ref': p.ref, 'Org Ref': p.org, 'Project Name': p.name,
    'Docx Feedback File': files_(old['Docx Feedback File']), 'PDF Feedback File': files_(old['PDF Feedback File']), 'Documents': files_(old['Documents']),
    'Finished At': is ? now : '', 'Finished By': is ? user.email : '',
  });
  stillOpen_(p.org);
  saveRow_(sh, TABS.PrePitch, row, at);
  tab_('PrePitch_Log').appendRow([now, user.email, p.ref, p.org, 'Finished', was, is]);
  bump_('PrePitch', 'PrePitch_Log');
  return { pre: preOut_(row), changed: 1 };
}

// Correct Excel file (Pitching, v2.9): one per organization. A change is logged in Pitching_Log with an empty
// Project Ref, like the budget-form feedback in PrePitch_Log.
function saveOrgPitching_(req, user) {
  need_(user, 'Staff');
  const o = org__(req.org);
  open_(o.org);
  phaseOn_('pitching');
  const d = req.data || {};
  const excel = file_(d.excel, o.org);
  if (excel && [KINDS.xlsx, KINDS.xls].indexOf(DriveApp.getFileById(excel.id).getMimeType()) < 0) throw new Error('Correct Excel file must be .xlsx or .xls');
  const sh = tab_('OrgPitching');
  const at = rowOf_(sh, o.org);
  const old = (at && rowAt_(sh, at)) || {};
  const now = new Date();
  const row = { 'Org Ref': o.org, 'Correct Excel File': one_(excel), 'Updated At': now, 'Updated By': user.email,
    'Finished At': old['Finished At'] || '', 'Finished By': old['Finished By'] || '' }; // a new file keeps the mark (as a project's answers do)
  if (logText_(old['Correct Excel File']) === logText_(row['Correct Excel File'])) return { orgPitch: orgPitchOut_(at ? old : null), changed: 0 };
  fresh_(at && old, req.base);
  stillOpen_(o.org);
  saveRow_(sh, TABS.OrgPitching, row, at);
  tab_('Pitching_Log').appendRow([now, user.email, '', o.org, 'Correct Excel file', cell_(logText_(old['Correct Excel File'])), cell_(logText_(row['Correct Excel File']))]);
  bump_('OrgPitching', 'Pitching_Log');
  return { orgPitch: orgPitchOut_(row), changed: 1 };
}

// "Mark as finished" on the Correct Excel box (v2.21), like setFinished_ for a project: needs a saved file; logged in
// Pitching_Log with an empty Project Ref. finished = false undoes it.
function setOrgFinished_(req, user) {
  need_(user, 'Staff');
  const o = org__(req.org);
  open_(o.org);
  phaseOn_('pitching');
  const sh = tab_('OrgPitching');
  const at = rowOf_(sh, o.org);
  const old = (at && rowAt_(sh, at)) || {};
  const is = req.finished === true ? 'Yes' : '';
  if (is && !files_(old['Correct Excel File']).length) throw new Error('Save a Correct Excel file first');
  const was = old['Finished At'] ? 'Yes' : '';
  if (was === is) return { orgPitch: orgPitchOut_(at ? old : null), changed: 0 };
  const now = new Date();
  const row = { 'Org Ref': o.org, 'Correct Excel File': files_(old['Correct Excel File']), 'Updated At': old['Updated At'] || '', 'Updated By': old['Updated By'] || '',
    'Finished At': is ? now : '', 'Finished By': is ? user.email : '' };
  stillOpen_(o.org);
  saveRow_(sh, TABS.OrgPitching, row, at);
  tab_('Pitching_Log').appendRow([now, user.email, '', o.org, 'Correct Excel finished', was, is]);
  bump_('OrgPitching', 'Pitching_Log');
  return { orgPitch: orgPitchOut_(row), changed: 1 };
}

// Re-submission decision for one project: 'Approved', 'Not Approved' or '' (cleared).
function saveResubmit_(req, user) {
  need_(user, 'Staff');
  const p = project_(req.ref);
  open_(p.org);
  phaseOn_('resubmit');
  const decision = String(req.decision || '');
  if (decision && decision !== 'Approved' && decision !== 'Not Approved') throw new Error('Decision must be Approved or Not Approved');
  const now = new Date();
  const sh = tab_('Resubmission');
  const at = rowOf_(sh, p.ref);
  const was = at ? rowAt_(sh, at) : null;
  const old = was ? String(was['Decision'] || '') : '';
  const oldFb = was ? String(was['Feedback'] || '') : '';
  const oldDisc = was ? String(was['Discretion Adjustment'] || '') : '';
  // v2.10: Not Approved needs written feedback; any other decision clears it. v2.22: section 1 or 2 is enough.
  const no = decision === 'Not Approved';
  const feedback = no ? text_(req.feedback, 2000).trim() : '';
  const disc = no ? keep_(req.disc, oldDisc, 2000).trim() : '';
  if (no && !feedback && !disc) throw new Error('Write feedback for a Not Approved project');
  const row = { 'Project Ref': p.ref, 'Org Ref': p.org, 'Project Name': p.name, 'Decision': decision, 'Updated At': now, 'Updated By': user.email, 'Feedback': feedback, 'Discretion Adjustment': disc };
  if (old !== decision || oldFb !== feedback || oldDisc !== disc) fresh_(was, req.base);
  stillOpen_(p.org);
  saveRow_(sh, TABS.Resubmission, row, at);
  const changes = [];
  if (old !== decision) changes.push([now, user.email, p.ref, p.org, 'Decision', old, decision]);
  if (oldFb !== feedback) changes.push([now, user.email, p.ref, p.org, 'Feedback', cell_(oldFb), cell_(feedback)]);
  if (oldDisc !== disc) changes.push([now, user.email, p.ref, p.org, 'Discretion Adjustment', cell_(oldDisc), cell_(disc)]);
  if (changes.length) resubLog_(changes);
  bump_('Resubmission', 'Resubmission_Log');
  return { resub: resubOut_(row) };
}

// Resubmission rows, read once per request.
function resubRows_() { return tabRows_('Resubmission'); }
// Settings rows (allocated budget, required questions, phases, extra tab).
function settings_() { return tabRows_('Settings'); }

function resubOut_(r) { return { decision: r['Decision'] || '', feedback: String(r['Feedback'] || ''), disc: String(r['Discretion Adjustment'] || ''), at: iso_(r['Updated At']), by: r['Updated By'] || '' }; }

/* ---------- dashboard ---------- */

// Every project of the organizations on the list (removed ones left out) with its budget at each stage:
// budget (proposed), approved (Pre-pitch approved budget), pitched (Pitching final approved budget), decision
// (Re-submission). null = not set yet. The page adds them up and lists them. Plus the allocated budget.
function dashboard_(req, user) {
  return cached_('dash', function () {
    const s = subs_();
    const removed = hidden_(s.log);
    const money = function (name, col) {
      const out = {};
      feedbackRows_(name).forEach(function (r) { const v = num_(r[col]); if (v != null) out[r['Project Ref']] = v; });
      return out;
    };
    const approved = money('PrePitch', 'Approved Budget');
    const pitched = money('Pitching', 'Final Approved Budget');
    const decision = {};
    tabRows_('Resubmission').forEach(function (r) { if (r['Decision']) decision[r['Project Ref']] = r['Decision']; });
    const or = function (o, k) { return k in o ? o[k] : null; };
    return {
      allocated: allocated_(),
      projects: s.projects.filter(function (p) { return removed.indexOf(p['Org Ref']) < 0; }).map(function (p) {
        const ref = p['Project Ref'];
        return { ref: ref, org: p['Org Ref'], name: p['Project Name'], budget: num_(p['Budget']) || 0,
          approved: or(approved, ref), pitched: or(pitched, ref), decision: decision[ref] || '' };
      }),
    };
  });
}

function allocated_() {
  const r = settings_().filter(function (x) { return x['Key'] === 'Allocated Budget'; })[0];
  return r ? num_(r['Value']) : null;
}

// PDF editor defaults (v2.13, Settings "Markup Defaults": JSON { size, textColor, shapeColor, font }): new text
// boxes start at this size, colour and font; new shapes (draw, line, arrow, rectangle) at shapeColor. size falls
// back to the v2.12 key "Markup Text Size". Keep MARKUP_FONTS in step with public/js/markup-fonts.js.
const MARKUP_FONTS = ['LINE Seed Sans TH', 'TH Sarabun New', 'TH SarabunPSK', 'Angsana New'];
const HEX_COLOR = /^#[0-9a-f]{6}$/i;
// v2.21: word { same, size, textColor, shapeColor, font }: the Word editor's own defaults; same (the default) = the
// PDF editor's. markupDefaults_('docx') gives the set the Word editor uses.
function markupDefaults_(kind) {
  const get = function (k) { const r = settings_().filter(function (x) { return x['Key'] === k; })[0]; return r ? r['Value'] : ''; };
  const v = parse_(String(get('Markup Defaults'))) || {};
  const size = Number(v.size != null ? v.size : get('Markup Text Size'));
  const pdf = cleanDefaults_(v, size);
  const w = v.word || {};
  const word = w.same === false ? cleanDefaults_(w, Number(w.size)) : pdf;
  if (kind === 'docx') return word;
  return Object.assign({}, pdf, { word: Object.assign({ same: w.same !== false }, word) });
}
function cleanDefaults_(v, size) {
  return {
    size: size >= 6 && size <= 72 ? size : 11,
    textColor: HEX_COLOR.test(v.textColor) ? v.textColor : '#990000',
    shapeColor: HEX_COLOR.test(v.shapeColor) ? v.shapeColor : '#990000',
    font: MARKUP_FONTS.indexOf(v.font) >= 0 ? v.font : MARKUP_FONTS[0],
  };
}
function checkDefaults_(v) {
  const size = Math.round(Number(v.size));
  if (!(size >= 6 && size <= 72)) throw new Error('Text size must be 6 to 72 pt');
  if (!HEX_COLOR.test(v.textColor) || !HEX_COLOR.test(v.shapeColor)) throw new Error('Bad colour');
  if (MARKUP_FONTS.indexOf(v.font) < 0) throw new Error('Unknown font');
  return { size: size, textColor: v.textColor.toLowerCase(), shapeColor: v.shapeColor.toLowerCase(), font: v.font };
}
function saveMarkupDefaults_(req, user) {
  need_(user, 'Chief');
  const out = checkDefaults_(req.defaults || {});
  const old = markupDefaults_().word;
  const w = req.word || old; // an older page sends no word part: it stays as it was
  out.word = w.same === false ? Object.assign({ same: false }, checkDefaults_(w)) : { same: true };
  setSetting_('Markup Defaults', JSON.stringify(out), user);
  const pdf = { size: out.size, textColor: out.textColor, shapeColor: out.shapeColor, font: out.font };
  return { markup: Object.assign({}, pdf, { word: out.word.same ? Object.assign({ same: true }, pdf) : out.word }) };
}

// Allocated budget (กรอบงบประมาณ): Admins and Chiefs. Empty = not set.
function saveAllocated_(req, user) {
  need_(user, 'Chief');
  const v = money_(req.allocated);
  setSetting_('Allocated Budget', v, user);
  return { allocated: v === '' ? null : v };
}

// One Settings row (Key | Value | Updated At | Updated By), written over the same key or appended.
function setSetting_(key, value, user) {
  locked_(function () {
    const sh = tab_('Settings');
    const keys = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(function (x) { return x[0]; }) : [];
    const i = keys.indexOf(key);
    sh.getRange(i >= 0 ? i + 2 : sh.getLastRow() + 1, 1, 1, 4).setValues([[key, value, new Date(), user.email]]);
    bump_('Settings');
  });
}

/* ---------- closed organizations ---------- */

// Closed organizations: { 'RS-ART-03': { at, by } }. No row, or Status other than Closed = Unclosed.
function closed_() {
  return memo_('closed', function () {
    const out = {};
    tabRows_('OrgStatus').forEach(function (r) { if (r['Status'] === 'Closed') out[r['Org Ref']] = { at: iso_(r['Updated At']), by: r['Updated By'] || '' }; });
    return out;
  });
}
// Writes to a closed organization's projects are refused, whoever asks.
function open_(orgRef) { if (closed_()[orgRef]) throw new Error('This organization is closed. Its data cannot be changed.'); }
// L8 (v2.8): the same check read from the Sheet itself right before a write (closed_ can be a few seconds old).
function stillOpen_(orgRef) {
  const sh = tab_('OrgStatus');
  const at = rowOf_(sh, orgRef);
  if (at && sh.getRange(at, TABS.OrgStatus.indexOf('Status') + 1).getValue() === 'Closed') throw new Error('This organization is closed. Its data cannot be changed.');
}

// L1 (v2.8): refuses a save when the row (`now`, read from the Sheet; null = none yet) changed after the page loaded
// it. base = the Updated At the page had ('' = no row). Requests without a base (pages from before v2.8) skip it.
// A second of slack: the Sheet may round the stored time.
function fresh_(now, base) {
  if (base === undefined || !now) return;
  const t = Date.parse(iso_(now['Updated At']));
  const b = Date.parse(String(base || ''));
  if (isNaN(t) || (!isNaN(b) && Math.abs(t - b) < 1000)) return;
  throw new Error('CONFLICT:' + JSON.stringify({ by: String(now['Updated By'] || ''), at: iso_(now['Updated At']) }));
}

// Close / open a case (top of the Re-submission tab): Admins, Chiefs and Data team staff (v2.11).
function canCase_(user) { return RANK[user.role] >= RANK.Chief || user.role === DATA_TEAM; }
function setOrgStatus_(req, user) {
  if (!canCase_(user)) throw new Error('Only Admins, Chiefs and Data team staff can close or open a case');
  const ref = String(req.ref || '');
  if (!ORG_REF.test(ref)) throw new Error('Bad organization code');
  const closing = req.closed === true;
  // L9 (v2.8): opening a closed case again needs a reason; it goes into Resubmission_Log.
  const reason = text_(req.reason, 500).trim();
  // A case closes only when every project in the latest submission is Approved on Re-submission.
  if (closing) {
    const decided = byKey_(tabRows_('Resubmission'), 'Project Ref');
    const left = subs_().projects.filter(function (p) { return p['Org Ref'] === ref && (decided[p['Project Ref']] || {})['Decision'] !== 'Approved'; });
    if (left.length) throw new Error('Every project must be Approved before the case can be closed (' + left.length + ' not Approved).');
  }
  const now = new Date();
  locked_(function () {
    const sh = tab_('OrgStatus');
    const refs = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(function (x) { return x[0]; }) : [];
    const i = refs.indexOf(ref);
    const was = i >= 0 && sh.getRange(i + 2, 2).getValue() === 'Closed' ? 'Closed' : 'Open';
    if (was === 'Closed' && !closing && !reason) throw new Error('Give a reason for opening the case again.');
    sh.getRange(i >= 0 ? i + 2 : sh.getLastRow() + 1, 1, 1, 4).setValues([[ref, closing ? 'Closed' : 'Unclosed', now, user.email]]);
    if (was !== (closing ? 'Closed' : 'Open')) resubLog_([[now, user.email, '', ref, 'Case', was, closing ? 'Closed' : 'Open — ' + reason]]);
    bump_('OrgStatus', 'Resubmission_Log');
  });
  return { closed: closing ? { at: now.toISOString(), by: user.email } : null };
}

/* ---------- Owner: site text and required questions ---------- */

// Control tab: the Owner and Data team staff. Edit log: Admins and Data team staff.
function canControl_(user) { return user.email === owner_() || user.role === DATA_TEAM; }
function canLog_(user) { return user.role === 'Admin' || user.role === DATA_TEAM; }
function needControl_(user) { if (!canControl_(user)) throw new Error('Only the Owner and Data team staff can do this'); }

/* ---------- master data (v2.20, F4) ----------
 * The MasterData tab: one row per campus, category or organization. The site's built-in copy (public/js/masterdata.js,
 * copied by hand from the pitching repo) seeds it from Control ("Copy the built-in list") and is used while the tab is
 * empty, so nothing changes until the first save. Organizations added in the pitching app reach the repo file late
 * or never; here the Data team adds them themselves.
 */
const MASTER_KINDS = { Campus: 'campuses', Category: 'categories', Organization: 'orgs' };
const ORG_TYPES = ['CLUB', 'IND', 'OTH'];
const activeVal_ = function (v) { return !(v === false || /^(false|no|0|n)$/i.test(String(v == null ? '' : v).trim())); };

// { campuses, categories, orgs, at, by } from the tab, or null when it has no rows (the site keeps its built-in lists).
// fresh: read the Sheet itself, not the cache (saves check against it under the lock).
function masterData_(fresh) {
  const rows = fresh ? rows_(tab_('MasterData')) : tabRows_('MasterData');
  const txt = function (v) { const t = String(v == null ? '' : v); return /^'[=+\-@]/.test(t) ? t.slice(1) : t; }; // a name kept as text by cell_
  const out = { campuses: [], categories: [], orgs: [], at: '', by: '' };
  rows.forEach(function (r) {
    const k = MASTER_KINDS[String(r['Kind'] || '').trim()]; const code = String(r['Code'] || '').trim();
    if (!k || !code) return;
    const o = { code: code, en: txt(r['EN']), th: txt(r['TH']), active: activeVal_(r['Active']) };
    if (k === 'orgs') { o.type = String(r['Type'] || ''); o.campus = String(r['Campus'] || ''); o.category = String(r['Category'] || ''); }
    out[k].push(o);
    const at = iso_(r['Updated At']);
    if (at > out.at) { out.at = at; out.by = String(r['Updated By'] || ''); }
  });
  return out.orgs.length ? out : null;
}

// Replaces the whole MasterData tab with the lists sent (Control). Codes as the pitching site writes them: campus AA,
// category AAA, organization AA-AAA-00; each code once; an organization's campus and category must be on the lists.
// An organization's code is not checked against its campus and category (some moved category and kept their code).
function saveMasterData_(req, user) {
  needControl_(user);
  const m = req.master || {};
  const list = function (v) { return Array.isArray(v) ? v : []; };
  const camps = list(m.campuses); const cats = list(m.categories); const orgs = list(m.orgs);
  if (camps.length + cats.length + orgs.length > 3000) throw new Error('Too many rows');
  if (!camps.length || !cats.length || !orgs.length) throw new Error('Master data needs at least one campus, one category and one organization.');
  const seen = {}; const now = new Date(); const rows = [];
  const base = function (kind, o, re) {
    const code = String(o && o.code || '').trim().toUpperCase();
    const en = text_(o.en, 300).trim(); const th = text_(o.th, 300).trim();
    if (!re.test(code)) throw new Error('Bad code (' + kind + '): ' + (code || '(empty)'));
    if (seen[kind + ':' + code]) throw new Error('Repeated code: ' + code);
    seen[kind + ':' + code] = true;
    if (!en && !th) throw new Error('Name missing: ' + code);
    if (/[<>]/.test(en + th)) throw new Error('Names cannot contain < or >: ' + code);
    return { code: code, en: en || th, th: th || en, active: o.active !== false };
  };
  camps.forEach(function (o) { const b = base('Campus', o, /^[A-Z]{2}$/); rows.push(['Campus', b.code, cell_(b.en), cell_(b.th), '', '', '', b.active, now, user.email]); });
  cats.forEach(function (o) { const b = base('Category', o, /^[A-Z]{3}$/); rows.push(['Category', b.code, cell_(b.en), cell_(b.th), '', '', '', b.active, now, user.email]); });
  orgs.forEach(function (o) {
    const b = base('Organization', o, ORG_REF);
    const type = String(o.type || '').trim().toUpperCase(); const campus = String(o.campus || '').trim().toUpperCase(); const cat = String(o.category || '').trim().toUpperCase();
    if (ORG_TYPES.indexOf(type) < 0) throw new Error('Type must be ' + ORG_TYPES.join(', ') + ': ' + b.code);
    if (!seen['Campus:' + campus]) throw new Error('Campus ' + (campus || '(empty)') + ' is not on the campus list: ' + b.code);
    if (!seen['Category:' + cat]) throw new Error('Category ' + (cat || '(empty)') + ' is not on the category list: ' + b.code);
    rows.push(['Organization', b.code, cell_(b.en), cell_(b.th), type, campus, cat, b.active, now, user.email]);
  });
  locked_(function () {
    // Integrity, under the lock: (1) someone else saved after this page loaded (req.base = the at it loaded) →
    // nothing is written and the page says who and when; (2) a code already in the Sheet must still be there
    // (projects and feedback are filed under it; untick Active instead); (3) codes and names are stored as plain
    // text, so Sheets never turns them into numbers or dates; (4) the rows are read back, and if they differ from
    // what was sent the old rows are put back.
    const cur = masterData_(true);
    if ((cur ? cur.at : '') !== String(req.base || '')) throw new Error('CONFLICT:' + JSON.stringify({ by: cur ? cur.by : '', at: cur ? cur.at : '' }));
    if (cur) {
      const lost = [];
      [['Campus', cur.campuses], ['Category', cur.categories], ['Organization', cur.orgs]].forEach(function (p) {
        p[1].forEach(function (o) { if (!seen[p[0] + ':' + o.code]) lost.push(o.code); });
      });
      if (lost.length) throw new Error('These codes are in the Sheet and cannot be removed (untick Active instead): ' + lost.join(', '));
    }
    const sh = tab_('MasterData'); const n = TABS.MasterData.length;
    const oldN = Math.max(0, sh.getLastRow() - 1);
    const old = oldN ? sh.getRange(2, 1, oldN, n).getValues() : [];
    const put = function (vals) {
      const last = Math.max(0, sh.getLastRow() - 1);
      if (last) sh.getRange(2, 1, last, n).clearContent();
      if (vals.length) { sh.getRange(2, 2, vals.length, 6).setNumberFormat('@'); sh.getRange(2, 1, vals.length, n).setValues(vals); }
    };
    put(rows);
    SpreadsheetApp.flush();
    const back = sh.getRange(2, 1, rows.length, 8).getValues();
    const same = function (a, b) { a = String(a); b = String(b); return a === b || a === b.replace(/^'/, ''); };
    const bad = sh.getLastRow() - 1 !== rows.length || rows.some(function (r, i) {
      for (let c = 0; c < 7; c++) if (!same(back[i][c], r[c])) return true;
      return activeVal_(back[i][7]) !== r[7];
    });
    if (bad) {
      put(old); SpreadsheetApp.flush(); bump_('MasterData');
      throw new Error('The Sheet did not keep the rows as sent, so the previous master data was put back. Nothing changed.');
    }
    bump_('MasterData');
  });
  return { master: masterData_() };
}

// The Owner's site text: { 'Built-in English line': { en, th } } (empty = keep the built-in line).
function texts_() {
  const out = {};
  tabRows_('Texts').forEach(function (r) {
    const en = String(r['EN'] || ''); const th = String(r['TH'] || '');
    if (en || th) out[String(r['Key'])] = { en: en, th: th };
  });
  return out;
}

// Replaces the whole Texts tab with the lines sent. No < or > (the site puts these lines into its pages).
function saveTexts_(req, user) {
  needControl_(user);
  const list = Array.isArray(req.texts) ? req.texts : [];
  if (list.length > 3000) throw new Error('Too many lines');
  const now = new Date();
  const seen = {};
  const rows = list.map(function (t) {
    const key = text_(t.key, 1000); const en = text_(t.en, 2000).trim(); const th = text_(t.th, 2000).trim();
    if (!key || seen[key]) throw new Error('Bad or repeated line: ' + key);
    seen[key] = true;
    if (/[<>]/.test(en + th)) throw new Error('Text cannot contain < or >: ' + key);
    return [cell_(key), cell_(en), cell_(th), now, user.email];
  }).filter(function (r) { return r[1] !== '' || r[2] !== ''; });
  locked_(function () {
    const sh = tab_('Texts');
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, TABS.Texts.length).clearContent();
    if (rows.length) sh.getRange(2, 1, rows.length, TABS.Texts.length).setValues(rows);
    bump_('Texts');
  });
  return { texts: texts_() };
}

// Required / Not required per question: the defaults overlaid with the Owner's choices (Settings, key "Required").
function required_() {
  return memo_('required', function () {
    const r = settings_().filter(function (x) { return x['Key'] === 'Required'; })[0];
    const saved = r ? parse_(String(r['Value'])) || {} : {};
    const out = {};
    Object.keys(QUESTIONS).forEach(function (k) { out[k] = k in saved ? saved[k] === true : QUESTIONS[k]; });
    return out;
  });
}
function isReq_(id) { return required_()[id]; }

function saveRequired_(req, user) {
  needControl_(user);
  const v = req.required || {};
  const out = {};
  Object.keys(QUESTIONS).forEach(function (k) { out[k] = k in v ? v[k] === true : QUESTIONS[k]; });
  setSetting_('Required', JSON.stringify(out), user);
  return { required: out };
}

/* ---------- pitching phases ---------- */

// Pre-pitch, Pitching and Re-submission each On or Off (Settings, key "Phases"). Default: all On.
// Off: the tab shows "Pending Phase" and its writes are refused.
const PHASES = ['prepitch', 'pitching', 'resubmit'];
function phases_() {
  return memo_('phases', function () {
    const r = settings_().filter(function (x) { return x['Key'] === 'Phases'; })[0];
    const saved = r ? parse_(String(r['Value'])) || {} : {};
    const out = {};
    PHASES.forEach(function (k) { out[k] = saved[k] !== false; });
    return out;
  });
}
function phaseOn_(k) { if (!phases_()[k]) throw new Error('This phase is not open yet.'); }

// Phase switches in the admin console: Admins and Chiefs.
function savePhases_(req, user) {
  need_(user, 'Chief');
  const v = req.phases || {};
  const out = {};
  PHASES.forEach(function (k) { out[k] = k in v ? v[k] !== false : phases_()[k]; });
  setSetting_('Phases', JSON.stringify(out), user);
  return { phases: out };
}

// Timeline (v2.12): each step of the round with its dates (Settings, key "Phase Dates": JSON { key: { from, to } },
// yyyy-mm-dd, Bangkok time). Defaults: the "TUSU:" events in the TUSU calendar (read 20 Oct 2026). The Organizations
// tab draws them as a chart; the dates do not switch phases on or off (the switches above still do).
const TIMELINE = [
  ['systemTest', '2026-10-20', '2026-10-31'], ['submission', '2026-11-01', '2026-11-20'],
  ['pitching', '2026-12-17', '2026-12-19'], ['mailing', '2026-12-20', '2026-12-20'], ['resubCampus', '2026-12-21', '2026-12-25'],
  ['resubCentre', '2026-12-27', '2026-12-31'], ['council', '2027-01-04', '2027-01-21'],
];
const ISO_DAY = /^\d{4}-\d{2}-\d{2}$/;
function phaseDates_() {
  return memo_('phaseDates', function () {
    const r = settings_().filter(function (x) { return x['Key'] === 'Phase Dates'; })[0];
    const saved = r ? parse_(String(r['Value'])) || {} : {};
    const out = {};
    TIMELINE.forEach(function (t) {
      const s = saved[t[0]] || {};
      out[t[0]] = { from: ISO_DAY.test(s.from) ? s.from : t[1], to: ISO_DAY.test(s.to) ? s.to : t[2] };
    });
    return out;
  });
}

// Timeline dates in the admin console: Admins and Chiefs.
function savePhaseDates_(req, user) {
  need_(user, 'Chief');
  const v = req.dates || {};
  const out = {};
  TIMELINE.forEach(function (t) {
    const d = v[t[0]] || phaseDates_()[t[0]];
    if (!ISO_DAY.test(d.from) || !ISO_DAY.test(d.to)) throw new Error('Every step needs a start and an end date');
    if (d.to < d.from) throw new Error('An end date is before its start date');
    out[t[0]] = { from: d.from, to: d.to };
  });
  setSetting_('Phase Dates', JSON.stringify(out), user);
  return { dates: out };
}

/* ---------- round codes ---------- */

// Round codes (v2.13): every Round of the pitching site (Organization tab) is First-Submission ('first': Pre-pitch
// and Pitching) or Re-Submission ('resub': the Re-submission tab). Settings key "Round Kinds": JSON { code: kind }.
// A round not set there: the earliest code is First-Submission, every later one Re-Submission (2569A, then 2569B…).
const ROUND_KINDS = ['first', 'resub'];
function rounds_() {
  return memo_('rounds', function () {
    const r = settings_().filter(function (x) { return x['Key'] === 'Round Kinds'; })[0];
    return roundList_(r ? parse_(String(r['Value'])) || {} : {});
  });
}
function roundList_(saved) {
  const codes = [];
  subsRaw_().orgs.forEach(function (o) { const c = roundOf_(o); if (c && codes.indexOf(c) < 0) codes.push(c); });
  return codes.sort().map(function (c, i) { return { code: c, kind: ROUND_KINDS.indexOf(saved[c]) >= 0 ? saved[c] : i ? 'resub' : 'first' }; });
}

// Round kinds in the admin console: Admins and Chiefs. req.kinds: { code: 'first' | 'resub' }.
function saveRoundKinds_(req, user) {
  need_(user, 'Chief');
  const v = req.kinds || {};
  const out = {};
  rounds_().forEach(function (r) {
    const k = r.code in v ? v[r.code] : r.kind;
    if (ROUND_KINDS.indexOf(k) < 0) throw new Error('Bad round kind for ' + r.code);
    out[r.code] = k;
  });
  setSetting_('Round Kinds', JSON.stringify(out), user);
  return { rounds: roundList_(out) };
}

/* ---------- admin ---------- */

// Admin console. The edit log goes to Admins only. Each part is cached until the next write.
function admin_(req, user) {
  // Data team staff see only the edit log.
  const logs = function (o) {
    o.log = cached_('log', function () { return logTail_('PrePitch_Log'); });
    o.pitchLog = cached_('pitchLog', function () { return logTail_('Pitching_Log'); });
    o.resubLog = cached_('resubLog', function () { return logTail_('Resubmission_Log'); });
    return o;
  };
  if (user.role === DATA_TEAM) return logs({ logOnly: true });
  need_(user, 'Chief');
  // removed: every organization removed on the pitching site; restored: those put back on our list.
  const out = cached_('admin', function () { return { removed: removed_(submissionLog_()), restored: restored_(), allocated: allocated_(), phases: phases_(), dates: phaseDates_(), markup: markupDefaults_(), rounds: rounds_() }; });
  out.users = users_();
  out.usersVer = usersVer_();
  out.owner = owner_();
  out.sheetUrl = 'https://docs.google.com/spreadsheets/d/' + FEEDBACK_SHEET_ID + '/edit';
  return canLog_(user) ? logs(out) : out;
}

// Print campus (organization list): the org data of every organization of one campus that has a submission
// (removed ones left out), in one call. Reads are shared across organizations (memo_).
function printData_(req, user) {
  need_(user, 'Staff');
  const campus = String(req.campus || '');
  if (!/^[A-Z]{2}$/.test(campus)) throw new Error('Bad campus code');
  const s = subs_();
  const gone = hidden_(s.log);
  const refs = s.orgs.map(function (o) { return o['Org Ref']; })
    .filter(function (r) { return r.split('-')[0] === campus && gone.indexOf(r) < 0; }).sort();
  return { orgs: refs.map(function (ref) { return { ref: ref, data: org_({ ref: ref }, user) }; }) };
}

// Extra top tab (Control): { label, url } linking to another website, or null (tab hidden).
function externalLink_() {
  const r = settings_().filter(function (x) { return x['Key'] === 'External Link'; })[0];
  const v = r ? parse_(String(r['Value'] || '')) : null;
  return v && /^https:\/\/\S+$/.test(v.url || '') ? { label: String(v.label || ''), url: v.url } : null;
}
function saveExternalLink_(req, user) {
  needControl_(user);
  const url = String(req.url || '').trim();
  const label = text_(req.label, 40).trim();
  if (url && !/^https:\/\/\S+$/.test(url)) throw new Error('The link must start with https://');
  if (url.length > 500) throw new Error('The link is too long');
  if (/[<>]/.test(label)) throw new Error('The label cannot contain < or >');
  setSetting_('External Link', url ? JSON.stringify({ label: label, url: url }) : '', user);
  return { link: externalLink_() };
}

// v2.22 export options: merge = false (sections 1 / 2 in two columns) or the blank lines between them in one cell (a
// page from before v2.22 sends nothing: 1); docs = true adds the phase sheets' file-link columns.
function mergeOf_(v) { return v === false ? false : v == null ? 1 : Math.max(0, Math.min(10, Math.floor(Number(v)) || 0)); }
function noteCols_(merge, name, a, b, prefix) {
  const o = {};
  if (merge === false) { o[(prefix || '') + 'Regulations Related'] = a; o[(prefix || '') + 'Discretion Adjustment'] = b; }
  else o[name] = [a, b].filter(function (t) { return String(t).trim(); }).join(new Array(merge + 2).join('\n'));
  return o;
}
const DOC_COLS = ['Docx Feedback File', 'PDF Feedback File', 'Documents', 'Noted DOCX', 'Noted PDF', 'Correct Excel File'];
const dropDocs_ = function (row, docs) { if (!docs) DOC_COLS.forEach(function (k) { delete row[k]; }); return row; };

// Export (admin console): organizations always, plus the phases asked for. Removed organizations are left out.
// The page turns the rows into an Excel or CSV file. Money as numbers, files as Drive links.
// Admin-only since v2.7 (personal data: phones, emails); every export is logged in Export_Log.
function exportData_(req, user) {
  need_(user, 'Admin');
  const want = req.phases || {};
  const merge = mergeOf_(req.merge); const docs = req.docs === true;
  const s = subs_();
  const gone = hidden_(s.log);
  const parts = ['organizations', 'projects'].concat(['prepitch', 'pitching', 'resubmit', 'emails'].filter(function (k) { return want[k]; }));
  const fmt = req.format === 'csv' ? 'CSV' : 'Excel';
  tab_('Export_Log').appendRow([new Date(), user.email, parts.join(', '), fmt]);
  const keep = function (ref) { return gone.indexOf(ref) < 0; };
  const shut = closed_();
  const links = function (list) { return files_(list).map(function (f) { return driveUrl_(f.id); }).join('\n'); };
  const orgs = s.orgs.filter(function (o) { return keep(o['Org Ref']); }).map(function (o) {
    const ref = o['Org Ref'];
    return {
      'Org Ref': ref, 'Organization': o['Organization'] || '', 'Org Type': o['Org Type'] || '', 'Campus': o['Campus'] || o['Campus Code'] || '',
      'Category': o['Category'] || o['Category Code'] || '', 'Version': o['Version'], 'Submitted At': iso_(o['Submitted At']),
      'Submitted By': o['Submitted By'] || '', 'Submitter Email': o['Submitter Email'] || '', 'Submitter Position': o['Submitter Position'] || '',
      'Telegram Phone': String(o['Telegram Phone'] || ''), 'Emergency Contact': o['Emergency Contact'] || '',
      'Emergency Position': o['Emergency Position'] || '', 'Emergency Phone': String(o['Emergency Phone'] || ''),
      'Total Proposed Budget': num_(o['Total Proposed Budget']), 'Project Count': Number(o['Project Count']) || 0,
      'Budget Proposal Form (.xlsx)': String(o['Budget Proposal Form (.xlsx)'] || ''),
      'Notification Emails': emails_(o).join(', '),
      'Persons in charge': users_().filter(function (u) { return u.orgs.indexOf(ref) >= 0; }).map(function (u) { return u.email; }).join(', '),
      'Case': shut[ref] ? 'Closed' : 'Open',
    };
  });
  const projects = s.projects.filter(function (p) { return keep(p['Org Ref']); }).map(function (p) {
    return { 'Project Ref': p['Project Ref'], 'Org Ref': p['Org Ref'], 'Project Name': p['Project Name'] || '', 'Project No': Number(p['Project No']) || '',
      'Budget': num_(p['Budget']), 'Project Dates': String(p['Project Dates'] || ''), 'Proposal .docx': p['Proposal .docx'] || '', 'Proposal .pdf': p['Proposal .pdf'] || '' };
  });
  const out = { orgs: orgs, projects: projects };
  // One row per notification email.
  if (want.emails) {
    out.emails = [];
    orgs.forEach(function (o) {
      emails_(s.orgs.filter(function (x) { return x['Org Ref'] === o['Org Ref']; })[0]).forEach(function (e) {
        out.emails.push({ 'Org Ref': o['Org Ref'], 'Organization': o['Organization'], 'Campus': o['Campus'], 'Email': e });
      });
    });
  }
  if (want.prepitch) {
    const pre = byKey_(feedbackRows_('PrePitch'), 'Project Ref');
    out.prepitch = projects.map(function (p) {
      const r = pre[p['Project Ref']] || {};
      return dropDocs_(Object.assign({ 'Project Ref': p['Project Ref'], 'Estimated Approved Budget': num_(r['Approved Budget']), 'Docx Approved': r['Docx Approved'] || '',
        'Docx Feedback File': links(r['Docx Feedback File']), 'PDF Approved': r['PDF Approved'] || '', 'PDF Feedback File': links(r['PDF Feedback File']) },
        noteCols_(merge, 'Note', String(r['Feedback Note'] || ''), String(r['Discretion Adjustment'] || '')),
        { 'Documents': links(r['Documents']), 'Finished At': iso_(r['Finished At']), 'Finished By': r['Finished By'] || '',
          'Updated At': iso_(r['Updated At']), 'Updated By': r['Updated By'] || '' }), docs);
    });
  }
  if (want.pitching) {
    const pit = byKey_(feedbackRows_('Pitching'), 'Project Ref');
    // Correct Excel file: one per organization (v2.9), on the Organizations sheet; v2.10 repeats it on each Pitching row.
    const xl = byKey_(tabRows_('OrgPitching'), 'Org Ref');
    if (docs) orgs.forEach(function (o) { o['Correct Excel File'] = links((xl[o['Org Ref']] || {})['Correct Excel File']); });
    // v2.10: same layout as the Pre-pitch sheet (Docx / PDF / Note become Summary / Noted Documents), so the two compare.
    out.pitching = projects.map(function (p) {
      const r = pit[p['Project Ref']] || {};
      return dropDocs_(Object.assign({ 'Project Ref': p['Project Ref'], 'Pitched Final Approved Budget': num_(r['Final Approved Budget']) },
        noteCols_(merge, 'Summary', String(r['Summary'] || ''), String(r['Discretion Adjustment'] || '')),
        { 'Noted DOCX': notedLink_(r, 'word'), 'Noted PDF': notedLink_(r, 'pdf'), 'Correct Excel File': links((xl[p['Org Ref']] || {})['Correct Excel File']),
          'Updated At': iso_(r['Updated At']), 'Updated By': r['Updated By'] || '' }), docs);
    });
  }
  if (want.resubmit) {
    const rs = byKey_(tabRows_('Resubmission'), 'Project Ref');
    out.resubmit = projects.map(function (p) {
      const r = rs[p['Project Ref']] || {};
      return Object.assign({ 'Project Ref': p['Project Ref'], 'Decision': r['Decision'] || '' },
        noteCols_(merge, 'Feedback', String(r['Feedback'] || ''), String(r['Discretion Adjustment'] || '')),
        { 'Updated At': iso_(r['Updated At']), 'Updated By': r['Updated By'] || '' });
    });
  }
  return out;
}

// Export data for mailing (v2.9, Admin only, logged like exportData_): the fields of the "Official Budget Allocation
// Update" email. Organizations: emails, budget requested / approved and the change, the category and campus
// benchmarks (active organizations = those with at least one final approved budget; average = total approved ÷
// active), the four shares (%, 2 decimals) and the links. Projects: contacts, dates (dd/mm/yyyy, Buddhist year),
// budgets, Committee feedback (= the Pitching summary) and file links. Approved = the Pitching final approved budget.
function mailData_(req, user) {
  need_(user, 'Admin');
  tab_('Export_Log').appendRow([new Date(), user.email, 'mailing', 'Mailing']);
  const merge = mergeOf_(req.merge); const docs = req.docs === true;
  const s = subs_();
  const gone = hidden_(s.log);
  const pit = byKey_(feedbackRows_('Pitching'), 'Project Ref');
  const xl = byKey_(tabRows_('OrgPitching'), 'Org Ref');
  const links = function (list) { return files_(list).map(function (f) { return driveUrl_(f.id); }).join('\n'); };
  const pct = function (a, b) { return b ? Math.round(a / b * 10000) / 100 : null; };
  const orgs = s.orgs.filter(function (o) { return gone.indexOf(o['Org Ref']) < 0; });
  const projects = s.projects.filter(function (p) { return gone.indexOf(p['Org Ref']) < 0; });
  const sum = {};
  orgs.forEach(function (o) { sum[o['Org Ref']] = { req: 0, appr: null, n: 0 }; });
  projects.forEach(function (p) {
    const x = sum[p['Org Ref']]; if (!x) return;
    x.n++; x.req += num_(p['Budget']) || 0;
    const fin = pit[p['Project Ref']] ? num_(pit[p['Project Ref']]['Final Approved Budget']) : null;
    if (fin != null) x.appr = (x.appr || 0) + fin;
  });
  const group = function (key) {
    const g = {};
    orgs.forEach(function (o) {
      const k = key(o['Org Ref']); const x = sum[o['Org Ref']];
      g[k] = g[k] || { total: 0, active: 0 };
      if (x.appr != null) { g[k].total += x.appr; g[k].active++; }
    });
    return g;
  };
  const catOf = function (ref) { return ref.split('-')[1]; };
  const campusOf = function (ref) { return ref.split('-')[0]; };
  const cat = group(catOf); const camp = group(campusOf);
  const grand = Object.keys(sum).reduce(function (t, k) { return t + (sum[k].appr || 0); }, 0);
  const round2 = function (v) { return v == null ? null : Math.round(v * 100) / 100; };
  const outOrgs = orgs.map(function (o) {
    const ref = o['Org Ref']; const x = sum[ref]; const c = cat[catOf(ref)]; const m = camp[campusOf(ref)];
    const e = emails_(o); const appr = x.appr || 0;
    return {
      'Email 1': e[0] || '', 'Email 2': e[1] || '', 'Email 3': e[2] || '', 'Org Ref': ref, 'Organization': o['Organization'] || '',
      'Campus': o['Campus'] || o['Campus Code'] || campusOf(ref), 'Category': o['Category'] || o['Category Code'] || catOf(ref),
      'Total projects': x.n, 'Requested budget': round2(x.req), 'Approved budget': x.appr == null ? null : round2(appr),
      'Change (THB)': x.appr == null ? null : round2(appr - x.req), 'Change (%)': x.appr == null ? null : pct(appr - x.req, x.req),
      'Category active organizations': c.active, 'Category average allocation': c.active ? round2(c.total / c.active) : null,
      'Campus active organizations': m.active, 'Campus average allocation': m.active ? round2(m.total / m.active) : null,
      'Share of category (%)': x.appr == null ? null : pct(appr, c.total), 'Share of campus (%)': x.appr == null ? null : pct(appr, m.total),
      'Category share of all (%)': pct(c.total, grand), 'Campus share of all (%)': pct(m.total, grand),
      'Budget form link': String(o['Budget Proposal Form (.xlsx)'] || ''),
      'Correct Excel file': docs ? links((xl[ref] || {})['Correct Excel File']) : undefined, // undefined: left out of the JSON
    };
  });
  const be = function (iso) { const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})$/); return m ? m[3] + '/' + m[2] + '/' + (Number(m[1]) + 543) : ''; };
  const byOrg = byKey_(orgs, 'Org Ref');
  const outProjects = projects.map(function (p) {
    const o = byOrg[p['Org Ref']] || {}; const r = pit[p['Project Ref']] || {};
    const dates = String(p['Project Dates'] || '').split(/[,\s]+/).filter(function (d) { return /^\d{4}-\d{2}-\d{2}$/.test(d); });
    return Object.assign({
      'Org Ref': p['Org Ref'], 'Project Ref': p['Project Ref'], 'Project name': p['Project Name'] || '', 'Event dates': dates.map(be).join(', '),
      'Primary contact': o['Submitted By'] || '', 'Primary position': o['Submitter Position'] || '', 'Primary phone': String(o['Telegram Phone'] || ''),
      'Emergency contact': o['Emergency Contact'] || '', 'Emergency position': o['Emergency Position'] || '', 'Emergency phone': String(o['Emergency Phone'] || ''),
      'Requested budget': num_(p['Budget']), 'Approved budget': num_(r['Final Approved Budget']),
    }, noteCols_(merge, 'Committee feedback', String(r['Summary'] || ''), String(r['Discretion Adjustment'] || ''), 'Committee feedback – '),
    { 'Proposal PDF': p['Proposal .pdf'] || '', 'Proposal DOCX': p['Proposal .docx'] || '' },
    docs ? { 'Feedback DOCX': notedLink_(r, 'word'), 'Feedback PDF': notedLink_(r, 'pdf') } : {}); // v2.15: one of each, or ''
  });
  return { orgs: outOrgs, projects: outProjects };
}

// One-time, from the Apps Script editor after deploying v2.9 (Run -> purgeProjectExcel): the Correct Excel file is
// one per organization now, so every per-project Correct Excel file is moved to the Drive trash (Google empties it
// after 30 days) and its cells are cleared. Each one is logged in Pitching_Log. Safe to run twice.
function purgeProjectExcel() {
  MEMO_ = {};
  const sh = tab_('Pitching');
  const rows = rows_(sh);
  const col = TABS.Pitching.indexOf('Correct Excel File') + 1;
  const twin = TABS.Pitching.indexOf('Correct Excel File' + TWIN) + 1;
  const lg = tab_('Pitching_Log');
  let files = 0; let projects = 0;
  rows.forEach(function (r) {
    const list = files_(r['Correct Excel File']);
    if (!list.length) return;
    const i = rowOf_(sh, r['Project Ref']) - 2; // rows_ leaves out blank rows: find the sheet row by key
    list.forEach(function (f) { try { DriveApp.getFileById(f.id).setTrashed(true); files++; } catch (e) { Logger.log('Not found: ' + f.id); } });
    sh.getRange(i + 2, col).clearContent();
    if (twin) sh.getRange(i + 2, twin).setValue('[]');
    lg.appendRow([new Date(), Session.getEffectiveUser().getEmail(), r['Project Ref'], r['Org Ref'], 'Correct Excel File',
      cell_(logText_(list)), '(removed in v2.9: one Correct Excel file per organization)']);
    projects++;
  });
  bump_('Pitching', 'Pitching_Log');
  Logger.log('Trashed ' + files + ' files from ' + projects + ' projects');
}

// Removed organizations need only Submission_Log: skip the Organization and Project tabs unless already read.
function submissionLog_() {
  if (MEMO_.subs) return MEMO_.subs.log;
  return rows_(SpreadsheetApp.openById(prop_('SUBMISSIONS_SHEET_ID')).getSheetByName('Submission_Log'));
}

// Re-submission log rows.
function resubLog_(rows) {
  const lg = tab_('Resubmission_Log');
  rows.forEach(function (r) { lg.appendRow(r); }); // atomic: safe without the lock
}

// The latest 500 rows of a log tab (PrePitch_Log, Pitching_Log or Resubmission_Log), newest first. Reads only those rows.
function logTail_(name) {
  const sh = tab_(name || 'PrePitch_Log');
  const last = sh.getLastRow();
  if (last < 2) return [];
  const n = Math.min(500, last - 1);
  return sh.getRange(last - n + 1, 1, n, TABS[name || 'PrePitch_Log'].length).getValues().reverse()
    .filter(function (r) { return r[0] !== ''; })
    .map(function (r) { return { at: iso_(r[0]), by: r[1], ref: r[2], org: r[3], field: r[4], old: String(r[5]), now: String(r[6]) }; });
}

// Replaces the whole Users tab. A Chief can't add, change or remove Admins (or they could make themselves one).
function saveUsers_(req, user) {
  need_(user, 'Chief');
  const before = {};
  const before2 = {};
  users_().forEach(function (u) { before[u.email] = u.role; before2[u.email] = u.email2; });
  const list = Array.isArray(req.users) ? req.users : [];
  if (list.length > 500) throw new Error('Too many users');
  const seen = {};
  const now = new Date();
  const rows = list.map(function (u) {
    const email = String(u.email || '').trim().toLowerCase();
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Bad email: ' + email);
    if (seen[email]) throw new Error('Listed twice: ' + email);
    seen[email] = true;
    const role = email === owner_() ? 'Admin' : u.role;
    if (!RANK[role]) throw new Error('Bad role for ' + email);
    if (user.role !== 'Admin' && (role === 'Admin') !== (before[email] === 'Admin')) throw new Error('Only Admins can add or change Admins');
    // Email 2 (v2.11): a second Gmail for the same person. Never the owner's (it would sign the owner in as someone
    // else), never listed twice, and a Chief can't change an Admin's (or they could sign in as that Admin).
    const email2 = String(u.email2 || '').trim().toLowerCase();
    if (email2) {
      if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email2)) throw new Error('Bad second email for ' + email + ': ' + email2);
      if (email2 === owner_()) throw new Error('The script owner’s email can’t be a second email');
      if (seen[email2]) throw new Error('Listed twice: ' + email2);
      seen[email2] = true;
    }
    if (user.role !== 'Admin' && (before[email] === 'Admin' || email === owner_()) && email2 !== (before2[email] || '')) throw new Error('Only Admins can add or change Admins');
    const orgs = (Array.isArray(u.orgs) ? u.orgs : []).map(function (r) { return String(r).trim().toUpperCase(); }).filter(String);
    orgs.forEach(function (r) { if (!ORG_REF.test(r)) throw new Error('Bad organization code ' + r + ' for ' + email); });
    return [email, role, orgs.join(', '), now, user.email, cell_(text_(u.name, 80).trim()), email2];
  });
  if (user.role !== 'Admin') {
    Object.keys(before).forEach(function (e) { if (before[e] === 'Admin' && e !== owner_() && !seen[e]) throw new Error('Only Admins can remove Admins'); });
  }
  const ver = locked_(function () {
    // L2 (v2.8): refused when the tab changed after the console loaded it (another Chief's save, or a person in
    // charge set on the list). Consoles from before v2.8 send no version and skip the check.
    if (req.version !== undefined && req.version !== usersVer_()) throw new Error('CONFLICT_USERS');
    const sh = tab_('Users');
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, TABS.Users.length).clearContent();
    if (rows.length) sh.getRange(2, 1, rows.length, TABS.Users.length).setValues(rows);
    bump_('Users');
    return usersVer_();
  });
  return { users: users_(), usersVer: ver };
}

// The Users tab's version: a digest of its cells, read from the Sheet itself (never the cache).
function usersVer_() {
  const sh = tab_('Users');
  const v = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, TABS.Users.length).getValues() : [];
  // Times to the second, so the Sheet's rounding can't change the version.
  v.forEach(function (r) { r.forEach(function (c, i) { if (c instanceof Date) r[i] = Math.floor(c.getTime() / 1000); }); });
  return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(v)));
}

// Person in charge of one organization (list-page dropdown): the chosen user gets the RefCode, everyone else loses it.
// email '' = nobody.
// v2.10: Staff can use it, and several people can be in charge of one organization. With `on` (true / false) the
// person is added to / removed from the organization; without `on` the person replaces everyone (a take-over).
// v2.11: Staff and Data team staff pick only themselves (the page warns before a take-over); Chiefs and Admins anyone.
function setInCharge_(req, user) {
  need_(user, 'Staff');
  const ref = String(req.ref || '');
  if (!ORG_REF.test(ref)) throw new Error('Bad organization code');
  const email = String(req.email || '').trim().toLowerCase();
  if (RANK[user.role] < RANK.Chief && email !== user.email) throw new Error('Staff can choose only themselves as the person in charge');
  const toggle = req.on === true || req.on === false;
  if (toggle && !email) throw new Error('Choose a person');
  return locked_(function () {
    const sh = tab_('Users');
    const n = sh.getLastRow() - 1;
    if (email && n < 1) throw new Error(email + ' is not on the user list');
    const vals = n > 0 ? sh.getRange(2, 1, n, 3).getValues() : [];
    if (email && !vals.some(function (r) { return String(r[0]).trim().toLowerCase() === email; })) throw new Error(email + ' is not on the user list');
    const now = new Date();
    vals.forEach(function (r, i) {
      const has = String(r[2] || '').split(/[,\s]+/).filter(function (x) { return x; });
      const mine = String(r[0]).trim().toLowerCase() === email;
      // Toggle: only the named person's row changes. Replace: everyone loses the organization, the named person gains it.
      const keep = has.filter(function (x) { return x !== ref || (toggle && !mine); });
      if (mine && (!toggle || req.on)) keep.push(ref);
      r[2] = keep.join(', ');
      if (keep.join(', ') !== has.join(', ')) sh.getRange(i + 2, 3, 1, 3).setValues([[keep.join(', '), now, user.email]]);
    });
    bump_('Users');
    return { people: vals.filter(function (r) { return String(r[2] || '').split(/[,\s]+/).indexOf(ref) >= 0; }).map(function (r) { return String(r[0]).trim().toLowerCase(); }) };
  });
}

// Pitching slots from the scheduling site: [{ ref, date: 'yyyy-mm-dd', start: 'HH:mm', end: 'HH:mm', room }].
// Empty until SCHEDULE_SHEET_ID is set (plus the demo slots while the pilot runs).
function schedule_() {
  return memo_('schedule', function () {
    const id = PropertiesService.getScriptProperties().getProperty('SCHEDULE_SHEET_ID');
    const fmt = function (v, f) { return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), f) : String(v || '').trim(); };
    const day = function (v) { return fmt(v, 'yyyy-MM-dd'); };
    const time = function (v) { return fmt(v, 'HH:mm'); };
    // The formatted slots are cached under the Sheet's last-updated time (v2.11; it was read on every request before).
    // Formatted first: the cache keeps JSON, which would turn the Sheet's dates into ISO strings.
    const c = CacheService.getScriptCache(); const key = 'sched@' + stamp_('schedule');
    let out = id ? cacheGet_(c, key) : [];
    if (out === undefined) {
      out = rows_(SpreadsheetApp.openById(id).getSheetByName('Schedule')).filter(function (r) { return PROJECT_REF.test(String(r['Project Ref'] || '')); }).map(function (r) {
        const link = String(r['Meeting Link'] || '').trim();
        return { ref: r['Project Ref'], date: day(r['Date']), start: time(r['Start']), end: time(r['End']), room: String(r['Room'] || ''),
          link: /^https:\/\/\S+$/.test(link) ? link : '' };
      });
      cachePut_(c, key, out);
    }
    if (DEMO) Object.keys(DEMO.Schedule).forEach(function (ref) {
      if (!out.some(function (r) { return r.ref === ref; })) out.push(Object.assign({ ref: ref }, DEMO.Schedule[ref]));
    });
    return out;
  });
}

/* ---------- rules ---------- */

// Pre-pitch "finished" (kept for the row data; not tracked since v2.2): Approved budget filled, and .docx and PDF
// each Yes, or No with a feedback file in that field.
// Required answers still empty (what "Mark as done / finished" waits for; MISSING in project.js).
function preMissing_(r) { return isReq_('pre.note') && !noted_(r['Feedback Note'], r['Discretion Adjustment']); }
function pitchMissing_(r) {
  return (isReq_('pitch.summary') && !noted_(r['Summary'], r['Discretion Adjustment'])) // v2.22: 1. or 2.
    || (isReq_('pitch.finalBudget') && num_(r['Final Approved Budget']) == null)
    || (isReq_('pitch.noted') && !notedPair_(r['Noted Documents']).length); // v2.15: either file counts
}
function preDone_(r) {
  r = r || {};
  return !preMissing_(r) && !(isReq_('pre.finished') && !r['Finished At']);
}
function pitchDone_(r, xl) {
  r = r || {};
  if (isReq_('pitch.finished') && !r['Finished At']) return false; // v2.21
  if (isReq_('pitch.excelFinished') && !(xl && xl['Finished At'])) return false; // v2.21: the organization's Correct Excel box
  return !pitchMissing_(r);
}
// v2.22: a two-section note counts as written when either section has text.
function noted_(a, b) { return !!(String(a || '').trim() || String(b || '').trim()); }
function resubDone_(r) { return !isReq_('resub.decision') || !!(r && r['Decision']); }

// Organizations whose latest remove / restore in Submission_Log is a remove (the pitching site hides them).
function removed_(log) {
  const last = {};
  log.forEach(function (r) { if (r['Action'] === 'remove' || r['Action'] === 'restore') last[r['Org Ref']] = r['Action']; });
  return Object.keys(last).filter(function (k) { return last[k] === 'remove'; }).sort();
}

// Organizations removed on the pitching site that Admins / Chiefs put back on our list (v2.7).
function restored_() {
  const r = settings_().filter(function (x) { return x['Key'] === 'Restored Orgs'; })[0];
  const v = r ? parse_(String(r['Value'] || '')) : null;
  return Array.isArray(v) ? v.filter(function (x) { return ORG_REF.test(String(x)); }) : [];
}
// Organizations hidden from our list, Dashboard, export and print: removed on the pitching site and not put back.
function hidden_(log) {
  const back = restored_();
  return removed_(log).filter(function (r) { return back.indexOf(r) < 0; });
}
// Put a removed organization back on our list (on = true) or take it off again: Admins and Chiefs. Logged in
// Resubmission_Log (Field = List).
function setRestored_(req, user) {
  need_(user, 'Chief');
  const ref = String(req.ref || '');
  if (!ORG_REF.test(ref)) throw new Error('Bad organization code');
  const on = req.on === true;
  return locked_(function () {
    const list = restored_().filter(function (r) { return r !== ref; });
    const was = list.length !== restored_().length;
    if (on) list.push(ref);
    list.sort();
    setSetting_('Restored Orgs', JSON.stringify(list), user);
    if (was !== on) resubLog_([[new Date(), user.email, '', ref, 'List', was ? 'Added back' : 'Removed', on ? 'Added back' : 'Removed']]);
    bump_('Settings', 'Resubmission_Log');
    return { restored: list };
  });
}

function need_(user, role) { if (RANK[user.role] < RANK[role]) throw new Error('Only ' + role + 's can do this'); }

/* ---------- data helpers ---------- */

// The pitching site's Sheet, read once per request (+ the pilot demo while it has no RS-ACA-01 row), split by round
// (v2.13): orgs / projects = the latest First-Submission row of each organization (Pre-pitch and Pitching);
// resubOrgs / resubProjects = every Re-Submission round row (the Re-submission tab). log = Submission_Log, all rounds.
function subs_() {
  return memo_('subs', function () {
    const raw = subsRaw_();
    const kind = {};
    rounds_().forEach(function (r) { kind[r.code] = r.kind; });
    const resub = function (r) { return kind[roundOf_(r)] === 'resub'; };
    // One First-Submission row per organization: the latest round, then the latest submission.
    const first = {};
    raw.orgs.forEach(function (o) {
      if (resub(o)) return;
      const k = o['Org Ref']; const b = first[k];
      if (!b || roundOf_(o) > roundOf_(b) || (roundOf_(o) === roundOf_(b) && iso_(o['Submitted At']) > iso_(b['Submitted At']))) first[k] = o;
    });
    const keys = Object.keys(first).map(function (k) { return orgKey_(first[k]); });
    return {
      orgs: Object.keys(first).map(function (k) { return first[k]; }),
      projects: raw.projects.filter(function (p) { return !resub(p) && keys.indexOf(orgKey_(p)) >= 0; }),
      resubOrgs: raw.orgs.filter(resub),
      resubProjects: raw.projects.filter(resub),
      log: raw.log,
    };
  });
}
function subsRaw_() {
  return memo_('subsRaw', function () {
    const c = CacheService.getScriptCache();
    const key = 'subs@' + stamp_('subs');
    let s = cacheGet_(c, key);
    if (s === undefined) {
      const ss = SpreadsheetApp.openById(prop_('SUBMISSIONS_SHEET_ID'));
      s = {
        orgs: rows_(ss.getSheetByName('Organization')),
        projects: rows_(ss.getSheetByName('Project')),
        log: rows_(ss.getSheetByName('Submission_Log')),
      };
      cachePut_(c, key, s);
    }
    if (DEMO && !s.orgs.some(function (o) { return o['Org Ref'] === DEMO.org['Org Ref']; })) {
      s.orgs.push(DEMO.org);
      s.projects = s.projects.concat(DEMO.projects);
    }
    return dummy_(s);
  });
}

// Dummy data (23 Oct 2026): "Dummy Data Pitch1.xlsx" as round 2569A, so the site can be tried with a full round.
// The rows are in DummyData.gs (DUMMY_DATA = { orgs, projects, log } in the Submissions columns), pushed to the
// server only, never to git (names, emails and phones). Real rows always win: an organization that has a real 2569A
// row gets no dummy rows. From DUMMY_UNTIL the rows are no longer read, so they disappear by themselves (the subs
// stamp changes then, so no cached answer keeps them); after that, delete DummyData.gs.
const DUMMY_UNTIL = Date.parse('2026-10-31T18:00:00+07:00');
function dummyOn_() { return typeof DUMMY_DATA !== 'undefined' && Date.now() < DUMMY_UNTIL; }
// The dummy budget forms made by dummySetup_: { <Org Ref>: file id, _folder: folder id } (script property).
function dummyForms_() { return memo_('dummyForms', function () { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('DUMMY_FORMS') || '{}'); } catch (e) { return {}; } }); }
function dummy_(s) {
  if (!dummyOn_()) { dummyGone_(); return s; }
  const real = {};
  s.orgs.forEach(function (o) { if (roundOf_(o) === '2569A') real[o['Org Ref']] = true; });
  const add = function (r) { return !real[r['Org Ref']]; };
  const forms = dummyForms_();
  const linked = function (o) { // the organization's budget form = its filled dummy form
    const id = forms[o['Org Ref']];
    return id ? Object.assign({}, o, { 'Budget Proposal Form (.xlsx)': 'https://drive.google.com/file/d/' + id + '/view' }) : o;
  };
  return { orgs: s.orgs.concat(DUMMY_DATA.orgs.filter(add).map(linked)), projects: s.projects.concat(DUMMY_DATA.projects.filter(add)), log: s.log.concat(DUMMY_DATA.log.filter(add)) };
}
// The end of the test (31 Oct 2026 18:00 Bangkok), at the first request after it, once: the site starts again as new.
// 1. A copy of our Sheet ("... - before reset 2026-10-31", next to the daily backups, never rotated out).
// 2. Every feedback tab emptied: Pre-pitch, Pitching, budget-form feedback, Correct Excel files, Re-submission
//    decisions, case Open / Closed and every log. Users (without their persons-in-charge), Settings and Texts stay.
// 3. Every file made in the organization folders since RESET_FROM (uploads, saved edits, Google copies, PDF drafts)
//    and the dummy forms' folder go to the bin (Drive keeps it 30 days).
// The pitching site's Submissions Sheet is not ours and is never touched.
const RESET_FROM = Date.parse('2026-10-23T00:00:00+07:00');
const RESET_TABS = ['PrePitch', 'PrePitch_Log', 'Pitching', 'Pitching_Log', 'OrgPrePitch', 'OrgPitching', 'Export_Log', 'Resubmission', 'Resubmission_Log', 'OrgStatus'];
function dummyAfter_() {
  if (Date.now() < DUMMY_UNTIL) return;
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('DUMMY_RESET')) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (props.getProperty('DUMMY_RESET')) return; // another request did it while this one waited
    const out = dummyReset_();
    props.setProperty('DUMMY_RESET', JSON.stringify(out));
  } finally { lock.releaseLock(); }
}
function dummyReset_() {
  const out = { at: new Date().toISOString(), backup: '', tabs: {}, people: 0, files: 0 };
  // 1. Backup
  const root = DriveApp.getRootFolder();
  const found = root.getFoldersByName(BACKUP_FOLDER);
  const folder = found.hasNext() ? found.next() : root.createFolder(BACKUP_FOLDER);
  out.backup = DriveApp.getFileById(FEEDBACK_SHEET_ID).makeCopy('TUSU Pitch 2 Feedback - before reset ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH-mm'), folder).getId();
  // 2. Tabs
  RESET_TABS.forEach(function (name) {
    const sh = tab_(name); const last = sh.getLastRow();
    if (last > 1) {
      sh.getRange(2, 1, last - 1, sh.getMaxColumns()).clearContent();
      if (sh.getMaxRows() > 2) sh.deleteRows(3, sh.getMaxRows() - 2); // a blank row 2 stays (a sheet keeps one row)
    }
    out.tabs[name] = Math.max(0, last - 1);
  });
  const users = tab_('Users'); const col = TABS.Users.indexOf('Org Refs') + 1;
  if (users.getLastRow() > 1) { users.getRange(2, col, users.getLastRow() - 1, 1).clearContent(); out.people = users.getLastRow() - 1; }
  // 3. Files
  const trash = function (f) { const it = f.getFiles(); while (it.hasNext()) { const x = it.next(); if (x.getDateCreated().getTime() >= RESET_FROM) { x.setTrashed(true); out.files++; } } const sub = f.getFolders(); while (sub.hasNext()) trash(sub.next()); };
  trash(DriveApp.getFolderById(DRIVE_FOLDER_ID));
  dummyGone_();
  bump_();
  return out;
}

// After DUMMY_UNTIL (or once DummyData.gs is deleted): the dummy forms' folder goes to the bin, at the first request.
function dummyGone_() {
  const forms = dummyForms_(); if (!forms._folder) return;
  try { DriveApp.getFolderById(forms._folder).setTrashed(true); } catch (e) { /* already gone */ }
  PropertiesService.getScriptProperties().deleteProperty('DUMMY_FORMS');
  MEMO_.dummyForms = {};
}

// Builds the dummy budget forms, a batch per run (a run stops at 6 minutes), into a folder in the Drive folder.
// Each: the template (DUMMY_FORM_B64) filled by dfForm_ with the organization and its projects, each project's
// budget lines read from its proposal .docx (dfBudget_). Answers { made, left, done, errors }.
function dummySetup_() {
  const props = PropertiesService.getScriptProperties();
  const got = JSON.parse(props.getProperty('DUMMY_FORMS') || '{}');
  let folder = null;
  try { folder = got._folder ? DriveApp.getFolderById(got._folder) : null; } catch (e) { folder = null; }
  if (!folder) { folder = DriveApp.getFolderById(DRIVE_FOLDER_ID).createFolder('Dummy 2569A budget forms (deleted 31 Oct 2026 18:00)'); got._folder = folder.getId(); }
  const tpl = Utilities.newBlob(Utilities.base64Decode(DUMMY_FORM_B64), 'application/zip', 'form.xlsx'); // unzip takes zip-typed blobs only
  const start = Date.now(); let made = 0; const errors = [];
  const editable = /^(xl\/workbook\.xml|xl\/_rels\/workbook\.xml\.rels|xl\/worksheets\/sheet\d+\.xml)$/;
  for (let i = 0; i < DUMMY_DATA.orgs.length; i++) {
    const o = DUMMY_DATA.orgs[i]; const ref = o['Org Ref'];
    if (got[ref]) continue;
    if (Date.now() - start > 4.5 * 60e3) break;
    const projects = DUMMY_DATA.projects.filter(function (p) { return p['Org Ref'] === ref; })
      .sort(function (a, b) { return Number(a['Project No']) - Number(b['Project No']); })
      .map(function (p) { return { name: String(p['Project Name'] || p['Project Ref']), items: docItems_(p['Proposal .docx'], p['Project Ref'], errors) }; });
    const parts = Utilities.unzip(tpl);
    const files = {};
    parts.forEach(function (b) { if (editable.test(b.getName())) files[b.getName()] = b.getDataAsString('UTF-8'); });
    const out = dfForm_(files, String(o['Organization'] || ref), projects);
    const blobs = parts.map(function (b) { return out[b.getName()] != null ? Utilities.newBlob(out[b.getName()], 'application/xml', b.getName()) : b; });
    const file = folder.createFile(Utilities.zip(blobs, ref + ' budget proposal form (dummy 2569A).xlsx').setContentType(KINDS.xlsx));
    got[ref] = file.getId(); made++;
    props.setProperty('DUMMY_FORMS', JSON.stringify(got));
  }
  const left = DUMMY_DATA.orgs.filter(function (o) { return !got[o['Org Ref']]; }).length;
  return { made: made, left: left, done: !left, folder: got._folder, errors: errors.slice(0, 30) };
}
// A proposal's budget lines (its .docx on Drive); [] when it can't be read.
function docItems_(link, ref, errors) {
  const id = (String(link || '').match(/[?&]id=([\w-]+)|\/d\/([\w-]+)/) || []).slice(1).filter(Boolean)[0];
  if (!id) return [];
  try {
    const doc = Utilities.unzip(DriveApp.getFileById(id).getBlob().setContentType('application/zip')).filter(function (b) { return b.getName() === 'word/document.xml'; })[0];
    return doc ? dfBudget_(doc.getDataAsString('UTF-8')) : [];
  } catch (e) { errors.push(ref + ': ' + (e && e.message || e)); return []; }
}
// Dummy budget forms (23 Oct 2026, v2.13.1): each dummy organization's "Budget Proposal Form (.xlsx)" is the real
// form template filled with its own projects. Each project's budget lines are read from the budget table of its
// proposal .docx: item text, unit price x quantity x times when the item says so, and the six funding columns
// (student fund: credit card / loan / no loan, sponsor: credit card / loan / no loan). The template's locks stay;
// Excel recalculates on open. Pure string functions here; dummySetup_ does the Drive and zip work.

// The budget table of a proposal (word/document.xml): [{ text, price, qty, times, amounts: [6 numbers] }].
function dfBudget_(xml) {
  const tables = xml.match(/<w:tbl>[\s\S]*?<\/w:tbl>/g) || [];
  const text = function (s) { return (s.match(/<w:t(?: [^>]*)?>[^<]*<\/w:t>/g) || []).map(function (t) { return t.replace(/<[^>]+>/g, ''); }).join('').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;/g, "'"); };
  const table = tables.filter(function (t) { return text(t).indexOf('รายการงบประมาณ') >= 0; })[0];
  if (!table) return [];
  const items = [];
  (table.match(/<w:tr[ >][\s\S]*?<\/w:tr>/g) || []).forEach(function (row) {
    const cells = (row.match(/<w:tc>[\s\S]*?<\/w:tc>/g) || []).map(function (c) { return text(c).replace(/\s+/g, ' ').trim(); });
    if (cells.length < 3 || !/^\d+\.?$/.test(cells[0])) return;
    const amounts = cells.slice(2, 8).map(dfNum_);
    while (amounts.length < 6) amounts.push(0);
    const total = amounts.reduce(function (a, b) { return a + b; }, 0);
    const it = { text: cells[1], price: total, qty: 1, times: 1, amounts: amounts };
    // "(100 คน x 60 บาท x 7 มื้อ = 42,000 บาท)": the number with บาท is the unit price, the others multiply.
    const m = cells[1].match(/\(([^()]*[x×*][^()]*)\)\s*$/i) || cells[1].match(/\(([^()]*[x×*][^()]*)\)/i);
    if (m) {
      const parts = m[1].split('=')[0].split(/\s[x×*]\s|[x×*]/i);
      let price = null; const mult = [];
      parts.forEach(function (p) {
        const n = dfNum_(p); if (!n) return;
        if (price == null && /บาท/.test(p)) price = n; else mult.push(n);
      });
      if (price != null && mult.length) { it.price = price; it.qty = mult[0]; it.times = mult.slice(1).reduce(function (a, b) { return a * b; }, 1); }
    }
    if (it.text) items.push(it);
  });
  return items.slice(0, 98);
}
function dfNum_(s) { const m = String(s || '').replace(/,/g, '').match(/\d+(?:\.\d+)?/); return m ? Number(m[0]) : 0; }

// Writes cells into a worksheet's XML. cells: { 'B5': 'text' | number | null (empty) }. Every cell keeps its style.
function dfCells_(xml, cells) {
  const esc = function (s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
  Object.keys(cells).forEach(function (ref) {
    const v = cells[ref];
    const re = new RegExp('<c r="' + ref + '"((?:\\s+[\\w:]+="[^"]*")*)\\s*(?:/>|>[\\s\\S]*?</c>)');
    const m = xml.match(re);
    const s = m ? (m[1].match(/\ss="\d+"/) || [''])[0] : '';
    const cell = v == null || v === '' ? '<c r="' + ref + '"' + s + '/>'
      : typeof v === 'number' ? '<c r="' + ref + '"' + s + '><v>' + v + '</v></c>'
        : '<c r="' + ref + '"' + s + ' t="inlineStr"><is><t xml:space="preserve">' + esc(v) + '</t></is></c>';
    if (m) { xml = xml.replace(re, cell); return; }
    // No such cell yet: add it to its row, in column order.
    const row = ref.match(/\d+$/)[0];
    const rre = new RegExp('(<row r="' + row + '"[^>]*>)([\\s\\S]*?)(</row>)');
    if (rre.test(xml)) {
      xml = xml.replace(rre, function (all, a, body, z) {
        const col = function (r) { const l = r.replace(/\d+/g, ''); return l.split('').reduce(function (n, ch) { return n * 26 + ch.charCodeAt(0) - 64; }, 0); };
        const parts = body.match(/<c r="[A-Z]+\d+"[\s\S]*?(?:\/>|<\/c>)/g) || [];
        let i = 0; while (i < parts.length && col(parts[i].match(/r="([A-Z]+)/)[1]) < col(ref)) i++;
        parts.splice(i, 0, cell);
        return a + parts.join('') + z;
      });
    }
  });
  return xml;
}

// The filled form's changed parts. files: { path: text } of the template's workbook.xml, workbook rels and sheets.
// org: name; projects: [{ name, items }] in project order (max 10). Returns { path: new text }.
function dfForm_(files, org, projects) {
  const wb = files['xl/workbook.xml']; const rels = files['xl/_rels/workbook.xml.rels'];
  const target = {};
  (rels.match(/<Relationship [^>]*>/g) || []).forEach(function (r) {
    const id = (r.match(/Id="([^"]+)"/) || [])[1]; const t = (r.match(/Target="([^"]+)"/) || [])[1];
    if (id && t) target[id] = 'xl/' + t.replace(/^\/?xl\//, '');
  });
  const sheet = {};
  (wb.match(/<sheet [^>]*>/g) || []).forEach(function (s) {
    const name = (s.match(/name="([^"]+)"/) || [])[1]; const id = (s.match(/r:id="([^"]+)"/) || [])[1];
    if (name && id) sheet[name] = target[id];
  });
  const out = {};
  out[sheet.Summary] = dfCells_(files[sheet.Summary], { A2: org });
  projects.slice(0, 10).forEach(function (p, i) {
    const path = sheet['Project' + (i + 1)]; if (!path) return;
    const cells = { A1: p.name };
    // One row per budget line from row 5; rows 5 and 6 (the template's two example lines) are always rewritten.
    const last = 4 + Math.max(p.items.length, 2);
    for (let r = 5; r <= last; r++) {
      const it = p.items[r - 5];
      cells['B' + r] = it ? it.text : null;
      cells['C' + r] = it ? it.price : 0;
      cells['D' + r] = it ? it.qty : 0;
      cells['E' + r] = it ? it.times : 0;
      ['G', 'H', 'I', 'J', 'K', 'L'].forEach(function (c, k) { cells[c + r] = it ? it.amounts[k] : 0; });
    }
    out[path] = dfCells_(files[path], cells);
  });
  // Excel works every formula out again when it opens the file.
  out['xl/workbook.xml'] = /<calcPr\b/.test(wb) ? wb.replace(/<calcPr\b(?![^>]*fullCalcOnLoad)/, '<calcPr fullCalcOnLoad="1"') : wb;
  return out;
}

// Round code of a Submissions row: its Round column, else the part of Org Key before the organization
// (Org Key = <round>_<Org Ref>; Submission_Log has no Round column). '' = none (the pilot demo).
function roundOf_(r) {
  if (r['Round'] !== '' && r['Round'] != null) return String(r['Round']);
  const k = String(r['Org Key'] || '');
  return k.indexOf('_') > 0 ? k.slice(0, k.lastIndexOf('_')) : '';
}
function orgKey_(r) { return roundOf_(r) + '_' + r['Org Ref']; }

// Our PrePitch / Pitching rows, plus pilot samples for demo projects that have no saved row yet.
function feedbackRows_(name) { return memo_('fb:' + name, function () { return feedbackRows0_(name); }); }
function feedbackRows0_(name) {
  const rows = tabRows_(name);
  if (!DEMO || !subs_().projects.some(function (p) { return p['Org Ref'] === DEMO.org['Org Ref'] && DEMO.projects.indexOf(p) >= 0; })) return rows;
  const have = rows.map(function (r) { return r['Project Ref']; });
  return rows.concat(Object.keys(DEMO[name]).filter(function (ref) { return have.indexOf(ref) < 0; }).map(function (ref) { return demoRow_(name, ref); }));
}
function demoRow_(name, ref) {
  return DEMO && DEMO[name][ref] ? Object.assign({ 'Project Ref': ref, 'Updated At': DEMO.org['Submitted At'] }, DEMO[name][ref]) : null;
}

// The project as it stands in the latest submission; the organization always comes from here, never from the client.
function project_(ref) {
  ref = String(ref || '');
  if (!PROJECT_REF.test(ref)) throw new Error('Bad project code');
  const p = subs_().projects.filter(function (x) { return x['Project Ref'] === ref; })[0];
  if (!p) throw new Error('Project ' + ref + ' is not in the latest submissions');
  return { ref: ref, org: p['Org Ref'], name: p['Project Name'] };
}

// An organization with a submission; the same shape as project_ (org = its RefCode).
function org__(ref) {
  ref = String(ref || '');
  if (!ORG_REF.test(ref)) throw new Error('Bad organization code');
  if (!subs_().orgs.some(function (o) { return o['Org Ref'] === ref; })) throw new Error('Organization ' + ref + ' is not in the latest submissions');
  return { org: ref };
}

// Notification emails from the submission (Organization tab, "Notification Emails"): up to 3, checked, lower case.
function emails_(o) {
  const seen = [];
  String((o && o['Notification Emails']) || '').split(/[\s,;]+/).forEach(function (e) {
    e = e.trim().toLowerCase();
    if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e) && seen.indexOf(e) < 0 && seen.length < 3) seen.push(e);
  });
  return seen;
}

// Correct Excel file row of one organization (or null), and what the page gets: { file, at, by } or null.
function orgPitchRow_(ref) {
  return tabRows_('OrgPitching').filter(function (r) { return r['Org Ref'] === ref; })[0] || null;
}
function orgPitchOut_(r) {
  if (!r) return null;
  return { file: files_(r['Correct Excel File'])[0] || null, at: iso_(r['Updated At']), by: r['Updated By'] || '',
    finished: r['Finished At'] ? { at: iso_(r['Finished At']), by: r['Finished By'] || '' } : null };
}

// Budget-form feedback row of one organization (or null).
function orgPreRow_(ref) {
  return tabRows_('OrgPrePitch').filter(function (r) { return r['Org Ref'] === ref; })[0] || null;
}
function orgPreOut_(r) {
  r = r || {};
  return { note: String(r['Feedback Note'] || ''), file: files_(r['Budget Form Feedback File'])[0] || null, at: iso_(r['Updated At']), by: r['Updated By'] || '' };
}

// My projects (v2.7): the org data of every organization I'm in charge of that has a submission.
function myProjects_(req, user) {
  need_(user, 'Staff');
  const me = users_().filter(function (u) { return u.email === user.email; })[0];
  const have = subs_().orgs.map(function (o) { return o['Org Ref']; });
  const refs = (me ? me.orgs : []).filter(function (r) { return have.indexOf(r) >= 0; }).sort();
  return { orgs: refs.map(function (ref) { return { ref: ref, data: org_({ ref: ref }, user) }; }) };
}

// A file picked earlier through upload_: must sit in DRIVE_FOLDER_ID/<org>/. Returns { id, name } or null.
function file_(f, org, kind) {
  if (!f || !f.id) return null;
  const id = String(f.id);
  if (!/^[\w-]{10,}$/.test(id)) throw new Error('Bad file id');
  const it = DriveApp.getFileById(id);
  const parent = it.getParents().hasNext() ? it.getParents().next() : null;
  const grand = parent && parent.getParents().hasNext() ? parent.getParents().next() : null;
  if (!parent || parent.getName() !== org || !grand || grand.getId() !== DRIVE_FOLDER_ID) throw new Error('File is not in this organization\'s folder');
  if (kind === 'word' ? [KINDS.docx, KINDS.doc].indexOf(it.getMimeType()) < 0 : kind && it.getMimeType() !== KINDS[kind]) {
    throw new Error(kind === 'word' ? 'Noted document must be .docx or .doc' : 'Feedback file must be .' + kind);
  }
  const name = cleanName_(f.name || it.getName());
  if (f.name) driveName_(it, name); // v2.21: a renamed (or tidied) file gets the same name in Drive
  return { id: id, name: name };
}
// A file name as the site keeps it (v2.21): no characters Drive or Windows refuse, and no " (1)" a browser adds to a
// second download of the same file ("report (2).docx" -> "report.docx").
function cleanName_(v) {
  let n = String(v || '').replace(/[\\/:*?"<>|]/g, '_').trim();
  for (let i = 0; i < 5 && /\s*\(\d{1,3}\)(\.[a-z0-9]+)$/i.test(n); i++) n = n.replace(/\s*\(\d{1,3}\)(\.[a-z0-9]+)$/i, '$1');
  return n.slice(0, 180);
}
// A Drive name as the site shows it: every leading "<ref> <purpose> — " (this site's uploads and copies, and the
// submission site's "<ref> proposal — ") taken off, then cleanName_. "TP-IND-03-P01 docs — TP-IND-03-P01 proposal —
// boy(1).docx" -> "boy.docx".
function siteName_(v) {
  const n = String(v || '').replace(/^(?:[A-Z]{2}-[A-Z]{3}-\d+(?:-P\d+)? [^—]{1,30}? — )+/, '');
  return cleanName_(/^\.[a-z0-9]+$/i.test(n) || !n ? v : n);
}
// Drive names are "<ref> <purpose> — <name>" (uploads) or "<ref> noted — <name>" (copies): only the part after the
// first " — " follows the site's name; a file without that prefix takes the name as it is.
function driveName_(it, name) {
  const cur = it.getName(); const at = cur.indexOf(' — ');
  const want = at >= 0 ? cur.slice(0, at + 3) + name : name;
  if (want !== cur) it.setName(want);
}
// Rename (v2.21): a file chip's Rename button. The file must be in the organization's folder. Every saved cell of this
// organization that lists it (Pre-pitch, Pitching, budget-form feedback, Correct Excel file) takes the new name, and so
// does Drive. The extension stays. A file not saved in any card yet is renamed in Drive only (its card's Save writes
// the name).
function renameFile_(req, user) {
  need_(user, 'Staff');
  const o = org__(req.org);
  open_(o.org);
  const it = DriveApp.getFileById(String(file_({ id: req.id }, o.org).id));
  const ext = (it.getName().match(/\.[a-z0-9]+$/i) || [''])[0];
  const base = cleanName_(String(req.name || '').replace(/\.[a-z0-9]+$/i, '')).trim();
  if (!base) throw new Error('Type a file name');
  const name = cleanName_(base + ext);
  const now = new Date();
  let saved = 0;
  // v2.21.1 (data integrity): only the file cells that list this file change (the cell and its hidden twin), read fresh
  // from the sheet under the lock. Before, the whole row was written back from the cached copy, which turned date cells
  // into text and could undo a card saved at the same moment.
  locked_(function () {
    ['PrePitch', 'Pitching', 'OrgPrePitch', 'OrgPitching'].forEach(function (tab) {
      const sh = tab_(tab); const n = sh.getLastRow() - 1; if (n < 1) return;
      const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
      const orgCol = head.indexOf('Org Ref'); if (orgCol < 0) return;
      const orgs = sh.getRange(2, orgCol + 1, n, 1).getValues();
      orgs.forEach(function (v, k) {
        if (v[0] !== o.org) return;
        const at = k + 2; const r0 = rowAt_(sh, at); if (!r0) return;
        let hit = false;
        FILE_COLS.forEach(function (c) {
          const ci = head.indexOf(c); if (ci < 0) return;
          let touched = false;
          const list = files_(r0[c]).map(function (f) { if (f.id !== req.id) return f; touched = true; return { id: f.id, name: name }; });
          if (!touched) return;
          hit = true;
          sh.getRange(at, ci + 1).setRichTextValue(filesOut_(list));
          const ti = head.indexOf(c + TWIN); if (ti >= 0) sh.getRange(at, ti + 1).setValue(JSON.stringify(list));
        });
        if (!hit) return;
        const log = tab.indexOf('PrePitch') >= 0 ? 'PrePitch_Log' : 'Pitching_Log';
        tab_(log).appendRow([now, user.email, tab.indexOf('Org') === 0 ? '' : r0['Project Ref'], o.org, 'File renamed', '', name]);
        saved++;
      });
    });
  });
  driveName_(it, name);
  if (saved) bump_();
  return { id: req.id, name: name, saved: saved };
}
// Noted documents (v2.15): 'word' (.docx / .doc) or 'pdf' by the file name, '' for anything else.
function notedKind_(name) {
  const m = String(name || '').match(/\.(docx?|pdf)$/i);
  return m ? (m[1].toLowerCase() === 'pdf' ? 'pdf' : 'word') : '';
}
// The newest Word file and the newest PDF of a list (later = newer), Word first. Rows saved before v2.15 may hold more.
function notedPair_(list) {
  const pick = function (k) { return files_(list).filter(function (f) { return notedKind_(f.name) === k; }).pop() || null; };
  return [pick('word'), pick('pdf')].filter(Boolean);
}
// A Pitching row's Noted Word file ('word') or PDF as a Drive link, '' when there is none (exports, v2.15).
function notedLink_(r, k) {
  const f = notedPair_(r['Noted Documents']).filter(function (x) { return notedKind_(x.name) === k; })[0];
  return f ? driveUrl_(f.id) : '';
}
function one_(f) { return f ? [f] : []; }
function files_(v) { return Array.isArray(v) ? v : []; }
function driveUrl_(id) { return 'https://drive.google.com/file/d/' + id + '/view'; }
// For the log and change checks: files as "name (link)", anything else as text.
function logText_(v) {
  return Array.isArray(v) ? v.map(function (f) { return f.name + ' (' + driveUrl_(f.id) + ')'; }).join(', ') : String(v == null ? '' : v);
}

// Users tab, cached: every request needs it for the role check. The owner may be listed (for a name or
// organizations in charge); the owner's role is always Admin whatever the tab says.
function users_() {
  return memo_('users', function () {
    return (function () {
      const owner = owner_();
      return tabRows_('Users').map(function (r) {
        const email = String(r['Email']).trim().toLowerCase();
        const email2 = String(r['Email 2'] || '').trim().toLowerCase();
        return {
          email2: email2 && email2 !== email && email2 !== owner ? email2 : '',
          email: email, role: email === owner ? 'Admin' : RANK[RENAMED[r['Role']] || r['Role']] ? RENAMED[r['Role']] || r['Role'] : '', name: String(r['Name'] || '').trim(),
          orgs: String(r['Org Refs'] || '').split(/[,\s]+/).filter(function (x) { return ORG_REF.test(x); }),
        };
      }).filter(function (u) { return u.email; });
    })();
  });
}

// A second Gmail (Email 2) -> that person's main Email; any other email as it is.
function mainEmail_(email) {
  if (email === owner_()) return email;
  const u = users_().filter(function (x) { return x.email2 === email; })[0];
  return u ? u.email : email;
}

function roleOf_(email) {
  if (email === owner_()) return 'Admin';
  const u = users_().filter(function (x) { return x.email === email; })[0];
  return u ? u.role : '';
}

function owner_() { return memo_('owner', function () { return String(Session.getEffectiveUser().getEmail() || '').toLowerCase(); }); }

function preOut_(r) {
  return {
    approvedBudget: num_(r['Approved Budget']), docxOk: r['Docx Approved'] || '', docxFile: files_(r['Docx Feedback File'])[0] || null,
    pdfOk: r['PDF Approved'] || '', pdfFile: files_(r['PDF Feedback File'])[0] || null, note: String(r['Feedback Note'] || ''), docs: files_(r['Documents']),
    disc: String(r['Discretion Adjustment'] || ''),
    at: iso_(r['Updated At']), by: r['Updated By'] || '', finished: finishedOut_(r),
  };
}

function finishedOut_(r) { return r['Finished At'] ? { at: iso_(r['Finished At']), by: r['Finished By'] || '' } : null; }
function pitchOut_(r) {
  return {
    summary: String(r['Summary'] || ''), finalBudget: num_(r['Final Approved Budget']),
    noted: notedPair_(r['Noted Documents']),
    at: iso_(r['Updated At']), by: r['Updated By'] || '',
    disc: String(r['Discretion Adjustment'] || ''), finished: finishedOut_(r),
  };
}

/* ---------- speed: per-request memo + script cache ---------- */

let MEMO_ = {};
function memo_(k, fn) { return Object.prototype.hasOwnProperty.call(MEMO_, k) ? MEMO_[k] : (MEMO_[k] = fn()); }

// Answers kept CACHE_SECONDS under the current version stamp; bump_() after a write makes every older answer unused.
// Each answer is gzipped, base64-encoded and split into pieces under the 100 KB per-value limit: key = piece count,
// key#0.. = the pieces. A missing piece counts as a miss.
const PIECE = 90000;
function cached_(key, fn) {
  const c = CacheService.getScriptCache();
  const k = key + '@' + CODE_VERSION + '@' + memo_('ver', function () { return c.get('ver') || '0'; }) + '@' + stamp_('subs') + '@' + stamp_('schedule');
  const hit = cacheGet_(c, k);
  if (hit !== undefined) return hit;
  const v = fn();
  cachePut_(c, k, v);
  return v;
}
// An outside Sheet's last-updated time (Drive), asked at most every STAMP_SECONDS: 'subs' = the pitching site's
// Submissions Sheet, 'schedule' = the scheduling site's Sheet ('-' when not set). A change there changes every key
// built on it, so new submissions show within about STAMP_SECONDS without re-reading unchanged Sheets.
function stamp_(name) {
  // Dummy data on / off, or more dummy forms made = new cache keys, so no cached answer keeps old rows or links.
  return stamp0_(name) + (name === 'subs' && dummyOn_() ? '+dummy' + Object.keys(dummyForms_()).length : '');
}
function stamp0_(name) {
  return memo_('stamp:' + name, function () {
    const c = CacheService.getScriptCache();
    const hit = c.get('stamp:' + name);
    if (hit) return hit;
    const id = name === 'subs' ? prop_('SUBMISSIONS_SHEET_ID') : PropertiesService.getScriptProperties().getProperty('SCHEDULE_SHEET_ID');
    let s = '-';
    try { if (id) s = DriveApp.getFileById(id).getLastUpdated().getTime().toString(36); } catch (e) { s = 'x' + Math.floor(Date.now() / 6e4); } // unreadable: a minute at a time
    c.put('stamp:' + name, s, STAMP_SECONDS);
    return s;
  });
}
function cachePut_(c, k, v, ttl) {
  try {
    const z = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(JSON.stringify(v), 'application/json')).getBytes());
    const n = Math.ceil(z.length / PIECE);
    if (n > 50) return; // too big to be worth it
    const o = {};
    o[k] = String(n);
    for (let i = 0; i < n; i++) o[k + '#' + i] = z.slice(i * PIECE, (i + 1) * PIECE);
    c.putAll(o, ttl || CACHE_SECONDS);
  } catch (e) { /* not cached */ }
}
function cacheGet_(c, k) {
  const n = Number(c.get(k));
  if (!(n > 0)) return undefined;
  const keys = [];
  for (let i = 0; i < n; i++) keys.push(k + '#' + i);
  const got = c.getAll(keys);
  let z = '';
  for (let i = 0; i < n; i++) { if (got[keys[i]] == null) return undefined; z += got[keys[i]]; }
  try { return JSON.parse(Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(z), 'application/x-gzip')).getDataAsString()); } catch (e) { return undefined; }
}
// After a write: a new version stamp (every composed answer is rebuilt) and a new stamp for each tab written (only
// those tabs are read again). No names = every tab.
function bump_() {
  const v = Date.now().toString(36) + Math.random().toString(36).slice(2, 8); // unique even for two writes in one ms
  const names = arguments.length ? Array.prototype.slice.call(arguments) : Object.keys(TABS);
  const o = { ver: v };
  names.forEach(function (n) { o['tv:' + n] = v; });
  CacheService.getScriptCache().putAll(o, 21600);
  // Keep the open spreadsheets and the Submissions rows (not changed by our writes); drop everything read from our tabs.
  const keep = { ver: v };
  ['owner', 'ours', 'subs'].forEach(function (k) { if (MEMO_[k] !== undefined) keep[k] = MEMO_[k]; }); // closed / required re-read
  MEMO_ = keep;
}

// One of our tabs as rows_, cached under its own stamp (changed only by writes to that tab). Writes read the Sheet
// directly, never this.
function tabRows_(name) {
  return memo_('rows:' + name, function () {
    const c = CacheService.getScriptCache();
    const stamps = memo_('tv', function () { return c.getAll(Object.keys(TABS).map(function (n) { return 'tv:' + n; })); });
    const k = 'rows:' + name + '@' + (stamps['tv:' + name] || '0');
    const hit = cacheGet_(c, k);
    if (hit !== undefined) return hit;
    const v = rows_(tab_(name));
    cachePut_(c, k, v, ROWS_SECONDS);
    return v;
  });
}

function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ---------- sheet helpers ---------- */

// Our tab, created with a frozen header row when missing. The spreadsheet is opened once per request.
function tab_(name) {
  const ss = memo_('ours', function () { return SpreadsheetApp.openById(FEEDBACK_SHEET_ID); });
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, TABS[name].length).setValues([TABS[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  } else if (sh.getLastColumn() < TABS[name].length) {
    // A column added in a later version: complete the header row (existing rows keep their cells).
    sh.getRange(1, 1, 1, TABS[name].length).setValues([TABS[name]]).setFontWeight('bold');
  } else return sh;
  // File twins are for the site only.
  TABS[name].forEach(function (h, i) { if (h.slice(-TWIN.length) === TWIN) sh.hideColumns(i + 1); });
  return sh;
}

// Rows as objects keyed by the header row. File columns come back as [{ id, name }] (filesIn_).
function rows_(sh) {
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getValues();
  const head = v.shift();
  return objects_(sh, head, v, 2);
}

// Values of consecutive sheet rows starting at row `first` -> objects, as rows_ (blank key rows left out).
function objects_(sh, head, v, first) {
  const fileCols = head.map(function (h, i) { return FILE_COLS.indexOf(h) >= 0 ? i : -1; }).filter(function (i) { return i >= 0; });
  // A file column is read from its text twin; the slow rich-text read runs only when some filled cell has no twin yet
  // (rows saved before v2.5 and not backfilled).
  const twin = {}; const rich = {};
  fileCols.forEach(function (i) {
    const t = head.indexOf(head[i] + TWIN);
    if (t >= 0) twin[i] = t;
    if (t < 0 || v.some(function (r) { return r[i] !== '' && r[t] === ''; })) rich[i] = sh.getRange(first, i + 1, v.length, 1).getRichTextValues();
  });
  return v.map(function (r, n) {
    const o = {};
    head.forEach(function (h, i) {
      if (i in twin && r[twin[i]] !== '') o[h] = files_(parse_(String(r[twin[i]])));
      else o[h] = i in rich ? filesIn_(rich[i][n][0], r[i]) : r[i];
    });
    return o;
  }).filter(function (o) { return o[head[0]] !== ''; });
}

// A file cell: every linked run is one file (text = name, link = Drive). Cells written by older versions hold
// JSON ({ id, name } or a list of them) and are still read.
function filesIn_(rt, raw) {
  const out = [];
  (rt ? rt.getRuns() : []).forEach(function (run) {
    const m = String(run.getLinkUrl() || '').match(/\/d\/([\w-]+)/);
    if (m && run.getText().trim()) out.push({ id: m[1], name: run.getText().trim() });
  });
  if (out.length) return out;
  const old = parse_(raw);
  return old ? (Array.isArray(old) ? old : [old]).filter(function (f) { return f && f.id; }) : [];
}

// A file cell: the names, one per line, each linked to its file in Drive.
function filesOut_(list) {
  const text = list.map(function (f) { return f.name; }).join('\n');
  const b = SpreadsheetApp.newRichTextValue().setText(text);
  let at = 0;
  list.forEach(function (f) { if (f.name) b.setLinkUrl(at, at + f.name.length, driveUrl_(f.id)); at += f.name.length + 1; });
  return b.build();
}

function byKey_(rows, key) {
  const o = {};
  rows.forEach(function (r) { o[r[key]] = r; });
  return o;
}

// Write `row` (object) over the row with the same Project Ref, or append it.
function upsert_(sh, all, cols, row) {
  const i = all.map(function (r) { return r['Project Ref']; }).indexOf(row['Project Ref']);
  writeRow_(sh, i >= 0 ? i + 2 : sh.getLastRow() + 1, cols, row);
}

// Sheet row number of a key (Project Ref / Org Ref, from the first column), 0 = none.
function rowOf_(sh, ref) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return 0;
  const i = sh.getRange(2, 1, n, 1).getValues().map(function (r) { return r[0]; }).indexOf(ref);
  return i < 0 ? 0 : i + 2;
}

// One sheet row as an object, as rows_ gives it.
function rowAt_(sh, at) {
  const w = sh.getLastColumn();
  return objects_(sh, sh.getRange(1, 1, 1, w).getValues()[0], sh.getRange(at, 1, 1, w).getValues(), at)[0] || null;
}

// Writes `row` over its project's row (at = its row number if already known). An existing row is overwritten in one
// write, without the lock (two saves of one project at once: the last wins). A new row is added under the lock, after
// looking again, so two first saves of one project can't both append.
function saveRow_(sh, cols, row, at) {
  const key = row[cols[0]]; // Project Ref, or Org Ref on OrgPrePitch
  at = at || rowOf_(sh, key);
  if (at) { writeRow_(sh, at, cols, row); return; }
  locked_(function () { writeRow_(sh, rowOf_(sh, key) || sh.getLastRow() + 1, cols, row); });
}

function writeRow_(sh, at, cols, row) {
  // A file twin holds its column's files as JSON text ('[]' = none).
  const twinOf = function (c) { const base = c.slice(0, -TWIN.length); return c.slice(-TWIN.length) === TWIN && Array.isArray(row[base]) ? JSON.stringify(row[base]) : null; };
  sh.getRange(at, 1, 1, cols.length).setValues([cols.map(function (c) { const t = twinOf(c); return t != null ? t : Array.isArray(row[c]) ? '' : cell_(row[c]); })]);
  cols.forEach(function (c, i) { if (Array.isArray(row[c]) && row[c].length) sh.getRange(at, i + 1).setRichTextValue(filesOut_(row[c])); });
}

function child_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

/* ---------- value helpers ---------- */

// Text into a cell: a leading = + - @ would make Sheets read it as a formula.
function cell_(v) { return typeof v === 'string' && /^[=+\-@]/.test(v) ? "'" + v : (v == null ? '' : v); }
function text_(v, max) { return String(v == null ? '' : v).slice(0, max); }
// v2.22: a field the page didn't send (a page from before it existed) keeps its stored value.
function keep_(v, old, max) { return v == null ? String(old == null ? '' : old) : text_(v, max); }
function yesNo_(v) {
  if (v === '' || v == null) return '';
  if (v !== 'Yes' && v !== 'No') throw new Error('Answer must be Yes or No');
  return v;
}
function money_(v) {
  if (v === '' || v == null) return '';
  const n = Number(v);
  if (!isFinite(n) || n < 0 || n > 1e12) throw new Error('Bad amount');
  return Math.round(n * 100) / 100;
}
function num_(v) { return v === '' || v == null || isNaN(Number(v)) ? null : Math.round(Number(v) * 100) / 100; }
function iso_(v) { return v instanceof Date ? v.toISOString() : String(v || ''); }
function parse_(s) { try { return s ? JSON.parse(s) : null; } catch (e) { return null; } }
function prop_(k) {
  const v = PropertiesService.getScriptProperties().getProperty(k) || DEFAULTS[k];
  if (!v) throw new Error('Script property ' + k + ' not set');
  return v;
}
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------- marking up files (v2.12) ---------- */
// The page's editor (public/js/views/markup.js) works on one file of one organization: a file its submission links
// (project PDF / .docx, Budget proposal form) or one in its folder (feedback, Noted documents, Correct Excel file).
// PDF: the bytes come here as base64 and the marks are drawn in the browser; the marks are kept as a draft, a JSON
// file "markup draft <file id>.json" in the organization's folder. .docx / .xlsx: a Google Docs / Sheets copy in the
// organization's folder (one per original, found again by its appProperties markupSrc), shared only with the staff
// member who opens it; markupExport turns it back into .docx / .xlsx. The result is uploaded as any feedback file.
const GOOGLE_TYPES = { docx: 'application/vnd.google-apps.document', xlsx: 'application/vnd.google-apps.spreadsheet' };

// The file, checked to belong to the organization: { file, kind } (kind pdf / docx / xlsx).
function markupFile_(org, id) {
  id = String(id || '');
  if (!/^[\w-]{10,}$/.test(id)) throw new Error('Bad file id');
  const s = subs_();
  const links = [];
  s.orgs.forEach(function (o) { if (o['Org Ref'] === org) links.push(o['Budget Proposal Form (.xlsx)']); });
  s.projects.forEach(function (p) { if (p['Org Ref'] === org) links.push(p['Proposal .docx'], p['Proposal .pdf']); });
  const linked = links.some(function (u) { return (String(u || '').match(/\/d\/([\w-]+)|[?&]id=([\w-]+)/) || []).slice(1).indexOf(id) >= 0; });
  if (!linked) {
    try { file_({ id: id }, org); } catch (e) { throw new Error('This file does not belong to this organization'); }
  }
  const f = DriveApp.getFileById(id);
  const kind = ['pdf', 'docx', 'xlsx'].filter(function (k) { return KINDS[k] === f.getMimeType(); })[0];
  if (!kind) throw new Error('Only PDF, .docx or .xlsx files can be edited here');
  return { file: f, kind: kind };
}

// Drive API v3 with this script's token; the parsed answer (export: the raw response).
function driveApi_(method, path, body, raw) {
  const res = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/' + path, {
    method: method, contentType: 'application/json; charset=UTF-8', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, payload: body ? JSON.stringify(body) : undefined,
  });
  if (res.getResponseCode() >= 300) throw new Error('Google Drive refused (' + res.getResponseCode() + '): ' + res.getContentText().slice(0, 200));
  return raw ? res : JSON.parse(res.getContentText() || '{}');
}

const draftName_ = function (id) { return 'markup draft ' + id + '.json'; };
function draftOf_(folder, id) {
  const it = folder.getFilesByName(draftName_(id));
  if (!it.hasNext()) return { file: null, draft: null };
  const file = it.next();
  try { const d = JSON.parse(file.getBlob().getDataAsString()); return { file: file, draft: { marks: d.marks || [], at: d.at || '', by: d.by || '' } }; } catch (e) { return { file: file, draft: null }; }
}

// The file's name, type and size; with bytes: true also its bytes (base64) and, for a PDF, the saved draft.
function markupOpen_(req, user) {
  need_(user, 'Staff');
  const org = org__(req.org).org;
  const m = markupFile_(org, req.id);
  const size = m.file.getSize();
  const out = { name: siteName_(m.file.getName()), kind: m.kind, size: size }; // v2.21: no Drive prefixes or " (1)"
  if (req.bytes) {
    if (size > MAX_BYTES) throw new Error('This file is over 12 MB, so it cannot be edited here. Open it in Drive instead.');
    out.data = Utilities.base64Encode(m.file.getBlob().getBytes());
    if (m.kind === 'pdf') out.draft = draftOf_(child_(DriveApp.getFolderById(DRIVE_FOLDER_ID), org), req.id).draft;
    if (m.kind === 'pdf' || m.kind === 'docx') out.defaults = markupDefaults_(m.kind); // v2.21: Word gets its own (or the PDF editor's) defaults
  }
  return out;
}

// A PDF's marks as a draft. base = the draft's saved time this page loaded ('' = none): someone else's newer draft is
// not overwritten (CONFLICT, as other saves).
function saveMarkupDraft_(req, user) {
  need_(user, 'Staff');
  const org = org__(req.org).org;
  open_(org);
  if (markupFile_(org, req.id).kind !== 'pdf') throw new Error('Drafts are for PDF files');
  if (!Array.isArray(req.marks)) throw new Error('Bad marks');
  const at = new Date().toISOString();
  const text = JSON.stringify({ marks: req.marks, at: at, by: user.email });
  if (text.length > 5e6) throw new Error('The draft is too large');
  const folder = child_(DriveApp.getFolderById(DRIVE_FOLDER_ID), org);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const cur = draftOf_(folder, req.id);
    if (cur.draft && cur.draft.at !== String(req.base || '')) throw new Error('CONFLICT:' + JSON.stringify({ by: cur.draft.by, at: cur.draft.at }));
    if (cur.file) cur.file.setContent(text); else folder.createFile(draftName_(req.id), text, 'application/json');
  } finally { lock.releaseLock(); }
  return { draft: { at: at, by: user.email } };
}

// The Google copy of a .docx / .xlsx (made the first time), shared as editor with the signed-in Gmail only.
function markupCopy_(req, user) {
  need_(user, 'Staff');
  const org = org__(req.org).org;
  open_(org);
  const m = markupFile_(org, req.id);
  if (!GOOGLE_TYPES[m.kind]) throw new Error('Only .docx or .xlsx files open in Google Docs / Sheets');
  const folder = child_(DriveApp.getFolderById(DRIVE_FOLDER_ID), org);
  const q = "'" + folder.getId() + "' in parents and trashed = false and appProperties has { key='markupSrc' and value='" + req.id + "' }";
  let copy = (driveApi_('get', 'files?fields=files(id)&q=' + encodeURIComponent(q)).files || [])[0];
  if (!copy) {
    copy = driveApi_('post', 'files/' + encodeURIComponent(req.id) + '/copy?fields=id', {
      name: m.file.getName().replace(/\.(docx|xlsx)$/i, '') + ' (Google copy)', parents: [folder.getId()],
      mimeType: GOOGLE_TYPES[m.kind], appProperties: { markupSrc: req.id },
    });
  }
  if (!req.check) driveApi_('post', 'files/' + copy.id + '/permissions?sendNotificationEmail=false&fields=id', { role: 'writer', type: 'user', emailAddress: user.login });
  return { copy: copy.id, name: m.file.getName(), kind: m.kind, edited: lastEdit_(copy.id),
    url: (m.kind === 'xlsx' ? 'https://docs.google.com/spreadsheets/d/' : 'https://docs.google.com/document/d/') + copy.id + '/edit' };
}

// A Google copy's last edit: { at, by (email) }.
function lastEdit_(id) {
  const f = driveApi_('get', 'files/' + id + '?fields=modifiedTime,lastModifyingUser(emailAddress,displayName)');
  return { at: f.modifiedTime || '', by: (f.lastModifyingUser && (f.lastModifyingUser.emailAddress || f.lastModifyingUser.displayName)) || '' };
}

// The Google copy back as .docx / .xlsx (base64), with the original's id (the page puts the Excel locks back from it).
function markupExport_(req, user) {
  need_(user, 'Staff');
  const org = org__(req.org).org;
  const id = String(req.copy || '');
  if (!/^[\w-]{10,}$/.test(id)) throw new Error('Bad file id');
  const meta = driveApi_('get', 'files/' + id + '?fields=mimeType,parents,appProperties,trashed');
  const src = (meta.appProperties || {}).markupSrc;
  const kind = Object.keys(GOOGLE_TYPES).filter(function (k) { return GOOGLE_TYPES[k] === meta.mimeType; })[0];
  if (!src || !kind || meta.trashed || (meta.parents || []).indexOf(child_(DriveApp.getFolderById(DRIVE_FOLDER_ID), org).getId()) < 0) throw new Error('This is not a Google copy of this organization');
  const bytes = driveApi_('get', 'files/' + id + '/export?mimeType=' + encodeURIComponent(KINDS[kind]), null, true).getBlob().getBytes();
  if (bytes.length > MAX_BYTES) throw new Error('The edited file is over 12 MB');
  return { data: Utilities.base64Encode(bytes), src: src, kind: kind };
}

/* ---------- who is editing (v2.13) ---------- */
// One person at a time edits a .docx / .xlsx in the page. The page claims the file and beats every 20 s; a hold with
// no beat for EDIT_HOLD_MS is free again. Anyone else who opens the file asks the holder to share: Yes = the holder
// saves to the site and everyone moves to one Google copy made from that saved file; No, or no answer within
// EDIT_ASK_MS = the asker stays read-only. State lives in the script cache only (edit:<file id>), never in a Sheet,
// so these calls stay fast. The rules are presenceStep_ (no Google services: tested in Node).
const EDIT_HOLD_MS = 60e3; // a hold with no beat for this long is free
const EDIT_ASK_MS = 60e3; // a request with no answer for this long has timed out
const EDIT_SEEN_MS = 15e3; // the holder is shown only requests whose asker checked in this recently
const EDIT_SAVE_MS = 5 * 60e3; // a Yes that never finished saving counts as No after this
const EDIT_TTL_S = 6 * 3600; // the cache entry (and Google mode) lasts at most this long

// op: claim | beat | ask | answer | handoff | pass | release | cancel | slot. claim and slot also return the slot's
// file. handoff (Word / Excel): everyone moves to one Google copy. pass (PDF): the holder saved their marks as the
// draft and the PDF goes to the first person waiting, who goes on from those marks.
function presence_(req, user) {
  need_(user, 'Staff');
  const op = String(req.op || '');
  if (op === 'slot') return { site: slotFile_(org__(req.org).org, req.slot) };
  const id = String(req.id || '');
  if (!/^[\w-]{10,}$/.test(id)) throw new Error('Bad file id');
  let site = null;
  if (op === 'claim') { const org = org__(req.org).org; markupFile_(org, id); site = slotFile_(org, req.slot); }
  const c = CacheService.getScriptCache(); const key = 'edit:' + id;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) throw new Error('BUSY: try again');
  try {
    let entry = null;
    try { entry = JSON.parse(c.get(key) || 'null'); } catch (e) { entry = null; }
    const r = presenceStep_(entry, op, { email: user.email, login: user.login }, Date.now(), req);
    if (r.entry) c.put(key, JSON.stringify(r.entry), EDIT_TTL_S); else c.remove(key);
    if (site) r.out.site = site;
    return r.out;
  } finally { lock.releaseLock(); }
}

// The rules. e = the file's entry or null: { by (holder email, '' = nobody), login, since, beat, kind,
// reqs: [{ by, holder, at, seen, state: wait | saving | yes | pass | no | timeout, done }], google: { src, copy, by, at } | null }.
// Returns { entry (null = delete), out (the page's answer) }.
function presenceStep_(e, op, who, now, a) {
  a = a || {};
  const me = who.email;
  if (e) {
    e.reqs = (e.reqs || []).map(function (q) {
      if (q.state === 'wait' && now - q.at > EDIT_ASK_MS) return Object.assign({}, q, { state: 'timeout', done: now });
      if (q.state === 'saving' && now - q.done > EDIT_SAVE_MS) return Object.assign({}, q, { state: 'no', done: now });
      return q;
    }).filter(function (q) { return now - (q.done || q.at) <= 10 * 60e3; }); // answered ones are kept 10 min
  }
  const held = !!(e && e.by && now - e.beat <= EDIT_HOLD_MS);
  const mine = held && e.by === me;
  const take = function () {
    const keep = mine ? e : null;
    return { by: me, login: who.login || me, since: keep ? keep.since : now, beat: now, kind: String(a.kind || (e && e.kind) || ''),
      reqs: keep ? keep.reqs : [], google: e && e.google ? e.google : null };
  };
  const tidy = function (x) { return x && (x.by || x.reqs.length || x.google) ? x : null; };
  const mineLast = function () { const l = e ? e.reqs.filter(function (q) { return q.by === me; }) : []; return l[l.length - 1] || null; };

  if (op === 'claim') {
    if (e && e.google && !held && !a.page) return { entry: e, out: { state: 'google', src: e.google.src, by: e.google.by } };
    if (!held || mine) return { entry: take(), out: { state: 'mine' } };
    let q = e.reqs.filter(function (x) { return x.by === me && (x.state === 'wait' || x.state === 'saving'); })[0];
    if (q) q.seen = now;
    else { q = { by: me, holder: e.by, at: now, seen: now, state: 'wait' }; e.reqs.push(q); }
    return { entry: e, out: { state: 'busy', by: e.by, at: q.at } };
  }
  if (op === 'beat') {
    if (held && !mine) return { entry: e, out: { lost: e.by } };
    if (!held) return { entry: take(), out: { reqs: [] } }; // lapsed while away, and nobody else took it
    e.beat = now;
    return { entry: e, out: { reqs: e.reqs.filter(function (q) { return q.state === 'wait' && now - q.seen <= EDIT_SEEN_MS; })
      .map(function (q) { return { by: q.by, at: q.at }; }) } };
  }
  if (op === 'ask') {
    const q = mineLast();
    if (!q) return { entry: tidy(e), out: { state: held ? 'gone' : 'free' } };
    if ((q.state === 'wait' || q.state === 'timeout') && !held) { // the holder left: the file is free to claim
      e.reqs = e.reqs.filter(function (x) { return x !== q; });
      return { entry: tidy(e), out: { state: 'free' } };
    }
    if (q.state === 'wait') {
      q.seen = now;
      return { entry: e, out: { state: 'wait', by: e.by, at: q.at } };
    }
    if (q.state === 'yes') return { entry: e, out: { state: 'yes', src: e.google ? e.google.src : '', by: q.holder } };
    return { entry: e, out: { state: q.state, by: q.holder } }; // saving | no | timeout
  }
  if (op === 'answer') {
    if (!mine) throw new Error('You are no longer editing this file');
    e.beat = now;
    e.reqs.forEach(function (q) {
      if (q.state === 'wait' && !a.fail) { q.state = a.yes ? 'saving' : 'no'; q.done = now; }
      if (q.state === 'saving' && a.fail) { q.state = 'no'; q.done = now; } // the save failed: the holder stays
    });
    return { entry: e, out: { ok: true } };
  }
  if (op === 'handoff') {
    if (!mine) throw new Error('You are no longer editing this file');
    if (!/^[\w-]{10,}$/.test(String(a.src || ''))) throw new Error('Bad file id');
    e.google = { src: String(a.src), copy: String(a.copy || ''), by: me, at: now };
    e.reqs.forEach(function (q) { if (q.state === 'saving' || q.state === 'wait') { q.state = 'yes'; q.done = now; } });
    e.by = ''; e.beat = 0;
    return { entry: e, out: { ok: true } };
  }
  if (op === 'pass') {
    if (!mine) throw new Error('You are no longer editing this file');
    const waiting = e.reqs.filter(function (q) { return q.state === 'saving' || q.state === 'wait'; });
    const next = waiting[0];
    if (!next) { e.by = ''; e.beat = 0; return { entry: tidy(e), out: { ok: true } }; }
    next.state = 'pass'; next.done = now; next.holder = me;
    waiting.slice(1).forEach(function (q) { q.state = 'wait'; q.holder = next.by; q.at = now; q.seen = now; }); // they ask the new holder
    e.by = next.by; e.login = next.by; e.beat = now; e.since = now;
    return { entry: e, out: { ok: true, to: next.by } };
  }
  if (op === 'release') {
    if (mine) { e.by = ''; e.beat = 0; }
    return { entry: tidy(e), out: { ok: true } };
  }
  if (op === 'cancel') {
    if (e) e.reqs = e.reqs.filter(function (q) { return !(q.by === me && q.state === 'wait'); });
    return { entry: tidy(e), out: { ok: true } };
  }
  throw new Error('Bad presence op');
}

// The file a Save to site from the Edit page would replace: { id, at, by }. Noted documents (v2.15) have a Word slot
// and a PDF slot ('noted:<ref>:docx' | 'noted:<ref>:pdf'); an editor opened before v2.15 sends 'noted:<ref>', which
// adds: { id (the last), count, adds: true }.
function slotFile_(org, slot) {
  slot = String(slot || '');
  const one = function (f, o) { return { id: f ? f.id : '', at: o ? o.at : '', by: o ? o.by : '' }; };
  if (slot === 'xl') { const o = orgPitchOut_(orgPitchRow_(org)); return one(o && o.file, o); }
  if (slot === 'form') { const o = orgPreOut_(orgPreRow_(org)); return one(o.file, o.file ? o : null); }
  if (/^doc:/.test(slot)) return { id: '', adds: true }; // v2.21: an edited document is added, never replaces
  let m = slot.match(/^pre:(.+):(pdf|docx)$/);
  if (m) {
    const r = feedbackRows_('PrePitch').filter(function (x) { return x['Project Ref'] === m[1]; })[0];
    const o = r ? preOut_(r) : null;
    return one(o && (m[2] === 'pdf' ? o.pdfFile : o.docxFile), o);
  }
  m = slot.match(/^noted:([^:]+)(?::(pdf|docx))?$/);
  if (m) {
    const r = feedbackRows_('Pitching').filter(function (x) { return x['Project Ref'] === m[1]; })[0];
    const o = r ? pitchOut_(r) : null; const list = o ? o.noted : [];
    if (m[2]) return one(list.filter(function (f) { return notedKind_(f.name) === (m[2] === 'pdf' ? 'pdf' : 'word'); })[0], o);
    return { id: list.length ? list[list.length - 1].id : '', count: list.length, at: o ? o.at : '', by: o ? o.by : '', adds: true };
  }
  throw new Error('Bad slot');
}

/* ---------- auth ---------- */

// Firebase ID token → verified email (same check as the pitching site's Code.gs). A verified token is remembered
// for 10 minutes (tokens live 1 hour), so most requests skip the round trip to Google.
function verifyUser_(idToken) {
  if (!idToken) throw new Error('Not signed in');
  const c = CacheService.getScriptCache();
  const key = 'tok:' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, idToken));
  const hit = c.get(key);
  if (hit) return { email: hit };
  const res = UrlFetchApp.fetch('https://identitytoolkit.googleapis.com/v1/accounts:lookup?key=' + prop_('FIREBASE_API_KEY'), {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    payload: JSON.stringify({ idToken: idToken }),
  });
  if (res.getResponseCode() !== 200) throw new Error('Session expired — sign in again');
  const u = JSON.parse(res.getContentText()).users[0];
  if (!u.email || !u.emailVerified) throw new Error('Email not verified');
  const email = u.email.toLowerCase();
  c.put(key, email, 600);
  return { email: email };
}

/* ---------- daily backup (v2.6.1) ---------- */
// A dated copy of our Sheet in "TUSU Pitch 2 Backups" (the script owner's My Drive, private), keeping the latest 14.
// Runs from a daily time-driven trigger added once in the editor (Triggers -> dailyBackup -> Day timer). Google emails
// the owner if a run fails. Restoring is manual: open a backup and copy the rows back.
const BACKUP_FOLDER = 'TUSU Pitch 2 Backups';
const BACKUP_PREFIX = 'TUSU Pitch 2 Feedback - backup ';
const BACKUP_KEEP = 14;
function dailyBackup() {
  const root = DriveApp.getRootFolder();
  const found = root.getFoldersByName(BACKUP_FOLDER);
  const folder = found.hasNext() ? found.next() : root.createFolder(BACKUP_FOLDER);
  const name = BACKUP_PREFIX + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  if (!folder.getFilesByName(name).hasNext()) DriveApp.getFileById(FEEDBACK_SHEET_ID).makeCopy(name, folder);
  const all = [];
  const it = folder.getFiles();
  while (it.hasNext()) { const f = it.next(); if (f.getName().indexOf(BACKUP_PREFIX) === 0) all.push(f); }
  all.sort(function (a, b) { return a.getName() < b.getName() ? 1 : -1; }); // newest first (dates sort as text)
  all.slice(BACKUP_KEEP).forEach(function (f) { f.setTrashed(true); });
  Logger.log('Backup ' + name + ' in ' + folder.getUrl() + ' (' + Math.min(all.length, BACKUP_KEEP) + ' kept)');
}

/** Run once from the editor after deploying v2.5: fills the hidden file twins of rows saved before them. */
function backfillFileJson() {
  ['PrePitch', 'Pitching'].forEach(function (name) {
    const sh = tab_(name);
    if (sh.getLastRow() < 2) return;
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const v = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
    FILE_COLS.forEach(function (c) {
      const i = head.indexOf(c); const t = head.indexOf(c + TWIN);
      if (i < 0 || t < 0) return;
      const rich = sh.getRange(2, i + 1, v.length, 1).getRichTextValues();
      const raw = sh.getRange(2, i + 1, v.length, 1).getValues();
      sh.getRange(2, t + 1, v.length, 1).setValues(v.map(function (r, n) { return [r[0] === '' ? '' : JSON.stringify(filesIn_(rich[n][0], raw[n][0]))]; }));
    });
  });
  bump_('PrePitch', 'Pitching');
  Logger.log('File twins filled.');
}

/** Run once from the editor: authorizes the scopes and creates our tabs. */
function setup() {
  Object.keys(TABS).forEach(tab_);
  DriveApp.getFolderById(DRIVE_FOLDER_ID).getName();
  SpreadsheetApp.openById(prop_('SUBMISSIONS_SHEET_ID')).getName();
  Logger.log('Ready. Owner (always Admin): ' + owner_());
}
