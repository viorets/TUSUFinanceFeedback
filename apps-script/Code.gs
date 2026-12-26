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
const CODE_VERSION = 'v2.28';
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
  OrgPrePitch: ['Org Ref', 'Feedback Note', 'Budget Form Feedback File', 'Updated At', 'Updated By', 'Budget Form Feedback File JSON',
    'Finished At', 'Finished By'], // v2.22: "Mark as done" on the budget-form box (setOrgPreFinished_)
  OrgPitching: ['Org Ref', 'Correct Excel File', 'Updated At', 'Updated By', 'Correct Excel File JSON',
    'Finished At', 'Finished By', 'Note'], // Finished (v2.21): "Mark as finished" on the box (setOrgFinished_); Note (v2.22)
  Export_Log: ['Logged At', 'By', 'Parts', 'Format'],
  Resubmission: ['Project Ref', 'Org Ref', 'Project Name', 'Decision', 'Updated At', 'Updated By', 'Feedback', 'Discretion Adjustment'], // Feedback (v2.10): Not Approved needs it or section 2 (v2.22)
  Resubmission_Log: ['Logged At', 'By', 'Project Ref', 'Org Ref', 'Field', 'Old', 'New'],
  Settings: ['Key', 'Value', 'Updated At', 'Updated By'],
  OrgStatus: ['Org Ref', 'Status', 'Updated At', 'Updated By'],
  Texts: ['Key', 'EN', 'TH', 'Updated At', 'Updated By'],
  Plan_Log: ['Logged At', 'By', 'Action', 'Fingerprint', 'Details'], // budget plan: Prepared / Signed / Template / Ceiling / Signed copy
  MasterData: ['Kind', 'Code', 'EN', 'TH', 'Type', 'Campus', 'Category', 'Active', 'Updated At', 'Updated By'],
};
// Feedback questions the Owner can mark Required / Not required, with their defaults (= the rules before v2).
// Keep in step with QUESTIONS in public/js/project.js.
// v2.22: Pre-pitch is tracked again: its note (section 1 or 2) and "Mark as done".
const QUESTIONS = {
  'pre.note': true, 'pre.finished': false, 'pre.approvedBudget': false, // the Pre-pitch Estimated Approved budget
  'pitch.summary': false, 'pitch.finalBudget': true, 'pitch.noted': false, 'resub.decision': true,
  // v2.21: the project marked finished; the organization's Correct Excel file marked finished (counts for each project)
  'pitch.finished': false, 'pitch.excelFinished': false,
  // v2.22: the Excel boxes (one per organization, counts for each project): their note, and the budget-form box marked done
  'pre.formNote': false, 'pre.formFinished': false, 'pitch.excelNote': false,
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

const ACTIONS = {
  boot: boot_, org: org_, upload: upload_, savePrePitch: savePrePitch_, savePitching: savePitching_,
  admin: admin_, saveUsers: saveUsers_, setInCharge: setInCharge_, saveResubmit: saveResubmit_,
  dashboard: dashboard_, saveAllocated: saveAllocated_,
  setOrgStatus: setOrgStatus_, saveTexts: saveTexts_, saveRequired: saveRequired_, savePhases: savePhases_,
  exportData: exportData_, printData: printData_, saveExternalLink: saveExternalLink_, saveShowEst: saveShowEst_, saveLampang: saveLampang_,
  saveOrgPrePitch: saveOrgPrePitch_, myProjects: myProjects_, setRestored: setRestored_,
  saveOrgPitching: saveOrgPitching_, setOrgFinished: setOrgFinished_, renameFile: renameFile_, uploadStart: uploadStart_, uploadDone: uploadDone_, mailData: mailData_,
  savePhaseDates: savePhaseDates_, saveMarkupDefaults: saveMarkupDefaults_, saveRoundKinds: saveRoundKinds_, markupOpen: markupOpen_, saveMarkupDraft: saveMarkupDraft_, markupCopy: markupCopy_, markupExport: markupExport_,
  presence: presence_, saveMarked: saveMarked_, setFinished: setFinished_, saveMasterData: saveMasterData_, carryToPitching: carryToPitching_,
  carryNotesToPitching: carryNotesToPitching_, setPreFinished: setPreFinished_, setOrgPreFinished: setOrgPreFinished_,
  planData: planData_, planTemplate: planTemplate_, savePlanFile: savePlanFile_, savePlanCeiling: savePlanCeiling_, signPlan: signPlan_,
};

function doPost(e) {
  MEMO_ = {};
  try {
    const req = JSON.parse(e.postData.contents);
    const fn = ACTIONS[req.action];
    if (!fn) throw new Error('Unknown action');
    const user = verifyUser_(req.idToken);
    user.login = user.email; // the Gmail actually signed in (Google copies are shared with it)
    user.email = mainEmail_(user.email);
    user.role = roleOf_(user.email);
    if (!user.role) throw new Error('NO_ACCESS');
    return json_(Object.assign({ ok: true, v: CODE_VERSION }, fn(req, user))); // v: pages opened before a release say so (api.js)
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function doGet(e) {
  MEMO_ = {};
  return json_({ ok: true, service: 'TUSU Budget Pitching — Feedback' });
}

/* ---------- reads ---------- */

// List page: per-organization summary, unfinished approvals, persons in charge, removed organizations.
// Admins also get the user list (for the person-in-charge dropdowns).
function boot_(req, user) {
  const core = cached_('boot', function () {
    const s = subs_();
    const pitch = byKey_(tabRows_('Pitching'), 'Project Ref');
    const xlRows = byKey_(tabRows_('OrgPitching'), 'Org Ref'); // v2.21: Correct Excel finished (pitchDone_)
    const resub = byKey_(tabRows_('Resubmission'), 'Project Ref');
    const ph = phases_();
    const orgs = {};
    // pending = projects unfinished on Pitching or Re-submission; proposed / approved = budget totals (approved:
    // the Pitching tab's final approved budgets, null while none is set).
    // v2.10 adds: est = Estimated Approved budget (the saved Pre-pitch approved budgets; v2.26: none saved counts 0),
    // pp / rp = projects unfinished on Pitching / Re-submission, ok = projects Approved at Re-submission, fin = their
    // pitched budgets (the final budget), ver / vers = submission versions (with their round code),
    // slots = the pitching slots of its projects.
    // v2.13: rounds = the Re-Submission round codes it submitted in, rs = how many.
    const pre = byKey_(tabRows_('PrePitch'), 'Project Ref');
    const formRows = byKey_(tabRows_('OrgPrePitch'), 'Org Ref'); // v2.22: the budget-form box (preDone_)
    const org = function (ref) {
      return orgs[ref] || (orgs[ref] = { count: 0, pending: 0, at: '', people: [], proposed: 0, approved: null, est: 0, pp: 0, rp: 0, ok: 0, dec: 0, fin: null,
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
      const pendPre = ph.prepitch && !preDone_(pre[ref], formRows[p['Org Ref']]); // v2.22: pr = projects unfinished on Pre-pitch
      if (pendP || pendR || pendPre) x.pending++;
      if (pendPre) x.pr++;
      if (pendP) x.pp++;
      if (pendR) x.rp++;
      const prop = num_(p['Budget']) || 0;
      x.proposed += prop;
      const est = pre[ref] ? num_(pre[ref]['Approved Budget']) : null;
      if (est != null) x.est += est; // v2.26: saved estimates only, as the Dashboard and the organization page
      const fin = pitch[ref] ? num_(pitch[ref]['Final Approved Budget']) : null;
      if (fin != null) x.approved = (x.approved || 0) + fin;
      if (resub[ref] && resub[ref]['Decision']) x.dec++; // dec = projects with a Re-submission decision
      if (resub[ref] && resub[ref]['Decision'] === 'Approved') { x.ok++; if (fin != null) x.fin = (x.fin || 0) + fin; }
    });
    const pOf = {}; s.projects.forEach(function (p) { (pOf[p['Org Ref']] = pOf[p['Org Ref']] || []).push(p['Project Ref']); });
    schedule_().forEach(function (r) {
      const ref = String(r.ref).replace(/-P\d+$/, '');
      if (orgs[ref] && r.date) slotRefs_(r, pOf[ref] || []).forEach(function () { orgs[ref].slots.push([r.date, r.start, r.end, r.room, r.link]); });
    });
    users_().forEach(function (u) { u.orgs.forEach(function (ref) { org(ref).people.push(u.email); }); });
    return { orgs: orgs, removed: hidden_(s.log), closed: closed_(), texts: texts_(), required: required_(), phases: phases_(), dates: phaseDates_(), link: externalLink_(), rounds: rounds_(), master: masterData_(), showEst: showEst_(), lampang: lampangIn_(), schedSaved: SCHED_SAVED_, fsErr: FS_ERR_ };
  });
  // names: display name per email (set in the admin console); the site shows the email where none is set.
  const names = {};
  users_().forEach(function (u) { if (u.name) names[u.email] = u.name; });
  const out = { me: { email: user.email, role: user.role, owner: user.email === owner_(), control: canControl_(user), log: canLog_(user), case: canCase_(user) },
    orgs: core.orgs, removed: core.removed, closed: core.closed, texts: core.texts, required: core.required, phases: core.phases,
    dates: core.dates, link: core.link, showEst: core.showEst, lampang: core.lampang, rounds: core.rounds, master: core.master, names: names, schedSaved: !!core.schedSaved };
  // The person-in-charge picker (v2.10: Staff too).
  if (user.email === owner_() && core.fsErr) out.fsErr = core.fsErr; // why the bookings could not be read (v2.28)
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
    tabRows_('PrePitch').forEach(function (r) { if (refs.indexOf(r['Project Ref']) >= 0) pre[r['Project Ref']] = preOut_(r); });
    const pitch = {};
    tabRows_('Pitching').forEach(function (r) { if (refs.indexOf(r['Project Ref']) >= 0) pitch[r['Project Ref']] = pitchOut_(r); });
    const resub = {};
    tabRows_('Resubmission').forEach(function (r) { if (refs.indexOf(r['Project Ref']) >= 0 || r['Project Ref'] === ref) resub[r['Project Ref']] = resubOut_(r); }); // ref: the Excel decision
    const slots = {};
    schedule_().forEach(function (r) { slotRefs_(r, refs).forEach(function (p) { slots[p] = r; }); });
    // Re-submitted data (v2.13): the organization's latest Re-Submission round and its projects, by Project Ref.
    const ro = latestResub_(s, ref);
    const resubmitted = ro ? {
      round: roundOf_(ro), version: ro['Version'], at: iso_(ro['Submitted At']), total: num_(ro['Total Proposed Budget']), projects: {},
      budgetForm: String(ro['Budget Proposal Form (.xlsx)'] || ''), // the round's re-submitted Excel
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
  const old = (at && rowAt_(sh, at)) || {};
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
    'Updated At': now, 'Updated By': user.email, 'Finished At': old['Finished At'] || '', 'Finished By': old['Finished By'] || '',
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
  const old = (at && rowAt_(sh, at)) || {};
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
    const w = preOut_((pat && rowAt_(psh, pat)) || {});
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
    const dw = preOut_((dat && rowAt_(dsh, dat)) || {});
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
  const was = pitchOut_((at && rowAt_(sh, at)) || {});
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
  const join = function (old, add) {
    if (!String(add).trim()) return old;
    return text_(req.mode === 'append' && String(old).trim() ? old + '\n\n' + add : add, 20000);
  };
  // v2.22: no ref = the budget-form box's note into the Correct Excel box's note (one section, no split).
  if (!req.ref) {
    const o = org__(req.org);
    open_(o.org);
    phaseOn_('pitching');
    const note = orgPreOut_(orgPreRow_(o.org)).note;
    if (!noted_(note)) throw new Error('No saved Pre-pitch note to carry on');
    const xsh = tab_('OrgPitching'); const xat = rowOf_(xsh, o.org);
    const xold = (xat && rowAt_(xsh, xat)) || {};
    return saveOrgPitching_({ org: o.org, data: { excel: files_(xold['Correct Excel File'])[0] || null, note: join(String(xold['Note'] || ''), note) } }, user);
  }
  const p = project_(req.ref);
  if (p.org !== String(req.org || '')) throw new Error('Bad project');
  open_(p.org);
  phaseOn_('pitching');
  const psh = tab_('PrePitch'); const pat = rowOf_(psh, p.ref);
  const pre = preOut_((pat && rowAt_(psh, pat)) || {});
  if (!noted_(pre.note, pre.disc)) throw new Error('No saved Pre-pitch note to carry on');
  const sh = tab_('Pitching'); const at = rowOf_(sh, p.ref);
  const was = pitchOut_((at && rowAt_(sh, at)) || {});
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
  const old = (at && rowAt_(sh, at)) || {};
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
  markRow_(sh, TABS.Pitching, row, at);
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
  const old = (at && rowAt_(sh, at)) || {};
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
  markRow_(sh, TABS.PrePitch, row, at);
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
  // v2.22: no note sent (the editor's save, an older page) keeps the saved one; a new file keeps the mark.
  const row = { 'Org Ref': o.org, 'Correct Excel File': one_(excel), 'Updated At': now, 'Updated By': user.email,
    'Finished At': old['Finished At'] || '', 'Finished By': old['Finished By'] || '', 'Note': keep_(d.note, old['Note'], 20000) };
  const log = [['Correct Excel File', 'Correct Excel file'], ['Note', 'Correct Excel note']].filter(function (k) { return logText_(old[k[0]]) !== logText_(row[k[0]]); })
    .map(function (k) { return [now, user.email, '', o.org, k[1], cell_(logText_(old[k[0]])), cell_(logText_(row[k[0]]))]; });
  if (!log.length) return { orgPitch: orgPitchOut_(at ? old : null), changed: 0 };
  fresh_(at && old, req.base);
  stillOpen_(o.org);
  saveRow_(sh, TABS.OrgPitching, row, at);
  const lg = tab_('Pitching_Log');
  log.forEach(function (r) { lg.appendRow(r); });
  bump_('OrgPitching', 'Pitching_Log');
  return { orgPitch: orgPitchOut_(row), changed: log.length };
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
  if (is && isReq_('pitch.excelNote') && !noted_(old['Note'])) throw new Error('Save the required answers first'); // v2.22
  const was = old['Finished At'] ? 'Yes' : '';
  if (was === is) return { orgPitch: orgPitchOut_(at ? old : null), changed: 0 };
  const now = new Date();
  const row = { 'Org Ref': o.org, 'Correct Excel File': files_(old['Correct Excel File']), 'Updated At': old['Updated At'] || '', 'Updated By': old['Updated By'] || '',
    'Finished At': is ? now : '', 'Finished By': is ? user.email : '', 'Note': old['Note'] || '' };
  stillOpen_(o.org);
  markRow_(sh, TABS.OrgPitching, row, at);
  tab_('Pitching_Log').appendRow([now, user.email, '', o.org, 'Correct Excel finished', was, is]);
  bump_('OrgPitching', 'Pitching_Log');
  return { orgPitch: orgPitchOut_(row), changed: 1 };
}

// "Mark as done" on the budget-form box (v2.22), as setOrgFinished_ on Pitching; logged in PrePitch_Log.
function setOrgPreFinished_(req, user) {
  need_(user, 'Staff');
  const o = org__(req.org);
  open_(o.org);
  phaseOn_('prepitch');
  const sh = tab_('OrgPrePitch');
  const at = rowOf_(sh, o.org);
  const old = (at && rowAt_(sh, at)) || {};
  const is = req.finished === true ? 'Yes' : '';
  if (is && isReq_('pre.formNote') && !noted_(old['Feedback Note'])) throw new Error('Save the required answers first');
  const was = old['Finished At'] ? 'Yes' : '';
  if (was === is) return { orgPre: orgPreOut_(old), changed: 0 };
  const now = new Date();
  const row = Object.assign({}, old, { 'Org Ref': o.org, 'Budget Form Feedback File': files_(old['Budget Form Feedback File']),
    'Finished At': is ? now : '', 'Finished By': is ? user.email : '' });
  stillOpen_(o.org);
  markRow_(sh, TABS.OrgPrePitch, row, at);
  tab_('PrePitch_Log').appendRow([now, user.email, '', o.org, 'Budget form finished', was, is]);
  bump_('OrgPrePitch', 'PrePitch_Log');
  return { orgPre: orgPreOut_(row), changed: 1 };
}

// Re-submission decision for one project: 'Approved', 'Not Approved' or '' (cleared).
function saveResubmit_(req, user) {
  need_(user, 'Staff');
  // The organization's re-submitted Excel has its own decision: a row keyed by the org code.
  const p = ORG_REF.test(String(req.ref || '')) ? { ref: org__(req.ref).org, org: String(req.ref), name: 'Excel' } : project_(req.ref);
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
    const removed = budgetGone_(s);
    const money = function (name, col) {
      const out = {};
      tabRows_(name).forEach(function (r) { const v = num_(r[col]); if (v != null) out[r['Project Ref']] = v; });
      return out;
    };
    const approved = money('PrePitch', 'Approved Budget');
    const pitched = money('Pitching', 'Final Approved Budget');
    const decision = {};
    tabRows_('Resubmission').forEach(function (r) { if (r['Decision']) decision[r['Project Ref']] = r['Decision']; });
    const or = function (o, k) { return k in o ? o[k] : null; };
    return {
      allocated: allocated_(), allocatedLp: allocatedLp_(), lampang: lampangIn_(),
      projects: s.projects.filter(function (p) { return removed.indexOf(p['Org Ref']) < 0; }).map(function (p) {
        const ref = p['Project Ref'];
        return { ref: ref, org: p['Org Ref'], name: p['Project Name'], budget: num_(p['Budget']) || 0,
          approved: or(approved, ref), pitched: or(pitched, ref), decision: decision[ref] || '' };
      }),
    };
  });
}

function allocated_(key) {
  const r = settings_().filter(function (x) { return x['Key'] === (key || 'Allocated Budget'); })[0];
  return r ? num_(r['Value']) : null;
}
// Lampang's own allocated budget (v2.25): the Organizations list's Lampang card while Lampang is excluded.
function allocatedLp_() { return allocated_('Allocated Budget Lampang'); }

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
  const lp = req.lampang === undefined ? undefined : money_(req.lampang); // both checked before either is saved
  setSetting_('Allocated Budget', v, user);
  if (lp !== undefined) setSetting_('Allocated Budget Lampang', lp, user); // a page before v2.25 sends none
  return { allocated: v === '' ? null : v, allocatedLp: allocatedLp_() };
}

// Include Lampang's budget (v2.24, Admin tab; default included). Off: Lampang (LP-) organizations are left out of the
// Dashboard, the exports and the Organizations list totals. Admins and Chiefs.
function lampangIn_() {
  const r = settings_().filter(function (x) { return x['Key'] === 'Include Lampang'; })[0];
  return !r || String(r['Value']) !== 'false';
}
function saveLampang_(req, user) {
  need_(user, 'Chief');
  setSetting_('Include Lampang', req.on === false ? 'false' : 'true', user);
  return { lampang: lampangIn_() };
}
// Organizations left out of budget totals and exports: removed ones, plus Lampang's while it is excluded.
// v2.26: include = the export's own "Include Lampang organizations" choice; not sent = the Admin switch.
function budgetGone_(s, include) {
  const gone = hidden_(s.log);
  if (include === true || (include !== false && lampangIn_())) return gone;
  return gone.concat(s.orgs.map(function (o) { return o['Org Ref']; }).concat(s.projects.map(function (p) { return p['Org Ref']; }))
    .filter(function (r) { return /^LP-/.test(r); }));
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
  // A question the page did not send (an older page) keeps its saved choice, as savePhases_ does.
  Object.keys(QUESTIONS).forEach(function (k) { out[k] = k in v ? v[k] === true : required_()[k]; });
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
  const out = cached_('admin', function () { return { removed: removed_(submissionLog_()), restored: restored_(), allocated: allocated_(), allocatedLp: allocatedLp_(), phases: phases_(), dates: phaseDates_(), markup: markupDefaults_(), rounds: rounds_() }; });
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

// Organization page: show the total Estimated Approved budget (Control switch; default shown).
function showEst_() {
  const r = settings_().filter(function (x) { return x['Key'] === 'Show Estimated Total'; })[0];
  return !r || String(r['Value']) !== 'false';
}
function saveShowEst_(req, user) {
  needControl_(user);
  setSetting_('Show Estimated Total', req.on === false ? 'false' : 'true', user);
  return { showEst: showEst_() };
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
  const gone = budgetGone_(s, req.lampang);
  const parts = ['organizations', 'projects'].concat(['prepitch', 'pitching', 'resubmit', 'emails'].filter(function (k) { return want[k]; }));
  const fmt = req.format === 'csv' ? 'CSV' : req.format === 'feedback' ? 'Feedback' : 'Excel'; // Feedback: the page keeps no contacts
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
    const pre = byKey_(tabRows_('PrePitch'), 'Project Ref');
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
    const pit = byKey_(tabRows_('Pitching'), 'Project Ref');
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
// budgets, Committee feedback (= the Pitching summary) and the original proposal links. Approved = the Pitching final approved budget.
function mailData_(req, user) {
  need_(user, 'Admin');
  tab_('Export_Log').appendRow([new Date(), user.email, 'mailing', 'Mailing']);
  const merge = mergeOf_(req.merge); const docs = req.docs === true;
  const s = subs_();
  const gone = budgetGone_(s, req.lampang);
  const pit = byKey_(tabRows_('Pitching'), 'Project Ref');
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
    { 'Proposal PDF': p['Proposal .pdf'] || '', 'Proposal DOCX': p['Proposal .docx'] || '' });
    // 21 Dec 2026: Proposal PDF/DOCX (original submission) stay; noted feedback Word/PDF dropped.
  });
  return { orgs: outOrgs, projects: outProjects };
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
    // v2.28: cached as { rows, saved } (saved = Firestore failed, so these are the Sheet's saved times). The Firestore
    // result is cached too (v2.27 dropped it, so every request read Firestore again), for FS_SECONDS.
    const fsp = fsProject_();
    const c = CacheService.getScriptCache(); const key = fsp ? 'schedfs2@' + fsBucket_() : 'sched2@' + stamp_('schedule');
    let got = fsp || id ? cacheGet_(c, key) : { rows: [], saved: false };
    if (got === undefined) {
      let rows; let saved = false;
      if (fsp) {
        try { rows = fsSchedule_(fsp); } catch (e) {
          FS_ERR_ = String(e.message).slice(0, 300); console.warn('Pitching bookings: ' + FS_ERR_);
          // The service account failed (wrong key, access not active yet): the owner's own access before the Sheet.
          if (fsSa_()) try { FS_OWNER_ = true; rows = fsSchedule_(fsp); } catch (e2) { FS_ERR_ += ' | owner: ' + String(e2.message).slice(0, 200); }
          if (rows === undefined) { saved = !!id; if (!id) rows = []; } // falls back to the Sheet
        }
      }
      if (rows === undefined) {
        rows = rows_(SpreadsheetApp.openById(id).getSheetByName('Schedule')).filter(function (r) { return PROJECT_REF.test(String(r['Project Ref'] || '')); }).map(function (r) {
          const link = String(r['Meeting Link'] || '').trim();
          return { ref: r['Project Ref'], date: day(r['Date']), start: time(r['Start']), end: time(r['End']), room: String(r['Room'] || ''),
            link: /^https:\/\/\S+$/.test(link) ? link : '' };
        });
      }
      got = { rows: rows, saved: saved, err: FS_ERR_ };
      cachePut_(c, key, got, fsp ? FS_SECONDS : undefined);
    }
    SCHED_SAVED_ = !!got.saved; FS_ERR_ = got.err || '';
    return got.rows;
  });
}
let FS_ERR_ = ''; // the last Firestore read error (shown to the owner only), '' = none
let FS_OWNER_ = false; // read with the owner's own access although PITCHING_SA is set (it failed)
function fsSa_() { return PropertiesService.getScriptProperties().getProperty('PITCHING_SA') || ''; }
let SCHED_SAVED_ = false; // set by schedule_(): the times shown are the Sheet's saved copy, as Firestore could not be read
const FS_SECONDS = 180; // v2.28: how long the pitching bookings read from Firestore are kept (was 30 s)
function fsBucket_() { return 'f' + Math.floor(Date.now() / (FS_SECONDS * 1000)); }

// The project refs one schedule row covers, of the refs given. A Firestore row is one organization's whole block
// (ref = Org Ref, v2.28): every project of that organization gets it, however many slots were booked. A Sheet row is
// one project. An organization with no known projects keeps its block under its own ref, so it still shows.
function slotRefs_(r, refs) {
  const ref = String(r.ref);
  if (!ORG_REF.test(ref)) return refs.indexOf(ref) >= 0 ? [ref] : [];
  const mine = refs.filter(function (p) { return p.indexOf(ref + '-P') === 0; });
  return mine.length ? mine : [ref];
}

// v2.27: the pitching site's Firebase project (script property PITCHING_PROJECT, e.g. tusu-budget-pitching). When set,
// the slots come straight from its Firestore bookings, read with the script owner's Google access (an Owner / Datastore
// Viewer there); the Schedule Sheet is then only the fallback when the read fails.
function fsProject_() { return PropertiesService.getScriptProperties().getProperty('PITCHING_PROJECT') || ''; }

// bookings/{round}_{org} of the current round (meta/app.round) = { org, committee, date, start (minutes), count, unit }:
// one block per organization, so each of its projects P01..Pnn gets the whole block. Room = committee name, link =
// committeeLinks/{code}.link.
function fsSchedule_(project) {
  const base = 'https://firestore.googleapis.com/v1/projects/' + encodeURIComponent(project) + '/databases/(default)/documents';
  const fetch = function (path, body) {
    const r = UrlFetchApp.fetch(base + path, { method: body ? 'post' : 'get', contentType: 'application/json', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + fsToken_() }, payload: body ? JSON.stringify(body) : undefined });
    if (r.getResponseCode() !== 200) throw new Error(r.getResponseCode() + ' ' + r.getContentText().slice(0, 200));
    return JSON.parse(r.getContentText());
  };
  const val = function (v) { return !v ? null : 'stringValue' in v ? v.stringValue : 'integerValue' in v ? Number(v.integerValue) : 'doubleValue' in v ? v.doubleValue : null; };
  const f = function (d, k) { return val(d && d.fields && d.fields[k]); };
  const code = function (d) { return d.name.slice(d.name.lastIndexOf('/') + 1); };
  const list = function (col) {
    let out = []; let page = '';
    do { const r = fetch('/' + col + '?pageSize=300' + (page ? '&pageToken=' + encodeURIComponent(page) : '')); out = out.concat(r.documents || []); page = r.nextPageToken; } while (page);
    return out;
  };
  const round = f(fetch('/meta/app'), 'round');
  if (!round) return [];
  const names = {}; list('committees').forEach(function (d) { names[code(d)] = f(d, 'name') || code(d); });
  const links = {}; list('committeeLinks').forEach(function (d) { links[code(d)] = f(d, 'link') || ''; });
  const docs = fetch(':runQuery', { structuredQuery: { from: [{ collectionId: 'bookings' }],
    where: { fieldFilter: { field: { fieldPath: 'round' }, op: 'EQUAL', value: { stringValue: round } } } } });
  const hm = function (m) { return ('0' + Math.floor(m / 60)).slice(-2) + ':' + ('0' + m % 60).slice(-2); };
  const out = [];
  docs.forEach(function (x) {
    const d = x.document; if (!d) return;
    const org = f(d, 'org'); const date = f(d, 'date'); const start = f(d, 'start'); const n = f(d, 'count') || 0; const unit = f(d, 'unit') || 0;
    if (!ORG_REF.test(String(org)) || !/^\d{4}-\d{2}-\d{2}$/.test(String(date)) || start == null) return;
    const com = f(d, 'committee'); const link = String(links[com] || '');
    // One row per organization (v2.28): its projects are matched by slotRefs_, not guessed from the slot count.
    out.push({ ref: org, date: date, start: hm(start), end: hm(start + n * unit), room: names[com] || com || '',
      link: /^https:\/\/\S+$/.test(link) ? link : '' });
  });
  return out;
}

// The access token for the pitching site's Firestore (v2.28). With script property PITCHING_SA (a service account's
// JSON key, the account given only "Cloud Datastore Viewer" on that project) the read can only read that one project;
// without it, the script owner's own access (the datastore scope in appsscript.json) is used as before.
function fsToken_() {
  const key = fsSa_();
  if (!key || FS_OWNER_) return ScriptApp.getOAuthToken();
  return memo_('fsTok', function () {
    const c = CacheService.getScriptCache(); const hit = c.get('fsTok'); if (hit) return hit;
    const k = JSON.parse(key); const now = Math.floor(Date.now() / 1000);
    const b64 = function (s) { return Utilities.base64EncodeWebSafe(s).replace(/=+$/, ''); };
    const body = b64(JSON.stringify({ alg: 'RS256', typ: 'JWT' })) + '.' + b64(JSON.stringify({ iss: k.client_email,
      scope: 'https://www.googleapis.com/auth/datastore', aud: 'https://oauth2.googleapis.com/token', iat: now, exp: now + 3600 }));
    const r = UrlFetchApp.fetch('https://oauth2.googleapis.com/token', { method: 'post', muteHttpExceptions: true,
      payload: { grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer', assertion: body + '.' + b64(Utilities.computeRsaSha256Signature(body, k.private_key)) } });
    if (r.getResponseCode() !== 200) throw new Error('Service account token: ' + r.getResponseCode() + ' ' + r.getContentText().slice(0, 200));
    const t = JSON.parse(r.getContentText()).access_token;
    c.put('fsTok', t, 3000); // tokens last an hour
    return t;
  });
}

/* ---------- rules ---------- */

// Pre-pitch "finished" (kept for the row data; not tracked since v2.2): Approved budget filled, and .docx and PDF
// each Yes, or No with a feedback file in that field.
// Required answers still empty (what "Mark as done / finished" waits for; MISSING in project.js).
function preMissing_(r) {
  return (isReq_('pre.note') && !noted_(r['Feedback Note'], r['Discretion Adjustment']))
    || (isReq_('pre.approvedBudget') && num_(r['Approved Budget']) == null);
}
function pitchMissing_(r) {
  return (isReq_('pitch.summary') && !noted_(r['Summary'], r['Discretion Adjustment'])) // v2.22: 1. or 2.
    || (isReq_('pitch.finalBudget') && num_(r['Final Approved Budget']) == null)
    || (isReq_('pitch.noted') && !notedPair_(r['Noted Documents']).length); // v2.15: either file counts
}
// box = the organization's budget-form row (v2.22): its note / mark count for each project when Control asks.
function preDone_(r, box) {
  r = r || {}; box = box || {};
  if (isReq_('pre.formNote') && !noted_(box['Feedback Note'])) return false;
  if (isReq_('pre.formFinished') && !box['Finished At']) return false;
  return !preMissing_(r) && !(isReq_('pre.finished') && !r['Finished At']);
}
function pitchDone_(r, xl) {
  r = r || {};
  if (isReq_('pitch.finished') && !r['Finished At']) return false; // v2.21
  if (isReq_('pitch.excelFinished') && !(xl && xl['Finished At'])) return false; // v2.21: the organization's Correct Excel box
  if (isReq_('pitch.excelNote') && !noted_(xl && xl['Note'])) return false; // v2.22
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
    return s;
  });
}

// Round code of a Submissions row: its Round column, else the part of Org Key before the organization
// (Org Key = <round>_<Org Ref>; Submission_Log has no Round column). '' = none (the pilot demo).
function roundOf_(r) {
  if (r['Round'] !== '' && r['Round'] != null) return String(r['Round']);
  const k = String(r['Org Key'] || '');
  return k.indexOf('_') > 0 ? k.slice(0, k.lastIndexOf('_')) : '';
}
function orgKey_(r) { return roundOf_(r) + '_' + r['Org Ref']; }
// An organization's latest Re-Submission row, or undefined.
function latestResub_(s, ref) {
  return s.resubOrgs.filter(function (x) { return x['Org Ref'] === ref; })
    .sort(function (a, b) { return orgKey_(a) < orgKey_(b) ? 1 : -1; })[0];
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
  return { file: files_(r['Correct Excel File'])[0] || null, note: String(r['Note'] || ''), at: iso_(r['Updated At']), by: r['Updated By'] || '',
    finished: r['Finished At'] ? { at: iso_(r['Finished At']), by: r['Finished By'] || '' } : null };
}

// Budget-form feedback row of one organization (or null).
function orgPreRow_(ref) {
  return tabRows_('OrgPrePitch').filter(function (r) { return r['Org Ref'] === ref; })[0] || null;
}
function orgPreOut_(r) {
  r = r || {};
  return { note: String(r['Feedback Note'] || ''), file: files_(r['Budget Form Feedback File'])[0] || null, at: iso_(r['Updated At']), by: r['Updated By'] || '',
    finished: r['Finished At'] ? { at: iso_(r['Finished At']), by: r['Finished By'] || '' } : null };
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
  return stamp0_(name);
}
function stamp0_(name) {
  // Firestore has no cheap last-updated time: the bookings are read again every FS_SECONDS (schedule_), and this stamp
  // is a digest of what was read (v2.28), so cached pages are rebuilt only when a booking really changed.
  if (name === 'schedule' && fsProject_()) {
    return memo_('stamp:fs', function () {
      const rows = schedule_();
      return 'h' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify([rows, SCHED_SAVED_]))).slice(0, 12);
    });
  }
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

// "Mark as done / finished" (v2.26, data integrity): an existing row gets only its Finished At / By cells, so a card
// saved at the same moment keeps its answers (the whole row used to be written back from this request's older read).
// No row yet: the whole new row, as saveRow_ adds it (under the lock).
function markRow_(sh, cols, row, at) {
  if (!at) return saveRow_(sh, cols, row, at);
  ['Finished At', 'Finished By'].forEach(function (c) { sh.getRange(at, cols.indexOf(c) + 1).setValue(row[c]); });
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
// so these calls stay fast. The rules are presenceStep_ (no Google services: tested in tools/test-server.mjs).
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
    const r = tabRows_('PrePitch').filter(function (x) { return x['Project Ref'] === m[1]; })[0];
    const o = r ? preOut_(r) : null;
    return one(o && (m[2] === 'pdf' ? o.pdfFile : o.docxFile), o);
  }
  m = slot.match(/^noted:([^:]+)(?::(pdf|docx))?$/);
  if (m) {
    const r = tabRows_('Pitching').filter(function (x) { return x['Project Ref'] === m[1]; })[0];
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

/* ---------- budget plan (ร่างแผนงบประมาณ) ---------- */
// The page (public/js/views/plan.js) fills a tagged Word template with the approved budgets. Admins, Chiefs and Data
// team staff only (canCase_). The template and the signed copies are in PLAN_FOLDER, in the script owner's My Drive
// and shared with nobody: Staff can open the feedback folder.
// The fingerprint is a digest of everything the document prints. "Prepared" and "Signed" are rows of Plan_Log that
// carry it, so any later change (a budget, a name, a case, the ceiling, the template) cancels both by itself.
const PLAN_FOLDER = 'TUSU Budget Plan (private)';
const PLAN_CAMPUSES = ['CT', 'TP', 'RS', 'LP', 'PY'];
function needPlan_(user) { if (!canCase_(user)) throw new Error('Only Admins, Chiefs and Data team staff can open the budget plan'); }
function planFolder_() { return child_(DriveApp.getRootFolder(), PLAN_FOLDER); }
function planSetting_(key) { const r = settings_().filter(function (x) { return x['Key'] === key; })[0]; return r ? r['Value'] : ''; }
function planTemplateOf_() { return parse_(String(planSetting_('Plan Template'))) || {}; } // { now: { id, name, at, by }, prev: the same }
function planLog_(user, action, fp, details) { tab_('Plan_Log').appendRow([new Date(), user.email, action, fp, cell_(details)]); }

// Always with Lampang, whatever the Admin switch says. No contacts.
function plan_() {
  const s = subs_();
  const gone = hidden_(s.log); const shut = closed_();
  const pit = byKey_(tabRows_('Pitching'), 'Project Ref');
  const xl = byKey_(tabRows_('OrgPitching'), 'Org Ref');
  const rs = byKey_(tabRows_('Resubmission'), 'Project Ref'); // the Excel decision is keyed by the organization's code
  const master = byKey_((masterData_() || { orgs: [] }).orgs, 'code');
  const again = {};
  const orgs = s.orgs.filter(function (o) { return gone.indexOf(o['Org Ref']) < 0; }).map(function (o) {
    const ref = o['Org Ref']; const m = master[ref] || {}; const ro = latestResub_(s, ref);
    if (ro) s.resubProjects.forEach(function (p) { if (orgKey_(p) === orgKey_(ro)) again[p['Project Ref']] = p; });
    const f = files_((xl[ref] || {})['Correct Excel File'])[0];
    return { ref: ref, name: m.th || o['Organization'] || '', campus: m.campus || ref.slice(0, 2), category: m.category || '', closed: shut[ref] || null,
      excel: f ? f.id : '', excelDecision: (rs[ref] || {})['Decision'] || '', resub: !!ro };
  }).sort(function (a, b) { return a.ref < b.ref ? -1 : 1; });
  const keep = orgs.map(function (o) { return o.ref; });
  const projects = s.projects.filter(function (p) { return keep.indexOf(p['Org Ref']) >= 0; }).map(function (p) {
    const ref = p['Project Ref']; const r = pit[ref] || {}; const a = again[ref];
    return { ref: ref, org: p['Org Ref'], no: Number(p['Project No']) || 0, name: (a && a['Project Name']) || p['Project Name'] || '',
      requested: num_(p['Budget']), approved: num_(r['Final Approved Budget']), resub: a ? num_(a['Budget']) : null,
      decision: (rs[ref] || {})['Decision'] || '', at: iso_(r['Updated At']), by: r['Updated By'] || '' };
  }).sort(function (a, b) { return a.org < b.org ? -1 : a.org > b.org ? 1 : a.no - b.no; });
  const own = num_(planSetting_('Plan Ceiling'));
  const out = { orgs: orgs, projects: projects, ceiling: own != null ? own : allocated_() };
  const t = planTemplateOf_();
  out.fingerprint = Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
    JSON.stringify([out, (t.now || {}).id || '']), Utilities.Charset.UTF_8)).slice(0, 24);
  out.template = t.now ? { name: t.now.name, at: t.now.at, by: t.now.by, prev: t.prev ? t.prev.name : '' } : null;
  return out;
}

// { prepared, signed: { at, by, details } | null, cancelled: a sign-off exists, but for other figures }.
function planState_(fp) {
  const out = { prepared: null, signed: null, cancelled: false };
  tabRows_('Plan_Log').forEach(function (r) {
    const a = r['Action']; if (a !== 'Prepared' && a !== 'Signed') return;
    if (r['Fingerprint'] !== fp) { out.cancelled = true; return; }
    out[a.toLowerCase()] = { at: iso_(r['Logged At']), by: r['By'], details: parse_(String(r['Details'])) || {} };
    if (a === 'Prepared') out.signed = null; // prepared again: signed again
  });
  if (out.prepared) out.cancelled = false;
  return out;
}
function planOut_() { const p = plan_(); p.sign = planState_(p.fingerprint); return p; }
function planData_(req, user) { needPlan_(user); return planOut_(); }
// Before anything that relies on the figures: read our tabs again from the Sheet, hand edits included.
function planFresh_() { bump_('Pitching', 'OrgPitching', 'Resubmission', 'OrgStatus', 'Settings', 'MasterData', 'Plan_Log'); }

// The template's bytes; every use is logged (what: review / check / update / template).
function planTemplate_(req, user) {
  needPlan_(user);
  const t = planTemplateOf_().now;
  if (!t) throw new Error('No template yet');
  const what = ['review', 'check', 'update', 'template'].indexOf(req.what) >= 0 ? req.what : 'template';
  tab_('Export_Log').appendRow([new Date(), user.email, 'budget plan: ' + what, 'Word']);
  return req.bytes === false ? {} : { data: Utilities.base64Encode(DriveApp.getFileById(t.id).getBlob().getBytes()) };
}

// kind: template (a new one; the one before is kept) | previous (swap back) | signed (the clean copy: only for figures signed off now).
function savePlanFile_(req, user) {
  needPlan_(user);
  planFresh_();
  const kind = req.kind; const t = planTemplateOf_();
  if (kind === 'previous') {
    if (!t.prev) throw new Error('There is no previous template');
    setSetting_('Plan Template', JSON.stringify({ now: t.prev, prev: t.now }), user);
    planLog_(user, 'Template', '', 'previous: ' + t.prev.name);
  } else if (kind === 'template' || kind === 'signed') {
    const name = text_(req.name, 150).replace(/[\\/:*?"<>|]+/g, ' ').trim();
    if (!/\.docx$/i.test(name)) throw new Error('Only a Word file (.docx) can go here');
    const bytes = Utilities.base64Decode(String(req.data || ''));
    if (bytes.length > MAX_BYTES) throw new Error('File is larger than 12 MB');
    if (bytes[0] !== 80 || bytes[1] !== 75) throw new Error('This is not a Word file (.docx)'); // PK: a zip
    let fp = '';
    if (kind === 'signed') {
      const p = planOut_(); fp = p.fingerprint;
      if (req.fingerprint !== fp || !p.sign.signed) throw new Error('The figures are not signed off, or changed after the sign-off. Reload the page.');
    }
    const f = planFolder_().createFile(Utilities.newBlob(bytes, KINDS.docx, name));
    if (kind === 'template') setSetting_('Plan Template', JSON.stringify({ now: { id: f.getId(), name: name, at: new Date().toISOString(), by: user.email }, prev: t.now || null }), user);
    planLog_(user, kind === 'template' ? 'Template' : 'Signed copy', fp, name);
  } else throw new Error('Bad kind');
  bump_('Plan_Log');
  return planOut_();
}

function savePlanCeiling_(req, user) {
  needPlan_(user);
  const v = money_(req.ceiling);
  setSetting_('Plan Ceiling', v, user);
  planLog_(user, 'Ceiling', '', String(v));
  bump_('Plan_Log');
  return planOut_();
}

// Campus totals of the approved budgets, in satang (whole numbers add up exactly).
function planTotals_(p) {
  const campus = {}; const out = {};
  p.orgs.forEach(function (o) { campus[o.ref] = o.campus; });
  PLAN_CAMPUSES.forEach(function (c) { out[c] = 0; });
  p.projects.forEach(function (x) { const c = campus[x.org]; out[c] = (out[c] || 0) + Math.round((x.approved || 0) * 100); });
  return out;
}

// step prepare: the checks were read; notes = { 'RS-ACA-01': reason } for every organization whose sources differ.
// step sign: another person, who types each campus total from the committee's record.
function signPlan_(req, user) {
  needPlan_(user);
  planFresh_();
  locked_(function () {
    const p = planOut_();
    if (req.fingerprint !== p.fingerprint) throw new Error('The data changed after this page loaded. Reload the page and check it again.');
    if (!p.template) throw new Error('No template yet');
    const open = p.orgs.filter(function (o) { return !o.closed; });
    if (!p.orgs.length || open.length) throw new Error('Every case must be closed first (' + open.length + ' open)');
    const none = p.projects.filter(function (x) { return x.approved == null; });
    if (none.length) throw new Error('No final approved budget: ' + none.map(function (x) { return x.ref; }).join(', '));
    if (req.step === 'prepare') {
      const notes = {};
      Object.keys(req.notes || {}).forEach(function (k) { if (ORG_REF.test(k)) notes[k] = text_(req.notes[k], 500).trim(); });
      // The page also compares the Correct Excel files, which this script does not read; the re-submitted budgets are checked here too.
      p.orgs.forEach(function (o) {
        const own = p.projects.filter(function (x) { return x.org === o.ref; });
        const differs = own.some(function (x) { return x.approved > 0 ? x.resub !== x.approved : (x.resub || 0) > 0; });
        if (differs && !(o.ref in notes)) notes[o.ref] = '';
      });
      const empty = Object.keys(notes).filter(function (k) { return !notes[k]; });
      if (empty.length) throw new Error('Write a reason for each difference: ' + empty.join(', '));
      const details = JSON.stringify({ notes: notes });
      if (details.length > 45000) throw new Error('The reasons are too long');
      planLog_(user, 'Prepared', p.fingerprint, details);
    } else if (req.step === 'sign') {
      if (!p.sign.prepared) throw new Error('The plan is not prepared yet');
      if (p.sign.prepared.by === user.email) throw new Error('The person who prepared the plan cannot sign it');
      const have = planTotals_(p);
      const bad = PLAN_CAMPUSES.filter(function (c) { const v = (req.totals || {})[c]; return v === '' || v == null || Math.round(Number(v) * 100) !== have[c]; });
      if (bad.length) throw new Error('These campus totals differ from the site: ' + bad.join(', '));
      planLog_(user, 'Signed', p.fingerprint, '{}');
    } else throw new Error('Bad step');
    bump_('Plan_Log');
  });
  return planOut_();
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

/** Run once from the editor: authorizes the scopes and creates our tabs. */
function setup() {
  Object.keys(TABS).forEach(tab_);
  DriveApp.getFolderById(DRIVE_FOLDER_ID).getName();
  SpreadsheetApp.openById(prop_('SUBMISSIONS_SHEET_ID')).getName();
  Logger.log('Ready. Owner (always Admin): ' + owner_());
}
