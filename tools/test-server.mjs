// Server rule checks (v2.22): node tools/test-server.mjs
// Loads apps-script/Code.gs into a sandbox (no Google services) and checks pure rules through its functions.
import { readFileSync } from 'node:fs';
import vm from 'node:vm';
import assert from 'node:assert/strict';

const code = readFileSync(new URL('../apps-script/Code.gs', import.meta.url), 'utf8');
function load(required = {}) {
  const g = vm.createContext({ console });
  vm.runInContext(code, g);
  g.required_ = () => Object.assign({}, vm.runInContext('QUESTIONS', g), required);
  return g;
}
let n = 0;
function test(name, fn) { fn(); n++; console.log('ok', name); }

test('Pitching summary rule: section 2 alone counts', () => {
  const g = load({ 'pitch.summary': true, 'pitch.finalBudget': false });
  assert.equal(g.pitchDone_({ 'Summary': '', 'Discretion Adjustment': 'cut food' }), true);
  assert.equal(g.pitchDone_({ 'Summary': ' ', 'Discretion Adjustment': '' }), false);
});

test('Pre-pitch done: note (either section) by default, Mark as done when required', () => {
  const g = load();
  assert.equal(g.preDone_(undefined), false);
  assert.equal(g.preDone_({ 'Feedback Note': '', 'Discretion Adjustment': 'x' }), true);
  const f = load({ 'pre.finished': true });
  assert.equal(f.preDone_({ 'Feedback Note': 'x' }), false);
  assert.equal(f.preDone_({ 'Feedback Note': 'x', 'Finished At': new Date() }), true);
  const off = load({ 'pre.note': false });
  assert.equal(off.preDone_({}), true);
});

// A fake Sheet: one stored row per tab; saveRow_ keeps exactly the columns a real write would (missing key = blank cell).
function withSheet(stored) {
  const g = load();
  const saved = {}; const log = [];
  Object.assign(g, {
    need_() {}, open_() {}, phaseOn_() {}, fresh_() {}, stillOpen_() {}, bump_() {},
    project_: (ref) => ({ ref, org: 'RS-ACA-01', name: 'P' }), file_: (f) => f || null,
    // getRange(at, col).setValue(v): one cell, as markRow_ writes it (kept on top of the last saved row).
    tab_: (name) => ({ name, appendRow: (r) => log.push(r),
      getRange: (at, col) => ({ setValue: (v) => { saved[name] = { ...saved[name], [vm.runInContext('TABS', g)[name][col - 1]]: v }; } }) }),
    rowOf_: (sh) => (stored[sh.name] ? 2 : 0), rowAt_: (sh) => stored[sh.name],
    saveRow_: (sh, cols, row) => { saved[sh.name] = Object.fromEntries(cols.map((c) => [c, row[c] ?? ''])); },
  });
  return { g, saved, log };
}
const user = { email: 'a@x' };

test('An old page (no disc) keeps stored section 2; a new page logs it', () => {
  const { g, saved, log } = withSheet({ PrePitch: { 'Feedback Note': 'a', 'Discretion Adjustment': 'keep me', 'Finished At': 'T', 'Finished By': 'b@x' } });
  g.savePrePitch_({ ref: 'R1', data: { note: 'a changed' } }, user);
  assert.equal(saved.PrePitch['Discretion Adjustment'], 'keep me');
  assert.equal(saved.PrePitch['Finished At'], 'T');
  g.savePrePitch_({ ref: 'R1', data: { note: 'a', disc: 'new' } }, user);
  assert.equal(saved.PrePitch['Discretion Adjustment'], 'new');
  assert.ok(log.some((r) => r[4] === 'Discretion Adjustment' && r[6] === 'new'));
});

test('Pitching save and Mark as finished keep section 2', () => {
  const { g, saved } = withSheet({ Pitching: { 'Summary': 's', 'Discretion Adjustment': 'keep me', 'Final Approved Budget': 1 } });
  g.savePitching_({ ref: 'R1', data: { summary: 's2' } }, user);
  assert.equal(saved.Pitching['Discretion Adjustment'], 'keep me');
  g.setFinished_({ ref: 'R1', finished: true }, user);
  assert.equal(saved.Pitching['Discretion Adjustment'], 'keep me');
});

test('Re-submission: Not Approved needs 1. or 2.; old page keeps 2.; Approved clears both', () => {
  const { g, saved } = withSheet({ Resubmission: { 'Decision': 'Not Approved', 'Feedback': 'f', 'Discretion Adjustment': 'keep me' } });
  g.resubLog_ = () => {};
  g.saveResubmit_({ ref: 'R1', decision: 'Not Approved', feedback: 'f2' }, user);
  assert.equal(saved.Resubmission['Discretion Adjustment'], 'keep me');
  g.saveResubmit_({ ref: 'R1', decision: 'Not Approved', feedback: '', disc: 'only 2' }, user);
  assert.equal(saved.Resubmission['Feedback'], '');
  assert.throws(() => g.saveResubmit_({ ref: 'R1', decision: 'Not Approved', feedback: ' ', disc: '' }, user));
  g.saveResubmit_({ ref: 'R1', decision: 'Approved' }, user);
  assert.equal(saved.Resubmission['Discretion Adjustment'], '');
});

test('Carry notes: append with a blank line, replace, empty source side kept, capped', () => {
  const run = (mode, pre, pit) => {
    const { g, saved, log } = withSheet({ PrePitch: pre, Pitching: pit });
    g.carryNotesToPitching_({ org: 'RS-ACA-01', ref: 'R1', mode }, user);
    return { row: saved.Pitching, log };
  };
  const pre = { 'Feedback Note': 'P1', 'Discretion Adjustment': 'P2' };
  const a = run('append', pre, { 'Summary': 'S1', 'Discretion Adjustment': '', 'Final Approved Budget': 500 });
  assert.equal(a.row['Summary'], 'S1\n\nP1');
  assert.equal(a.row['Discretion Adjustment'], 'P2');
  assert.equal(a.row['Final Approved Budget'], 500);
  const r = run('replace', { 'Feedback Note': 'P1', 'Discretion Adjustment': '' }, { 'Summary': 'S1', 'Discretion Adjustment': 'S2' });
  assert.equal(r.row['Summary'], 'P1');
  assert.equal(r.row['Discretion Adjustment'], 'S2');
  const big = run('append', { 'Feedback Note': 'x'.repeat(15000) }, { 'Summary': 'y'.repeat(15000) });
  assert.equal(big.row['Summary'].length, 20000);
  const { g } = withSheet({ PrePitch: {}, Pitching: {} });
  assert.throws(() => g.carryNotesToPitching_({ org: 'RS-ACA-01', ref: 'R1', mode: 'append' }, user), /No saved Pre-pitch note/);
  assert.throws(() => g.carryNotesToPitching_({ org: 'RS-ACA-01', ref: 'R1', mode: 'merge' }, user), /Bad mode/);
});

test('Mark as done (Pre-pitch) / finished (Pitching): refused while a required answer is missing', () => {
  const { g, saved, log } = withSheet({ PrePitch: { 'Feedback Note': '', 'Discretion Adjustment': '' } });
  assert.throws(() => g.setPreFinished_({ ref: 'R1', finished: true }, user), /required/);
  const ok = withSheet({ PrePitch: { 'Feedback Note': '', 'Discretion Adjustment': 'd', 'Approved Budget': 9 } });
  ok.g.setPreFinished_({ ref: 'R1', finished: true }, user);
  assert.ok(ok.saved.PrePitch['Finished At'].getTime());
  assert.equal(ok.saved.PrePitch['Finished By'], 'a@x');
  // v2.26: only the two Finished cells are written; the answers stay as stored (never rewritten from this read)
  assert.deepEqual(Object.keys(ok.saved.PrePitch).sort(), ['Finished At', 'Finished By']);
  assert.equal(JSON.stringify(ok.log.at(-1).slice(4)), '["Finished","","Yes"]');
  ok.g.setPreFinished_({ ref: 'R1', finished: false }, user); // undo never needs answers
  const p = withSheet({ Pitching: { 'Summary': 's' } }); // final budget is required by default
  assert.throws(() => p.g.setFinished_({ ref: 'R1', finished: true }, user), /required/);
  void saved; void log;
});

test('Mark as finished does not write back answers saved at the same moment (v2.26)', () => {
  // The row this request read is stale: another save already changed Summary in the Sheet.
  const { g, saved } = withSheet({ Pitching: { 'Summary': 'old', 'Final Approved Budget': 5 }, OrgPitching: { 'Correct Excel File': [{ id: 'f', name: 'a.xlsx' }], 'Note': 'old' },
    OrgPrePitch: { 'Feedback Note': 'old' } });
  saved.Pitching = { 'Summary': 'new' }; saved.OrgPitching = { 'Note': 'new' }; saved.OrgPrePitch = { 'Feedback Note': 'new' };
  g.org__ = (ref) => ({ org: ref });
  g.setFinished_({ ref: 'R1', finished: true }, user);
  g.setOrgFinished_({ org: 'RS-ACA-01', finished: true }, user);
  g.setOrgPreFinished_({ org: 'RS-ACA-01', finished: true }, user);
  assert.equal(saved.Pitching['Summary'], 'new');
  assert.equal(saved.OrgPitching['Note'], 'new');
  assert.equal(saved.OrgPrePitch['Feedback Note'], 'new');
  assert.ok(saved.Pitching['Finished At'] && saved.OrgPitching['Finished At'] && saved.OrgPrePitch['Finished At']);
  // No row yet: the whole new row is added.
  const n = withSheet({});
  n.g.org__ = (ref) => ({ org: ref });
  n.g.setOrgPreFinished_({ org: 'RS-ACA-01', finished: true }, user);
  assert.equal(n.saved.OrgPrePitch['Org Ref'], 'RS-ACA-01');
});

test('Lampang in exports: the export choice wins; none sent follows the Admin switch (v2.26)', () => {
  const g = load();
  const s = { log: [], orgs: [{ 'Org Ref': 'LP-ART-01' }, { 'Org Ref': 'RS-ACA-01' }], projects: [{ 'Org Ref': 'LP-SPT-02' }] };
  g.hidden_ = () => ['RS-OLD-01'];
  g.lampangIn_ = () => false;
  assert.deepEqual([...g.budgetGone_(s)], ['RS-OLD-01', 'LP-ART-01', 'LP-SPT-02']);
  assert.deepEqual([...g.budgetGone_(s, true)], ['RS-OLD-01']);
  g.lampangIn_ = () => true;
  assert.deepEqual([...g.budgetGone_(s)], ['RS-OLD-01']);
  assert.deepEqual([...g.budgetGone_(s, false)], ['RS-OLD-01', 'LP-ART-01', 'LP-SPT-02']);
});

test('Export note columns: merged with n blank lines (empty side skipped) or two columns', () => {
  const g = load();
  const j = (o) => JSON.stringify(o);
  assert.equal(j(g.noteCols_(1, 'Note', 'A', 'B')), j({ Note: 'A\n\nB' }));
  assert.equal(j(g.noteCols_(2, 'Note', 'A', 'B')), j({ Note: 'A\n\n\nB' }));
  assert.equal(j(g.noteCols_(0, 'Note', 'A', 'B')), j({ Note: 'A\nB' }));
  assert.equal(j(g.noteCols_(1, 'Note', '', 'B')), j({ Note: 'B' }));
  assert.equal(j(g.noteCols_(false, 'Note', 'A', '')), j({ 'Regulations Related': 'A', 'Discretion Adjustment': '' }));
  assert.equal(j(g.noteCols_(false, 'Committee feedback', 'A', 'B', 'Committee feedback – ')),
    j({ 'Committee feedback – Regulations Related': 'A', 'Committee feedback – Discretion Adjustment': 'B' }));
  assert.equal(g.mergeOf_(undefined), 1);
  assert.equal(g.mergeOf_(false), false);
  assert.equal(g.mergeOf_('99'), 10);
  assert.equal(g.mergeOf_(-3), 0);
});

test('Excel cards: note required and marked done count for each project, when Control asks', () => {
  const g = load({ 'pre.formNote': true, 'pre.formFinished': true, 'pitch.excelNote': true, 'pitch.finalBudget': false });
  const pre = { 'Feedback Note': 'x' };
  assert.equal(g.preDone_(pre, { 'Feedback Note': 'n' }), false);
  assert.equal(g.preDone_(pre, { 'Feedback Note': 'n', 'Finished At': 'T' }), true);
  assert.equal(g.preDone_(pre, { 'Feedback Note': ' ', 'Finished At': 'T' }), false);
  assert.equal(g.pitchDone_({}, { 'Note': '' }), false);
  assert.equal(g.pitchDone_({}, { 'Note': 'n' }), true);
  const off = load();
  assert.equal(off.preDone_(pre, undefined), true);
  assert.equal(off.pitchDone_({ 'Final Approved Budget': 1 }, undefined), true);
});

test('Excel cards: Mark as done needs the required note; saves keep the note and the mark', () => {
  const { g, saved } = withSheet({ OrgPrePitch: { 'Feedback Note': '', 'Finished At': '' }, OrgPitching: { 'Correct Excel File': 'f', 'Note': 'keep me' } });
  g.org__ = (o) => ({ org: o }); g.files_ = (x) => (x ? [{ id: '1', name: 'a.xlsx' }] : []); g.one_ = (f) => (f ? [f] : []);
  g.required_ = () => Object.assign({}, vm.runInContext('QUESTIONS', g), { 'pre.formNote': true, 'pitch.excelNote': true });
  assert.throws(() => g.setOrgPreFinished_({ org: 'RS-ACA-01', finished: true }, user), /required/);
  g.saveOrgPrePitch_({ org: 'RS-ACA-01', data: { note: 'n', file: null } }, user);
  g.setOrgFinished_({ org: 'RS-ACA-01', finished: true }, user);
  assert.ok(!('Note' in saved.OrgPitching), 'Mark as finished never writes the note (v2.26)');
  g.saveOrgPitching_({ org: 'RS-ACA-01', data: { excel: null } }, user); // the editor's save sends no note
  assert.equal(saved.OrgPitching['Note'], 'keep me');
});

test('Carry notes: the budget-form note into the Correct Excel note', () => {
  const run = (mode, note, was) => {
    const { g, saved } = withSheet({ OrgPitching: { 'Correct Excel File': '', 'Note': was } });
    g.org__ = (o) => ({ org: o }); g.files_ = () => []; g.one_ = () => [];
    g.orgPreRow_ = () => ({ 'Feedback Note': note });
    g.carryNotesToPitching_({ org: 'RS-ACA-01', mode }, user);
    return saved.OrgPitching?.['Note'];
  };
  assert.equal(run('append', 'new', 'old'), 'old\n\nnew');
  assert.equal(run('replace', 'new', 'old'), 'new');
  assert.equal(run('append', 'new', ''), 'new');
  assert.throws(() => run('append', ' ', 'old'), /No saved Pre-pitch note/);
});

test('Control saved from an older page keeps the Required rows it does not know', () => {
  const g = load({ 'pre.finished': true, 'pre.formNote': true });
  g.needControl_ = () => {}; let saved = null; g.setSetting_ = (k, v) => { saved = JSON.parse(v); };
  const out = g.saveRequired_({ required: { 'pitch.summary': true } }, user);
  assert.equal(out.required['pre.finished'], true);
  assert.equal(saved['pre.formNote'], true);
  assert.equal(saved['pitch.summary'], true);
  assert.equal(saved['pitch.noted'], false);
});

test('One editor at a time: a second person waits, an unanswered request times out, a lapsed hold is free', () => {
  const g = load();
  const A = { email: 'a@x' }; const B = { email: 'b@x' };
  const step = (e, op, who, t) => g.presenceStep_(e && JSON.parse(JSON.stringify(e)), op, who, t, {});
  let r = step(null, 'claim', A, 0);
  assert.equal(r.out.state, 'mine');
  r = step(r.entry, 'claim', B, 1000);
  assert.equal(r.out.state, 'busy'); // B can't edit while A holds it
  const asked = step(r.entry, 'beat', A, 20e3).entry; // A keeps beating
  assert.equal(step(asked, 'ask', B, 30e3).out.state, 'wait');
  const late = step(asked, 'beat', A, 50e3).entry;
  assert.equal(step(late, 'ask', B, 62e3).out.state, 'timeout'); // no answer within a minute: B stays read-only
  assert.equal(step(late, 'claim', B, 50e3 + 61e3).out.state, 'mine'); // A stopped beating for over a minute
});

// v2.28: the pitching bookings from Firestore. A fake Firestore (UrlFetchApp) and an in-memory cache.
function withFirestore(bookings) {
  const g = load();
  const calls = []; const cache = {};
  const doc = (name, fields) => ({ name: 'p/' + name, fields: Object.fromEntries(Object.entries(fields).map(([k, v]) =>
    [k, typeof v === 'number' ? { integerValue: String(v) } : { stringValue: v }])) });
  Object.assign(g, {
    PropertiesService: { getScriptProperties: () => ({ getProperty: (k) => ({ PITCHING_PROJECT: 'pitch', SCHEDULE_SHEET_ID: 'sheet' })[k] || null }) },
    ScriptApp: { getOAuthToken: () => 'owner-token' },
    CacheService: { getScriptCache: () => ({}) },
    Session: { getScriptTimeZone: () => 'Asia/Bangkok' },
    cacheGet_: (c, k) => cache[k], cachePut_: (c, k, v) => { cache[k] = JSON.parse(JSON.stringify(v)); },
    UrlFetchApp: { fetch: (url) => {
      calls.push(url);
      const body = url.endsWith('/meta/app') ? doc('app', { round: '2569B' })
        : url.includes('/committees?') ? { documents: [doc('C07', { name: 'TPC (Thaprachan)' })] }
        : url.includes('/committeeLinks?') ? { documents: [doc('C07', { link: 'https://teams/x' })] }
        : bookings.map((b) => ({ document: doc('b', b) }));
      return { getResponseCode: () => 200, getContentText: () => JSON.stringify(body) };
    } },
  });
  const fresh = () => vm.runInContext('MEMO_ = {}', g); // a new request
  return { g, calls, cache, fresh };
}

test('Firestore bookings: one row per organization, cached so the next request reads nothing (v2.28)', () => {
  const { g, calls, fresh } = withFirestore([{ org: 'TP-OTH-02', committee: 'C07', date: '2026-12-18', start: 600, count: 3, unit: 15 }]);
  const rows = g.schedule_();
  assert.deepEqual(JSON.parse(JSON.stringify(rows)), [{ ref: 'TP-OTH-02', date: '2026-12-18', start: '10:00', end: '10:45', room: 'TPC (Thaprachan)', link: 'https://teams/x' }]);
  assert.equal(calls.length, 4);
  fresh(); g.schedule_();
  assert.equal(calls.length, 4, 'the second request came from the cache');
  assert.equal(vm.runInContext('SCHED_SAVED_', g), false);
});

test('Booked slots go to the projects that exist, not to P01..Pn by slot count (v2.28)', () => {
  const { g } = withFirestore([]);
  const r = { ref: 'TP-OTH-02' };
  assert.deepEqual([...g.slotRefs_(r, ['TP-OTH-02-P01', 'TP-OTH-02-P05', 'TP-OTH-03-P01'])], ['TP-OTH-02-P01', 'TP-OTH-02-P05']);
  assert.deepEqual([...g.slotRefs_(r, [])], ['TP-OTH-02']); // no known projects: the booking still shows
  assert.deepEqual([...g.slotRefs_({ ref: 'TP-OTH-02-P02' }, ['TP-OTH-02-P01', 'TP-OTH-02-P02'])], ['TP-OTH-02-P02']); // a Sheet row
});

// Budget plan: made-up figures; fp stands in for the digest.
function planServer(plan, log = []) {
  const g = load();
  const rows = () => log.map((r) => ({ 'Logged At': r[0], By: r[1], Action: r[2], Fingerprint: r[3], Details: r[4] }));
  Object.assign(g, { bump_() {}, locked_: (f) => f(), tabRows_: (t) => (t === 'Plan_Log' ? rows() : []), tab_: () => ({ appendRow: (r) => log.push(r) }), plan_: () => structuredClone(plan) });
  return { g, log };
}
const A = { email: 'a@x', role: 'Chief' }; const B = { email: 'b@x', role: 'Data team staff' };
const plan = () => ({ fingerprint: 'fp1', template: { name: 't.docx' }, ceiling: 1, orgs: [{ ref: 'RS-VOL-01', campus: 'RS', closed: { at: 'T' } }],
  projects: [{ ref: 'RS-VOL-01-P01', org: 'RS-VOL-01', approved: 0.1, resub: 0.1 }, { ref: 'RS-VOL-01-P02', org: 'RS-VOL-01', approved: 0.2, resub: 0.2 }] });
const totals = { CT: 0, TP: 0, RS: 0.3, LP: 0, PY: 0 };

test('Budget plan: Staff are refused by every action', () => {
  const { g } = planServer(plan());
  ['planData_', 'planTemplate_', 'savePlanFile_', 'savePlanCeiling_', 'signPlan_'].forEach((f) => assert.throws(() => g[f]({}, { email: 's@x', role: 'Staff' }), /Only Admins/));
});

test('Budget plan: two people, right totals; the preparer, a wrong or empty total and an unprepared plan are refused', () => {
  const { g } = planServer(plan());
  const sign = (u, t) => g.signPlan_({ step: 'sign', fingerprint: 'fp1', totals: t }, u);
  assert.throws(() => sign(B, totals), /not prepared/);
  g.signPlan_({ step: 'prepare', fingerprint: 'fp1' }, A);
  assert.throws(() => sign(A, totals), /cannot sign/);
  assert.throws(() => sign(B, { ...totals, RS: 0.31 }), /RS/);
  assert.throws(() => sign(B, { ...totals, PY: '' }), /PY/);
  assert.equal(sign(B, totals).sign.signed.by, 'b@x');
  assert.equal(g.signPlan_({ step: 'prepare', fingerprint: 'fp1' }, B).sign.signed, null); // prepared again: signed again
});

test('Budget plan: an open case, a missing budget and an unexplained difference are refused', () => {
  const run = (change, notes) => { const p = plan(); change(p); return planServer(p).g.signPlan_({ step: 'prepare', fingerprint: 'fp1', notes }, A); };
  assert.throws(() => run((p) => { p.orgs[0].closed = null; }), /closed first/);
  assert.throws(() => run((p) => { p.projects[0].approved = null; }), /No final approved budget: RS-VOL-01-P01/);
  const differ = (p) => { p.projects[0].resub = 0.2; p.projects[1].resub = 0.1; };
  assert.throws(() => run(differ), /reason for each difference: RS-VOL-01/);
  assert.equal(run(differ, { 'RS-VOL-01': 'agreed' }).sign.prepared.details.notes['RS-VOL-01'], 'agreed');
});

test('Budget plan: a changed figure cancels the sign-off, and the clean copy is then refused', () => {
  const p = plan(); const { g, log } = planServer(p);
  g.signPlan_({ step: 'prepare', fingerprint: 'fp1' }, A);
  g.signPlan_({ step: 'sign', fingerprint: 'fp1', totals }, B);
  g.Utilities = { base64Decode: () => [80, 75, 3], newBlob: () => ({}) }; g.planFolder_ = () => ({ createFile: () => ({ getId: () => 'id' }) });
  const signed = () => g.savePlanFile_({ kind: 'signed', name: 'p.docx', data: 'x', fingerprint: 'fp1' }, A);
  signed(); assert.equal(log.at(-1)[2], 'Signed copy');
  p.fingerprint = 'fp2';
  assert.equal(g.planData_({}, A).sign.cancelled, true);
  assert.throws(signed, /not signed off/);
  assert.throws(() => g.signPlan_({ step: 'sign', fingerprint: 'fp1', totals }, B), /changed after/);
  assert.throws(() => g.savePlanFile_({ kind: 'template', name: 'p.pdf', data: 'x' }, A), /Only a Word file/);
});

test('Budget plan: what the page gets has the latest re-submission and no contacts', () => {
  const g = load();
  const o = (Round, x) => ({ 'Org Ref': 'RS-VOL-01', Round, Organization: 'Club', 'Submitter Email': 'secret@x', 'Telegram Phone': '0800000000', ...x });
  const p = (Round, Budget, name) => ({ 'Org Ref': 'RS-VOL-01', Round, 'Project Ref': 'RS-VOL-01-P01', 'Project No': 1, 'Project Name': name, Budget });
  const digests = [];
  Object.assign(g, {
    subs_: () => ({ orgs: [o('2569A')], projects: [p('2569A', 9, 'old')], resubOrgs: [o('2569B'), o('2569C')], resubProjects: [p('2569B', 7, 'b'), p('2569C', 5, 'c')], log: [] }),
    tabRows_: (t) => ({ Pitching: [{ 'Project Ref': 'RS-VOL-01-P01', 'Final Approved Budget': 5 }], MasterData: [] }[t] || []),
    Utilities: { computeDigest: (a, s) => { digests.push(s); return s; }, base64EncodeWebSafe: () => 'x'.repeat(40), DigestAlgorithm: {}, Charset: {} },
  });
  const out = g.planData_({}, A);
  assert.equal(JSON.stringify(out).match(/secret|0800/), null);
  assert.equal(out.projects[0].name, 'c'); assert.equal(out.projects[0].resub, 5); assert.equal(out.projects[0].requested, 9);
  assert.ok(digests[0].includes('"approved":5'));
});

console.log(n, 'passed');
