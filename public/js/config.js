// Our own Firebase project (Google sign-in only). Firebase console → Project settings → Your apps → Web app.
export const firebaseConfig = {
  apiKey: 'AIzaSyCSpl4GTgkYvlSWFIqnkUABioPS-GZZOHE',
  // Own host, not firebaseapp.com: iOS Safari partitions storage across sites and sign-in loses its state.
  authDomain: location.hostname.endsWith('.web.app') ? location.hostname : 'tusu-budget-pitching-feedback.firebaseapp.com',
  projectId: 'tusu-budget-pitching-feedback',
  appId: '1:905415164744:web:9b62ab5f93481fe6c8a97d',
};

// Apps Script → Deploy → Web app URL (ends in /exec). See README.md.
const LIVE_SCRIPT_URL = 'https://script.google.com/macros/s/AKfycbw5IN8b4kg-9k1XyDlC300QF20FXis1hBfoarULPnRoPFH7T5B7Bw33HevwXi86ETHS/exec';
// Test runs only: on localhost, or on a Firebase preview channel of this project (v2.21:
// tusu-budget-pitching-feedback--<channel>.web.app), a test deployment's /exec URL kept in this browser as
// localStorage 'scriptUrl' (set by hand in the browser console; never from a link, so a link can't send sign-in
// tokens to someone else's script). Only script.google.com URLs count.
// The live site (no "--" in the host) always uses the URL above.
const testHost = () => ['localhost', '127.0.0.1'].includes(location.hostname) || /^tusu-budget-pitching-feedback--[\w-]+\.web\.app$/.test(location.hostname);
const testUrl = () => {
  try {
    if (!testHost()) return null;
    const u = localStorage.getItem('scriptUrl');
    return u && /^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(u) ? u : null;
  } catch { return null; }
};
// The current release's test deployment (v2.27): what a test site uses when this browser has no 'scriptUrl'. Update it
// with each new test deployment; the live site never reads it.
const TEST_SCRIPT_URL = 'https://script.google.com/macros/s/AKfycbySsiG9lVWReNVcPn5sMJq3PlesnmiBgVjNxsfGE8OYiz3M3w0Mih-gzeuFpUSjTQmo/exec';
export const SCRIPT_URL = testUrl() || (testHost() ? TEST_SCRIPT_URL : LIVE_SCRIPT_URL);
