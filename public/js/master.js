// Master data (F4, v2.20): campuses, categories and organizations. masterdata.js is the built-in list (a copy of the
// pitching site's). When the Feedback Sheet's MasterData tab has rows, boot carries them and they replace the
// built-in list here, in place, so every view that imports CAMPUSES / CATEGORIES / ORGS sees them at its next paint.
// An empty tab (or a server older than v2.20) keeps the built-in list. Owners and the Data team edit it in Control.
import { CAMPUSES, CATEGORIES, ORGS } from './masterdata.js';

const copy = (a) => a.map((x) => ({ ...x }));
// The built-in list as masterdata.js gives it (its PATCH already applied), kept before any Sheet rows replace it.
export const BUILT_IN = { campuses: copy(CAMPUSES), categories: copy(CATEGORIES), orgs: copy(ORGS) };

let source = 'built-in'; let stamp = null;
/** 'sheet' when the Sheet's rows are in use, else 'built-in'; stamp = { at, by } of the Sheet's last save. */
export const masterSource = () => ({ source, at: stamp?.at || '', by: stamp?.by || '' });

const put = (arr, rows) => { arr.splice(0, arr.length, ...copy(rows)); };

/** m: boot's master ({ campuses, categories, orgs, at, by }) or null. → true when the lists changed. */
export function setMaster(m) {
  const use = m && m.orgs?.length && m.campuses?.length && m.categories?.length ? m : null;
  const next = use || BUILT_IN;
  const before = JSON.stringify([CAMPUSES, CATEGORIES, ORGS]);
  put(CAMPUSES, next.campuses); put(CATEGORIES, next.categories); put(ORGS, next.orgs);
  source = use ? 'sheet' : 'built-in'; stamp = use ? { at: use.at, by: use.by } : null;
  return JSON.stringify([CAMPUSES, CATEGORIES, ORGS]) !== before;
}
