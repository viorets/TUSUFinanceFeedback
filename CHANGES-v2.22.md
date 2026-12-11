# v2.22 change log

Branch `feature/v2.22-notes-tracking`, from the 11 Dec 2026 feedback to-do list.

**Status:** in testing. Not merged into `main`; the live site is still v2.21.1.

## Notes in two sections

- **Pre-pitch Note, Pitching Summary and Re-submission feedback** each have two parts:
  - **1. Regulations Related:** the regulation the budget does not follow.
  - **2. Discretion Adjustment:** the reviewer's own judgement.
- **Examples:** each part shows an example that you can copy with one click.
- **Earlier notes:** they show in part 1, with nothing to move by hand.
- **Not changed:** the note on the budget form (the Excel card).
- **Re-submission:** a Not Approved project needs part 1 or part 2 filled in.

## Pre-pitch is tracked again

- **Progress banner:** Pre-pitch has one, as Pitching does, showing unfinished projects and an "Unfinished only" filter.
- **Mark as done:** a new button on each project card. It works after the required answers are saved.
- **Organizations list:** the Pre-pitch tab has the tracking line, an Unfinished column and the Finished / Unfinished filter.
- **Control → Required:** two new rows.
  - **Note (1. or 2.):** required by default. Either part filled in counts.
  - **Project marked done:** not required by default.
- **Summary (1. or 2.):** in Pitching, either part filled in now counts.
- **Server check:** "Mark as done" and "Mark as finished" are refused while a required answer is missing. Before, only the page checked this.

## Carry notes to Pitching

- **New button:** **Carry notes to Pitching** on a Pre-pitch card, and **From Pre-pitch: notes** on the Pitching card.
- **Where the text goes:** part 1 goes into the Summary's part 1, and part 2 into part 2.
- **Empty Summary:** the notes are copied straight away.
- **Summary already has text:** you choose **Append**, **Replace** or **Cancel**.
- **Empty Pre-pitch part:** it leaves that part of the Summary as it is.
- **Unsaved changes:** the card must be saved first.
- **Log:** the copy is recorded in the Pitching log.

## Data export

- **Merge 1. and 2. into one cell:** on by default, with **blank lines between** them (default 1).
  - **Off:** each part gets its own column.
- **Include documents:** off by default.
  - **When on:** the export adds the file-link columns: the Pre-pitch feedback files and Documents, and the Pitching Noted documents and Correct Excel file.
- **Data for mailing:** follows both options.
  - **Merge on:** one Committee feedback column.
  - **Merge off:** two columns.

## Other changes

- **Caution:** Pre-pitch and Pitching show a notice at the top: files are not sent to organizations (ชุมนุม), so marking documents is optional. Control can change its wording.
- **Word editor:** text inside text boxes no longer shows the orange "changed" bar or the focus ring. Body paragraphs still show the bar.
- **Regulations sidebar:** GPT's work was re-checked against the PDFs and merged. The result is in `Documents\Regulations\GPT\2026-12-11-claude-recheck.md`.

## Fixes after the first test (11 Dec)

- **Copy examples:** without the leading "1. ". Section 1 now reads "รายการงบประมาณที่ … ค่า...เห็นควรให้ปรับลด... ตาม".
- **Carry notes from the Pitching card:** the carried text now shows in the boxes at once. Before, it was saved but the card kept the old text, and Save put the old text back.

## Safety clean-up (code audit, 11 Dec)

- **Old reset removed:** the server checked an old 31 Oct reset on every request. It would have emptied every feedback tab and binned the uploads again if one setting were ever lost (for example in a copied project). It is gone, with the dummy-data and pilot-demo code (about 290 lines).
- **Library check:** the Excel, Word and PDF tools now load their libraries only if the files match a known fingerprint. (pdf.js itself is the exception.)
- **CSV export:** text that starts with = + - or @ stays text in Excel. It can't run as a formula.
- **Tests before deploy:** the server rule checks now also cover "one editor at a time", and GitHub runs them before every deploy.

## Sheet changes (added automatically on first use)

- **PrePitch:** `Discretion Adjustment`, `Finished At`, `Finished By` at the end.
- **Pitching:** `Discretion Adjustment` at the end.
- **Resubmission:** `Discretion Adjustment` at the end.

Existing rows keep their cells. A page from v2.21 that saves a card keeps its part 2 text.

## Checks

- **Server rules:** `node tools/test-server.mjs` runs 8 checks on `Code.gs` in a sandbox:
  - the required rules;
  - part 2 kept on saves from older pages;
  - the Re-submission rules;
  - carry notes;
  - Mark as done;
  - the export columns.

## To go live

1. **Test first.**
   - **Test server:** push `Code.gs` to a **new** Apps Script test deployment.
   - **Test site:** deploy the branch to a Firebase preview channel.
   - **Point the test site at the test server:** set `localStorage.scriptUrl` to the test deployment's `/exec` URL.
   - **Test data:** the test server writes the live Sheet, so use test projects only.
2. **After the test is approved:**
   1. Point the live Apps Script deployment at the new version (`clasp create-deployment --deploymentId …`).
   2. Merge into `main` and push. GitHub Actions deploys the site.
   3. Tag `v2.22`.
3. **In Control → Required,** check:
   - **Noted documents:** not ticked.
   - **Note (1. or 2.):** set the way the team wants.
4. **Clean up:** delete the test deployment and the preview channel.

## Excel boxes (added after the first test)

- **Control → Required:** three new rows, all off by default. Each counts for every project of the organization.
  - **Pre-pitch:** "Budget form note" and "Budget form marked done".
  - **Pitching:** "Correct Excel note".
- **Pre-pitch, Feedback on the budget form:** Note now shows the required star. The box has **Mark as done**, and **Carry notes to Pitching** copies its note into the Correct Excel note.
- **Pitching, Correct Excel file:** a new **Note** field (one section; new Sheet column `Note` on OrgPitching). The box gets **From Pre-pitch: notes** and **From Pre-pitch: .xlsx**. Mark as finished waits for the note when it is required.
- **Copy examples:** each section shows the briefed example, and Copy gives the fill-in template.

## Audit fixes (11 Dec 2026)

- Control saved from a page opened before a release keeps the Required rows that page did not know (`saveRequired_`).
- Every server answer carries its version; a page opened before a release shows "A new version of the site is out … Reload".
- The progress banner links to the Budget proposal form or Correct Excel file box when that box keeps the projects unfinished.
- My projects shows a Pre-pitch progress column.
- Org page and the list show only the phases that are on.
- The v2.21/v2.22 test deployments and the v222-test preview channel are deleted.
