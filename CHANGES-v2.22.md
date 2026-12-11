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
