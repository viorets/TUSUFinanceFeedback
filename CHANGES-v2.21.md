# v2.21 change log

Merged into `main` on 9 Dec 2026 from branch `feature/v2.21-editors-carry` (18 commits, 36 files).

**Status:** live since 9 Dec 2026 (tag `v2.21`, Apps Script @50, Firebase hosting from `main`).

- **v2.21.1 (pending deploy):** committed locally in `apps-script/Code.gs`, not yet pushed or deployed.
- **Test server:** Apps Script test deployment @49 (to be removed).
- **Test site:** https://tusu-budget-pitching-feedback--v221-test-cauyqvdy.web.app (to be removed; expires 16 Dec 2026).

## v2.21.1: data integrity fix

- **Rename a file:** the server used to rewrite the whole sheet row from cached data, without the script lock. This could turn date cells (such as Updated At) into text, or overwrite an edit made at the same moment. Now it reads the row fresh under the lock and writes only the file cell and its JSON twin.
- **Check of the live Sheet (9 Dec 2026):** no "File renamed" entries in PrePitch_Log or Pitching_Log. All Updated At cells are still real dates. File cells match their JSON twins. No repair needed.

## Pre-pitch and Pitching cards

- **Edit on Pre-pitch:** Edit is back on Pre-pitch files, and an edit is saved straight into the card. A file in a card's Documents can be edited too; the edited copy is added right after it as "<name> - edited".
- **Carry to Pitching:** a saved Pre-pitch .docx, PDF or budget form (.xlsx) can be copied into its Pitching slot. You can pick which file to carry, and the site asks before replacing a file.
- **Correct Excel box:** it has a Mark as finished button. In Control, finished marks can be set as required.
- **File names:** no " (1)" from repeat downloads. Each file has a Rename button, which also renames the file in Drive.
- **Editor title:** shows the site's file name, without Drive prefixes such as "TP-IND-03-P01 docs — ". Copies made by Carry don't pile up prefixes either.

## Control (admin console)

- **Word editor section:** new. The Word editor's default text size, text colour, shape colour and font. Ticked "Same as PDF editor" (the default) means it follows the PDF editor's settings.
- **Both editors get the defaults:** the server now sends the defaults to the Word editor as well as the PDF editor.

## Word editor

- **Page breaks closer to Word:**
  - Line height comes from each font's real measurements.
  - Paragraphs split across pages, with widow/orphan control.
  - "Keep with next" and "Keep lines together" are followed.
  - "Don't add space between paragraphs of the same style" is followed.
- **Line spacing per line, as in Word:** a few words in a bigger font make only their own line taller, not the whole paragraph.
- **No jumping while typing:** a paragraph split across two pages stays split as you type. Before, it flipped back and forth with every key. Redrawing a paragraph also keeps the view where it is.
- **Typing style, as in Word:** a font, size or colour picked with only a cursor applies to the next text you type, through spaces, until you click elsewhere or use an arrow key.
- **Markup mode:** typed text uses the defaults set in Control (font, size and colour).
- **Apply default style:**
  - With a cursor: the next typed text gets the default font, size and colour.
  - With text selected (or a text box picked): that text changes, as one Undo step.
- **Alignment buttons:** Left, Centre, Right, Justify and Thai distributed.
- **Tables:** columns follow the file's grid. Borders follow the table style and each cell's own borders.
- **Full-screen button.**

## PDF editor

- **Edit text:**
  - Click a paragraph of the PDF to change its words. Nothing changes until you type.
  - Size and font stay close to the original, and justified paragraphs keep their width.
  - An edited paragraph keeps its real font (Tahoma, Cordia New, Browallia New, Leelawadee and so on), and the font menu shows it.
  - Thai in a font with looped letters (Tahoma, Arial Unicode MS) no longer turns into a loopless font.
- **Alignment buttons:** Justify and Thai distributed, also in the downloaded PDF.
- **Apply default style:**
  - With a cursor in a text box: the next typed text gets the default colour. An empty box also gets the default font and size, because a box has one font and size for all its text.
  - With text selected: that text changes.
  - A picked box you aren't typing in: the whole box gets the default font, size and colour.
  - In every case, new text boxes start in the default style.

## Fonts

- **The computer's own fonts first:** on screen, every editor uses the real font when it is installed. In Chrome and Edge on a computer, a saved PDF also embeds the real font; the first save asks once for permission to use the computer's fonts.
- **Free look-alikes elsewhere:** where the real font isn't installed (an iPad, Safari, Firefox), the editors use a free look-alike:

  | Font in the file | Look-alike |
  |---|---|
  | Tahoma, Arial Unicode MS, Thonburi, Leelawadee (Thai) | Noto Sans Thai Looped |
  | Cambria | Caladea |
  | Georgia | Gelasio |
  | Browallia New, Cordia New | TH SarabunPSK |
  | Calibri | Carlito (already on the site) |

- **New font files in `public/fonts`:** Noto Sans Thai Looped, Caladea, Gelasio and Prompt, all under SIL Open Font License, from github.com/google/fonts. Noto Sans Thai Looped and Gelasio are fixed Regular and Bold copies made from the variable versions. The variable versions dropped Thai tone marks when saved into a PDF.
- **Microsoft fonts are not hosted on the site.** Files on Firebase Hosting can be downloaded by anyone with the link, and the fonts' licence doesn't allow sharing them that way.
- **EucrosiaUPC:** bold and italic are now found under their real Windows names. Before, bold was faked by thickening the regular letters.

## Notice when a font is missing

When a Word file or PDF opens and it uses fonts this device doesn't have, an amber note names those fonts. The note can be closed.

- **Word files:** the note says, in bold, "Add a Text box instead of typing into the text, or open the file in Microsoft Word or Google Docs instead." It has **Download for Microsoft Word** and **Open in Google Docs** buttons.
- **PDFs:** the note says, in bold, "For comments, use Text box instead of Edit text, or download the file and edit it in Adobe Acrobat instead." It has a **Download for Adobe Acrobat** button.
- **Not counted as missing:** fonts the site hosts, symbol fonts and the PDF's built-in fonts.

## Hover text

Every button and box in the Word, PDF and Excel editors now shows what it does on hover. So do the buttons above the editor: Download, Save, Save and quit, Card data, and Discard draft.

## Excel editor

- **Grid lines:** hidden under filled cells. Merged cells have edges as in Excel.
- **Toolbar buttons:** no longer overlap.

## Server (Apps Script): changes to deploy

- **`markupOpen`:** sends the defaults for .docx too, and gives the file name without Drive prefixes or " (1)" (`siteName_`).
- **New actions:** `setOrgFinished` (Correct Excel box finished mark) and `renameFile`.
- **Carry and edits:** `carryToPitching` lets you pick which file to carry (`src`). An edited copy in a card's Documents is saved after its original (`doc:<ref>:<id>` slot).
- **`saveMarkupDefaults`:** stores the Word editor part (`word: { same, size, textColor, shapeColor, font }`). An older page that sends no Word part leaves it as it was.
- **Sheet columns:** the OrgPitching tab gets the columns Finished At and Finished By.

## To go live

1. Push `main` to GitHub, then tag `v2.21`.
2. Server first: from `apps-script/`, run `clasp push`, then `clasp create-deployment --deploymentId AKfycbw5IN8…` (keeps the /exec URL).
3. Then the website: `firebase deploy --only hosting`.
4. Delete the test Apps Script deployment and the `v221-test` preview channel.
5. Copy the shared editor files to Finance Team Tools so the two sites stay in step: `pdf-markup.js`, `pdf-realtext.js`, `docx-edit.js`, `xlsx-edit.js`, `hex-color.js`, `font-notice.js` and `fonts.css`.
