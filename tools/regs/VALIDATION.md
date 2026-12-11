# Regulations sidebar source and validity check

Checked on 11 December 2026 using the six PDFs in Documents/Regulations/PDF, their RawMD transcriptions, and the 29-page คู่มือระเบียบงบประมาณกิจกรรมนักศึกษา-มธ.pdf.

| Document | PDF pages | Main clause labels |
| --- | ---: | --- |
| 01 · Sports club budget announcement | 2 | ข้อ ๑–๖ |
| 02 · Document review timeline | 2 | Two numbered lists (1.–2. and 1.–4.) and three กรณีที่ labels |
| 03 · Student activities regulation 2563 | 26 | ข้อ ๑–๙๖ |
| 04 · Central revenue payment rates 2567 | 27 | ข้อ ๑–๘๗ |
| 05 · Student activity budget regulation 2569 | 15 | ข้อ 1–60 |
| 06 · Independent groups regulation 2566 | 5 | ข้อ 1–18 |

The Markdown keeps the printed numbering and the transcribed wording in document order. It uses bold main labels and flat subparagraphs. The build creates stable anchors from the document number and clause label. Only anchor keys and search fold Thai digits into Arabic digits. Repeated printed labels get distinct anchors.

## Transcription corrections

- **03, pp. 6, 19 and 26.** ข้อ ๒๐ and ข้อ ๖๙ were wrapped in highlight markup in the OCR transcription. The page images confirm both clause numbers. Highlight tags were removed as annotation markup, with their contents kept. The 2563 signing day was corrected to ๘ October from the scan, corroborated by the university's transcription. [University legal database, 2563 regulation](https://db.legal.tu.ac.th/070801-01/)
- **04, pp. 1–25.** The announcement uses Thai digits in its clause labels, including ข้อ ๔๗, which had separate bold tags on ข้อ and 47. Thai digits were restored in clause labels, numeric subparagraphs, and numbered section headings. Printed subparagraphs that the transcription had run together were split on pp. 16–17 and 22–23.
- **04, pp. 15, 17–18.** Driver-room items under ข้อ ๕๑ (๓) are printed as (๑.๑) and (๑.๒). The transport items (๒.๒.๒) and (๒.๒.๓) under ข้อ ๕๖ and the repeated (๑.๔) and (๒.๔) under ข้อ ๖๓ are also printed that way. Keep those labels when citing. In the group 4 amount under ข้อ ๖๓, the PDF shows ๗,๐๐๐ where the transcription had ๗,o๐๐.
- **04, pp. 1 and 25.** The English placeholder above the emblem is recorded as an overlay comment. The black text in ข้อ ๘๕ (๘) gives ๔,๐๐๐ baht, correcting the transcription's ๕,๐๐๐. Since 11 Dec 2026, all 43 red notes on pp. 9–25 replace the printed rate they amend in the sidebar. They are shown in red, with a note to check them before use; hover or tap says "โปรดตรวจสอบก่อนใช้". They are the savings-measure rates (มาตรการประหยัด). Each was matched to its item by eye on the page images, and they are listed in `RED_RATES` in tools/normalize-regs.py. That script fails if a printed rate can't be found. In ข้อ ๖๙ the red souvenir note "ไม่เกิน 20,000 บาท" had run into the printed text; it is now a red note, and the paragraph "ในกรณีเดินทางเป็นหมู่คณะ" is its own again. The other PDFs have no red rate edits: 03 p. 11 has red highlighting only, and 05 and 06 have red only in the emblem and seal.
- **05, pp. 13 and 15.** The apparent second ข้อ 14 is an in-text reference on a wrapped line inside ข้อ 55. The cover heading reads ระเบียบกิจกรรมมหาวิทยาลัยธรรมศาสตร์ as printed. The handwritten day on the signed last page is 8 June 2569. That date was restored, and the OCR marks for the handwritten signature were replaced with a signature comment.
- **01, signing date.** The handwritten day in the sports announcement remains a review item in the transcription. The summary cites July 2568.

## Handbook and sidebar findings

| Check | Result |
| --- | --- |
| 2569 student project rates · handbook pp. 11–13 | Checked examples against the regulation, including 60/40 baht for meals and refreshments (ข้อ 35), flight limits (ข้อ 36 (4)), quotation thresholds (ข้อ 40–42), and the cash-prize restriction (ข้อ 49). The quotation alternative belongs to ข้อ 50. ข้อ 39 requires details and evidence for utilities. |
| 2567 rates · handbook pp. 17–18, 22 | The lower highlighted rates for food, speakers, domestic lodging, and religious expenses match the corresponding rows in the signed 27 September 2567 Finance Division circular. For example, offering sets are 4,000 baht in the announcement and 1,200 baht in the circular. The circular addresses central offices and divisions. It provides for cases where the measure cannot be followed to be explained when requesting reimbursement. [Finance Division circular, pp. 1, 3–4](https://finance.tu.ac.th/wp-content/uploads/2025/07/pjuk180768B-1.pdf) |
| 2567 speaker citations | The sidebar now points hourly counting to ข้อ ๓๗ (๔), duplicate compensation to ข้อ ๓๗ (๕), rates to ข้อ ๓๘, and the 60-day evaluation report to ข้อ ๔๐. [University legal database, original announcement](https://db.legal.tu.ac.th/020201-14-02/) |
| Reporting deadlines · handbook pp. 14, 22 | 2563 ข้อ ๓๙ (๖) and ข้อ ๖๙ cover annual reports due 30 days before fiscal year end. 2569 ข้อ 59 covers the committee's published income and expenditure report within 30 days after year end. ข้อ 60 covers proponents' financial and project reports within 60 days after year end. These citations describe different reporting duties. The handbook's suggestion to send supporting documents later is guidance. [University legal database, 2563 regulation](https://db.legal.tu.ac.th/070801-01/) |
| 2567 amendment | The university separately publishes ฉบับที่ ๒, adding ข้อ ๘๕ (๑๓)–(๑๕). The sidebar renders the supplied original edition and links to the amendment. [University legal database, amendment](https://db.legal.tu.ac.th/02020102-02-2/) |
| Edition scope | The local PDFs establish the text and numbering of the supplied editions. Current applicability to a specific project can depend on its funding source or implementing guidance. The latest revision status of the student-issued regulations remains unverified. |

## Rebuild

Run from the repository root. The sidebar builds from the checked-in normalized Markdown. The source check takes the original transcription directory.

    python -I tools/normalize-regs.py ../regulations/RawMD --check
    python -I tools/build-regs.py
    python -I tools/build-regs.py --check

Normalization verifies that a second run makes no changes. The build checks the complete main-clause sequence and rejects summary citations with no exact target. Browser checks exercised the anchor jumps and Thai/Arabic digit search at desktop and phone widths.
