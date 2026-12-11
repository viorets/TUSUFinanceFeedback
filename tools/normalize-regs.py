"""Normalize the six verified PDF transcriptions into the sidebar's Markdown sources."""

import argparse
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent
DEST = ROOT / 'regs/normalized'
SOURCES = {
    '01': 'การพิจารณางบประมาณสำหรับชุมนุมกิจกรรมกีฬาและสร้างเสริมสุขภาพ',
    '02': 'หลักเกณฑ์และกำหนดระยะเวลาการตรวจสอบเอกส',
    '03': 'ข้อบังคับว่าด้วยกิจกรรมนักศึกษา พ.ศ.2563pdf (มธ)',
    '04': 'ประกาศฯอัตราการจ่ายเงินจากเงินรายได้ส่วนกลาง พ.ศ.2567 ',
    '05': 'ระเบียบกิจกรรมนศ_ว่าด้วยหลักเกณฑ์พิจารณาและวิธีการงบประมาณ_พ_ศ_2569',
    '06': 'ระเบียบกิจกรรมนักศึกษามหาวิทยาลัยธรรมศาสตร์_กลุ่มอิสระ',
}
THAI_DIGITS = str.maketrans('0123456789', '๐๑๒๓๔๕๖๗๘๙')
CLAUSE = re.compile(r'^(\*\*)?ข้อ(?:\*\*)?\s*(?:\*\*)?(\d+)(?:\*\*)?(?=\s|$)', re.M)


def normalize(md, doc):
    if doc == '03':
        md = md.replace('วันที่ ๒ <!-- handwritten day digit; unclear in scan --> เดือน ตุลาคม',
                        'วันที่ ๘ เดือน ตุลาคม')
    # The same line of clause 55 wraps to "ข้อ 14" in the PDF at the body indent.
    if doc == '05':
        md = re.sub(r'(ให้ผู้มีสิทธิเสนอตาม)\s+(ข้อ 14 ดำเนินโครงการ)', r'\1 \2', md)
        md = md.replace('ประกาศ ณ วันที่ มิถุนายน พ.ศ. 2569\n\n·\n\nธนัญพ',
                        'ประกาศ ณ วันที่ 8 มิถุนายน พ.ศ. 2569\n\n<!-- signature -->')
    if doc == '04':
        # The transcription ran these printed subparagraphs onto the previous
        # line. Match their opening words to leave the inline reference alone.
        md = re.sub(
            r' (\((?:๑\.๒\.๑|๑\.๒\.๒|๑\.๓\.[๑๒]|๒\.๒\.๒)\))'
            r' (?=รถยนต์|รถจักรยานยนต์|บุคลกร|บุคลากร)',
            r'\n\n\1 ', md,
        )
        pages = re.split(r'(<!-- page \d+ -->)', md)
        for i, page in enumerate(pages[:-1]):
            if page in ('<!-- page 22 -->', '<!-- page 23 -->'):
                pages[i + 1] = re.sub(r' (\([๑-๕]\.[๑-๓]\)) ', r'\n\n\1 ', pages[i + 1])
        md = ''.join(pages)
        # These structural labels use Thai numerals in print. The PDF text layer
        # and its transcription sometimes substitute Arabic digits for the glyphs.
        md = re.sub(
            r'^(#{2,3} (?:หมวด|ส่วนที่) )(\d+)|^(\()(\d+(?:\.\d+)*)(?=\))',
            lambda m: (m[1] or m[3]) + (m[2] or m[4]).translate(THAI_DIGITS),
            md, flags=re.M,
        )
        md = re.sub(r'^# รายชื่อกลุ่มประเทศ$', '## รายชื่อกลุ่มประเทศ', md, flags=re.M)
        md = md.replace('\nType text here\n', '\n<!-- PDF overlay: Type text here -->\n')
        md = md.replace('จัดซื้อเครื่องไทยธรรมหรือเครื่องบูชาต่าง ๆ ไม่เกิน ๕,๐๐๐',
                        'จัดซื้อเครื่องไทยธรรมหรือเครื่องบูชาต่าง ๆ ไม่เกิน ๔,๐๐๐')
        md = md.replace('วันละ ๗,o๐๐ บาท', 'วันละ ๗,๐๐๐ บาท')
    if doc == '02':
        md = re.sub(r'^(\d+\.|(?:\*\*)?กรณีที่ \d+)(?:\*\*)?(?=\s|$)',
                    lambda m: '**' + m[1].removeprefix('**') + '**', md, flags=re.M)

    # Keep page and scan notes. The annotated scan's highlighting is separate
    # from its text, so it does not participate in numbering.
    md = re.sub(r'</?mark(?: class="red")?>', '', md)
    md = CLAUSE.sub(
        lambda m: f'**ข้อ {m[2].translate(THAI_DIGITS) if doc == "04" else m[2]}**',
        md,
    )
    return re.sub(r'\n{3,}', '\n\n', '\n'.join(l.rstrip() for l in md.splitlines())).strip() + '\n'


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('source', type=Path)
    parser.add_argument('--check', action='store_true')
    args = parser.parse_args()
    sources = [(doc, args.source / f'{name}.md') for doc, name in SOURCES.items()]
    outputs = [
        (DEST / f'{doc}.md', normalize(src.read_text(encoding='utf-8-sig'), doc))
        for doc, src in sources
    ]
    for path, md in outputs:
        if normalize(md, path.stem) != md:
            raise SystemExit(f'{path}: normalization is not idempotent')
        if args.check and path.read_text(encoding='utf-8') != md:
            raise SystemExit(f'{path}: differs from its normalized source')
    if not args.check:
        DEST.mkdir(exist_ok=True)
        for path, md in outputs:
            path.write_text(md, encoding='utf-8', newline='\n')
    print(f'{len(outputs)} normalized regulation sources')


if __name__ == '__main__':
    main()
