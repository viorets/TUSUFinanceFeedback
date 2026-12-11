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


# 04's red notes (typed red text above an item in the PDF): the lower rate for that item. Checked by eye against
# pp. 9-25. Per clause, in print order: (item label, printed rate, red rate). The red rate replaces the printed
# amount as {red: <red> บาท|<printed> บาท}; build-regs.py shows it in red, with the printed rate on hover.
RED_RATES = {
    '๒๘': [('(๑.๑) ค่าอาหารว่าง', '120', '90'), ('(๑.๒) ค่าอาหารเช้า', '200', '120'), ('(๑.๓) ค่าอาหารกลางวัน', '650', '650'), ('(๑.๔) ค่าอาหารเย็น', '800', '650')],
    '๒๙': [('(๑.๑) ค่าอาหารว่าง', '100', '60'), ('(๑.๒) ค่าอาหารเช้า', '120', '100'), ('(๑.๓) ค่าอาหารกลางวัน', '500', '250'), ('(๑.๔) ค่าอาหารเย็น', '650', '350')],
    '๓๐': [('(๑.๑) ค่าอาหารว่าง', '50', '50'), ('(๑.๒) ค่าอาหารเช้า', '100', '80'), ('(๑.๓) ค่าอาหารกลางวัน', '200', '120'), ('(๑.๔) ค่าอาหารเย็น', '300', '150')],
    '๓๑': [('(๑) ค่าอาหารกลางวัน', '3,000', '2,000'), ('(๒) ค็อกเทล', '5,000', '3,500')],
    '๓๒': [('(๑.๑) ค่าอาหารว่าง', '60', '50'), ('(๑.๒) ค่าอาหารเช้า', '100', '80'), ('(๑.๓) ค่าอาหารกลางวัน', '200', '120'), ('(๑.๔) ค่าอาหารเย็น', '250', '150')],
    '๓๘': [('(๑) บุคคลภายนอก', '2,000', '1,500'), ('(๒) บุคลากรซึ่งเป็นผู้ปฏิบัติงาน', '1,500', '1,000'), ('(๓) ผู้ช่วยวิทยากร', '500', '300')],
    '๕๑': [('(๑.๑) ห้องพักหนึ่งคน', '3,500', '2,700'), ('(๑.๒) ห้องพักสองคน', '1,750', '1,350'), ('(๒.๑) ห้องพักหนึ่งคน', '2,400', '2,000'),
           ('(๒.๒) ห้องพักสองคน', '1,200', '1,000'), ('(๓) บุคลากรตำแหน่งพนักงานขับรถยนต์', '1,200', '1,000')],
    '๖๓': [('ประเทศกลุ่มที่ ๑', '14,000', '10,000'), ('ประเทศกลุ่มที่ ๒', '12,500', '8,700'), ('ประเทศกลุ่มที่ ๓', '10,000', '7,000'),
           ('ประเทศกลุ่มที่ ๔', '7,000', '5,000'), ('ประเทศกลุ่มที่ ๕', '4,500', '3,200'), ('ประเทศกลุ่มที่ ๑', '10,500', '7,500'),
           ('ประเทศกลุ่มที่ ๒', '9,500', '6,700'), ('ประเทศกลุ่มที่ ๓', '7,500', '5,300'), ('ประเทศกลุ่มที่ ๔', '5,000', '3,500'),
           ('ประเทศกลุ่มที่ ๕', '3,000', '2,200')],
    '๖๙': [('**ข้อ ๖๙**', '50,000', '30,000'), ('ค่าของที่ระลึก', '30,000', '20,000')],
    '๘๕': [('(๑) ค่าเช่าเครื่องแบบ', '1,000', '800'), ('(๖) ค่าใช้จ่ายในการจัดซื้อของขวัญ', '3,000', '2,000'), ('(๗) ค่าใช้จ่ายสำหรับสนับสนุน', '50,000', '30,000'),
           ('(๘) ค่าใช้จ่ายในการจัดซื้อเครื่องไทยธรรม', '4,000', '1,200'), ('(๙) ค่าใช้จ่ายสำหรับการถวายปัจจัย', '2,000', '500')],
}
RED_NOTE = ('> ตัวเลข{red: สีแดง} คืออัตราที่แก้ไขตามตัวอักษรสีแดงใน PDF (มาตรการประหยัดของกองคลัง) แทนอัตราที่พิมพ์ไว้ '
            'โปรดตรวจสอบกับประกาศฉบับจริงหรือกองคลังก่อนนำไปใช้ ชี้หรือแตะที่ตัวเลขเพื่อดูอัตราที่พิมพ์ไว้\n')


def red_rates(md):
    md = re.sub(r'^<!-- overlay annotation \(red text in PDF\): .*? -->\n', '', md, flags=re.M)
    md = re.sub(r'^<!-- OCR \+ manual proofread against page image; red overlay annotations .*? -->\n', '', md, flags=re.M)
    if '{red: ' in md:
        return md
    for clause, items in RED_RATES.items():
        at = md.index(f'**ข้อ {clause}**')
        for label, old, new in items:
            at = md.index(label, at)
            amount = ''.join(f'[{c}{c.translate(THAI_DIGITS)}]' if c.isdigit() else re.escape(c) for c in old)
            m = re.compile(amount + r'\s*บาท').search(md, at)
            if not m or m.start() - at > 400:
                raise ValueError(f'04 ข้อ {clause} {label}: printed rate {old} not found')
            red = f'{{red: {new} บาท|{m[0]}}}'
            md = md[:m.start()] + red + md[m.end():]
            at = m.start() + len(red)
    title = re.search(r'^# .+\n', md, re.M)
    return md[:title.end()] + '\n' + RED_NOTE + md[title.end():]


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
        # Clause 69: the red note for the souvenir rate had run into the printed text; the next paragraph is its own.
        md = md.replace('50,000 บาท\n\nไม่เกิน 20,000 บาทและให้เบิกจ่ายค่าของที่ระลึกได้', '50,000 บาท และให้เบิกจ่ายค่าของที่ระลึกได้')
        md = md.replace('เหมาะสมและประหยัด ในกรณีเดินทางเป็นหมู่คณะ', 'เหมาะสมและประหยัด\n\nในกรณีเดินทางเป็นหมู่คณะ')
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
    if doc == '04':
        md = red_rates(md)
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
