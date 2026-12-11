"""Regulations sidebar data: the six normalized PDF transcriptions, the
กองกิจ practice guide and the Summary tables (tools/regs/*.md) -> public/data/regs.json, read by public/js/regs.js.

    python -I tools/build-regs.py [--check]

Markdown here is the plain subset those files use: headings, <a id> anchors, tables, lists, quotes, bold, links.
Sample-document cards come from tools/regs/samples.json; a card shows public/img/regs/p<page>.png when it exists.
"""
import argparse
from collections import Counter
import html
import json
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
REGS = [  # document ID, short name, font of the printed original, number of main clauses
    ('03', 'ข้อบังคับกิจกรรมนักศึกษา 2563', 'TH Sarabun New', 96),
    ('05', 'ระเบียบงบประมาณกิจกรรมนักศึกษา 2569', 'TH Sarabun New', 60),
    ('04', 'ประกาศอัตราการจ่ายเงินรายได้ส่วนกลาง 2567', 'TH Sarabun New', 87),
    ('01', 'ประกาศงบชุมนุมกีฬาฯ 2568', 'TH Sarabun New', 6),
    ('06', 'ระเบียบกลุ่มอิสระ 2566', 'TH Sarabun New', 18),
    ('02', 'หลักเกณฑ์ระยะเวลาตรวจเอกสาร', 'TH Sarabun PSK', 0),
]
ARABIC_DIGITS = str.maketrans('๐๑๒๓๔๕๖๗๘๙', '0123456789')
CLAUSE = re.compile(r'^\*\*ข้อ (\d+)\*\*(?=\s|$)')
ITEM = re.compile(r'^(?:\((\d+(?:\.\d+)*|[ก-ฮ])\)|([ก-ฮ])\.)(?=\s|$)')
TIMELINE = re.compile(r'^\*\*((?:กรณีที่ )?\d+\.?)\*\*(?=\s|$)')
RULE = re.compile(r'^(?:\\_|\\?-){3,}\s*$')
REF = re.compile(r'ข้อ\s*(\d+)((?:\s*\(\d+(?:\.\d+)*\))*)(?:(\s*[–-]\s*)(\d+))?')
SUMMARY_SECTIONS = {'s-sports': '01', 's-independent': '06', 's-conditions': '05'}


def inline(s, doc):
    """Escape, then bold / italic / code / links. Links to another .md become in-panel links."""
    s = html.escape(re.sub(r'<!--.*?-->', '', s), quote=False)
    s = re.sub(r'`([^`]+)`', r'<code>\1</code>', s)
    # 04's red notes (normalize-regs.py RED_RATES): the PDF's red rate in place of the printed one, to check before use.
    s = re.sub(r'\{red: ([^|}]+)\|([^}]+)\}', r'<span class="rg-red" tabindex="0" data-printed="\2" title="แก้ไขตามตัวอักษรสีแดงใน PDF · อัตราที่พิมพ์ไว้ \2 · โปรดตรวจสอบก่อนใช้">\1</span>', s)
    s = re.sub(r'\{red: ([^}]+)\}', r'<span class="rg-red">\1</span>', s)
    s = re.sub(r'\*\*(.+?)\*\*', r'<b>\1</b>', s)
    s = re.sub(r'(?<![*\w])\*([^*\s][^*]*?)\*(?!\*)', r'<i>\1</i>', s)

    def link(m):
        text, url = m.group(1), html.unescape(m.group(2))
        if re.match(r'https?://', url):
            return f'<a href="{html.escape(url)}" target="_blank" rel="noopener">{text}</a>'
        f = re.match(r'(\d\d)-[\w-]+\.md(?:#([\w-]+))?$', url)
        if f:
            return f'<a href="#" data-reg="{f.group(1)}" data-at="{f.group(2) or ""}">{text}</a>'
        if url.startswith('#'):
            return f'<a href="#" data-reg="{doc}" data-at="{html.escape(url[1:])}">{text}</a>'
        return text
    return re.sub(r'\[([^\]]+)\]\(([^)]+)\)', link, s)


def cite(cell, doc, targets, *, bare=False):
    def link(text, n, sub=''):
        key = f'clause-{n}' + ''.join('-' + p.replace('.', '-') for p in re.findall(r'\(([^)]+)\)', sub))
        key = key.translate(ARABIC_DIGITS)
        if key not in targets[doc]:
            raise ValueError(f'Summary citation in {doc} has no exact target: {text}')
        return f'[{text}]({doc}-reg.md#{key})'

    def ref(m):
        number, sub, dash, end = m.groups()
        first = link(m[0] if not end else m[0][:-len(dash + end)], number, sub)
        return first + dash + link(end, end) if end else first

    return link(cell, cell) if bare and cell.isdecimal() else REF.sub(ref, cell)


def convert(md, doc, prefix, *, clauses=None, targets=None):
    """Markdown subset -> (html, toc). Heading ids: the <a id> before them, else prefix + n."""
    out, toc = [], []
    lines = md.replace('\r', '').split('\n')
    anchor, n, i = None, 0, 0
    section = clause = letter_group = number_group = None
    seen = Counter()

    def label(line):
        if clauses is None:
            return None
        return CLAUSE.match(line) or (ITEM.match(line) if clause else None) or (
            TIMELINE.match(line) if doc == '02' else None)

    def labeled(m, paragraph):
        nonlocal clause, letter_group, number_group
        printed = m[0].strip('*')
        value = (m[1] or m[2]).translate(ARABIC_DIGITS)
        depth = 0
        if m.re is CLAUSE:
            clauses.append(int(value))
            clause = f'clause-{value}'
            letter_group = number_group = None
            key = clause
        elif m.re is TIMELINE:
            key = 'item-' + value.rstrip('.').replace('กรณีที่ ', 'case-')
        elif m[2]:
            letter_group = value
            number_group = None
            key = f'{clause}-{value}'
            depth = 1
        elif not value[0].isdecimal():
            key = f'{clause}-{number_group}-{value}' if number_group else f'{clause}-{value}'
            depth = 2 if number_group else 1
        else:
            parts = [letter_group, *value.split('.')] if letter_group else value.split('.')
            number_group = '-'.join(parts)
            key = f'{clause}-{number_group}'
            depth = len(parts)
        seen[key] += 1
        hid = f'{prefix}-{key}' + (f'-rep{seen[key]}' if seen[key] > 1 else '')
        body = inline(paragraph[m.end():].strip(), doc)
        return f'<p id="{hid}" class="rg-clause" style="--rg-level:{depth}"><b class="rg-no">{printed}</b> {body}</p>'

    def table(rows):
        cells = lambda r: [c.strip() for c in r.strip().strip('|').split('|')]
        head, body = cells(rows[0]), [cells(r) for r in rows[2:]]
        th = ''.join(f'<th>{inline(c, doc)}</th>' for c in head)
        docs = []
        if targets is not None:
            for heading in head:
                match = re.match(r'^(0\d)\b', heading)
                docs.append(match[1] if match else SUMMARY_SECTIONS.get(section))
        def cell(text, index):
            selected = docs[index] if index < len(docs) else None
            if selected:
                text = cite(text, selected, targets, bare=section == 's-conditions' and index == 0)
            return f'<td>{inline(text, doc)}</td>'
        tb = ''.join('<tr>' + ''.join(cell(c, k) for k, c in enumerate(r)) + '</tr>' for r in body)
        return f'<div class="rg-table"><table><thead><tr>{th}</tr></thead><tbody>{tb}</tbody></table></div>'

    def lst(block):
        html_, stack = '', []  # stack of (indent, tag)
        for ln in block:
            m = re.match(r'^(\s*)([-*]|\d+\.)\s+(.*)$', ln)
            if not m:  # continuation line
                html_ += ' ' + inline(ln.strip(), doc)
                continue
            ind, tag = len(m.group(1)), 'ol' if m.group(2)[0].isdigit() else 'ul'
            while stack and stack[-1][0] > ind:
                html_ += f'</li></{stack.pop()[1]}>'
            if not stack or stack[-1][0] < ind:
                html_ += f'<{tag}><li>'
                stack.append((ind, tag))
            else:
                html_ += '</li><li>'
            html_ += inline(m.group(3), doc)
        while stack:
            html_ += f'</li></{stack.pop()[1]}>'
        return html_

    while i < len(lines):
        ln = lines[i]
        m = re.match(r'^<a id="([^"]+)"></a>\s*$', ln)
        if m:
            anchor = m.group(1); i += 1; continue
        m = re.match(r'^(#{1,4})\s+(.*)$', ln)
        if m:
            level, text = len(m.group(1)), m.group(2).strip()
            n += 1
            hid = f'{prefix}-{anchor}' if anchor else f'{prefix}-h{n}'
            section, anchor = hid, None
            clause = None
            out.append(f'<h{level} id="{hid}">{inline(text, doc)}</h{level}>')
            if level in (2, 3):
                toc.append({'id': hid, 'title': re.sub(r'<[^>]+>', '', inline(text, doc)), 'level': level})
            i += 1; continue
        if ln.startswith('|'):
            rows = []
            while i < len(lines) and lines[i].startswith('|'):
                rows.append(lines[i]); i += 1
            out.append(table(rows)); continue
        if re.match(r'^\s*([-*]|\d+\.)\s+', ln):
            block = []
            while i < len(lines) and lines[i].strip() and (re.match(r'^\s*([-*]|\d+\.)\s+', lines[i]) or lines[i].startswith('  ')):
                block.append(lines[i]); i += 1
            out.append(lst(block)); continue
        if ln.startswith('>'):
            q = []
            while i < len(lines) and lines[i].startswith('>'):
                q.append(lines[i].lstrip('>').strip()); i += 1
            out.append('<blockquote>' + '<br>'.join(inline(x, doc) for x in q if x) + '</blockquote>'); continue
        if RULE.fullmatch(ln):
            out.append('<hr>'); i += 1; continue
        if ln.strip() == '[[samples]]':
            out.append(samples()); i += 1; continue
        if not ln.strip() or ln.startswith('<!--'):
            i += 1; continue
        m = label(ln)
        para = [ln.strip()]
        i += 1
        while (i < len(lines) and lines[i].strip() and not label(lines[i])
               and not RULE.fullmatch(lines[i])
               and not re.match(r'^(#|\||>|<a id|<!--|\s*([-*]|\d+\.)\s)', lines[i])):
            para.append(lines[i].strip())
            i += 1
        paragraph = ' '.join(para)
        out.append(labeled(m, paragraph) if m else f'<p>{inline(paragraph, doc)}</p>')
    return '\n'.join(out), toc, seen


def samples():
    cards = []
    for c in json.loads((ROOT / 'tools/regs/samples.json').read_text(encoding='utf-8')):
        img = f'img/regs/p{c["page"]}.png'
        pic = (f'<a href="{img}" target="_blank" rel="noopener" title="เปิดภาพขนาดเต็ม"><img src="{img}" alt="{html.escape(c["title"])}" loading="lazy"></a>'
               if (ROOT / 'public' / img).exists()
               else '')  # no picture (blank or not exported): the card is text only
        note = f'<span>{html.escape(c["note"])}</span>' if c['note'] else ''
        cards.append(f'<figure class="rg-card">{pic}<figcaption><b>{html.escape(c["title"])}</b>{note}'
                     f'<small>สไลด์ "ข้อมูลภายใน" หน้า {c["page"]}</small></figcaption></figure>')
    return '<div class="rg-cards">' + ''.join(cards) + '</div>'


def bold_clauses(h):
    """Regulation mode: "ข้อ 34", "(ข้อ 5–6)" in bold, outside tags."""
    return re.sub(r'(>[^<]*)', lambda m: re.sub(r'(ข้อ\s?\d+(?:\s?\(\d+\))?(?:[–-]\d+)?)', r'<b class="rg-no">\1</b>', m.group(1)), h)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--check', action='store_true')
    args = parser.parse_args()
    regs = []
    targets = {}
    for doc, short, font, last in REGS:
        md = (ROOT / f'tools/regs/normalized/{doc}.md').read_text(encoding='utf-8')
        title = re.search(r'^# (.+)$', md, re.M).group(1).strip()
        md = re.sub(r'^# .+$', '', md, count=1, flags=re.M)
        clauses = []
        body, toc, targets[doc] = convert(md, doc, f'r{doc}', clauses=clauses)
        if clauses != list(range(1, last + 1)):
            raise ValueError(f'{doc}: unexpected main clause sequence: {clauses}')
        regs.append({'id': doc, 'title': title, 'short': short, 'font': font, 'kind': 'reg', 'html': body, 'toc': toc})
    md = (ROOT / 'tools/regs/kongkit.md').read_text(encoding='utf-8')
    title = re.search(r'^# (.+)$', md, re.M).group(1).strip()
    body, toc, _ = convert(re.sub(r'^# .+$', '', md, count=1, flags=re.M), 'kk', 'rkk')
    regs.append({'id': 'kk', 'title': title, 'short': title, 'font': 'TH Sarabun New', 'kind': 'guide', 'html': bold_clauses(body), 'toc': toc})

    md = (ROOT / 'tools/regs/summary.md').read_text(encoding='utf-8')
    title = re.search(r'^# (.+)$', md, re.M).group(1).strip()
    body, toc, _ = convert(re.sub(r'^# .+$', '', md, count=1, flags=re.M), 'sum', 's', targets=targets)
    out = {'summary': {'title': title, 'html': body, 'toc': [t for t in toc if t['level'] == 2]}, 'regs': regs}
    dest = ROOT / 'public/data/regs.json'
    content = json.dumps(out, ensure_ascii=False, separators=(',', ':'))
    if args.check:
        if dest.read_text(encoding='utf-8') != content:
            raise SystemExit(f'{dest}: run tools/build-regs.py to regenerate')
    else:
        dest.parent.mkdir(parents=True, exist_ok=True)
        dest.write_text(content, encoding='utf-8')
    print(f'{dest}: {dest.stat().st_size // 1024} KB, {len(regs)} documents, {len(out["summary"]["toc"])} summary topics')


if __name__ == '__main__':
    main()
