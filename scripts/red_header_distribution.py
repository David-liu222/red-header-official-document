"""Shared rules for the editable distribution block of an internal document."""
from __future__ import annotations

import json
from pathlib import Path
import re

from docx.oxml.ns import qn
from docx.shared import Twips

from red_header_common import (effective_ppr, indent_issues, on, run_format_issues,
                               spacing_issues, text_runs)


DISTRIBUTION_GAP_PT = 28
LABELS = ('主题：', '抄送：', '发文：')
PLACEHOLDER = re.compile(r'待(?:核实|确认|补|定|填)|未(?:确认|定|填)|^(?:抄送范围|发文单位|印数|示例占位)$|^(?:无|暂无|N|N/A|[-—…]+)$', re.I)
DATE = re.compile(r'\d{4}年\d{1,2}月\d{1,2}日')
BLOCK_LABEL = re.compile(r'^\s*(?:主题|抄报|抄送|发文|印发)\s*[:：]')


def _scope(text):
    return re.sub(r'\s+', '', text).rstrip('：:')


def read_template(path):
    data = json.loads(Path(path).expanduser().read_text(encoding='utf-8-sig'))
    if not isinstance(data, dict):
        raise ValueError('印发模板须为JSON对象。')
    return data


def local_template(recipient):
    """Only opt in for the exact addressee of a user-local, scoped profile."""
    path = Path.home() / '.config/red-header-official-document/distribution.json'
    if not recipient or not path.is_file():
        return None
    data = read_template(path)
    scope = data.get('match_recipient')
    if isinstance(scope, str) and _scope(scope) and _scope(scope) == _scope(recipient):
        return data
    return None


def distribution_values(template, title):
    fields = [template.get(k) for k in ('copy_to', 'issue_unit')]
    count = template.get('print_count')
    if (any(not isinstance(t, str) or not t.strip() or PLACEHOLDER.search(t.strip())
            or BLOCK_LABEL.match(t) or re.search(r'[\t\r\n]|共印', t) for t in fields)
            or type(count) is not int or count < 1):
        raise ValueError('印发栏必须提供明确的copy_to、issue_unit及正整数print_count，不能使用占位文字，不自动猜测。')
    subject = ''.join(line.lstrip() for line in title.splitlines()).strip()
    if not subject:
        raise ValueError('印发栏主题缺少文件标题。')
    return [f'主题：{subject}', f'抄送：{fields[0].strip()}', f'发文：{fields[1].strip()}\t共印{count}份']


def resolve_template(recipient, template=None, *, copy_to=None, issue_unit=None, print_count=None):
    supplied = any(v is not None for v in (copy_to, issue_unit, print_count))
    if template is not None and supplied:
        raise ValueError('印发模板与单项印发字段不能同时传入。')
    if supplied:
        return {'copy_to': copy_to, 'issue_unit': issue_unit, 'print_count': print_count}
    if template is not None:
        return template
    return local_template(recipient)


def find_block(doc):
    """Do not edit a body paragraph merely because it starts with a label."""
    paragraphs = doc.paragraphs
    # Ignore isolated dates in the body and inside an attachment.
    company = '内蒙古准格尔旗力量煤业有限公司'
    date_index = None
    for start, paragraph in enumerate(paragraphs):
        if paragraph.text.strip() != company:
            continue
        for i in range(start + 1, len(paragraphs)):
            text = re.sub(r'\s+', '', paragraphs[i].text)
            if not text or text == '大饭铺煤矿':
                continue
            if DATE.fullmatch(text):
                date_index = i
            break
        if date_index is not None:
            break
    if date_index is None:
        raise ValueError('印发栏须位于明确的落款日期后。')
    tail = []
    for p in paragraphs[date_index + 1:]:
        if re.match(r'^附件\s*[:：]', p.text.strip()):
            break
        tail.append(p)
    if any(BLOCK_LABEL.match(''.join(p.xpath('.//w:t/text()'))) for p in
           paragraphs[date_index]._p.xpath('following-sibling::*/descendant::w:p')):
        raise ValueError('落款后表格或文本框有疑似印发栏，须核对后再处理。')
    marked = [p for p in tail if BLOCK_LABEL.match(p.text)]
    if not marked:
        return [], paragraphs[date_index]
    if (len(marked) != 3 or any(not p.text.strip().startswith(label) for p, label in zip(marked, LABELS))
            or any(a._p.getnext() is not b._p for a, b in zip(marked, marked[1:]))
            or next((p for p in tail if p.text.strip()), None) is not marked[0]):
        raise ValueError('日期后须是唯一、连续的主题、抄送、发文三段。请先核对原印发栏及附件。')
    node = paragraphs[date_index]._p.getnext()
    while node is not None and node is not marked[0]._p:
        if node.tag != qn('w:p') or node.xpath(
                './w:pPr/w:sectPr | .//w:br | .//w:pict | .//w:drawing | .//w:object | ./w:pPr/w:pBdr'):
            raise ValueError('日期与版记间有原图形、横线、分页或表格，须核实后处理。')
        node = node.getnext()
    return marked, paragraphs[date_index]


def parse_block(block):
    """Read a complete original block, including old space-padded print counts."""
    match = re.fullmatch(r'发文：(.+?)\s*共印\s*([1-9][0-9]*)\s*份', block[2].text.strip())
    if not match:
        raise ValueError('原发文单位或印数不明确，需提供已核实的模板。')
    return {'copy_to': block[1].text.strip()[3:].strip(), 'issue_unit': match[1].strip(),
            'print_count': int(match[2])}


def block_issues(doc, title, template=None):
    """Check actual content and formatting even when --execution-layout was omitted."""
    try:
        block, date = find_block(doc)
        if not block:
            return [{'issue': '缺少落款后印发栏'}]
        actual = [p.text for p in block]
        expected = distribution_values(template if template is not None else parse_block(block),
                                       title or actual[0][3:])
    except ValueError as exc:
        return [{'issue': str(exc)}]
    issues = []
    if date._p.getnext() is not block[0]._p or not on(effective_ppr(date, 'keepNext').get('val')):
        issues.append({'issue': '落款日期须与版记首段相邻并设置同页，间距用主题段前设置'})
    for i, p in enumerate(block):
        if actual[i] != expected[i]:
            issues.append({'issue': LABELS[i] + '内容或制表位不符'})
        spacing = spacing_issues(p, line_pt=17)
        if i == 0 and spacing.pop('before', None) != str(DISTRIBUTION_GAP_PT * 20):
            issues.append({'issue': '版记与落款日期之间须留一行'})
        if (spacing or indent_issues(p, chars=0)
                or effective_ppr(p, 'jc').get('val') not in ('left', 'start')
                or on(effective_ppr(p, 'keepNext').get('val')) != (i < 2)
                or not on(effective_ppr(p, 'keepLines').get('val'))
                or on(effective_ppr(p, 'pageBreakBefore').get('val'))):
            issues.append({'issue': LABELS[i] + '对齐、缩进、行距或同页设置不符'})
        if any(run_format_issues(r, font='仿宋', size=12, bold=False, color='000000')
               for r in text_runs(p) if r.text.strip()):
            issues.append({'issue': LABELS[i] + '须为仿宋小四黑色常规字重'})
        borders = p._p.xpath('./w:pPr/w:pBdr/*')
        if i == 0:
            if len(borders) != 1 or not p._p.xpath(
                    './w:pPr/w:pBdr/w:top[@w:val="single" and @w:color="000000" and @w:sz="8"]'):
                issues.append({'issue': '主题上方须有一条1磅黑色实线'})
        elif borders:
            issues.append({'issue': '抄送、发文处不应另加横线'})
    section = doc.sections[0]
    width = (section.page_width - section.left_margin - section.right_margin) // Twips(1)
    tabs = block[-1]._p.xpath('./w:pPr/w:tabs/w:tab')
    if (len(tabs) != 1 or tabs[0].get(qn('w:val')) != 'right'
            or tabs[0].get(qn('w:pos')) != str(width)):
        issues.append({'issue': '印数须用版心右端的右对齐制表位'})
    return issues


def check_existing_values(block, template):
    """The local default may complete a draft, never replace a conflicting fact."""
    copy = block[1].text.strip()[3:].strip()
    unit, sep, count = block[2].text.strip()[3:].partition('共印')
    existing = [copy, unit.strip(), count.strip().removesuffix('份').strip() if sep else '']
    for key, value in zip(('copy_to', 'issue_unit', 'print_count'), existing):
        if value and not PLACEHOLDER.search(value) and value != str(template.get(key)):
            raise ValueError('原稿印发信息与本机模板不一致，须核实后显式传入本次模板。')
