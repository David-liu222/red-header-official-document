"""Recognize one standalone contact form and check the saved result read-only."""
import re

from docx.oxml.ns import qn

from red_header_common import effective_ppr, indent_issues, on, safe_blank, title_format_issues
from red_header_distribution import DATE, LABELS


def _text(node):
    return re.sub(r'\s+', '', ''.join(node.xpath('.//w:t/text()')))


def _form_parts(doc):
    """Return the standalone attachment marker and paragraphs before its table."""
    paragraphs = doc.paragraphs
    markers = [i for i, p in enumerate(paragraphs) if _text(p._p) in ('附件：', '附件:')]
    if len(markers) != 1:
        return [], [], None
    i = markers[0]
    table = doc.tables[0]._tbl if len(doc.tables) == 1 else None
    form = []
    for p in paragraphs[i:]:
        if p._p.xpath('preceding-sibling::w:tbl'):
            break
        form.append(p)
    return paragraphs[:i], form, table


def _layout(table):
    # Use physical cells, including merge continuations, not repeated row.cells.
    grid = [col.get(qn('w:w')) for col in table.xpath('./w:tblGrid/w:gridCol')]
    def merges(cell):
        tags = cell.xpath('./w:tcPr/w:gridSpan | ./w:tcPr/w:vMerge | ./w:tcPr/w:hMerge')
        return [(n.tag, n.get(qn('w:val'), 'continue')) for n in tags]
    rows = [[merges(tc) for tc in row.tc_lst] for row in table.tr_lst]
    return grid, rows


def _edge_break(p, index):
    items = p._p.xpath('.//w:t[normalize-space()] | .//w:br[@w:type="page"]')
    return bool(items and items[index].tag == qn('w:br'))


def _new_page(before, marker):
    if on(effective_ppr(marker, 'pageBreakBefore').get('val')) or _edge_break(marker, 0):
        return True
    for p in reversed(before):
        if _edge_break(p, -1):
            return True
        if p._p.xpath('./w:pPr/w:sectPr'):
            starts = p._p.xpath('following::w:sectPr[1]/w:type/@w:val')
            return not starts or starts[0] in ('nextPage', 'oddPage', 'evenPage')
        if p.text.strip():
            break
    return False


def _split_prefix(form):
    for index, p in enumerate(form):
        if p._p.xpath('./w:pPr/w:sectPr'):
            return True
        if index and on(effective_ppr(p, 'pageBreakBefore').get('val')):
            return True
        breaks = p._p.xpath('.//w:br[@w:type="page"]')
        if breaks and (index or len(breaks) != 1 or not _edge_break(p, 0)):
            return True
    return False


def form_prefix(doc):
    """Match only the date + standalone marker + title + contact + single table pattern."""
    if len(doc.tables) != 1:
        return []
    before, form, table = _form_parts(doc)
    if not form or table is None or not any(DATE.fullmatch(_text(p._p)) for p in before):
        return []
    headings = [p for p in form if _text(p._p)]
    if len(headings) < 3 or not any(re.search('部门|单位|联系|联络|电话', _text(p._p)) for p in headings[2:]):
        return []
    return form


def prepare_form_prefix(doc):
    """Preserve existing page boundaries and never insert a second consecutive break."""
    form = form_prefix(doc)
    if form:
        if _split_prefix(form):
            raise ValueError('附件标记至表格之间有额外分页或分节，请在工作副本中核对。')
        before, _, _ = _form_parts(doc)
        if not _new_page(before, form[0]):
            form[0].paragraph_format.page_break_before = True
    return form


def grouped_form_headers(doc):
    """Recognize repeated blocks in a blank form, never infer headers from filled rows."""
    if not form_prefix(doc):
        return set()
    rows = doc.tables[0]._tbl.tr_lst
    starts = set()
    for index, row in enumerate(rows[:-1]):
        cells, following = row.tc_lst, rows[index + 1].tc_lst
        if (len(cells) >= 3 and len(cells) == len(following)
                and cells[0].xpath('./w:tcPr/w:vMerge[@w:val="restart"]')
                and following[0].xpath('./w:tcPr/w:vMerge[not(@w:val) or @w:val="continue"]')
                and all(_text(cell) for cell in cells)
                and not any(_text(cell) for cell in following)):
            starts.add(index)
    return starts if 0 in starts and len(starts) > 1 else set()


def audit_attachment_form(doc, source=None):
    """Return redacted issue dictionaries and the set of non-body paragraph nodes."""
    before, form, table = _form_parts(doc)
    nodes = {p._p for p in form}
    issues = []

    def fail(message):
        issues.append({'issue': message})

    if not form:
        fail('附件表单须有唯一、独立的附件标记，且位于表格之前')
        return issues, nodes
    if table is None or len(doc._element.body.xpath('.//w:tbl')) != 1 or not table.tr_lst:
        fail('附件须包含一张可编辑的非嵌套表格')
        return issues, nodes
    headings = [p for p in form[1:] if _text(p._p)]
    if not any(re.search('部门|单位|联系|联络|电话', _text(p._p)) for p in headings[1:]):
        fail('附件表单缺少独立表题或联络栏')
    if headings:
        title = headings[0]
        if title_format_issues(title) or indent_issues(title, chars=0):
            fail('附件表题须居中、黑体二号、不加粗、无缩进')
        prior = [value for p in before if (value := _text(p._p))]
        if (len(prior) < 4 or not DATE.fullmatch(prior[-4])
                or not all(t.startswith(label) for t, label in zip(prior[-3:], LABELS))):
            fail('附件表单须位于日期和三行版记之后')
        names = [t[3:] for t in prior[:-4] if t.startswith(('附件：', '附件:'))]
        if names != [_text(title._p)]:
            fail('正文附件说明与附件表题不一致或数量不符')
    if not _new_page(before, form[0]):
        fail('附件须在版记后另起一页')
    if _split_prefix(form):
        fail('附件标记、表题、联络栏与表格之间存在额外分页或分节')
    if table.xpath('./w:tblPr/w:tblpPr'):
        fail('附件表格存在浮动定位')
    tail = table.xpath('following-sibling::*[not(self::w:sectPr)]')
    if tail and (len(tail) != 1 or tail[0].tag != qn('w:p')
                 or not safe_blank(doc.paragraphs[-1])
                 or on(effective_ppr(doc.paragraphs[-1], 'pageBreakBefore').get('val'))):
        fail('附件表后有多余空段、分页或其他内容，须核对末页')
    if source is not None:
        _, original, original_table = _form_parts(source)
        if not original or original_table is None:
            fail('原稿附件表单不唯一或缺失，无法比对')
        else:
            if ''.join(_text(p._p) for p in original) != ''.join(_text(p._p) for p in form):
                fail('附件标记、表题或联络栏文字与原稿不一致')
            if _layout(table) != _layout(original_table):
                fail('附件表格行数、单元格、网格列宽或合并关系与原稿不一致')
            if ([_text(c) for c in table.xpath('./w:tr/w:tc')]
                    != [_text(c) for c in original_table.xpath('./w:tr/w:tc')]):
                fail('附件表格单元格文字与原稿不一致')
    return issues, nodes
