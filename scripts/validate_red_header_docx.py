#!/usr/bin/env python3
"""Read-only structural validator for a red-header official-document DOCX.

This intentionally reports evidence and does not rewrite the document. It is a
first-pass check; red-header color/line placement and visual balance still need
rendered page-image inspection.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
from datetime import date as calendar_date
from pathlib import Path

from red_header_form import audit_attachment_form, form_prefix
from apply_red_header_docx import (
    DEFAULT_NUMBER_LINE_PT,
    RED_LINE_WIDTH_PT,
    SIGNER_LABEL_TRACKING_TWIPS,
    SIGNER_RIGHT_INDENT_PT,
    find_title_paragraphs,
    official_filename,
)
from red_header_distribution import block_issues, find_block, read_template, resolve_template
from red_header_common import (attachment_start, closing, independent_heading, numbered_level,
                               safe_blank, spacing_issues, indent_issues, run_format_issues, title_format_issues,
                               effective_ppr, on, source_bold_map, text_runs, effective_bold, tail_layout,
                               external_document_number, recipient_layout_issues, rendered_page_content)

try:
    from docx import Document
    from docx.shared import Mm, Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
    from docx.oxml.ns import qn
except ImportError as exc:  # pragma: no cover - environment-dependent
    raise SystemExit("缺少 python-docx，请在工作环境安装后重试。") from exc


def east_asia_font(run):
    """Return the East Asian font name when it is explicitly present."""
    rpr = run._element.rPr
    if rpr is None or rpr.rFonts is None:
        return None
    return rpr.rFonts.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}eastAsia")


def mm(value):
    return round(value / Mm(1), 2)


def pt(value):
    return None if value is None else round(value / Pt(1), 2)


def nonempty_paragraphs(doc):
    return [(idx + 1, p) for idx, p in enumerate(doc.paragraphs) if p.text.strip()]


def is_signer_paragraph(paragraph):
    return bool(re.match(r"^签\s*发\s*人\s*[:：]", paragraph.text.strip()))


def has_paragraph_border(paragraph):
    return bool(paragraph._p.xpath("./w:pPr/w:pBdr"))


TABLE_RE = re.compile(rb"<w:tbl(?:\s[^>]*)?>.*?</w:tbl>", re.DOTALL)
TBL_BORDERS_RE = re.compile(rb"<w:tblBorders(?:\s[^>]*)?>(.*?)</w:tblBorders>", re.DOTALL)
TC_BORDERS_RE = re.compile(rb"<w:tcBorders(?:\s[^>]*)?>(.*?)</w:tcBorders>", re.DOTALL)
BORDER_ELEMENT_RE = re.compile(rb"<w:(top|left|bottom|right|insideH|insideV|tl2br|tr2bl)\b([^>]*)/>")
REQUIRED_TABLE_BORDERS = (b"top", b"left", b"bottom", b"right", b"insideH", b"insideV")


def attr_value(attrs: bytes, name: bytes) -> bytes | None:
    match = re.search(rb"\s" + re.escape(name) + rb'="([^"]*)"', attrs)
    return match.group(1) if match else None


def table_border_issues(docx_path: Path) -> tuple[int, list[dict]]:
    """Return issues for non-solid/missing borders and unsafe floating tables."""
    with zipfile.ZipFile(docx_path, "r") as package:
        document_xml = package.read("word/document.xml")
    issues: list[dict] = []
    tables = TABLE_RE.findall(document_xml)
    for table_idx, table_xml in enumerate(tables, 1):
        if b"<w:tblpPr" in table_xml:
            issues.append({"table": table_idx, "issue": "floating_table_text_wrapping", "tag": "w:tblpPr"})
        tbl_borders = TBL_BORDERS_RE.search(table_xml)
        if not tbl_borders:
            issues.append({"table": table_idx, "issue": "missing_tblBorders"})
        else:
            present = {name for name, attrs in BORDER_ELEMENT_RE.findall(tbl_borders.group(1))}
            for required in REQUIRED_TABLE_BORDERS:
                if required not in present:
                    issues.append({"table": table_idx, "issue": "missing_table_border", "border": required.decode()})
        border_scopes = []
        if tbl_borders:
            border_scopes.append(tbl_borders.group(1))
        border_scopes.extend(match.group(1) for match in TC_BORDERS_RE.finditer(table_xml))
        for scope in border_scopes:
            for name, attrs in BORDER_ELEMENT_RE.findall(scope):
                value = attr_value(attrs, b"w:val")
                if value != b"single":
                    issues.append({
                        "table": table_idx,
                        "border": name.decode(),
                        "val": None if value is None else value.decode(errors="replace"),
                        "issue": "not_single",
                    })
    return len(tables), issues


def main():
    parser = argparse.ArgumentParser(description="检查套红头 DOCX 的常见固定规则（只读）")
    parser.add_argument("docx", type=Path)
    parser.add_argument("--title", help="正文标题，用于校验文件名和标题段落")
    parser.add_argument("--source", type=Path, help="转换后的原稿副本；按文字范围核对原有加粗与任职通知原内容")
    parser.add_argument("--appointment-notice", action="store_true", help="任职类迎检通知按原内容检查，不强制序号层级或新增标题")
    parser.add_argument("--no-title", action="store_true", help="原稿无正文标题，--title仅用于核对文件名")
    parser.add_argument("--issuing-number", help="正式文号；省略时读取带红色下边框的文号段落")
    parser.add_argument("--expected-company", default="内蒙古准格尔旗力量煤业有限公司")
    parser.add_argument("--expected-mine", help="需要校验时传入矿名；不传则不强制要求矿名")
    parser.add_argument("--body-bold", action="store_true", help="仅用户明确要求普通正文加粗时使用；一级独立小标题默认加粗")
    parser.add_argument("--no-recipient", action="store_true", help="与生成器同步：明确原稿无主送，不把首段正文当主送")
    parser.add_argument("--require-manual-review", action="store_true", help="人工项未完成时返回2；默认返回码仅反映自动硬性不符合")
    parser.add_argument("--allow-table-spacing-adjustment", action="store_true", help="仅有真实表格且已记录局部压缩原因时，允许25—28磅正文；仍须渲染")
    parser.add_argument("--sign-type", choices=("external", "internal"), default="external")
    parser.add_argument("--inspection-material", action="store_true", help="迎检文件必须无签发人/印发栏")
    parser.add_argument("--blank-document-number", action="store_true", help="按用户要求核验红头后第3段文号正文留空")
    parser.add_argument("--blank-number-line-pt", type=float, default=DEFAULT_NUMBER_LINE_PT,
                        help="空文号段预期行距，默认27磅；本次2023内发样本使用19磅")
    parser.add_argument("--signer-label-tracking-twips", type=int, default=SIGNER_LABEL_TRACKING_TWIPS,
                        help="按同类型正式样本核验签发栏‘签发’字距，默认140")
    parser.add_argument("--signer-right-indent-pt", type=float, default=SIGNER_RIGHT_INDENT_PT,
                        help="按同类型正式样本核验签发栏右缩进，默认68磅")
    parser.add_argument("--json", action="store_true", help="输出 JSON")
    parser.add_argument('--page-images', type=Path, help='最终DOCX完整渲染PNG目录；逐页检测正文区域空白，不能用局部截图代替')
    parser.add_argument('--execution-layout', action='store_true', help='真实执行内发文：表头居中加粗、仿宋小四固定22磅及序号/标点专项检查')
    parser.add_argument('--attachment-form', action='store_true', help='版记后单独起页的一张带联络栏的附件表单，配合--execution-layout及--source')
    parser.add_argument('--distribution-template', type=Path, help='用户已确认的固定印发栏JSON；仅真实执行内发文适用')
    parser.add_argument('--copy-to', help='已确认的抄送范围，与生成时一致')
    parser.add_argument('--issue-unit', help='印发栏发文单位，与生成时一致')
    parser.add_argument('--print-count', type=int, help='已确认的共印份数')
    parser.add_argument('--keep-table-together', type=int, action='append', default=[], help='与真实执行修正同步：已渲染确认可整页容纳的表格序号')
    args = parser.parse_args()
    if args.attachment_form and not args.execution_layout:
        parser.error('单张附件表单检查须同时指定--execution-layout')
    if args.execution_layout:
        from revise_internal_execution_docx import subheading
    supplied = any(v is not None for v in (args.copy_to, args.issue_unit, args.print_count))
    if (args.execution_layout or args.distribution_template or args.keep_table_together or supplied) and (args.sign_type != 'internal' or args.inspection_material):
        parser.error('真实执行排版及固定印发栏仅用于--sign-type internal且非迎检文件')
    if args.appointment_notice and not args.inspection_material:
        parser.error('任职通知原内容分支须声明迎检用途')
    if args.no_title and not args.appointment_notice:
        parser.error('无正文标题分支须声明任职类迎检通知')

    if args.docx.suffix.lower() != ".docx":
        raise SystemExit("只接受 .docx；旧 .doc 请先在副本上转换。")
    doc = Document(str(args.docx))
    if any(i < 1 or i > len(doc.tables) for i in args.keep_table_together):
        parser.error('整表同页的表格序号超出文档范围')
    source_masks, dropped_bold, source_content_equal = {}, [], None
    if args.source:
        if args.source.suffix.lower() != '.docx':
            parser.error('原稿须为只读DOCX副本；旧DOC先复制转换')
        source_document = Document(args.source)
        if args.execution_layout:
            from revise_internal_execution_docx import normalize_execution_paragraph
            for p in source_document.paragraphs:
                normalize_execution_paragraph(p)
        source_masks, dropped_bold, source_content_equal = source_bold_map(source_document, doc)
    checks = []

    def add(rule, status, evidence, severity="info"):
        if status == 'review' and severity == 'error':
            status = 'fail'
        checks.append({"rule": rule, "status": status, "evidence": evidence, "severity": severity})

    def run_bold_expectation(paragraph, run, base=False):
        if base:
            return True
        if not args.source:
            return None
        offset = 0
        for candidate in text_runs(paragraph):
            if candidate._r is run._r:
                break
            offset += len(candidate.text)
        flags = source_masks.get(paragraph._p, [False] * len(paragraph.text))[offset:offset + len(run.text)]
        visible = [flag for char, flag in zip(run.text, flags) if not char.isspace()]
        if len(set(visible)) > 1 and effective_bold(run):
            dropped_bold.append({'text': run.text[:80], 'issue': '原稿局部加粗被扩展到普通文字'})
        return any(visible)

    title_nodes = {p._p for p in find_title_paragraphs(doc.paragraphs, args.title)} if args.title and not args.no_title else set()

    def is_title(paragraph):
        return paragraph._p in title_nodes

    if args.no_title:
        add('任职迎检原稿无标题时不新增正文标题', 'pass' if args.source and source_content_equal else 'manual',
            '文件名标签不插入正文；原内容一致性另行检查')

    for idx, section in enumerate(doc.sections, 1):
        size_ok = abs(mm(section.page_width) - 210) < 0.2 and abs(mm(section.page_height) - 297) < 0.2
        add(f'第{idx}节A4纸张', 'pass' if size_ok else 'fail',
            {'width_mm': mm(section.page_width), 'height_mm': mm(section.page_height)}, 'info' if size_ok else 'error')
        margins = {
            "top_mm": mm(section.top_margin),
            "bottom_mm": mm(section.bottom_margin),
            "left_mm": mm(section.left_margin),
            "right_mm": mm(section.right_margin),
        }
        ok = all(21 <= value <= 25 for value in margins.values())
        add(f"第{idx}节页边距 23mm±2mm", "pass" if ok else "review", margins, "error" if not ok else "info")

    paragraphs = nonempty_paragraphs(doc)
    red_headers = [p for _, p in paragraphs if any(
        run.font.color.rgb is not None and str(run.font.color.rgb) == "FF0000"
        for run in p.runs
    )]
    distributed = len(red_headers) == 2 and all(
        p._p.xpath('./w:pPr/w:jc[@w:val="distribute"]') for p in red_headers
    )
    add("红头两行按定稿分散对齐", "pass" if distributed else "review",
        {"red_header_count": len(red_headers), "distributed": distributed},
        "info" if distributed else "error")
    inherited_header_issues = [{'text': p.text, 'indent': indent_issues(p, chars=0),
                                'spacing': spacing_issues(p, line_pt=65)} for p in red_headers]
    inherited_header_issues = [x for x in inherited_header_issues if x['indent'] or x['spacing']]
    add('红头有效缩进为0且实际格式不受网格影响', 'fail' if inherited_header_issues else 'pass',
        inherited_header_issues, 'error' if inherited_header_issues else 'info')
    header_style_ok = len(red_headers) == 2 and all(
        p.paragraph_format.line_spacing_rule == WD_LINE_SPACING.EXACTLY
        and pt(p.paragraph_format.line_spacing) == 65
        and all(east_asia_font(r) in ("宋体", "SimSun") and pt(r.font.size) == 45
                and r.bold is True and str(r.font.color.rgb) == "FF0000"
                for r in p.runs if r.text.strip())
        for p in red_headers
    )
    add("红头统一宋体45磅、红色加粗、固定65磅行距",
        "pass" if header_style_ok else "review", header_style_ok,
        "info" if header_style_ok else "error")
    header_text_and_spacing_ok = (
        len(red_headers) == 2
        and red_headers[0].text == "内蒙古准格尔旗"
        and red_headers[1].text == "力量煤业有限公司文件"
        and all(not p._p.xpath('./w:pPr/w:ind') for p in red_headers)
        and all(not p._p.xpath('.//w:rPr/w:spacing') for p in red_headers)
    )
    add("红头原文完整且无手工字距和缩进",
        "pass" if header_text_and_spacing_ok else "review",
        {"red_header_text": [p.text for p in red_headers],
         "manual_tracking": [bool(p._p.xpath('.//w:rPr/w:spacing')) for p in red_headers],
         "paragraph_indents": [bool(p._p.xpath('./w:pPr/w:ind')) for p in red_headers],
         "note": "仍需在WPS/Word逐页核对两行左右齐平及整体居中"},
        "info" if header_text_and_spacing_ok else "error")
    detected_number = next(
        (
            p.text.strip()
            for _, p in paragraphs
            if re.fullmatch(r".+〔\d{4}〕\d+号", p.text.strip())
            or p.text.strip() == "〔发文字号待补〕"
        ),
        "",
    )
    issuing_number = "" if args.blank_document_number else (args.issuing_number or detected_number)
    if args.issuing_number and not args.blank_document_number:
        try:
            issuing_number = external_document_number(issuing_number, sign_type=args.sign_type, inspection_material=args.inspection_material)
        except ValueError as exc:
            parser.error(str(exc))
    number_paragraphs = ([p for _, p in paragraphs if p.text.strip() == issuing_number]
                         if issuing_number else [])
    if args.sign_type == 'external' and not args.inspection_material and issuing_number and issuing_number != '〔发文字号待补〕':
        external_prefix_ok = bool(re.fullmatch(r'蒙力煤发〔\d{4}〕\d+号', detected_number))
        add('外发文号使用蒙力煤发，年度及序号沿用已确认值', 'pass' if external_prefix_ok else 'fail',
            {'document_number': detected_number, 'expected_number': issuing_number, 'expected_prefix': '蒙力煤发'}, 'info' if external_prefix_ok else 'error')
    if not args.title:
        filename_number = issuing_number or '〔发文字号待补〕'
        filename_ok = args.docx.name.startswith(filename_number + '：') and bool(args.docx.stem[len(filename_number) + 1:].strip())
        add('未传标题时文件名仍须包含正文文号及标题标签', 'pass' if filename_ok else 'fail',
            {'filename': args.docx.name, 'required_prefix': filename_number + '：'}, 'info' if filename_ok else 'error')
    if args.blank_document_number:
        blank_number = doc.paragraphs[2] if len(doc.paragraphs) > 2 else None
        blank_number_ok = bool(
            blank_number is not None
            and blank_number.text.strip() == ""
            and blank_number.paragraph_format.line_spacing_rule == WD_LINE_SPACING.EXACTLY
            and pt(blank_number.paragraph_format.line_spacing) == args.blank_number_line_pt
        )
        add("文号正文按要求留空且保留设定行距",
            "pass" if blank_number_ok else "review",
            {"paragraph_index": 3, "text": blank_number.text if blank_number is not None else None,
             "line_spacing_pt": pt(blank_number.paragraph_format.line_spacing) if blank_number is not None else None,
             "expected_line_spacing_pt": args.blank_number_line_pt,
             "note": "文件名仍标注发文字号待补；取得正式文号后须重新验收"},
            "info" if blank_number_ok else "error")
    number_font_issues = []
    for p in number_paragraphs:
        for r in p.runs:
            if not r.text.strip():
                continue
            fonts = r._r.rPr.rFonts if r._r.rPr is not None else None
            cjk = fonts.get(qn("w:eastAsia")) if fonts is not None else None
            latin = fonts.get(qn("w:ascii")) if fonts is not None else None
            if any(not c.isascii() for c in r.text) and cjk not in ("宋体", "SimSun"):
                number_font_issues.append({"text": r.text, "chinese_font": cjk})
            if any(c.isdigit() and c.isascii() for c in r.text) and latin != "Times New Roman":
                number_font_issues.append({"text": r.text, "digit_font": latin})
            if pt(r.font.size) != 14 or r.bold is not False:
                number_font_issues.append({"text": r.text, "size_pt": pt(r.font.size), "bold": r.bold})
    if not args.blank_document_number:
        add("文号宋体中文、Times New Roman数字、四号不加粗",
            "pass" if number_paragraphs and not number_font_issues else "review",
            number_font_issues or {"number_paragraphs": len(number_paragraphs)},
            "error" if not number_paragraphs or number_font_issues else "info")
    red_rule_paragraphs = [
        p for p in doc.paragraphs
        if any(b.get(qn("w:color")) == "FF0000" for b in p._p.xpath('./w:pPr/w:pBdr/w:bottom'))
    ]
    if red_rule_paragraphs:
        p = red_rule_paragraphs[0]
        sec = doc.sections[0]
        pf = p.paragraph_format
        width = pt(sec.page_width - sec.left_margin - sec.right_margin -
                   (pf.left_indent or 0) - (pf.right_indent or 0))
        b = p._p.xpath('./w:pPr/w:pBdr/w:bottom')[0]
        ok = abs(width - RED_LINE_WIDTH_PT) <= 2 and b.get(qn("w:sz")) == "16"
        add("红线约178毫米、2磅粗、伸出正文版心", "pass" if ok else "review",
            {"calculated_width_pt": width, "width_mm": round(width * 25.4 / 72, 2), "paragraph": p.text.strip(), "note": "仍须渲染确认最终长度与位置"},
            "info" if ok else "error")
    else:
        add("红线约178毫米、2磅粗、伸出正文版心", "manual", "模板使用图形等非段落边框时需测量渲染效果")

    distribution_nodes = set()
    if args.inspection_material:
        visible_text = "".join(doc._element.body.xpath('.//w:t/text()'))
        furniture = re.findall(r"签\s*发\s*人\s*[:：]|(?:主题|抄报|抄送|发文|印发)\s*[:：]|共印\s*\d+\s*份", visible_text)
        add("迎检文件无签发人及末尾印发栏", "review" if furniture else "pass", furniture,
            "error" if furniture else "info")
        add("迎检文件无遗留印发黑横线/文本框", "manual", "逐页核查原印发区域，含图形线条；不删除红色分隔线")
    elif args.sign_type == "internal":
        signers = [(idx, p) for idx, p in paragraphs if is_signer_paragraph(p)]
        add("内发文包含签发人栏", "pass" if signers else "review", [idx for idx, _ in signers], "error" if not signers else "info")
        signer_layout_ok = False
        signer_evidence = {}
        if len(signers) == 1:
            signer_paragraph = signers[0][1]
            if re.fullmatch(r'签\s*发\s*人\s*[:：]\s*', signer_paragraph.text.strip()):
                add('签发人姓名待核', 'manual', '原栏为空，保留签发位置，核实后再定稿')
            signer_pos = next(i for i, p in enumerate(doc.paragraphs) if p._p is signer_paragraph._p)
            next_paragraph = doc.paragraphs[signer_pos + 1] if signer_pos + 1 < len(doc.paragraphs) else None
            label_runs = signer_paragraph.runs
            tracking = (label_runs[0]._r.rPr.find(qn("w:spacing"))
                        if label_runs and label_runs[0]._r.rPr is not None else None)
            tracking_twips = int(tracking.get(qn("w:val"))) if tracking is not None else None
            rule_below = bool(next_paragraph and next_paragraph._p.xpath(
                './w:pPr/w:pBdr/w:bottom[@w:color="FF0000"]'))
            signer_evidence = {
                "right_indent_pt": pt(signer_paragraph.paragraph_format.right_indent),
                "expected_right_indent_pt": args.signer_right_indent_pt,
                "label_runs": [r.text for r in label_runs],
                "first_tracking_twips": tracking_twips,
                "expected_tracking_twips": args.signer_label_tracking_twips,
                "wide_rule_on_next_paragraph": rule_below,
                "rule_line_pt": pt(next_paragraph.paragraph_format.line_spacing) if next_paragraph else None,
                "rule_after_pt": pt(next_paragraph.paragraph_format.space_after) if next_paragraph else None,
            }
            signer_layout_ok = (
                signer_paragraph.alignment == WD_ALIGN_PARAGRAPH.RIGHT
                and signer_evidence["right_indent_pt"] is not None
                and abs(signer_evidence["right_indent_pt"] - args.signer_right_indent_pt) <= 0.05
                and len(label_runs) >= 2
                and label_runs[0].text == "签发"
                and label_runs[1].text == "人："
                and tracking_twips == args.signer_label_tracking_twips
                and rule_below
                and signer_evidence["rule_line_pt"] == 2
                and signer_evidence["rule_after_pt"] == 3
            )
        add("内发文签发栏及红线位置按同类样本设置",
            "pass" if signer_layout_ok else "review", signer_evidence,
            "info" if signer_layout_ok else "error")
    footer_issues = []
    for i, section in enumerate(doc.sections, 1):
        footer = section.footer
        page_runs = [r for p in footer.paragraphs for r in p.runs if "PAGE" in r._r.xml]
        if not page_runs:
            footer_issues.append({"section": i, "issue": "missing_PAGE"})
        for r in page_runs:
            if r.font.name != "Times New Roman" or pt(r.font.size) != 9:
                footer_issues.append({"section": i, "font": r.font.name, "size_pt": pt(r.font.size)})
    add("页码Times New Roman、9磅、PAGE域", "pass" if not footer_issues else "review", footer_issues, "error" if footer_issues else "info")
    if not paragraphs:
        add("存在正文段落", "fail", "未找到非空段落", "error")
    else:
        add("存在正文段落", "pass", f"共 {len(paragraphs)} 个非空段落")

    title_hits = []
    if args.title and not args.no_title:
        title_hits = [(idx, p) for idx, p in paragraphs if is_title(p)]
        add("正文标题与传入标题一致", "pass" if title_hits else "review", [idx for idx, _ in title_hits], "error" if not title_hits else "info")
        expected_name = official_filename(args.title, issuing_number)
        name_ok = args.docx.name == expected_name
        add("文件名为发文字号：正文标题.docx", "pass" if name_ok else "review", {"filename": args.docx.name, "expected": expected_name}, "error" if not name_ok else "info")
        add("多行标题上长下短且不拆词", "manual",
            {"title_lines": [p.text.splitlines() for _, p in title_hits], "note": "需渲染核对各行实际宽度及语义边界，不能只比较字数"})
        add("标题汉字数字间约四分之一字宽间隔", "manual",
            "检查渲染后间距；autoSpaceDN/DE仅是复现方式，不保证实际字形间隔")
        title_issues = []
        for idx, paragraph in title_hits:
            problem = title_format_issues(paragraph)
            if problem:
                title_issues.append({'paragraph': idx, **problem})
        add("标题黑体二号、居中、不加粗", "pass" if title_hits and not title_issues else "review", title_issues[:20] if title_issues else [idx for idx, _ in title_hits], "error" if title_issues else "info")
        title_spacing_issues = []
        for idx, paragraph in title_hits:
            before = pt(paragraph.paragraph_format.space_before)
            after = pt(paragraph.paragraph_format.space_after)
            if before not in (None, 0.0):
                title_spacing_issues.append({"paragraph": idx, "space_before_pt": before})
            if after not in (None, 0.0):
                title_spacing_issues.append({"paragraph": idx, "space_after_pt": after})
        add("标题段前段后均为0", "pass" if title_hits and not title_spacing_issues else "review", title_spacing_issues[:20] if title_spacing_issues else [idx for idx, _ in title_hits], "error" if title_spacing_issues else "info")
        title_line_spacing_issues = []
        for idx, paragraph in title_hits:
            spacing = paragraph._p.pPr.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}spacing") if paragraph._p.pPr is not None else None
            if spacing is not None:
                for attribute in ("before", "after", "beforeLines", "afterLines", "beforeAutospacing", "afterAutospacing"):
                    value = spacing.get(f"{{http://schemas.openxmlformats.org/wordprocessingml/2006/main}}{attribute}")
                    if value is not None:
                        title_line_spacing_issues.append({"paragraph": idx, attribute: value})
        add("标题段前段后继承模板0行显示", "pass" if title_hits and not title_line_spacing_issues else "review", title_line_spacing_issues[:20] if title_line_spacing_issues else [idx for idx, _ in title_hits], "error" if title_line_spacing_issues else "info")
        title_style_issues = []
        for idx, paragraph in title_hits:
            if paragraph.style.name != "Normal":
                title_style_issues.append({"paragraph": idx, "style": paragraph.style.name, "expected": "Normal"})
        add("标题使用正文文本Normal样式", "pass" if title_hits and not title_style_issues else "review", title_style_issues[:20] if title_style_issues else [idx for idx, _ in title_hits], "error" if title_style_issues else "info")
        inherited_title_issues = []
        for idx, paragraph in title_hits:
            problem = spacing_issues(paragraph, single=True)
            indent = indent_issues(paragraph, chars=0)
            if problem or indent:
                inherited_title_issues.append({'paragraph': idx, 'spacing': problem, 'indent': indent})
        add('标题继承后的段前段后为0、单倍且无遗留缩进', 'fail' if inherited_title_issues else 'pass',
            inherited_title_issues, 'error' if inherited_title_issues else 'info')

    recipient_paragraph = None if args.no_recipient else next(
        (
            p
            for idx, p in paragraphs
            if not is_title(p)
            and p.text.strip() != issuing_number
            and not is_signer_paragraph(p)
            and not has_paragraph_border(p)
            and p not in red_headers
        ),
        None,
    )
    if args.appointment_notice and recipient_paragraph is not None and not recipient_paragraph.text.strip().endswith(('：', ':')):
        recipient_paragraph = None
    if args.no_title and args.title:
        expected_name = official_filename(args.title, issuing_number)
        add('文件名使用文号与原稿内容标签，不要求正文出现该标签', 'pass' if args.docx.name == expected_name else 'fail',
            {'filename': args.docx.name, 'expected': expected_name})
    if args.no_recipient or (args.appointment_notice and recipient_paragraph is None):
        add('原稿无主送分支', 'pass', '已显式传入--no-recipient；首段按正文检查')
    elif recipient_paragraph is None or not recipient_paragraph.text.strip().endswith(('：', ':')):
        add('主送单位可明确识别', 'fail', '首段不是明确的主送段；核对原稿，确无主送时生成与校验均传--no-recipient', 'error')
    if recipient_paragraph is not None:
        recipient_position = recipient_layout_issues(recipient_paragraph)
        add('主送单位顶格：左对齐、零缩进、每行开头无空格或制表位',
            'fail' if recipient_position else 'pass', recipient_position, 'error' if recipient_position else 'info')
    if args.sign_type == 'internal' and not args.inspection_material:
        try:
            template = resolve_template(recipient_paragraph.text if recipient_paragraph is not None else None,
                                        read_template(args.distribution_template) if args.distribution_template else None,
                                        copy_to=args.copy_to, issue_unit=args.issue_unit, print_count=args.print_count)
            distribution_nodes = {p._p for p in find_block(doc)[0]}
            problems = block_issues(doc, args.title, template)
        except (OSError, ValueError) as exc:
            problems = [{'issue': str(exc)}]
            template = None
        add('内发印发栏三行内容、上方单黑线、仿宋小四及共印份数右对齐',
            'fail' if problems else 'pass', problems, 'error' if problems else 'info')
        if not problems:
            verified = template is not None and bool(args.title)
            add('印发栏与已核实的模板或字段逐项一致', 'pass' if verified else 'manual',
                '已比对主题、抄送、发文单位、印数' if verified else '需用本次标题和已核实的印发字段或模板比对')
    form_nodes = set()
    if args.attachment_form or (args.execution_layout and
            (form_prefix(doc) or (args.source and form_prefix(source_document)))):
        problems, form_nodes = audit_attachment_form(doc, source_document if args.source else None)
        add('随文表单另页、表题、联络栏、表格定位及可用原稿比对',
            'fail' if problems else 'pass', problems, 'error' if problems else 'info')
        if not args.source:
            add('附件文字、各单元格、合并和列网格未变', 'manual', '缺少--source原稿副本，须逐项核对')
        else:
            add('随表通知正文与比对稿一致', 'pass' if source_content_equal else 'fail',
                '按正文字符顺序比对，忽略排版空白，文号和版记另查。改写稿须另用对应文字底稿比对。',
                'info' if source_content_equal else 'error')
        add('落款与版记、表题与填写区分页', 'manual',
            '逐页核对落款与三行版记同页，各分区表头与首行填写区同页，末页备注完整')
    body_candidates = [
        (idx, p)
        for idx, p in paragraphs
        if not is_title(p)
        and p.text.strip() != issuing_number
        and not is_signer_paragraph(p)
        and p._p not in distribution_nodes
        and p._p not in form_nodes
    ]
    font_issues = []
    recipient_font_issues = []
    heading_font_issues = []
    paragraph_issues = []
    body_indent_issues = []
    alignment_issues = []
    semicolon_hits = []
    signatures = {p._p for _, p in paragraphs if p.text.strip() in (args.expected_company, args.expected_mine, '大饭铺煤矿')
                  or re.fullmatch(r'\d{4}年\d{1,2}月\d{1,2}日', p.text.strip())}
    for idx, paragraph in body_candidates:
        # Red-head paragraphs are intentionally not body text.
        if has_paragraph_border(paragraph) or paragraph in red_headers:
            continue
        if paragraph.text.rstrip().endswith("；"):
            semicolon_hits.append(idx)
        pf = paragraph.paragraph_format
        alignment = effective_ppr(paragraph, 'jc').get('val', 'left')
        if paragraph._p not in signatures and alignment not in ('left', 'start'):
            alignment_issues.append({'paragraph': idx, 'text': paragraph.text[:80], 'effective_alignment': alignment})
        spacing_problem = spacing_issues(paragraph)
        if on(effective_ppr(paragraph, 'snapToGrid').get('val')):
            spacing_problem['snapToGrid'] = 'enabled'
        if paragraph._p not in signatures and paragraph is not recipient_paragraph:
            indent_problem = indent_issues(paragraph, chars=2)
            if indent_problem:
                body_indent_issues.append({'paragraph': idx, 'text': paragraph.text[:50], 'indent': indent_problem})
        if spacing_problem:
            paragraph_issues.append({'paragraph': idx, 'spacing': spacing_problem})
        allow_adjustment = args.allow_table_spacing_adjustment and bool(doc.tables)
        line_pt = pt(pf.line_spacing) if pf.line_spacing_rule == WD_LINE_SPACING.EXACTLY else None
        if line_pt is None or not (25 <= line_pt <= 28 if allow_adjustment else abs(line_pt - 28) < 0.05):
            paragraph_issues.append({"paragraph": idx, "line_spacing_pt": line_pt, "expected": "25—28磅有表格例外" if allow_adjustment else "固定28磅"})
        for run in text_runs(paragraph):
            if not run.text.strip():
                continue
            is_heading = independent_heading(paragraph.text) and not args.appointment_notice
            base_bold = paragraph is recipient_paragraph or is_heading or (args.body_bold and paragraph._p not in signatures)
            expected_bold = run_bold_expectation(paragraph, run, base_bold)
            target = recipient_font_issues if paragraph is recipient_paragraph else heading_font_issues if is_heading else font_issues
            issues = run_format_issues(run, font='仿宋', size=14, bold=expected_bold)
            if issues:
                target.append({'paragraph': idx, 'text': run.text[:30], **issues})
        marker = paragraph._p.xpath('./w:pPr/w:rPr')
        if marker:
            bold = marker[0].find(qn('w:b'))
            if bold is not None:
                first = next((r for r in text_runs(paragraph) if r.text.strip()), None)
                expected = effective_bold(first) if first is not None else False
                if on(bold.get(qn('w:val'), '1')) != expected:
                    paragraph_issues.append({'paragraph': idx, 'paragraph_marker_bold': 'conflicts with paragraph role'})

    body_label = "普通正文仿宋四号且按当次要求加粗" if args.body_bold else "普通正文仿宋四号，保留原稿加粗"
    add(body_label, "pass" if not font_issues else "review", font_issues[:20], "error" if font_issues else "info")
    add("主送单位仿宋四号且加粗", "pass" if not recipient_font_issues else "review", recipient_font_issues[:20], "error" if recipient_font_issues else "info")
    add('一级独立小标题仿宋四号且加粗', 'fail' if heading_font_issues else 'pass', heading_font_issues,
        'error' if heading_font_issues else 'info')
    add("正文段前段后为0、默认固定28磅（有表格局部压缩须显式声明）", "pass" if not paragraph_issues else "review", paragraph_issues[:20], "error" if paragraph_issues else "info")
    add('正文、小标题和条目首行缩进2字符，续行顶格', 'fail' if body_indent_issues else 'pass',
        body_indent_issues, 'error' if body_indent_issues else 'info')
    add('主送及普通正文左对齐，任职条目不居中', 'fail' if alignment_issues else 'pass', alignment_issues,
        'error' if alignment_issues else 'info')
    add("正文条目末尾标点", "pass" if not semicolon_hits else "review", semicolon_hits,
        "error" if semicolon_hits and not args.appointment_notice else "info")

    full_text = "\n".join(p.text for _, p in paragraphs)
    book_hits = [{'paragraph': idx, 'text': p.text[:120]} for idx, p in paragraphs if re.search(r'》\s*、\s*《', p.text)]
    add('相邻书名号之间无顿号', 'review' if book_hits else 'pass', book_hits, 'error' if book_hits and not args.appointment_notice else 'info')
    hierarchy_issues, punctuation_issues, previous_level, in_attachments = [], [], None, False
    for idx, p in body_candidates:
        text = p.text.strip()
        if p in red_headers or has_paragraph_border(p) or p is recipient_paragraph or p._p in signatures:
            continue
        if attachment_start(text):
            in_attachments = True
            continue
        if closing(text):
            in_attachments = False
            continue
        if in_attachments and re.match(r'^\d+[.．]', text):
            continue
        in_attachments = False
        level = numbered_level(text)
        if level is not None:
            direct_chapter_items = args.execution_layout and previous_level == 1 and level == 3
            if not args.appointment_notice and not direct_chapter_items and ((previous_level is None and level > 1) or (previous_level is not None and level > previous_level + 1)):
                hierarchy_issues.append({'paragraph': idx, 'text': text[:80], 'previous_level': previous_level, 'level': level})
            previous_level = level
            if not args.appointment_notice and not independent_heading(text) and not (args.execution_layout and subheading(text)) and not text.endswith(('。', '：', ':')):
                punctuation_issues.append({'paragraph': idx, 'text': text[-100:], 'expected': '完整条目以。结束；冒号引出内容和独立小标题除外'})
    add('显式序号层级无跳级', 'fail' if hierarchy_issues else 'pass', hierarchy_issues, 'error' if hierarchy_issues else 'info')
    add('完整序号条目用句号结束', 'fail' if punctuation_issues else 'pass', punctuation_issues, 'error' if punctuation_issues else 'info')
    if any(p._p.xpath('./w:pPr/w:numPr[not(w:numId/@w:val="0")]') for _, p in paragraphs):
        add('自动编号的实际显示层级与序号', 'manual', 'XML自动编号需结合numbering.xml与实际页面核对，未按纯文本规则假定通过')
    closing_issues = [{'paragraph': idx, 'text': p.text} for idx, p in paragraphs if closing(p.text) and p.text.strip()[-1] in '。.;；！!？?']
    add('已识别结束语不带结束标点（任职迎检按原稿保留）',
        'review' if closing_issues and args.appointment_notice else 'fail' if closing_issues else 'pass',
        closing_issues, 'error' if closing_issues and not args.appointment_notice else 'info')
    separator_issues, protected_separators = [], []
    all_p = list(doc.paragraphs)
    for i, p in enumerate(all_p):
        if not attachment_start(p.text) and not closing(p.text) and p.text.strip() != args.expected_company:
            continue
        j = i - 1
        blanks = 0
        while j >= 0 and safe_blank(all_p[j]):
            blanks += 1
            j -= 1
        if j >= 0 and not all_p[j].text.strip():
            protected_separators.append({'paragraph': j + 1, 'before': p.text[:80]})
        applicable = p.text.strip() == args.expected_company or (attachment_start(p.text) and j >= 0 and closing(all_p[j].text))
        if closing(p.text) and j >= 0 and re.match(r'^\d+[.．]', all_p[j].text.strip()):
            applicable = any(attachment_start(x.text) for x in all_p[:j + 1])
        if applicable and blanks != 1:
            separator_issues.append({'paragraph': i + 1, 'text': p.text[:80], 'blank_count': blanks, 'expected': 1})
    add('已识别附件/结束语及落款前恰好空一行', 'fail' if separator_issues else 'pass', separator_issues, 'error' if separator_issues else 'info')
    if protected_separators:
        add('带标记或对象空段的实际分隔间距', 'manual', protected_separators)
    companies = [p for _, p in paragraphs if p.text.strip() == args.expected_company]
    dates = [p for _, p in paragraphs if re.fullmatch(r"\d{4}年\d{1,2}月\d{1,2}日", p.text.strip())]
    date_issues = []
    for p in dates:
        match = re.fullmatch(r'(\d{4})年(\d{1,2})月(\d{1,2})日', p.text.strip())
        try:
            calendar_date(int(match[1]), int(match[2]), int(match[3]))
        except ValueError:
            date_issues.append({'text': p.text, 'issue': 'invalid_calendar_date'})
        if match[2].startswith('0') or match[3].startswith('0'):
            date_issues.append({'text': p.text, 'issue': 'leading_zero'})
    add('落款日期为有效阿拉伯日期且无前导0', 'fail' if not dates or date_issues else 'pass',
        date_issues or {'date_count': len(dates)}, 'error' if not dates or date_issues else 'info')
    mine = args.expected_mine or ('大饭铺煤矿' if any(p.text.strip() == '大饭铺煤矿' for _, p in paragraphs) else None)
    separate_signature = bool(companies) and (mine is None or any(p.text.strip() == mine for _, p in paragraphs))
    add('公司与矿名在独立段落分行', 'pass' if separate_signature else 'fail',
        {'company_paragraph_count': len(companies), 'mine': mine}, 'info' if separate_signature else 'error')
    signature_paragraphs = ([companies[-1], dates[-1]] if companies and dates else [])
    mine_paragraphs = [p for _, p in paragraphs if mine and p.text.strip() == mine]
    if mine_paragraphs:
        signature_paragraphs.append(mine_paragraphs[-1])
    def signature_area(paragraph):
        attrs = effective_ppr(paragraph, 'ind')
        return tuple(float(attrs.get(modern, attrs.get(legacy, '0'))) for modern, legacy in
                     [('start', 'left'), ('end', 'right'), ('startChars', 'leftChars'), ('endChars', 'rightChars')])
    signature_ok = bool(companies and dates) and all(
        effective_ppr(p, 'jc').get('val') == 'center' and signature_area(p) == signature_area(companies[-1])
        for p in signature_paragraphs
    )
    add("公司落款、矿名与日期在同一对齐区域居中", "pass" if signature_ok else "review",
        {"company_found": bool(companies), "date_found": bool(dates), 'mine_found': bool(mine_paragraphs),
         "note": "结构校验不能替代实际字形居中的渲染检查"},
        "info" if signature_ok else "error")
    signature_position_issues = []
    for p in signature_paragraphs:
        attrs = effective_ppr(p, 'ind')
        extra = {key: attrs[key] for key in ('firstLine', 'firstLineChars', 'hanging', 'hangingChars')
                 if float(attrs.get(key, '0')) != 0}
        if extra or p.text != p.text.strip() or '\t' in p.text:
            signature_position_issues.append({'text': p.text, 'first_line_or_hanging': extra,
                                               'padding_or_tab': p.text != p.text.strip() or '\t' in p.text})
    add('落款无首行/悬挂字符缩进及用于定位的空格或制表位', 'fail' if signature_position_issues else 'pass',
        signature_position_issues, 'error' if signature_position_issues else 'info')
    expected_values = [("公司名", args.expected_company)]
    if args.expected_mine:
        expected_values.append(("矿名", args.expected_mine))
    for label, value in expected_values:
        add(f"包含{label}", "pass" if value in full_text else "review", value, "error" if value not in full_text else "info")

    table_count, border_issues = table_border_issues(args.docx)
    add(
        "所有表格边框均为single实线",
        "pass" if table_count == 0 or not border_issues else "review",
        {"table_count": table_count, "issues": border_issues[:30]},
        "error" if border_issues else "info",
    )

    if args.source:
        for p in doc.paragraphs:
            if is_title(p) or p._p in form_nodes:
                continue
            offset = 0
            for run in text_runs(p):
                flags = source_masks[p._p][offset:offset + len(run.text)]
                if any(flags) and not effective_bold(run):
                    dropped_bold.append({'text': run.text[:80], 'issue': '原稿加粗被清除'})
                offset += len(run.text)
        add('原稿加粗文字范围保留', 'fail' if dropped_bold else 'pass', dropped_bold, 'error' if dropped_bold else 'info')
    else:
        add('原稿加粗文字范围保留', 'manual', '传入--source原稿副本或逐项人工对照；普通正文加粗不自动判为错误')
    if args.appointment_notice:
        add('任职迎检通知原内容未增写标题、序号或改写条目',
            'manual' if not args.source else 'pass' if source_content_equal else 'fail',
            {'source_provided': bool(args.source), 'content_equal': source_content_equal},
            'error' if args.source and not source_content_equal else 'info')
    _, trailing_blanks, trailing_breaks, tail_applicable = tail_layout(doc)
    tail_issues = {'trailing_empty_paragraphs': len(trailing_blanks), 'trailing_breaks': len(trailing_breaks)} if tail_applicable else {}
    tail_bad = tail_applicable and bool(trailing_blanks or trailing_breaks)
    add('文末无可安全识别的空段及末尾分页', 'fail' if tail_bad else 'pass', tail_issues, 'error' if tail_bad else 'info')
    add('落款后无多余空白页', 'manual', '逐页渲染至最后一页；仅有页码/页眉的页面仍为空白页，保留真实附件和业务内容')
    if args.page_images:
        try:
            page_evidence = rendered_page_content(args.page_images, doc.sections[0])
            blank_pages = [p['page'] for p in page_evidence if p['blank_body']]
            add('完整渲染页面无多余空白页', 'fail' if blank_pages else 'pass',
                {'page_count': len(page_evidence), 'blank_pages': blank_pages, 'pages': page_evidence},
                'error' if blank_pages else 'info')
        except (OSError, ValueError) as exc:
            add('完整渲染页面无多余空白页', 'fail', str(exc), 'error')
    else:
        add('完整渲染页面无多余空白页', 'manual', '须传--page-images最终完整渲染目录并逐页目测；未提供图像不能宣称无空白页')
    if not args.title and not args.no_title:
        add("标题黑体二号、居中、不加粗", "manual", "请传入 --title 后自动检查标题段落")
    add("红头颜色、红线、右下角落款、页码和上长下短", "manual", "需渲染页面图片或用目标办公软件目测确认")
    add("公司落款靠近版心右边界，矿名和日期以公司为基准居中", "manual", "核对公司名称实际字宽；不得仅凭固定220磅左缩进或与旧版相比平移5毫米验收")
    add('序号语义、附件范围及未知结束语', 'manual', '机械规则已独立检查；完整词语、条目是否完整与附件业务范围仍需逐页确认')

    if args.execution_layout:
        from revise_internal_execution_docx import execution_issues
        issues = execution_issues(doc, args.title or '', None, args.keep_table_together,
                                  no_recipient=args.no_recipient)
        add('真实执行内发文表格、序号、缩进和标点专项检查', 'fail' if issues else 'pass', issues,
            'error' if issues else 'info')
        add('渲染行首无逗号句号等闭合标点，表题与表格无大块留白', 'manual', '逐页检查，XML禁则和keepNext不是实际显示验收')
    failed = sum(c['status'] == 'fail' for c in checks)
    pending = sum(c['status'] in ('review', 'manual') for c in checks)
    report = {"file": str(args.docx), "checks": checks, "summary": {"total": len(checks),
              "passed": sum(c['status'] == 'pass' for c in checks), "review": pending, "pending_manual": pending,
              "failed": failed, "automatic_ok": failed == 0, "formal_ready": failed == 0 and pending == 0}}
    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        print(f"文件：{args.docx}")
        for check in checks:
            print(f"[{check['status']}] {check['rule']}：{check['evidence']}")
        print(f"汇总：{report['summary']}")
    return 1 if failed else 2 if pending and args.require_manual_review else 0


if __name__ == "__main__":
    raise SystemExit(main())
