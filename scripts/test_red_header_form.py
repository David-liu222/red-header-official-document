"""Synthetic attachment checks. Never read a user document or local template."""
import json
import unittest

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from apply_red_header_docx import set_run
from red_header_form import audit_attachment_form, grouped_form_headers
from revise_internal_execution_docx import revise_tables


def example():
    doc = Document()
    for text in ('附件：示例表', '示例单位', '2026年1月1日', '主题：测试', '抄送：测试组', '发文：测试组　共印2份'):
        doc.add_paragraph(text)
    doc.add_paragraph('附件：').paragraph_format.page_break_before = True
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_run(title.add_run('示例表'), font='黑体', size=22, bold=False)
    doc.add_paragraph('部门：\t联络人：\t电话：')
    table = doc.add_table(rows=3, cols=3)
    table.cell(0, 0).merge(table.cell(1, 0)).text = '分类'
    table.cell(0, 1).merge(table.cell(0, 2)).text = '示例内容'
    return doc


class AttachmentFormTest(unittest.TestCase):
    def test_readonly_and_whitespace(self):
        doc, source = example(), example()
        doc.add_paragraph()
        doc.paragraphs[1].text = '正文另行审核'
        doc.tables[0].cell(0, 0).text = '分 类'
        originals = doc._element.xml, source._element.xml
        issues, nodes = audit_attachment_form(doc, source)
        self.assertEqual(issues, [])
        self.assertEqual(nodes, {p._p for p in doc.paragraphs[6:9]})
        self.assertEqual(originals, (doc._element.xml, source._element.xml))

    def test_required_marker_caption_page_and_contact(self):
        for index in (0, 2, 3, 6, 7, 8):
            with self.subTest(index=index):
                doc = example()
                doc.paragraphs[index].clear()
                self.assertTrue(audit_attachment_form(doc)[0])
        doc = example()
        doc.paragraphs[6].paragraph_format.page_break_before = False
        self.assertTrue(audit_attachment_form(doc)[0])
        doc.paragraphs[6].add_run().add_break(WD_BREAK.PAGE)
        self.assertTrue(audit_attachment_form(doc)[0])
        doc.paragraphs[6].text = '附件：'
        doc.paragraphs[6].insert_paragraph_before().add_run().add_break(WD_BREAK.PAGE)
        self.assertFalse(audit_attachment_form(doc)[0])

        doc.paragraphs[9].text = '其他内容'
        self.assertTrue(audit_attachment_form(doc)[0])

    def test_title_and_table_integrity(self):
        for defect in ('caption', 'bold', 'grid', 'vertical', 'horizontal', 'row', 'float', 'extra', 'break', 'tail'):
            with self.subTest(defect=defect):
                doc = example()
                table = doc.tables[0]
                if defect == 'caption':
                    doc.paragraphs[0].text = '附件：其他表'
                elif defect == 'bold':
                    doc.paragraphs[7].runs[0].bold = True
                elif defect == 'grid':
                    table._tbl.xpath('./w:tblGrid/w:gridCol')[0].set(qn('w:w'), '999')
                elif defect in ('vertical', 'horizontal'):
                    tag = 'vMerge' if defect == 'vertical' else 'gridSpan'
                    table._tbl.xpath('.//w:' + tag)[0].set(qn('w:val'), 'continue' if tag == 'vMerge' else '1')
                elif defect == 'row':
                    table.add_row()
                elif defect == 'float':
                    table._tbl.tblPr.append(OxmlElement('w:tblpPr'))
                elif defect == 'extra':
                    doc.add_table(1, 1)
                elif defect == 'break':
                    doc.add_page_break()
                elif defect == 'tail':
                    doc.add_paragraph()
                    doc.add_paragraph()
                self.assertTrue(audit_attachment_form(doc, example())[0])

    def test_extra_break_in_title_or_contact_does_not_pass_as_a_single_form(self):
        for index in (7, 8):
            doc = example()
            doc.paragraphs[index].paragraph_format.page_break_before = True
            self.assertTrue(audit_attachment_form(doc)[0])
        doc = example()
        doc.paragraphs[7].paragraph_format.first_line_indent = 25400
        self.assertTrue(audit_attachment_form(doc)[0])

    def test_distinct_section_headers_stay_with_the_first_blank_row(self):
        doc = example()
        doc.tables[0]._tbl.getparent().remove(doc.tables[0]._tbl)
        table = doc.add_table(rows=4, cols=3)
        for i in (0, 2):
            table.cell(i, 0).merge(table.cell(i + 1, 0)).text = '分区'
            table.cell(i, 1).text = '名称'
            table.cell(i, 2).text = '项目'
        self.assertEqual(grouped_form_headers(doc), {0, 2})
        revise_tables(doc)
        self.assertFalse(table._tbl.xpath('.//w:tblHeader'))
        for i in (0, 2):
            heading = table.cell(i, 1).paragraphs[0]
            self.assertTrue(heading.runs[0].bold)
            self.assertTrue(heading.paragraph_format.keep_with_next)
            self.assertFalse(table.cell(i + 1, 1).paragraphs[0].paragraph_format.keep_with_next)
        table.cell(3, 1).text = '已填内容'
        self.assertFalse(grouped_form_headers(doc))

    def test_redaction_and_explicit_edit_mode(self):
        doc = example()
        doc.paragraphs[8].add_run('不应回显')
        doc.tables[0].cell(2, 0).text = '不应回显'
        issues, _ = audit_attachment_form(doc, example())
        self.assertEqual(len(issues), 2)
        self.assertNotIn('不应回显', json.dumps(issues, ensure_ascii=False))
        self.assertFalse(audit_attachment_form(doc)[0])


if __name__ == '__main__':
    unittest.main()
