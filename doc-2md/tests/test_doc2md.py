# -*- coding: utf-8 -*-
"""Unit tests for doc2md.py. Fixtures are built in code (zip + XML), no binary files.

Run:  python -X utf8 -I -m unittest discover -s doc-2md/tests -v
"""
import contextlib
import importlib.util
import io
import json
import os
import shutil
import tempfile
import unittest
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
spec = importlib.util.spec_from_file_location('doc2md', os.path.join(HERE, '..', 'skill', 'scripts', 'doc2md.py'))
d2m = importlib.util.module_from_spec(spec)
spec.loader.exec_module(d2m)

NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
      'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" '
      'xmlns:v="urn:schemas-microsoft-com:vml"')
HDR = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'


def R(text, b=False, i=False, strike=False, font=None, sz=None, style=None):
    pr = ''
    if style:
        pr += '<w:rStyle w:val="%s"/>' % style
    if font:
        pr += '<w:rFonts w:ascii="%s" w:hAnsi="%s"/>' % (font, font)
    if b:
        pr += '<w:b/>'
    if i:
        pr += '<w:i/>'
    if strike:
        pr += '<w:strike/>'
    if sz:
        pr += '<w:sz w:val="%d"/>' % sz
    return '<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % ('<w:rPr>%s</w:rPr>' % pr if pr else '', text)


def P(content, style=None, num=None):
    ppr = ''
    if style:
        ppr += '<w:pStyle w:val="%s"/>' % style
    if num:
        ppr += '<w:numPr><w:ilvl w:val="%d"/><w:numId w:val="%d"/></w:numPr>' % (num[1], num[0])
    if isinstance(content, str) and not content.startswith('<'):
        content = R(content)
    return '<w:p>%s%s</w:p>' % ('<w:pPr>%s</w:pPr>' % ppr if ppr else '', content)


def TBL(rows):
    """rows: list of list of cell xml (already <w:tc>...</w:tc>)"""
    return '<w:tbl>%s</w:tbl>' % ''.join('<w:tr>%s</w:tr>' % ''.join(r) for r in rows)


def TC(text, span=None, vmerge=None):
    pr = ''
    if span:
        pr += '<w:gridSpan w:val="%d"/>' % span
    if vmerge is not None:
        pr += '<w:vMerge%s/>' % (' w:val="restart"' if vmerge == 'restart' else '')
    return '<w:tc>%s%s</w:tc>' % ('<w:tcPr>%s</w:tcPr>' % pr if pr else '', P(text) if text else '<w:p/>')


STYLES = HDR + '<w:styles %s>%s</w:styles>' % (NS, ''.join(
    '<w:style w:type="paragraph" w:styleId="%s"><w:name w:val="%s"/>%s</w:style>' % (sid, name, extra)
    for sid, name, extra in (
        ('Heading1', 'heading 1', ''), ('Heading2', 'heading 2', ''), ('Heading3', 'heading 3', ''),
        ('Title', 'Title', ''), ('TOC1', 'toc 1', ''), ('Normal', 'Normal', ''))))

NUMBERING = HDR + '<w:numbering %s>%s%s<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' \
    '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>' % (
        NS,
        '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/>'
        '<w:lvlText w:val="o"/></w:lvl><w:lvl w:ilvl="1"><w:numFmt w:val="bullet"/></w:lvl></w:abstractNum>',
        '<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>'
        '<w:lvlText w:val="%1."/></w:lvl></w:abstractNum>')


def make_docx(body, styles=STYLES, numbering=None, rels='', footnotes=None, media=None):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', HDR + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
        z.writestr('word/document.xml', HDR + '<w:document %s><w:body>%s</w:body></w:document>' % (NS, body))
        if styles:
            z.writestr('word/styles.xml', styles)
        if numbering:
            z.writestr('word/numbering.xml', numbering)
        z.writestr('word/_rels/document.xml.rels',
                   HDR + '<Relationships xmlns="%s">%s</Relationships>' % (d2m.PKG, rels))
        if footnotes:
            z.writestr('word/footnotes.xml', HDR + '<w:footnotes %s>%s</w:footnotes>' % (NS, footnotes))
        for k, v in (media or {}).items():
            z.writestr(k, v)
    return buf.getvalue()


class O:
    def __init__(self, **kw):
        self.outdir = tempfile.gettempdir()
        self.images, self.ascii, self.heur, self.comments = 'mark', True, True, False
        self.__dict__.update(kw)


def conv(body, opts=None, **kw):
    md, info = d2m.convert_docx_bytes(make_docx(body, **kw), opts or O(), 'doc')
    return md, info


class Converter(unittest.TestCase):
    def test_heading_styles_and_level_clamp(self):
        md, info = conv(P('Title text', 'Title') + P('Body') + P('Deep', 'Heading3') + P('Sub', 'Heading3'))
        self.assertIn('# Title text\n', md)
        self.assertIn('## Deep\n', md)       # H1 -> H3 is clamped to H2
        self.assertEqual(info['H'], 3)

    def test_heuristic_headings_when_no_styles(self):
        body = P(R('Big title', sz=40)) + P(R('Section', b=True, sz=22))
        body += ''.join(P(R('Normal body paragraph number %d with some words.' % k, sz=22)) for k in range(12))
        md, info = conv(body)
        self.assertIn('# Big title', md)
        self.assertIn('## Section', md)
        self.assertTrue(any('heuristic' in w for w in info['warn']))

    def test_heuristics_can_be_disabled(self):
        body = P(R('Big title', sz=40)) + ''.join(P(R('Body text number %d here.' % k, sz=22)) for k in range(8))
        md, info = conv(body, O(heur=False))
        self.assertNotIn('# Big', md)
        self.assertIn('no headings found', info['warn'])

    def test_nested_and_ordered_lists(self):
        body = (P('a', num=(1, 0)) + P('b', num=(1, 1)) + P('c', num=(1, 0)) +
                P('one', num=(2, 0)) + P('two', num=(2, 0)))
        md, info = conv(body, numbering=NUMBERING)
        self.assertIn('- a\n  - b\n- c', md)
        self.assertIn('1. one\n2. two', md)
        self.assertEqual(info['L'], 5)

    def test_inline_formatting_merge_escape_and_code(self):
        body = P(R('Hel', b=True) + R('lo', b=True) + R(' plain ') + R('word ', i=True) + R('x*y a_b') +
                 R(' ') + R('code()', font='Consolas') + R(' ') + R('gone', strike=True))
        md, _ = conv(body)
        self.assertIn('**Hello** plain *word* x\\*y a_b `code()` ~~gone~~', md)

    def test_bold_whitespace_inherits_between_equal_runs(self):
        md, _ = conv(P(R('a', b=True) + R(' ') + R('b', b=True)))
        self.assertIn('**a b**', md)

    def test_code_block_from_monospace_paragraphs(self):
        body = P('intro text') + P(R('def f():', font='Consolas')) + P(R('    return 1', font='Consolas')) + P('after')
        md, _ = conv(body)
        self.assertIn('```\ndef f():\n    return 1\n```', md)

    def test_simple_table_and_header_bold_stripped(self):
        body = TBL([
            ['<w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Name</w:t></w:r></w:p></w:tc>', TC('Qty')],
            [TC('a|b'), TC('2')]])
        md, info = conv(body)
        self.assertIn('| Name | Qty |\n|-|-|\n| a\\|b | 2 |', md)
        self.assertEqual(info['T'], 1)

    def test_merged_cells_flagged_and_empty_column_dropped(self):
        body = TBL([[TC('Head', span=2), TC(''), TC('Z')],
                    [TC('a'), TC('b'), TC(''), TC('c')]])
        md, info = conv(body)
        self.assertTrue(any('merged cells' in w for w in info['warn']))
        self.assertIn('| Head |  | Z |\n|-|-|-|\n| a | b | c |', md)   # empty 3rd column dropped

    def test_single_column_layout_table_is_flattened(self):
        md, info = conv(TBL([[TC('first')], [TC('second')]]))
        self.assertNotIn('|', md)
        self.assertIn('first\n\nsecond', md)
        self.assertTrue(any('table flattened' in w for w in info['warn']))

    def test_hyperlinks_all_kinds(self):
        rels = ('<Relationship Id="rId9" Type="x" Target="https://example.com/a" TargetMode="External"/>'
                '<Relationship Id="rId8" Type="x" Target="mailto:a@b.co" TargetMode="External"/>')
        body = P('<w:hyperlink r:id="rId9">%s</w:hyperlink>%s<w:hyperlink r:id="rId8">%s</w:hyperlink>%s'
                 '<w:hyperlink w:anchor="_Toc1">%s</w:hyperlink>%s<w:hyperlink r:id="rId9">%s</w:hyperlink>' % (
                     R('site'), R(' and '), R('a@b.co'), R(' and '), R('local'), R(' and '), R('https://example.com/a')))
        md, _ = conv(body, rels=rels)
        self.assertIn('[site](https://example.com/a)', md)
        self.assertIn('<a@b.co>', md)
        self.assertIn('and local and', md)
        self.assertIn('and <https://example.com/a>', md)

    def test_complex_field_hyperlink_and_toc_dropped(self):
        fld = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> HYPERLINK "https://x.io" </w:instrText></w:r>'
               '<w:r><w:fldChar w:fldCharType="separate"/></w:r>%s<w:r><w:fldChar w:fldCharType="end"/></w:r>') % R('link')
        toc = P(R('Contents entry ........ 3'), 'TOC1')
        pageref = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGEREF _Toc1 </w:instrText></w:r>'
                   '<w:r><w:fldChar w:fldCharType="separate"/></w:r>%s<w:r><w:fldChar w:fldCharType="end"/></w:r>') % R('7')
        md, _ = conv(toc + P(fld) + P(R('see p. ') + pageref))
        self.assertIn('[link](https://x.io)', md)
        self.assertNotIn('Contents entry', md)
        self.assertNotIn(' 7', md)

    def test_footnotes(self):
        notes = '<w:footnote w:id="2"><w:p><w:r><w:t>Note body</w:t></w:r></w:p></w:footnote>'
        body = P(R('Claim') + '<w:r><w:footnoteReference w:id="2"/></w:r>')
        md, _ = conv(body, footnotes=notes)
        self.assertIn('Claim[^1]', md)
        self.assertIn('[^1]: Note body', md)

    def test_textbox_takes_choice_only(self):
        tb = '<w:txbxContent>%s</w:txbxContent>' % P('BOXTEXT')
        body = P(R('host') + '<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wps:wsp><wps:txbx>%s</wps:txbx></wps:wsp>'
                 '</w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape><v:textbox>%s</v:textbox></v:shape></w:pict></mc:Fallback>'
                 '</mc:AlternateContent></w:r>' % (tb, tb))
        md, _ = conv(body)
        self.assertEqual(md.count('BOXTEXT'), 1)

    def test_fragmented_text_boxes_are_rebuilt_into_lines(self):
        def shape(x, y, text):
            return ('<wps:wsp><wps:spPr><a:xfrm><a:off x="%d" y="%d"/></a:xfrm></wps:spPr><wps:txbx><w:txbxContent>%s'
                    '</w:txbxContent></wps:txbx></wps:wsp>') % (x, y, P(text))
        shapes = ''.join([shape(300, 1000, 'World'), shape(0, 1000, 'Hello'), shape(200, 1000, ' '),
                          shape(0, 900000, 'Sec'), shape(100, 900000, 'ond'), shape(500, 900000, ' line')] +
                         [shape(k, 2000000, 'x') for k in range(3)])
        body = P('<w:r><w:drawing><wps:wgp>%s</wps:wgp></w:drawing></w:r>' % shapes)
        md, _ = conv(body)
        self.assertIn('Hello World', md)
        self.assertIn('Second line', md)

    def test_tracked_changes(self):
        body = P(R('keep ') + '<w:ins w:id="1">%s</w:ins><w:del w:id="2"><w:r><w:delText>dropped</w:delText></w:r></w:del>' % R('added'))
        md, _ = conv(body)
        self.assertIn('keep added', md)
        self.assertNotIn('dropped', md)

    def test_images_modes(self):
        rels = '<Relationship Id="rId5" Type="image" Target="media/pic.png"/>'
        draw = ('<w:r><w:drawing><wp:inline><wp:docPr id="1" name="Picture 1" descr="Architecture overview"/>'
                '<a:graphic><a:graphicData><a:blip r:embed="rId5"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>')
        media = {'word/media/pic.png': b'PNGDATA'}
        md, info = conv(P(draw), rels=rels, media=media)
        self.assertIn('![image-1: Architecture overview]()', md)
        self.assertEqual(info['I'], 1)
        md, info = conv(P(draw) + P('text'), O(images='none'), rels=rels, media=media)
        self.assertNotIn('image-1', md)
        self.assertEqual(info['I'], 1)
        tmp = tempfile.mkdtemp()
        try:
            md, _ = conv(P(draw), O(images='extract', outdir=tmp), rels=rels, media=media)
            self.assertIn('![image-1: Architecture overview](doc_assets/image-1.png)', md)
            self.assertTrue(os.path.exists(os.path.join(tmp, 'doc_assets', 'image-1.png')))
        finally:
            shutil.rmtree(tmp)

    def test_typography_and_non_ascii_letters(self):
        text = '\u201cQuoted\u201d \u2013 it\u2019s\u00a0fine\u2026 \u0406\u043c\u2019\u044f \u2014 \u00ab\u0422\u0435\u0441\u0442\u00bb'
        md, _ = conv(P(text))
        self.assertIn('"Quoted" - it\'s fine... \u0406\u043c\'\u044f - \u00ab\u0422\u0435\u0441\u0442\u00bb', md)
        md, _ = conv(P(text), O(ascii=False))
        self.assertIn('\u201cQuoted\u201d \u2013 it\u2019s fine\u2026', md)   # NBSP still normalised

    def test_equation_fraction(self):
        omml = ('<m:oMath><m:f><m:num><m:r><m:t>a+b</m:t></m:r></m:num><m:den><m:r><m:t>c</m:t></m:r></m:den></m:f>'
                '<m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:oMath>')
        md, info = conv(P(R('E = ') + omml))
        self.assertIn('$(a+b)/cx^2$', md)
        self.assertTrue(any('equations' in w for w in info['warn']))

    def test_escapes_do_not_break_normal_text(self):
        self.assertEqual(d2m.esc('snake_case and a * b'), 'snake_case and a * b')
        self.assertEqual(d2m.esc('2*3'), '2\\*3')
        self.assertEqual(d2m.esc('Name: ________'), 'Name: \\________')
        self.assertEqual(d2m.esc('C:\\Users\\x'), 'C:\\Users\\x')
        self.assertEqual(d2m.esc('List<String>'), 'List\\<String>')

    def test_not_a_word_zip(self):
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, 'w') as z:
            z.writestr('xl/workbook.xml', '<x/>')
        with self.assertRaises(d2m.Fail):
            d2m.convert_docx_bytes(buf.getvalue(), O(), 'x')


class Cli(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.src = os.path.join(self.tmp, 'src')
        self.out = os.path.join(self.tmp, 'out')
        os.makedirs(self.src)

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def run_cli(self, *args):
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            code = d2m.main(list(args) + ['-o', self.out])
        return code, buf.getvalue().strip().splitlines()

    def write(self, name, data):
        p = os.path.join(self.src, name)
        with open(p, 'wb') as fh:
            fh.write(data)
        return p

    def test_cache_force_and_change(self):
        p = self.write('Report 1.docx', make_docx(P('Hello', 'Heading1') + P('body')))
        code, out = self.run_cli(p)
        self.assertEqual(code, 0)
        self.assertTrue(out[0].startswith('OK Report 1.docx -> '), out)
        self.assertTrue(os.path.exists(os.path.join(self.out, 'Report_1.md')))
        self.assertTrue(self.run_cli(p)[1][0].startswith('cached '))
        self.assertTrue(self.run_cli(p, '--force')[1][0].startswith('OK '))
        self.write('Report 1.docx', make_docx(P('Changed', 'Heading1')))
        self.assertTrue(self.run_cli(p)[1][0].startswith('OK '))
        with open(os.path.join(self.out, 'Report_1.md'), encoding='utf-8') as fh:
            self.assertIn('# Changed', fh.read())

    def test_magic_byte_routing_and_errors(self):
        empty = self.write('empty.docx', b'')
        text = self.write('fake.docx', b'just some text, not a document')
        xlsx = io.BytesIO()
        with zipfile.ZipFile(xlsx, 'w') as z:
            z.writestr('xl/workbook.xml', '<x/>')
        notword = self.write('sheet.docx', xlsx.getvalue())
        code, out = self.run_cli(empty, text, notword, os.path.join(self.src, 'missing.docx'))
        self.assertEqual(code, 1)
        self.assertIn('empty file', out[0])
        self.assertIn('not a Word file', out[1])
        self.assertIn('not a Word document', out[2])
        self.assertIn('cannot read', out[3])

    def test_sniff(self):
        self.assertEqual(d2m.sniff(b'PK\x03\x04'), 'ooxml')
        self.assertEqual(d2m.sniff(b'\xd0\xcf\x11\xe0\xa1\xb1'), 'ole')
        self.assertEqual(d2m.sniff(b'{\\rtf1\\ansi'), 'rtf')
        self.assertEqual(d2m.sniff(b'MIME-Version: 1.0\r\nContent-Type: multipart/related'), 'wordish')
        self.assertEqual(d2m.sniff(b''), 'empty')
        self.assertEqual(d2m.sniff(b'hello'), 'unknown')

    def test_name_collision_between_doc_and_docx(self):
        a = self.write('same.docx', make_docx(P('one')))
        sub = os.path.join(self.tmp, 'src2')
        os.makedirs(sub)
        with open(os.path.join(sub, 'same.docx'), 'wb') as fh:
            fh.write(make_docx(P('two')))
        self.run_cli(a)
        code, out = self.run_cli(os.path.join(sub, 'same.docx'))
        self.assertIn('same-docx.md', out[0])
        self.assertEqual(sorted(f for f in os.listdir(self.out) if f.endswith('.md')), ['same-docx.md', 'same.md'])

    def test_folder_input_json_and_outline(self):
        self.write('b.docx', make_docx(P('Top', 'Heading1') + P('text') + P('Sub', 'Heading2')))
        self.write('~$tmp.docx', b'lock file')
        self.write('notes.txt', b'ignored')
        code, out = self.run_cli(self.src, '--outline')
        self.assertEqual(code, 0)
        self.assertEqual(len([l for l in out if l.startswith('OK')]), 1)
        self.assertTrue(any('# Top' in l for l in out))
        self.assertTrue(any('## Sub' in l for l in out))
        code, out = self.run_cli(self.src, '--json', '--force')
        data = json.loads('\n'.join(out))
        self.assertEqual(data[0]['status'], 'OK')

    def test_sanitize_name(self):
        self.assertEqual(d2m.sanitize_name('A: B/C?  d&e#f%'), 'A_BC_def')
        self.assertEqual(len(d2m.sanitize_name('x' * 200)), 80)
        self.assertEqual(d2m.sanitize_name('\u041e\u0431\u043b \u0413\u0430\u0437'), '\u041e\u0431\u043b_\u0413\u0430\u0437')


if __name__ == '__main__':
    unittest.main()
