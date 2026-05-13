#!/usr/bin/env python3
"""Convert markdown thesis to school-spec formatted DOCX."""
import argparse, json, os, re
from docx import Document
from docx.shared import Pt, Cm, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml

class ThesisConverter:
    def __init__(self, config):
        self.cfg = config
        self.doc = Document()
        self._setup_styles()

    def _font_rpr(self, cn_font, en_font, size_pt, bold=False):
        rpr = parse_xml(f'<w:rPr {nsdecls("w")}></w:rPr>')
        rfonts = parse_xml(
            f'<w:rFonts {nsdecls("w")} '
            f'w:ascii="{en_font}" w:hAnsi="{en_font}" '
            f'w:eastAsia="{cn_font}" w:cs="{en_font}"/>'
        )
        rpr.append(rfonts)
        sz = parse_xml(f'<w:sz {nsdecls("w")} w:val="{int(size_pt * 2)}"/>')
        rpr.append(sz)
        szCs = parse_xml(f'<w:szCs {nsdecls("w")} w:val="{int(size_pt * 2)}"/>')
        rpr.append(szCs)
        if bold:
            b = parse_xml(f'<w:b {nsdecls("w")}/>')
            rpr.append(b)
        return rpr

    def _set_paragraph_format(self, para, align=None, line_spacing=None,
                               spacing_rule=None, first_indent=None,
                               left_indent=None, space_before=None, space_after=None):
        pf = para.paragraph_format
        if align:
            pf.alignment = align
        if line_spacing:
            if spacing_rule == 'EXACTLY':
                pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
                pf.line_spacing = Pt(line_spacing)
            else:
                pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
                pf.line_spacing = line_spacing
        if first_indent:
            pf.first_line_indent = Cm(first_indent)
        if left_indent:
            pf.left_indent = Cm(left_indent)
        if space_before is not None:
            pf.space_before = Pt(space_before)
        if space_after is not None:
            pf.space_after = Pt(space_after)

    def _setup_styles(self):
        section = self.doc.sections[0]
        mg = self.cfg.get('margins_cm', {})
        section.top_margin = Cm(mg.get('top', 2.5))
        section.bottom_margin = Cm(mg.get('bottom', 2.5))
        section.left_margin = Cm(mg.get('left', 2.5))
        section.right_margin = Cm(mg.get('right', 2.5))

        page_cfg = self.cfg.get('page', {})
        header = section.header
        hp = header.paragraphs[0]
        hp.text = page_cfg.get('header_text', '')
        hp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in hp.runs:
            run.font.size = Pt(page_cfg.get('header_size_pt', 9))
            run.font.name = page_cfg.get('header_font', '宋体')

    def _add_paragraph(self, text, cn_font, en_font, size_pt, bold=False,
                       align='left', line_spacing=1.25, spacing_rule='MULTIPLE',
                       first_indent_cm=None, space_before=None, space_after=None):
        para = self.doc.add_paragraph()
        run = para.add_run(text)
        run._element.rPr.append(self._font_rpr(cn_font, en_font, size_pt, bold))

        align_map = {
            'left': WD_ALIGN_PARAGRAPH.LEFT,
            'center': WD_ALIGN_PARAGRAPH.CENTER,
            'right': WD_ALIGN_PARAGRAPH.RIGHT,
            'justify': WD_ALIGN_PARAGRAPH.JUSTIFY,
        }
        self._set_paragraph_format(
            para, align=align_map.get(align, WD_ALIGN_PARAGRAPH.LEFT),
            line_spacing=line_spacing, spacing_rule=spacing_rule,
            first_indent=first_indent_cm, space_before=space_before,
            space_after=space_after
        )
        return para

    def convert_md(self, md_path, output_path):
        with open(md_path, 'r', encoding='utf-8') as f:
            lines = f.read().split('\n')

        body_cn = self.cfg['fonts']['body_cn']
        body_en = self.cfg['fonts']['body_en']
        head_cn = self.cfg['fonts']['heading_cn']
        sizes = self.cfg['sizes_pt']
        indent_chars = self.cfg['indents']['body_first_line_indent_chars']

        indent_cm = indent_chars * 0.74
        spacing = self.cfg['spacing']['body']

        i = 0
        while i < len(lines):
            line = lines[i].strip()

            if not line:
                i += 1
                continue

            if line.startswith('# '):
                self._add_paragraph(
                    line[2:], head_cn, body_en, sizes['chapter'],
                    align='center', space_before=12, space_after=6
                )
            elif line.startswith('## '):
                self._add_paragraph(
                    line[3:], head_cn, body_en, sizes['section'],
                    align='center', space_before=10, space_after=4
                )
            elif line.startswith('### '):
                self._add_paragraph(
                    line[4:], head_cn, body_en, sizes['subsection'],
                    align='left', space_before=8, space_after=4
                )
            elif line.startswith('!['):
                img_match = re.match(r'!\[(.*?)\]\((.*?)\)', line)
                if img_match:
                    alt_text = img_match.group(1)
                    img_path = img_match.group(2)
                    abs_path = os.path.join(os.path.dirname(md_path), img_path)
                    if os.path.exists(abs_path):
                        self.doc.add_picture(abs_path, width=Cm(12))
                    else:
                        self._add_paragraph(
                            f'[图片未找到: {img_path}]', body_cn, body_en, sizes['body']
                        )
                    if alt_text:
                        cap_text = alt_text if alt_text.startswith(('图', '表')) else f'图 {alt_text}'
                        cap_para = self._add_paragraph(
                            cap_text, self.cfg['fonts']['caption_cn'],
                            self.cfg['captions']['number_font'],
                            sizes['caption'], align='center',
                            space_before=4, space_after=8
                        )
            elif line.startswith('|'):
                table_data = []
                while i < len(lines) and lines[i].strip().startswith('|'):
                    row = [c.strip() for c in lines[i].strip().split('|')[1:-1]]
                    if row and not all(set(c) <= set('-:| ') for c in row):
                        table_data.append(row)
                    i += 1
                if table_data:
                    num_cols = max(len(r) for r in table_data)
                    table = self.doc.add_table(rows=len(table_data), cols=num_cols)
                    table.style = 'Table Grid'
                    for ri, row_data in enumerate(table_data):
                        for ci, cell_text in enumerate(row_data):
                            if ci < num_cols:
                                cell = table.cell(ri, ci)
                                cell.text = cell_text
                                for p in cell.paragraphs:
                                    for run in p.runs:
                                        run.font.size = Pt(sizes['body'])
                                        run.font.name = body_en
                continue
            else:
                is_ref = re.match(r'^\[\d+\]', line)
                ref_font = body_cn if not is_ref else body_cn
                self._add_paragraph(
                    line, ref_font, body_en, sizes['body'],
                    line_spacing=spacing['line_spacing'],
                    spacing_rule=spacing['line_spacing_rule'],
                    first_indent_cm=indent_cm
                )
            i += 1

        self.doc.save(output_path)
        print(f'[OK] Converted: {md_path} → {output_path}')
        print(f'    School: {self.cfg["_meta"]["school"]}')

def main():
    parser = argparse.ArgumentParser(description='Convert MD thesis to formatted DOCX')
    parser.add_argument('--input', required=True, help='Input markdown path')
    parser.add_argument('--output', required=True, help='Output docx path')
    parser.add_argument('--config', required=True, help='School config JSON path')
    args = parser.parse_args()

    for path, label in [(args.input, 'Input'), (args.config, 'Config')]:
        if not os.path.exists(path):
            print(f'[ERROR] {label} not found: {path}')
            exit(1)

    with open(args.config, 'r', encoding='utf-8') as f:
        config = json.load(f)

    converter = ThesisConverter(config)
    converter.convert_md(args.input, args.output)

if __name__ == '__main__':
    main()
