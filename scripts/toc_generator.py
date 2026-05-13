#!/usr/bin/env python3
"""Generate table of contents for thesis document."""
import argparse, json, os, re
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml

def load_config(path):
    with open(path, 'r', encoding='utf-8') as f:
        return json.load(f)

def generate_toc(docx_path, config):
    doc = Document(docx_path)
    toc_cfg = config.get('toc', {})
    title = toc_cfg.get('title', '目  录')

    has_toc = any(title.replace(' ', '') in p.text.replace(' ', '') for p in doc.paragraphs)
    if has_toc:
        print(f"[SKIP] TOC already exists (found: {title})")
        return

    headings_found = []
    for i, p in enumerate(doc.paragraphs):
        style_name = p.style.name if p.style else ''
        if style_name.startswith('Heading') and p.text.strip():
            level = int(style_name.split()[-1])
            if level <= toc_cfg.get('max_level', 3):
                headings_found.append((level, p.text.strip(), i))

    if not headings_found:
        print("[WARN] No headings found. Ensure heading styles are applied.")
        return

    first_heading_idx = headings_found[0][2]
    toc_para = doc.paragraphs[first_heading_idx].insert_paragraph_before('')

    run = toc_para.add_run(title)
    run.font.name = toc_cfg.get('title_font', '黑体')
    run._element.rPr.rFonts.set(qn('w:eastAsia'), toc_cfg.get('title_font', '黑体'))
    run.font.size = Pt(toc_cfg.get('title_size_pt', 16))
    toc_para.alignment = WD_ALIGN_PARAGRAPH.CENTER

    p_para = doc.paragraphs[first_heading_idx].insert_paragraph_before('')
    p_run = p_para.add_run()

    fld_char_begin = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>')
    p_run._element.addnext(fld_char_begin)

    instr_run = parse_xml(
        f'<w:r {nsdecls("w")}>'
        f'  <w:rPr><w:rFonts w:ascii="{toc_cfg.get("level1_font", "宋体")}" w:hAnsi="{toc_cfg.get("level1_font", "宋体")}"/></w:rPr>'
        f'  <w:instrText xml:space="preserve"> TOC \\o "1-{toc_cfg.get("max_level", 3)}" \\h \\z \\u </w:instrText>'
        f'</w:r>'
    )
    fld_char_begin.addnext(instr_run)

    sep_run = parse_xml(f'<w:r {nsdecls("w")}><w:fldChar w:fldCharType="separate"/></w:r>')
    instr_run.addnext(sep_run)

    placeholder = parse_xml(f'<w:r {nsdecls("w")}><w:t>【更新目录后显示】</w:t></w:r>')
    sep_run.addnext(placeholder)

    end_run = parse_xml(f'<w:r {nsdecls("w")}><w:fldChar w:fldCharType="end"/></w:r>')
    placeholder.addnext(end_run)

    output_path = docx_path.replace('.docx', '_带目录.docx')
    doc.save(output_path)
    print(f"[OK] TOC generated: {output_path}")
    print(f"    Title: {title}")
    print(f"    Max level: {toc_cfg.get('max_level', 3)}")
    print(f"    Headings found: {len(headings_found)}")
    print(f"[HINT] Open in Word and press Ctrl+A → F9 to update the TOC")

def main():
    parser = argparse.ArgumentParser(description='Generate thesis table of contents')
    parser.add_argument('--input', required=True, help='Input docx path')
    parser.add_argument('--config', required=True, help='School config JSON path')
    args = parser.parse_args()

    if not os.path.exists(args.input):
        print(f"[ERROR] Input not found: {args.input}")
        exit(1)
    if not os.path.exists(args.config):
        print(f"[ERROR] Config not found: {args.config}")
        exit(1)

    config = load_config(args.config)
    generate_toc(args.input, config)

if __name__ == '__main__':
    main()
