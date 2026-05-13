#!/usr/bin/env python3
"""Check, fix, and verify thesis formatting against school config."""
import argparse, json, os, re, sys
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml, OxmlElement

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

def load_config(path):
    with open(path, 'r', encoding='utf-8') as f:
        return json.load(f)

def get_run_info(run):
    rpr = run._element.find(f'{{{W_NS}}}rPr')
    if rpr is None:
        return {'font': None, 'size_pt': None, 'bold': None, 'east_asia': None}
    rfonts = rpr.find(f'{{{W_NS}}}rFonts')
    sz = rpr.find(f'{{{W_NS}}}sz')
    b = rpr.find(f'{{{W_NS}}}b')
    return {
        'font': rfonts.get(f'{{{W_NS}}}ascii') if rfonts is not None else None,
        'east_asia': rfonts.get(f'{{{W_NS}}}eastAsia') if rfonts is not None else None,
        'size_pt': int(sz.get(f'{{{W_NS}}}val')) / 2 if sz is not None else None,
        'bold': b is not None,
    }

def get_para_info(para):
    text = para.text.strip()
    if not text:
        return None
    pf = para.paragraph_format
    align = pf.alignment
    runs = para.runs
    if not runs:
        return None
    r0 = get_run_info(runs[0])
    ls = pf.line_spacing
    ls_rule = pf.line_spacing_rule
    first_indent = pf.first_line_indent
    left_indent = pf.left_indent
    space_before = pf.space_before
    return {
        'text': text,
        'align': str(align) if align else None,
        'font': r0['font'],
        'east_asia': r0['east_asia'],
        'size_pt': r0['size_pt'],
        'bold': r0['bold'],
        'line_spacing': ls,
        'line_spacing_rule': str(ls_rule) if ls_rule else None,
        'first_indent': first_indent,
        'left_indent': left_indent,
        'space_before': space_before,
    }

class FormatPipeline:
    def __init__(self, docx_path, config):
        self.docx_path = docx_path
        self.cfg = config
        self.doc = Document(docx_path)
        self.issues = []
        self.fixed_count = 0

    def _check_font_size(self, label, info, expected_font, expected_size,
                         expected_align=None, check_ea=True):
        status = 'PASS'
        details = []
        if check_ea and info['east_asia'] and info['east_asia'] != expected_font:
            details.append(f'中文字体={info["east_asia"]}, 应为{expected_font}')
            status = 'FAIL'
        if info['size_pt'] and abs(info['size_pt'] - expected_size) > 0.5:
            details.append(f'字号={info["size_pt"]}pt, 应为{expected_size}pt')
            status = 'FAIL'
        if expected_align and info['align']:
            expected_str = f'{expected_align.upper()} (1)' if expected_align == 'center' else f'{expected_align.upper()} (0)'
            if info['align'] != expected_str:
                details.append(f'对齐={info["align"]}, 应为{expected_align}')
                status = 'FAIL'
        self.issues.append({
            'section': label,
            'status': status,
            'details': details if details else ['OK'],
        })

    def check(self):
        self.issues = []
        sizes = self.cfg['sizes_pt']
        fonts = self.cfg['fonts']
        paras = [get_para_info(p) for p in self.doc.paragraphs]
        paras = [p for p in paras if p is not None]

        if not paras:
            print('[ERROR] No content found in document')
            return

        idx = 0
        while idx < len(paras):
            p = paras[idx]

            if '摘 要' in p['text'] or p['text'] == '摘要':
                self._check_font_size(
                    '中文摘要标题', p, fonts['heading_cn'], sizes['chapter'],
                    expected_align='center'
                )
                idx += 1
                body_count = 0
                while idx < len(paras) and '关键词' not in paras[idx]['text']:
                    bp = paras[idx]
                    if bp['text'] and bp['text'] != '[EMPTY]':
                        body_count += 1
                        self._check_font_size(
                            f'中文摘要正文(段{idx})', bp,
                            fonts['abstract_cn'], sizes['abstract_body']
                        )
                        if bp['size_pt']:
                            abs_sp = self.cfg['spacing']['abstract']
                            if bp['line_spacing'] != abs_sp.get('line_spacing_pt'):
                                pass
                    idx += 1
                continue

            if '关键词：' in p['text'] or p['text'].startswith('关键词'):
                kw_label = self.cfg['abstract']['kw_label']
                label_part = p['text'][:len(kw_label)] if len(p['text']) > len(kw_label) else p['text']
                body_part = p['text'][len(kw_label):] if len(p['text']) > len(kw_label) else ''
                kw_count = len([k for k in body_part.split(self.cfg['abstract']['kw_separator']) if k.strip()])
                kw_cfg = self.cfg['abstract']
                self._check_font_size('中文关键词标签', p, kw_cfg['kw_label_font'], kw_cfg['kw_label_size_pt'])
                if body_part:
                    if not (kw_cfg['kw_min_count'] <= kw_count <= kw_cfg['kw_max_count']):
                        self.issues.append({
                            'section': '中文关键词数量',
                            'status': 'FAIL',
                            'details': [f'关键词数={kw_count}, 应为{kw_cfg["kw_min_count"]}-{kw_cfg["kw_max_count"]}'],
                        })
                    else:
                        self.issues.append({
                            'section': '中文关键词数量',
                            'status': 'PASS',
                            'details': [f'关键词数={kw_count}'],
                        })
                idx += 1
                continue

            if p['text'] == 'ABSTRACT':
                self._check_font_size(
                    '英文摘要标题', p, fonts['body_en'], sizes['chapter'],
                    expected_align='center'
                )
                if not p['bold']:
                    self.issues.append({
                        'section': '英文摘要标题加粗',
                        'status': 'FAIL',
                        'details': ['ABSTRACT 应为加粗'],
                    })
                idx += 1
                while idx < len(paras) and 'Key Words' not in paras[idx]['text'] and 'KEY WORDS' not in paras[idx]['text']:
                    ep = paras[idx]
                    if ep['text']:
                        self._check_font_size(
                            f'英文摘要正文(段{idx})', ep,
                            fonts['body_en'], sizes['abstract_body']
                        )
                    idx += 1
                continue

            if 'Key Words' in p['text'] or 'KEY WORDS' in p['text']:
                self.issues.append({
                    'section': '英文关键词',
                    'status': 'CHECK_MANUAL',
                    'details': [f'内容: {p["text"][:80]}'],
                })
                idx += 1
                continue

            if '目' in p['text'] and '录' in p['text']:
                self._check_font_size(
                    '目录标题', p, fonts['heading_cn'], sizes['chapter'],
                    expected_align='center'
                )
                idx += 1
                continue

            if p['text'].startswith('第') and '章' in p['text'][:10]:
                self._check_font_size(
                    f'章标题: {p["text"][:30]}', p,
                    fonts['heading_cn'], sizes['chapter'], expected_align='center'
                )
                idx += 1
                continue

            dot_match = re.match(r'^(\d+\.\d+)\s', p['text'])
            dot2_match = re.match(r'^(\d+\.\d+\.\d+)\s', p['text'])
            if dot2_match:
                self._check_font_size(
                    f'小节标题: {p["text"][:30]}', p,
                    fonts['heading_cn'], sizes['subsection']
                )
                idx += 1
                continue
            if dot_match:
                self._check_font_size(
                    f'节标题: {p["text"][:30]}', p,
                    fonts['heading_cn'], sizes['section'], expected_align='center'
                )
                idx += 1
                continue

            if '参考文献' in p['text'] and len(p['text']) < 10:
                self._check_font_size(
                    '参考文献标题', p, fonts['heading_cn'], sizes['chapter'],
                    expected_align='center'
                )
                idx += 1
                ref_check_count = 0
                while idx < len(paras):
                    rp = paras[idx]
                    if '致谢' in rp['text'] or '附录' in rp['text']:
                        break
                    if rp['text'] and ref_check_count < 3:
                        ref_check_count += 1
                        self._check_font_size(
                            f'参考文献正文(段{idx})', rp,
                            fonts['body_cn'], sizes['body']
                        )
                    idx += 1
                continue

            if '致' in p['text'] and '谢' in p['text']:
                self._check_font_size(
                    '致谢标题', p, fonts['heading_cn'], sizes['chapter'],
                    expected_align='center'
                )
                idx += 1
                ack_count = 0
                while idx < len(paras):
                    ap = paras[idx]
                    if '附录' in ap['text']:
                        break
                    if ap['text'] and ack_count < 2:
                        ack_count += 1
                        self._check_font_size(
                            f'致谢正文(段{idx})', ap,
                            fonts['body_cn'], sizes['body']
                        )
                    idx += 1
                continue

            idx += 1

        pass_count = sum(1 for i in self.issues if i['status'] == 'PASS')
        fail_count = sum(1 for i in self.issues if i['status'] == 'FAIL')
        manual_count = sum(1 for i in self.issues if i['status'] == 'CHECK_MANUAL')
        total = len(self.issues)

        print(f'格式检查报告')
        print(f'{"=" * 60}')
        print(f'总检查项: {total}')
        print(f'通过: {pass_count}, 失败: {fail_count}, 需人工确认: {manual_count}')
        print()
        for item in self.issues:
            symbol = {'PASS': 'PASS', 'FAIL': 'FAIL', 'CHECK_MANUAL': 'MANUAL'}[item['status']]
            print(f'[{symbol}] {item["section"]}')
            for d in item['details']:
                if d != 'OK':
                    print(f'    {d}')
        print()

        return pass_count, fail_count, manual_count

    def fix(self):
        doc = Document(self.docx_path)
        sizes = self.cfg['sizes_pt']
        fonts = self.cfg['fonts']
        body_sp = self.cfg['spacing']['body']

        normal_style = doc.styles['Normal']
        style_elem = normal_style.element
        rPr = style_elem.find(f'{{{W_NS}}}rPr')
        if rPr is None:
            rPr = OxmlElement('w:rPr')
            style_elem.insert(0, rPr)
        rFonts = rPr.find(f'{{{W_NS}}}rFonts')
        if rFonts is None:
            rFonts = OxmlElement('w:rFonts')
            rPr.insert(0, rFonts)
        rFonts.set(f'{{{W_NS}}}ascii', fonts['body_en'])
        rFonts.set(f'{{{W_NS}}}hAnsi', fonts['body_en'])
        rFonts.set(f'{{{W_NS}}}eastAsia', fonts['body_cn'])
        rFonts.set(f'{{{W_NS}}}cs', fonts['body_en'])
        self.fixed_count += 1

        for style_name, level_cfg in [('Heading 1', self.cfg['headings']['chapter']),
                                       ('Heading 2', self.cfg['headings']['section']),
                                       ('Heading 3', self.cfg['headings']['subsection'])]:
            try:
                style = doc.styles[style_name]
                style_elem = style.element
                rPr = style_elem.find(f'{{{W_NS}}}rPr')
                if rPr is None:
                    rPr = OxmlElement('w:rPr')
                    style_elem.insert(0, rPr)
                rFonts = rPr.find(f'{{{W_NS}}}rFonts')
                if rFonts is None:
                    rFonts = OxmlElement('w:rFonts')
                    rPr.insert(0, rFonts)
                rFonts.set(f'{{{W_NS}}}eastAsia', level_cfg['font'])
                rFonts.set(f'{{{W_NS}}}ascii', fonts['body_en'])
                rFonts.set(f'{{{W_NS}}}hAnsi', fonts['body_en'])
                sz = rPr.find(f'{{{W_NS}}}sz')
                if sz is None:
                    sz = OxmlElement('w:sz')
                    rPr.append(sz)
                sz.set(f'{{{W_NS}}}val', str(int(level_cfg['size_pt'] * 2)))
                self.fixed_count += 1
            except KeyError:
                pass

        for para in doc.paragraphs:
            text = para.text.strip()
            if not text:
                continue

            is_fig = bool(re.match(r'^图\d+\.\d+', text))
            is_tab = bool(re.match(r'^表\d+\.\d+', text))
            if is_fig or is_tab:
                for run in para.runs:
                    rPr = run._element.find(f'{{{W_NS}}}rPr')
                    if rPr is None:
                        rPr = OxmlElement('w:rPr')
                        run._element.insert(0, rPr)
                    rFonts = rPr.find(f'{{{W_NS}}}rFonts')
                    if rFonts is None:
                        rFonts = OxmlElement('w:rFonts')
                        rPr.insert(0, rFonts)
                    rFonts.set(f'{{{W_NS}}}eastAsia', fonts['caption_cn'])
                    sz = rPr.find(f'{{{W_NS}}}sz')
                    if sz is None:
                        sz = OxmlElement('w:sz')
                        rPr.append(sz)
                    sz.set(f'{{{W_NS}}}val', str(int(self.cfg['captions']['size_pt'] * 2)))
                    self.fixed_count += 1

            if text.startswith('第') and '章' in text[:10]:
                for run in para.runs:
                    rPr = run._element.find(f'{{{W_NS}}}rPr')
                    if rPr is None:
                        continue
                    rFonts = rPr.find(f'{{{W_NS}}}rFonts')
                    if rFonts is not None:
                        rFonts.set(f'{{{W_NS}}}eastAsia', fonts['heading_cn'])
                        self.fixed_count += 1

            pPr = para._element.find(f'{{{W_NS}}}pPr')
            if pPr is None:
                pPr = OxmlElement('w:pPr')
                para._element.insert(0, pPr)
            pBdr = pPr.find(f'{{{W_NS}}}pBdr')
            if pBdr is not None:
                pPr.remove(pBdr)
                self.fixed_count += 1

        for para in doc.paragraphs:
            pPr = para._element.find(f'{{{W_NS}}}pPr')
            if pPr is None:
                continue
            pb = pPr.find(f'{{{W_NS}}}pageBreakBefore')
            if pb is not None:
                pPr.remove(pb)
                prev_i = -1
                for pi, pp in enumerate(doc.paragraphs):
                    if pp._element is para._element:
                        prev_i = pi - 1
                        break
                if prev_i >= 0:
                    prev_para = doc.paragraphs[prev_i]
                    prev_pPr = prev_para._element.find(f'{{{W_NS}}}pPr')
                    if prev_pPr is None:
                        prev_pPr = OxmlElement('w:pPr')
                        prev_para._element.insert(0, prev_pPr)
                    last_run = prev_para.runs[-1] if prev_para.runs else None
                    if last_run:
                        br = OxmlElement('w:br')
                        br.set(f'{{{W_NS}}}type', 'page')
                        last_run._element.addnext(br)
                        self.fixed_count += 1

        output_path = self.docx_path.replace('.docx', '_fixed.docx')
        if output_path == self.docx_path:
            output_path = self.docx_path.replace('.docx', '_fixed.docx')
        doc.save(output_path)
        print(f'[OK] Fixes applied: {self.fixed_count} changes')
        print(f'    Output: {output_path}')
        return output_path

def main():
    parser = argparse.ArgumentParser(description='Thesis format pipeline: check, fix, verify')
    parser.add_argument('--input', required=True, help='Input docx path')
    parser.add_argument('--config', required=True, help='School config JSON path')
    parser.add_argument('--check', action='store_true', help='Run format check only')
    parser.add_argument('--fix', action='store_true', help='Run format fix')
    parser.add_argument('--verify', action='store_true', help='Run check after fix')
    parser.add_argument('--all', action='store_true', help='Run check → fix → verify')
    args = parser.parse_args()

    for path, label in [(args.input, 'Input'), (args.config, 'Config')]:
        if not os.path.exists(path):
            print(f'[ERROR] {label} not found: {path}')
            exit(1)

    config = load_config(args.config)
    pipeline = FormatPipeline(args.input, config)

    do_all = args.all or not (args.check or args.fix or args.verify)

    if do_all or args.check:
        print(f'\n=== Phase 1: Format Check ===')
        pass_c, fail_c, manual_c = pipeline.check()
        if fail_c > 0 and not (do_all or args.fix):
            print(f'[HINT] Use --fix to auto-correct failures')

    if (do_all and fail_c > 0) or args.fix:
        print(f'\n=== Phase 2: Format Fix ===')
        fixed_path = pipeline.fix()
        if do_all or args.verify:
            args.input = fixed_path

    if (do_all and fail_c > 0) or args.verify:
        print(f'\n=== Phase 3: Verify Fixes ===')
        pipeline2 = FormatPipeline(args.input, config)
        pipeline2.check()

    if not (args.check or args.fix or args.verify or args.all):
        pipeline.check()

if __name__ == '__main__':
    main()
