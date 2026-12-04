"""Manual Word acceptance probe: native fields, two text directions, mixed sections.
Never changes Word application settings. PDF extraction is a diagnostic, not visual acceptance.
"""
from collections import Counter
from pathlib import Path
import argparse
import json
import re
from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

PERSIAN = '۰۱۲۳۴۵۶۷۸۹'
LATIN = '0123456789'
ARABIC = '٠١٢٣٤٥٦٧٨٩'
DIGITS = re.compile(r'[0-9۰-۹٠-٩]+')


def native_field(paragraph, name, rtl=False):
    """Keep the instruction native and unlocked; vary only cached run formatting."""
    if name not in ('PAGE', 'NUMPAGES'):
        raise ValueError('unsupported page field')
    field = OxmlElement('w:fldSimple')
    field.set(qn('w:instr'), f' {name} ')
    field.set(qn('w:dirty'), 'true')
    field.set(qn('w:fldLock'), 'false')
    run = OxmlElement('w:r')
    rpr = OxmlElement('w:rPr')
    fonts = OxmlElement('w:rFonts')
    for key in ('ascii', 'hAnsi', 'cs'):
        fonts.set(qn('w:' + key), 'B Nazanin' if rtl else 'Times New Roman')
    rpr.append(fonts)
    for key in ('sz', 'szCs'):
        sz = OxmlElement('w:' + key); sz.set(qn('w:val'), '24'); rpr.append(sz)
    direction = OxmlElement('w:rtl'); direction.set(qn('w:val'), '1' if rtl else '0'); rpr.append(direction)
    lang = OxmlElement('w:lang'); lang.set(qn('w:val'), 'fa-IR' if rtl else 'en-US'); lang.set(qn('w:bidi'), 'fa-IR' if rtl else 'en-US'); rpr.append(lang)
    run.append(rpr)
    t = OxmlElement('w:t'); t.text = '۱' if rtl else '1'; run.append(t)
    field.append(run); paragraph._p.append(field)


def field_line(paragraph, label, name, rtl):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.space_after = Pt(0)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.line_spacing = 1.0
    bidi = OxmlElement('w:bidi'); paragraph._p.get_or_add_pPr().append(bidi)
    r = paragraph.add_run(label + ' '); r.font.size = Pt(12); r.font.name = 'B Nazanin'
    rpr = r._r.get_or_add_rPr(); direction = OxmlElement('w:rtl'); rpr.append(direction)
    lang = OxmlElement('w:lang'); lang.set(qn('w:bidi'), 'fa-IR'); rpr.append(lang)
    native_field(paragraph, name, rtl)


def make_probe(path):
    path = Path(path)
    if path.exists(): raise FileExistsError(f'Will not overwrite {path}')
    doc = Document()
    doc.core_properties.title = 'Word numbering QA probe (synthetic)'
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.top_margin, sec.bottom_margin = Cm(3.2), Cm(3.2)
    sec.left_margin = sec.right_margin = Cm(2.2)
    sec.header_distance = sec.footer_distance = Cm(0.7)
    # Header uses the existing LTR baseline, footer uses the contextual RTL candidate.
    for story, rtl in ((sec.header, False), (sec.footer, True)):
        field_line(story.paragraphs[0], 'صفحه:', 'PAGE', rtl)
        field_line(story.add_paragraph(), 'تعداد صفحات:', 'NUMPAGES', rtl)
    doc.add_paragraph('آزمون شماره گذاری پویا در Word', style='Title')
    doc.add_paragraph('Header = baseline LTR; footer = candidate Persian RTL. Synthetic QA only.')
    p = doc.add_paragraph()
    r = p.add_run(); begin = OxmlElement('w:fldChar'); begin.set(qn('w:fldCharType'), 'begin'); begin.set(qn('w:dirty'), 'true'); r._r.append(begin)
    instr = OxmlElement('w:instrText'); instr.set(qn('xml:space'), 'preserve'); instr.text = ' TOC \\o "1-1" \\h \\z \\u '; p.add_run()._r.append(instr)
    sep = OxmlElement('w:fldChar'); sep.set(qn('w:fldCharType'), 'separate'); p.add_run()._r.append(sep)
    p.add_run('Update the table of contents in Word.')
    end = OxmlElement('w:fldChar'); end.set(qn('w:fldCharType'), 'end'); p.add_run()._r.append(end)
    for i in range(2, 7):
        if i in (3, 5):
            s = doc.add_section(WD_SECTION.NEW_PAGE)
            if i == 3:
                s.orientation = WD_ORIENT.LANDSCAPE; s.page_width, s.page_height = Cm(29.7), Cm(21)
            else:
                s.orientation = WD_ORIENT.PORTRAIT; s.page_width, s.page_height = Cm(21), Cm(29.7)
        else:
            doc.add_page_break()
        doc.add_heading(f'بخش آزمایشی {i}', level=1)
        doc.add_paragraph('Technical control: ID E-1231 | Pressure 5.6 bar(g) | Flow 12,345 kg/h')
        doc.add_paragraph('کنترل فارسی: مقدار ۱۲,۳۴۵ و شناسه P-01-02-2024')
    # No restart numbering and no hardcoded page values other than the normal field caches.
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(path)
    return path


def inspect_number_tokens(text, page, total):
    tokens = DIGITS.findall(text)
    expected = [str(page).translate(str.maketrans(LATIN, PERSIAN)), str(total).translate(str.maketrans(LATIN, PERSIAN))]
    exact = Counter(tokens) == Counter(expected)
    numeric = Counter(t.translate(str.maketrans(PERSIAN + ARABIC, LATIN * 2)) for t in tokens) == Counter([str(page), str(total)])
    return {'tokens': tokens, 'expected_persian': expected, 'numeric_match': numeric, 'exact_persian': exact}


def check_pdf(path):
    import fitz  # optional diagnostic dependency, not used to generate Word
    with fitz.open(path) as pdf:
        total = len(pdf)
        if not total: raise ValueError('empty PDF')
        pages = []
        for i, p in enumerate(pdf, 1):
            # Header/footer are two dedicated lines outside the body margins.
            top = p.get_text(clip=fitz.Rect(0, 0, p.rect.width, 82))
            bottom = p.get_text(clip=fitz.Rect(0, p.rect.height - 82, p.rect.width, p.rect.height))
            pages.append({'page': i, 'header_baseline': inspect_number_tokens(top, i, total),
                          'footer_rtl_candidate': inspect_number_tokens(bottom, i, total)})
    return {'pages': total, 'header_numeric_pass': all(p['header_baseline']['numeric_match'] for p in pages),
            'footer_numeric_pass': all(p['footer_rtl_candidate']['numeric_match'] for p in pages),
            'header_exact_persian': all(p['header_baseline']['exact_persian'] for p in pages),
            'footer_exact_persian': all(p['footer_rtl_candidate']['exact_persian'] for p in pages),
            'results': pages, 'acceptance': 'DIAGNOSTIC ONLY: verify visible digits, TOC and scientific values in actual Word, before and after edit.'}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest='command', required=True)
    g = sub.add_parser('generate'); g.add_argument('docx', type=Path)
    c = sub.add_parser('check'); c.add_argument('pdf', type=Path); c.add_argument('--report', type=Path)
    args = parser.parse_args()
    if args.command == 'generate':
        print(make_probe(args.docx)); return 0
    result = check_pdf(args.pdf)
    data = json.dumps(result, ensure_ascii=False, indent=2) + '\n'
    if args.report:
        if args.report.exists(): raise FileExistsError(f'Will not overwrite {args.report}')
        args.report.write_text(data, encoding='utf-8')
    print(data)
    # Pass only the extraction check for the contextual candidate. Never claim Word acceptance.
    return 0 if result['footer_exact_persian'] else 1


if __name__ == '__main__':
    raise SystemExit(main())
