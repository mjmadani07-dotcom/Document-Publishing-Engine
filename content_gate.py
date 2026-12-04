"""Offline content-risk screen. Findings are never automatic edits or scientific approval."""
from __future__ import annotations
from dataclasses import dataclass, asdict
import argparse, json, re, zipfile, unicodedata
from pathlib import Path
from markdown_it import MarkdownIt
from lxml import etree

VERSION = '1.0'
# Contextual phrases, not a blacklist of Markdown, AI, instruction or template.
PRODUCTION = r'(?:دستورالعمل|راهنمای|قواعد|الزامات)\s+(?:عمومی\s+)?(?:تولید|نگارش|ساخت)\s+(?:فایل\s+)?(?:Markdown|مارکدان|محتوای\s+سند)'
RULES = [
 ('C-REF', 'review', rf'(?:مطابق|طبق|بر\s+اساس|بر\s+مبنای|با\s+توجه\s+به)\s+[^!؟\n]{{0,160}}{PRODUCTION}', 'ارجاع محتمل به قواعد داخلی تولید سند؛ تناسب با موضوع سند بررسی شود.'),
 ('C-PROMPT', 'error', r'(?:طبق|مطابق|بر\s+اساس)\s+(?:پرامپت|prompt)\s+(?:کاربر|سیستم|اولیه|تولید)|(?:as requested|according to)\s+(?:the\s+)?(?:system|user|generation)\s+prompt', 'ارجاع به دستور داخلی تولید.'),
 ('C-META', 'error', r'(?:^|[.!؟]\s+)(?:به عنوان (?:یک )?مدل زبانی|من به عنوان هوش مصنوعی|در ادامه (?:متن|نسخه|سند) (?:درخواستی|بازنویسی شده) (?:شما|را)|as an ai language model|here is your (?:revised|requested) document)\b', 'عبارت گفت‌وگویی یا توضیح فرایند تولید.'),
 ('C-INTERNAL', 'error', r'(?:^|[|]\s*)(?:یادداشت\s+(?:داخلی\s+)?(?:نویسنده|ویراستار|هوش مصنوعی)|internal\s+(?:author|editor|generation)\s+note|(?:AI|LLM)\s+(?:note|comment))\s*[:：]', 'یادداشت داخلی نویسنده/تولیدکننده.'),
 ('C-PLACEHOLDER', 'error', r'\[(?:[^\[\]\n]{0,70}(?:را وارد کنید|را درج کنید|را جایگزین کنید|تکمیل شود)|(?:عنوان|نام|شماره|تاریخ|کد|شرح|آدرس|نشانی)\s+(?:سند|واحد|شرکت|سازمان|پروژه|کارفرما|پیمانکار|مسئول|شخص|فرد|مدرک))\](?!\s*\()|\[(?:insert|enter|replace|fill in|your)\s+[^\]\n]{1,80}\](?!\s*\()|\{\{\s*[\w. -]{1,80}\s*\}\}|<(?:insert|enter|replace)\s+[^>\n]{1,80}>', 'جای‌نگهدار تکمیل‌نشده؛ اگر فیلد فرم است باید با برچسب و فضای خالی ارائه شود.'),
 ('C-TODO', 'review', r'(?:^|[|:]\s*)(?:TBD|TODO|FIXME|تعیین شود|بعداً تکمیل شود)(?=\s*(?:[|:;؛.!؟]|$))', 'مورد حل‌نشده؛ ممکن است وضعیت واقعی باشد و نیاز به بررسی دارد.'),
 ('C-TEMPLATE', 'review', r'\(\s*Blank\s+(?:Form\s+)?Templates?\s*\)', 'برچسب تولید قالب؛ ضرورت آن برای مخاطب بررسی شود.'),
]
PATTERNS=[(code,sev,re.compile(p,re.I|re.M),msg) for code,sev,p,msg in RULES]
W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'

@dataclass(frozen=True)
class Finding:
    rule: str
    severity: str
    location: str
    excerpt: str
    message: str


def normalized(s):
    s=unicodedata.normalize('NFKC',s).replace('ي','ی').replace('ك','ک').replace('\u200c',' ').replace('\u200f','').replace('\u200e','')
    # Normalize presentation only, not the actual document.
    return re.sub(r'[\t ]+', ' ', s).strip()


def inspect_text(text, location, context='audience'):
    text=normalized(text)
    out=[]
    for code,sev,pat,msg in PATTERNS:
        for m in pat.finditer(text):
            # Technical documentation can legitimately discuss generation rules.
            # Keep a review finding rather than silently excluding it.
            level = 'error' if code=='C-REF' and context=='audience' else sev
            out.append(Finding(code,level,location,m.group(0)[:180],msg))
    return out


def inspect_markdown(source, context='audience'):
    parser=MarkdownIt('commonmark').enable('table')
    tokens=parser.parse(source)
    findings=[]
    table_line=None
    for t in tokens:
        if t.type=='tr_open':table_line=(t.map[0]+1) if t.map else table_line
        if t.type=='tr_close':table_line=None
        if t.type=='inline':
            # Inline content retains placeholder syntax; remove formatting markers
            # only, not square brackets. Keep legitimate inline code as text risk.
            raw=t.content.replace('**','').replace('__','').replace('`','')
            loc=f'line {t.map[0]+1}' if t.map else (f'line {table_line} (table)' if table_line else 'table cell')
            findings+=inspect_text(raw.replace('\n',' '),loc,context)
        elif t.type=='fence' and 'diagram=' in t.info:
            for i,line in enumerate(t.content.splitlines(),(t.map or [0])[0]+2):
                findings+=inspect_text(line,f'line {i} (diagram)',context)
        elif t.type in ('fence','code_block'):
            # Literal examples may include placeholders. Scan and downgrade to
            # review only; never silently erase them.
            for i,line in enumerate(t.content.splitlines(),(t.map or [0])[0]+(2 if t.type=='fence' else 1)):
                findings += [Finding(f.rule,'review',f.location,f.excerpt,'نمونه کد؛ عمدی بودن عبارت بررسی شود. '+f.message) for f in inspect_text(line,f'line {i} (code)',context)]
        elif t.type=='html_block':
            for i,line in enumerate(t.content.splitlines(),(t.map or [0])[0]+1):
                findings+=inspect_text(line,f'line {i} (HTML)',context)
    # Source comments are not reader content. Internal TODO comments must still
    # be identified for removal/review before publication.
    for m in re.finditer(r'<!--(.*?)-->',source,re.S):
        loc=f'line {source.count(chr(10),0,m.start())+1} (HTML comment)'
        findings.append(Finding('C-COMMENT','review',loc,normalized(m.group(1))[:180],'کامنت منبع؛ بررسی شود که یادداشت داخلی باقی نمانده باشد.'))
    return findings


def inspect_docx(path, context='audience'):
    findings=[]
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if not re.fullmatch(r'word/(?:document|header\d+|footer\d+|footnotes|endnotes)\.xml',name):continue
            root=etree.fromstring(z.read(name),parser=etree.XMLParser(resolve_entities=False,no_network=True))
            for i,p in enumerate(root.iter(f'{{{W}}}p'),1):
                text=''.join(t.text or '' for t in p.iter(f'{{{W}}}t'))
                findings+=inspect_text(text,f'{name}: paragraph {i}',context)
    return findings


def write_report(path, source_findings, output_findings, context, stage, status):
    data={'policy_version':VERSION,'context':context,'stage':stage,'status':status,'source_findings':[asdict(f) for f in source_findings], 'output_findings':[asdict(f) for f in output_findings], 'limitations':'Heuristic screening only. Review items are not automatic approvals; full factual, mathematical, visual and source verification remains separate.'}
    path=Path(path);path.parent.mkdir(parents=True,exist_ok=True);path.write_text(json.dumps(data,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')


def blocked(findings):
    return any(f.severity=='error' for f in findings)


def main():
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('input',type=Path);p.add_argument('--context',choices=['audience','technical-documentation'],default='audience');p.add_argument('--report',type=Path,required=True);a=p.parse_args()
    findings=inspect_markdown(a.input.read_text(encoding='utf-8'),a.context)
    status='BLOCKED' if blocked(findings) else ('REVIEW_REQUIRED' if findings else 'SCREEN_PASS')
    write_report(a.report,findings,[],a.context,'source',status)
    print(f'Content screen: {status}; {len(findings)} findings')
    return 2 if blocked(findings) else 0

if __name__=='__main__':raise SystemExit(main())
