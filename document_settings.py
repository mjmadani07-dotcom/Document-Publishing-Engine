"""Validation of existing v1 JSON settings and a flat YAML metadata subset.

No network service or additional runtime dependency. Values are preserved as
text, including document codes, dates and revisions with leading zeroes.
"""
from __future__ import annotations
import json
import math
import re

PROFILES = {'general', 'technical', 'formal', 'academic', 'tender'}
DOCUMENT_TYPES = {'general', 'sop', 'technical_report', 'technical_proposal',
                  'training_guide', 'contract', 'meeting_minutes', 'policy', 'form'}
METADATA_KEYS = {'title', 'short_title', 'code', 'revision', 'date', 'language',
                 'document_type', 'owner', 'employer', 'contractor'}


def _fail(path, reason):
    raise ValueError(f'{path}: {reason}')


def unique_json_pairs(pairs):
    result = {}
    for key, value in pairs:
        if key in result:
            _fail(key, 'duplicate JSON key')
        result[key] = value
    return result


def _number(value, path, low, high):
    if type(value) not in (int, float) or not math.isfinite(value) or not low <= value <= high:
        _fail(path, f'expected a finite number in [{low}, {high}]')


def _text(value, path, allow_empty=True):
    if not isinstance(value, str) or (not allow_empty and not value.strip()):
        _fail(path, 'expected a string' if allow_empty else 'expected nonempty string')
    if any(ord(c) < 32 for c in value):
        _fail(path, 'control characters are not allowed')


def _bool(value, path):
    if type(value) is not bool:
        _fail(path, 'expected JSON boolean true or false')


def _enum(value, path, choices):
    if not isinstance(value, str) or value not in choices:
        _fail(path, 'expected one of ' + ', '.join(sorted(choices)))


def _color(value, path):
    if not isinstance(value, str) or not re.fullmatch(r'[0-9A-Fa-f]{6}', value):
        _fail(path, 'expected six hexadecimal RGB digits, without #')


def _path(value, path):
    if value is not None:
        _text(value, path)


def _object(obj, path, rules):
    if not isinstance(obj, dict):
        _fail(path, 'expected JSON object')
    for key, value in obj.items():
        if key not in rules:
            _fail(f'{path}.{key}', 'unknown setting')
        rules[key](value, f'{path}.{key}')


def _num(low, high):
    return lambda v, p: _number(v, p, low, high)


def _mapping(rules):
    return lambda v, p: _object(v, p, rules)


def _choice(*choices):
    return lambda v, p: _enum(v, p, set(choices))


def _heading_styles(value, path):
    _object(value, path, {str(i): _mapping({'size_pt': _num(6, 72),
        'color': _color, 'space_before_pt': _num(0, 144),
        'space_after_pt': _num(0, 144)}) for i in range(1, 7)})


_PROFILE_RULES = {
    'renderer_style': _choice('standard', 'tender'),
    'page': _mapping({'width_cm': _num(10, 55.8), 'height_cm': _num(10, 55.8),
        'orientation': _choice('portrait', 'landscape'),
        'margins_cm': _mapping({k: _num(0.1, 20) for k in ('left','right','top','bottom')})}),
    'fonts': _mapping({'persian': lambda v,p: _text(v,p,False),
        'latin': lambda v,p: _text(v,p,False), 'code': lambda v,p: _text(v,p,False),
        'body_size_pt': _num(6,72), 'table_size_pt': _num(6,72), 'font_file': _path}),
    'theme': _mapping({k: _color for k in ('navy','table_header_fill','table_alt_fill','code_fill','border_color')}),
    'branding': _mapping({'project_title': _text, 'employer_logo': _path, 'contractor_logo': _path}),
    'header': _mapping({'enabled': _bool, 'short_title': _text}),
    **{k: _mapping({'enabled': _bool}) for k in ('footer','cover','toc')},
    **{k: _bool for k in ('appendix_separator_pages','page_borders','tender_grayscale')},
    'metadata': _mapping({'subject': _text, 'author': _text}),
    'heading_styles': _heading_styles,
    'toc_level_start_indent_cm': _mapping({str(i): _num(0, 15) for i in (1,2,3)}),
}


def validate_config(raw):
    """Validate overrides before merging; typos are errors, never ignored."""
    _object(raw, 'config', {'config_version': lambda v,p: _fail(p,'only integer 1 supported') if type(v) is not int or v != 1 else None,
        'default_profile': lambda v,p: _enum(v,p,PROFILES | {'standard'}),
        'profiles': _mapping({name: _mapping(_PROFILE_RULES) for name in PROFILES})})


def validate_effective_profile(settings):
    _object(settings, 'profile', _PROFILE_RULES)
    page = settings['page']; margins = page['margins_cm']
    w, h = sorted((page['width_cm'], page['height_cm']))
    if page['orientation'] == 'landscape':
        w, h = h, w
    if w-margins['left']-margins['right'] < 3:
        _fail('page.margins_cm', 'horizontal usable width must be at least 3 cm')
    if h-margins['top']-margins['bottom'] < 3:
        _fail('page.margins_cm', 'vertical usable height must be at least 3 cm')


def split_front_matter(source):
    """Optional first-line --- flat YAML subset; plain legacy Markdown unchanged.

    No YAML objects, sequences, tags, aliases, multiline scalars, or evaluation.
    Plain scalars are text, double-quoted values use JSON escapes, single-quoted
    values use YAML doubled apostrophes. Comments are standalone lines only.
    """
    lines = source.splitlines(keepends=True)
    if not lines or lines[0].strip() != '---':
        return {}, source
    meaningful = next((line for line in lines[1:] if line.strip()), '')
    if not re.match(r'^[A-Za-z_][A-Za-z0-9_-]*\s*:', meaningful):
        return {}, source
    closing = next((i for i,line in enumerate(lines[1:],1) if line.strip() == '---'), None)
    if closing is None or closing > 64 or sum(map(len,lines[:closing])) > 16384:
        _fail('front matter', 'missing closing --- or metadata exceeds size limit')
    result = {}
    for i, line in enumerate(lines[1:closing],2):
        if not line.strip() or line.lstrip().startswith('#'):
            continue
        m = re.fullmatch(r'([A-Za-z_][A-Za-z0-9_-]*):[ \t]*(.*?)\s*',line.rstrip('\r\n'))
        path = f'front matter line {i}'
        if not m:
            _fail(path, 'expected a flat key: scalar pair')
        key, value = m.groups()
        if key not in METADATA_KEYS or key in result:
            _fail(path, f'unknown or duplicate key {key!r}')
        if value.startswith('"'):
            try:
                value = json.loads(value)
            except (ValueError, TypeError) as exc:
                raise ValueError(f'{path}: invalid quoted value') from exc
        elif value.startswith("'"):
            if not re.fullmatch(r"'(?:[^']|'')*'",value):
                _fail(path, 'invalid single-quoted value')
            value = value[1:-1].replace("''", "'")
        elif re.search(r'^(?:[\[\]{}&*!>|]|-\s|\?\s)|\s#|:\s',value):
            _fail(path, 'unsupported YAML syntax; quote a plain scalar')
        _text(value, path, False)
        if value != value.strip() or len(value) > 500 or '$' in value or any(c in value for c in ('\u202a','\u202b','\u202d','\u202e','\u202c')):
            _fail(path, 'use a single-line literal value without math delimiters or bidi controls')
        result[key] = value
    if 'document_type' in result:
        _enum(result['document_type'],'front matter.document_type',DOCUMENT_TYPES)
    if 'language' in result and not re.fullmatch(r'(?:fa|en)(?:-[A-Z]{2})?', result['language']):
        _fail('front matter.language','use fa, fa-IR, en or en-US/GB etc.')
    # Keep original source line offsets for the body, even though metadata is not rendered.
    return result, '\n'*(closing+1)+''.join(lines[closing+1:])
