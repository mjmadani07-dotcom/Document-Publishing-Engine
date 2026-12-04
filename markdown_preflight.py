"""Pure Markdown source checks and math delimiter protection.

Extracted from converter.py without changes to the parsing contract.
No Word dependencies, global document settings, or I/O beyond explicit file reads.
"""
from __future__ import annotations
import re
import hashlib
from pathlib import Path
from typing import Any


def _is_xml10_legal_character(ch: str) -> bool:
    """بررسی مجاز بودن یک نویسه طبق XML 1.0 (نسخه پنجم)."""
    cp = ord(ch)
    return (
        cp in (0x09, 0x0A, 0x0D)
        or 0x20 <= cp <= 0xD7FF
        or 0xE000 <= cp <= 0xFFFD
        or 0x10000 <= cp <= 0x10FFFF
    )


class MarkdownPreflightError(ValueError):
    """خطاهای منبع Markdown که باید پیش از تولید DOCX برطرف شوند."""

    def __init__(self, issues: list[dict[str, Any]]):
        self.issues = issues
        super().__init__(format_preflight_issues(issues))


# این توالی‌ها فقط درون محدوده فرمول LaTeX قابل بازیابی تلقی می‌شوند.
# مقدار replacement جایگزین خود نویسه کنترل است و ادامه واژه را دست نمی‌زند.
_LATEX_CONTROL_REPAIRS = (
    ("\r", "ightarrow", r"\r", r"\rightarrow", r"U+000D در \rightarrow"),
    ("\r", "ight", r"\r", r"\right", r"U+000D در \right"),
    ("\x0c", "rac", r"\f", r"\frac", r"U+000C در \frac"),
    ("\x08", "ar", r"\b", r"\bar", r"U+0008 در \bar"),
    ("\t", "imes", r"\t", r"\times", r"TAB در \times"),
    ("\t", "ext{", r"\t", r"\text{", r"TAB در \text{"),
)


def _is_escaped_at(text: str, position: int) -> bool:
    """آیا نویسه در position با تعداد فردی از backslashها escape شده است؟"""
    count = 0
    index = position - 1
    while index >= 0 and text[index] == "\\":
        count += 1
        index -= 1
    return count % 2 == 1


def _build_markdown_code_mask(text: str) -> bytearray:
    """محدوده fenced/inline code را برای جلوگیری از تشخیص کاذب فرمول علامت می‌زند."""
    mask = bytearray(len(text))
    offset = 0
    in_fence = False
    fence_char = ""
    fence_length = 0

    # split فقط روی LF انجام می‌شود تا CRهای مشکوک داخل متن از بین نروند.
    lines = text.split("\n")
    for line_index, line in enumerate(lines):
        line_length = len(line) + (1 if line_index < len(lines) - 1 else 0)
        fence_match = re.match(r"^ {0,3}(`{3,}|~{3,})(.*)$", line)

        if not in_fence and fence_match:
            in_fence = True
            fence_char = fence_match.group(1)[0]
            fence_length = len(fence_match.group(1))
            mask[offset:offset + line_length] = b"\x01" * line_length
        elif in_fence:
            mask[offset:offset + line_length] = b"\x01" * line_length
            close_match = re.match(r"^ {0,3}(`+|~+)\s*$", line)
            if (
                close_match
                and close_match.group(1)[0] == fence_char
                and len(close_match.group(1)) >= fence_length
            ):
                in_fence = False
                fence_char = ""
                fence_length = 0
        elif re.match(r"^(?: {4,}|\t)", line):
            # بلوک‌های کد با تورفتگی چهار فاصله یا Tab در CommonMark.
            mask[offset:offset + line_length] = b"\x01" * line_length

        offset += line_length

    # CommonMark اجازه می‌دهد code span با backtick از انتهای یک خط به خط بعد برسد.
    # run هم‌اندازهٔ بعدی را پیدا می‌کنیم و کل span را از تشخیص Math خارج می‌کنیم.
    i = 0
    while i < len(text):
        if mask[i] or text[i] != "`":
            i += 1
            continue

        run_end = i
        while run_end < len(text) and text[run_end] == "`":
            run_end += 1
        run_length = run_end - i

        search = run_end
        closing_start = None
        while search < len(text):
            if mask[search]:
                # code span نمی‌تواند از مرز یک block-code عبور کند.
                break
            if text[search] != "`":
                search += 1
                continue
            candidate_end = search
            while candidate_end < len(text) and text[candidate_end] == "`":
                candidate_end += 1
            if candidate_end - search == run_length:
                closing_start = search
                break
            search = candidate_end

        if closing_start is not None:
            mask[i:closing_start + run_length] = b"\x01" * (closing_start + run_length - i)
            i = closing_start + run_length
        else:
            i = run_end

    return mask


def _find_latex_math_spans(text: str) -> list[tuple[int, int, str]]:
    """محدوده‌های تقریبی فرمول‌های $...$ و $$...$$ را خارج از کد پیدا می‌کند."""
    code_mask = _build_markdown_code_mask(text)
    delimiters: list[tuple[int, str]] = []
    i = 0
    while i < len(text):
        if code_mask[i] or text[i] != "$" or _is_escaped_at(text, i):
            i += 1
            continue

        if i > 0 and text[i - 1] == "$":
            i += 1
            continue
        if i + 1 < len(text) and text[i + 1] == "$":
            if i + 2 < len(text) and text[i + 2] == "$":
                i += 1
                continue
            delimiters.append((i, "$$"))
            i += 2
        else:
            delimiters.append((i, "$"))
            i += 1

    spans: list[tuple[int, int, str]] = []
    active: tuple[int, str] | None = None
    for position, delimiter in delimiters:
        if active is None:
            active = (position, delimiter)
        elif delimiter == active[1]:
            spans.append((active[0], position + len(delimiter), delimiter))
            active = None

    return spans


def _strict_math_source_spans(text: str) -> list[tuple[int, int, str]]:
    """Check the documented dollar-delimiter contract independently of rendering.

    Single-dollar math must stay on one line. Display math begins on its own
    line. Unescaped literal currency must be written as USD or escaped. Code
    blocks/spans are excluded by the existing source mask.
    """
    mask = _build_markdown_code_mask(text)
    spans = []
    start = None
    delimiter = None
    i = 0

    def fail(offset, reason):
        line, column = _offset_location(text, offset)
        raise ValueError(f"Math source line {line}, column {column}: {reason}")

    while i < len(text):
        if start is not None and delimiter == "$" and text[i] == "\n":
            fail(start, "unclosed inline math; use USD or escaped dollar for currency")
        if mask[i]:
            if start is not None:
                fail(start, "math crosses a code boundary")
            i += 1
            continue
        if text[i] != "$" or _is_escaped_at(text, i):
            i += 1
            continue
        end = i + 1
        while end < len(text) and text[end] == "$":
            end += 1
        token = text[i:end]
        if len(token) > 2:
            fail(i, "invalid dollar delimiter")
        if start is None:
            if token == "$$" and text[text.rfind("\n", 0, i)+1:i].strip():
                fail(i, "display math must start on its own line")
            start, delimiter = i, token
        else:
            if token != delimiter:
                fail(i, "mismatched math delimiter")
            if not text[start+len(delimiter):i].strip():
                fail(start, "empty math expression")
            spans.append((start, end, delimiter))
            start = delimiter = None
        i = end
    if start is not None:
        fail(start, "unclosed math delimiter; use USD or escaped dollar for currency")
    return spans


def _protect_math_table_pipes(md, source: str) -> str:
    """Hide pipes within math until after Markdown block/table splitting.

    Preserve exact LaTeX, including escaped double bars. Restore token content
    before inline parsing. The marker must not occur in the input.
    """
    marker = "DPEMATHTABLEPIPE" + hashlib.sha256(source.encode("utf-8")).hexdigest()[:16] + "X"
    while marker in source:
        marker += "X"
    spans = _find_latex_math_spans(source)
    pieces = []
    cursor = 0
    for start, end, delimiter in spans:
        if delimiter != "$" or "\n" in source[start:end] or "|" not in source[start:end]:
            continue
        pieces.extend((source[cursor:start], source[start:end].replace("|", marker)))
        cursor = end
    if not pieces:
        return source
    pieces.append(source[cursor:])

    def restore(state):
        for token in state.tokens:
            if token.content:
                token.content = token.content.replace(marker, "|")

    md.core.ruler.before("inline", "restore_math_table_pipes", restore)
    return "".join(pieces)


def _offset_location(text: str, offset: int) -> tuple[int, int]:
    """شماره خط/ستون بر پایه LF؛ CR خراب‌شده به‌عنوان newline شمرده نمی‌شود."""
    line = text.count("\n", 0, offset) + 1
    last_newline = text.rfind("\n", 0, offset)
    column = offset - last_newline
    return line, column


def inspect_markdown_source(markdown_text: str) -> list[dict[str, Any]]:
    """کنترل‌کاراکترهای خطرناک، backslashهای خراب‌شده و دلار escapeشده در Math را می‌یابد."""
    spans = _find_latex_math_spans(markdown_text)

    span_index = 0
    issues: list[dict[str, Any]] = []
    for offset, char in enumerate(markdown_text):
        while span_index < len(spans) and offset >= spans[span_index][1]:
            span_index += 1
        in_math = span_index < len(spans) and spans[span_index][0] <= offset < spans[span_index][1]
        cp = ord(char)
        candidate = None
        if in_math:
            # ترتیب الگوها باعث می‌شود توالی بلندتر پیش از کوتاه‌تر بررسی شود.
            for control, suffix, replacement, display, label in _LATEX_CONTROL_REPAIRS:
                if char == control and markdown_text.startswith(suffix, offset + 1):
                    candidate = {
                        "replacement": replacement,
                        "label": label,
                        "display": display,
                        "suffix": suffix,
                    }
                    break

        illegal_xml = not _is_xml10_legal_character(char)
        if candidate or illegal_xml:
            line, column = _offset_location(markdown_text, offset)
            start = max(0, offset - 24)
            end = min(len(markdown_text), offset + 36)
            snippet = markdown_text[start:end].replace("\n", " ").replace("\r", "<CR>").replace("\t", "<TAB>")
            issues.append({
                "kind": "corrupted_latex_escape" if candidate else "invalid_xml_control",
                "offset": offset,
                "line": line,
                "column": column,
                "codepoint": f"U+{cp:04X}",
                "label": candidate["label"] if candidate else "نویسه کنترل غیرمجاز در XML",
                "suggestion": candidate["display"] if candidate else "حذف یا جایگزینی دستی نویسه کنترل پس از بررسی منبع",
                "replacement": candidate["replacement"] if candidate else None,
                "suffix": candidate["suffix"] if candidate else None,
                "snippet": snippet,
                "repairable": bool(candidate),
            })

    # ارجاع‌های عددی HTML که به نویسه‌های ممنوع XML اشاره می‌کنند نیز
    # پیش از MarkdownIt تشخیص داده می‌شوند تا sanitizer آن‌ها را پنهانی حذف نکند.
    numeric_entity_pattern = re.compile(r"&#(?:x([0-9A-Fa-f]+)|([0-9]+));", re.IGNORECASE)
    for match in numeric_entity_pattern.finditer(markdown_text):
        try:
            cp = int(match.group(1), 16) if match.group(1) else int(match.group(2), 10)
            if 0 <= cp <= 0x10FFFF and _is_xml10_legal_character(chr(cp)):
                continue
        except (ValueError, OverflowError):
            cp = -1
        line, column = _offset_location(markdown_text, match.start())
        issues.append({
            "kind": "invalid_xml_numeric_entity",
            "offset": match.start(),
            "line": line,
            "column": column,
            "codepoint": f"U+{cp:04X}" if cp >= 0 else "invalid numeric entity",
            "label": "ارجاع عددی HTML به نویسه غیرمجاز XML",
            "suggestion": "ارجاع عددی را با یک نویسه معتبر یا متن جایگزین کنید.",
            "replacement": None,
            "suffix": None,
            "snippet": markdown_text[max(0, match.start() - 24):min(len(markdown_text), match.end() + 24)].replace("\n", " "),
            "repairable": False,
        })

    # MarkdownIt backslash escapeهای قبل از $ را حذف می‌کند؛ این وضعیت می‌تواند
    # مرزبندی فرمول Inline را به‌هم بزند. آن را پیش از تبدیل به‌صورت خطا گزارش می‌کنیم.
    for start, end, delimiter in spans:
        if delimiter != "$":
            continue
        for pos in range(start + 1, end - 1):
            if markdown_text[pos] == "$" and _is_escaped_at(markdown_text, pos):
                line, column = _offset_location(markdown_text, pos)
                issues.append({
                    "kind": "escaped_dollar_in_math",
                    "offset": pos,
                    "line": line,
                    "column": column,
                    "codepoint": "U+0024",
                    "label": "علامت دلار escape‌شده در فرمول Inline",
                    "suggestion": r"به‌جای \$ از \mathrm{USD} یا متن واحد پولی استفاده کنید",
                    "replacement": None,
                    "suffix": None,
                    "snippet": markdown_text[max(0, pos - 24):min(len(markdown_text), pos + 36)].replace("\n", " "),
                    "repairable": False,
                })

    issues.sort(key=lambda item: (item["offset"], item["kind"]))
    return issues


def format_preflight_issues(issues: list[dict[str, Any]], limit: int = 40) -> str:
    """گزارش قابل‌فهم و دارای شماره خط/ستون برای خطاهای پیش‌پرواز."""
    if not issues:
        return "اعتبارسنجی پیش‌پرواز موفق بود."
    lines = [
        f"اعتبارسنجی پیش‌پرواز ناموفق بود: {len(issues)} مورد مشکل در فایل Markdown پیدا شد.",
        "برای جلوگیری از تولید DOCX ناقص، تبدیل متوقف شد.",
    ]
    for index, issue in enumerate(issues[:limit], start=1):
        lines.append(
            f"  [{index}] خط {issue['line']}، ستون {issue['column']}، {issue['codepoint']}: "
            f"{issue['label']}"
        )
        lines.append(f"      پیشنهاد: {issue['suggestion']}")
        lines.append(f"      متن اطراف: {issue['snippet']!r}")
    if len(issues) > limit:
        lines.append(f"  ... و {len(issues) - limit} مورد دیگر.")
    if any(issue["repairable"] for issue in issues):
        lines.append(
            "الگوهای کاملاً قابل‌تشخیص را می‌توان با گزینهٔ "
            "--repair-corrupted-latex-escapes فقط در حافظه بازیابی کرد؛ فایل منبع تغییر نمی‌کند."
        )
    if any(issue["kind"] == "escaped_dollar_in_math" for issue in issues):
        lines.append(
            "علامت دلار escape‌شده باید در فایل منبع به‌صورت دستی به واحدی مانند USD تبدیل شود؛ "
            "این مورد به‌صورت حدسی اصلاح نمی‌شود."
        )
    return "\n".join(lines)


def read_markdown_with_preflight(
    input_path: Path,
    *,
    repair_corrupted_latex_escapes: bool = False,
) -> tuple[str, int]:
    """خواندن UTF-8 با حفظ کنترل‌ها، پیش‌اعتبارسنجی و در صورت درخواست تعمیر محدود."""
    try:
        raw = input_path.read_bytes().decode("utf-8-sig")
    except UnicodeDecodeError as exc:
        raise MarkdownPreflightError([{
            "kind": "encoding_error",
            "offset": 0,
            "line": 1,
            "column": 1,
            "codepoint": "UTF-8",
            "label": f"فایل UTF-8 معتبر نیست: {exc}",
            "suggestion": "کدگذاری فایل را به UTF-8 تبدیل کنید.",
            "snippet": "",
            "repairable": False,
        }]) from exc

    # CRLF را به LF استاندارد می‌کنیم؛ CRهای منفرد داخل متن دست‌نخورده می‌مانند
    # تا خرابی احتمالی \right / \rightarrow قابل تشخیص باشد.
    raw = raw.replace("\r\n", "\n")
    if "\n" not in raw and "\r" in raw:
        # پشتیبانی از فایل‌های قدیمی با پایان‌خط صرفاً CR (Mac کلاسیک).
        raw = raw.replace("\r", "\n")

    initial_issues = inspect_markdown_source(raw)
    repairs = 0

    if repair_corrupted_latex_escapes:
        repairable = [issue for issue in initial_issues if issue["repairable"]]
        # از انتهای متن به ابتدا جایگزین می‌کنیم تا offsetهای قبلی ثابت بمانند.
        for issue in sorted(repairable, key=lambda item: item["offset"], reverse=True):
            offset = issue["offset"]
            replacement = issue["replacement"]
            raw = raw[:offset] + replacement + raw[offset + 1:]
            # ادامه واژه عمداً بدون تغییر حفظ می‌شود (مثلاً rac پس از backslash+f).
            repairs += 1

        remaining_issues = inspect_markdown_source(raw)
        if remaining_issues:
            raise MarkdownPreflightError(remaining_issues)
    elif initial_issues:
        raise MarkdownPreflightError(initial_issues)

    return raw, repairs
