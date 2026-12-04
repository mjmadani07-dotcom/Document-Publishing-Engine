# -*- coding: utf-8 -*-
"""نسخه ۱۲.۲.۳: مبدل عمومی Markdown به Word با پروفایل‌ها، تنظیمات مستقل سند و اجرای مستقیم در Spyder.

پایه فنی: نسخه ۱۲.۰.۱؛ قابلیت‌های پردازش متن، RTL/BiDi، فرمول، جدول، نمودار و
بازپردازش Word حفظ شده‌اند. تنظیمات ظاهری و سربرگ/جلد از موتور تبدیل جدا شده‌اند.
اجرای مستقیم در Spyder با تعیین مسیر ورودی در تنظیمات ابتدای فایل نیز پشتیبانی می‌شود.
"""

from __future__ import annotations

import argparse
import copy
import hashlib
import json
import os
import shutil
import subprocess
import zipfile
import re
import shlex
import sys
import tempfile
import time
import warnings
import unicodedata
from pathlib import Path
from io import BytesIO
from typing import Any
from dataclasses import dataclass, field

from docx import Document
from docx.enum.section import WD_SECTION, WD_ORIENT
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT, WD_ROW_HEIGHT_RULE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.shared import Cm, Inches, Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from markdown_it import MarkdownIt
from PIL import Image, ImageDraw
from lxml import etree
import copy as pycopy
from document_settings import (unique_json_pairs, validate_config, validate_effective_profile, split_front_matter)


# =============================================================================
# 1. مسیرها و تنظیمات اصلی
# =============================================================================

if getattr(sys, "frozen", False):
    BASE_DIR = Path(sys.executable).resolve().parent
else:
    BASE_DIR = (
        Path(__file__).resolve().parent.parent
        if Path(__file__).resolve().parent.name == "codes"
        else Path(__file__).resolve().parent
    )

DEFAULT_CONFIG_PATH = BASE_DIR / "document_config.json"
CURRENT_CONFIG_PATH: Path | None = None

# مسیرهای پیش‌فرض لوگو برای اجرای مستقیم در Spyder؛ فایل JSON در صورت داشتن
# مسیر غیرخالی اولویت دارد. برای حذف پیش‌فرض یک لوگو، مقدار آن را None کنید.
DEFAULT_LOGO_EMPLOYER: Path | None = None
DEFAULT_LOGO_CONTRACTOR: Path | None = None
LOGO_Employer: Path | None = DEFAULT_LOGO_EMPLOYER
LOGO_Contractor: Path | None = DEFAULT_LOGO_CONTRACTOR
FONT_FILE: Path | None = None

# -----------------------------------------------------------------------------
# تنظیمات اجرای مستقیم در Spyder (بدون نیاز به Bash یا آرگومان خط فرمان)
# -----------------------------------------------------------------------------
# مسیر فایل Markdown ورودی را اینجا قرار بده؛ نمونه:
# SPYDER_INPUT_MD_PATH = r"D:\Documents\My_Report.md"
# اگر خالی بماند و SPYDER_USE_FILE_DIALOG=True باشد، پنجره انتخاب فایل باز می‌شود.
SPYDER_INPUT_MD_PATH = r""

# مسیر خروجی اختیاری؛ در حالت None فایل DOCX کنار فایل MD و با همان نام ساخته می‌شود.
SPYDER_OUTPUT_DOCX_PATH: str | None = None

# پروفایل سند: general / technical / formal / academic / tender
SPYDER_PROFILE = "tender"
# fast / balanced / publication (independent of document profile)
SPYDER_PROCESSING_MODE = "balanced"
SPYDER_WORD_TIMEOUT_SECONDS = None  # defaults: 180 / 900 seconds
SPYDER_STRICT_CONTENT = False  # True: block recognized production-content leakage
PANDOC_TIMEOUT_SECONDS = 30
ENABLE_PERSISTENT_MATH_CACHE = True
MATH_CACHE_DIR = Path(os.environ.get("LOCALAPPDATA") or Path.home() / ".cache") / "MarkdownToWord" / "omml-v1"

def _progress(message):
    print(message, flush=True)


# مسیر فایل JSON تنظیمات؛ در حالت None، document_config.json کنار اسکریپت خوانده می‌شود.
SPYDER_CONFIG_PATH: str | None = None

# اگر مسیر ورودی بالا خالی باشد، پنجره انتخاب فایل باز شود.
SPYDER_USE_FILE_DIALOG = True

# مسیر ورودی نهایی که در زمان اجرا استفاده می‌شود.
MD_FILE: Path | None = None
HEADER_PROJECT_TITLE = ""

FONT_NAME = "B Nazanin"
LATIN_FONT_NAME = "Times New Roman"
CODE_FONT = "Consolas"

BODY_FONT_SIZE = 11.0
TABLE_FONT_SIZE = 9.0

TOC_LEVEL_START_INDENT_CM = {1: 0.00, 2: 0.45, 3: 0.90}
CHECKBOX_THIN_SPACING = "\u2009"

PAGE_WIDTH_CM = 21.0
PAGE_HEIGHT_CM = 29.7
PAGE_MARGIN_LEFT = 2.0
PAGE_MARGIN_RIGHT = 2.0
PAGE_MARGIN_TOP = 2.2
PAGE_MARGIN_BOTTOM = 2.0
PAGE_ORIENTATION = "portrait"

ACTIVE_DOCUMENT_PROFILE = "standard"  # مسیر رندر داخلی: standard یا tender
ACTIVE_PROFILE_NAME = "general"       # نام پروفایل عمومی انتخاب‌شده
CURRENT_DOCUMENT_METADATA: dict[str, str] = {}
DOCUMENT_SETTINGS: dict[str, Any] = {}

HEADER_ENABLED = False
FOOTER_ENABLED = False
COVER_ENABLED = False
TOC_ENABLED = False
APPENDIX_SEPARATOR_PAGES = False
PAGE_BORDERS_ENABLED = False
TENDER_GRAYSCALE_ENABLED = False
DOCUMENT_SUBJECT = ""
DOCUMENT_AUTHOR = ""
HEADING_STYLE_SPECS: dict[int, tuple[float, str, float, float]] = {}

STANDARD_THEME = {
    "navy": "1F3864",
    "table_header_fill": "D9E2F3",
    "table_alt_fill": "F5F7FA",
    "code_fill": "F3F5F7",
    "border_color": "808080",
}
TENDER_THEME = {
    "navy": "111111",
    "table_header_fill": "EAEAEA",
    "table_alt_fill": "F7F7F7",
    "code_fill": "F7F7F7",
    "border_color": "000000",
}

NAVY = STANDARD_THEME["navy"]
TABLE_HEADER_FILL = STANDARD_THEME["table_header_fill"]
TABLE_ALT_FILL = STANDARD_THEME["table_alt_fill"]
CODE_FILL = STANDARD_THEME["code_fill"]
BORDER_COLOR = STANDARD_THEME["border_color"]


def _deep_merge(base: dict[str, Any], override: dict[str, Any]) -> dict[str, Any]:
    """ادغام بازگشتی دیکشنری تنظیمات؛ مقادیر ورودی اولویت دارند."""
    result = copy.deepcopy(base)
    for key, value in (override or {}).items():
        if isinstance(value, dict) and isinstance(result.get(key), dict):
            result[key] = _deep_merge(result[key], value)
        else:
            result[key] = copy.deepcopy(value)
    return result


def _resolve_config_path(value: str | Path | None, config_dir: Path) -> Path | None:
    if not value:
        return None
    path = Path(value).expanduser()
    if not path.is_absolute():
        path = config_dir / path
    return path.resolve()


# Built-in defaults mirror the shipped JSON. Keep them synchronized using the parity test.
BUILTIN_PROFILE_SETTINGS = json.loads(r'''
{
  "general": {
    "renderer_style": "standard",
    "page": {
      "width_cm": 21.0,
      "height_cm": 29.7,
      "orientation": "portrait",
      "margins_cm": {
        "left": 2.2,
        "right": 2.2,
        "top": 2.2,
        "bottom": 2.0
      }
    },
    "fonts": {
      "persian": "B Nazanin",
      "latin": "Times New Roman",
      "code": "Consolas",
      "body_size_pt": 11.0,
      "table_size_pt": 9.0,
      "font_file": null
    },
    "theme": {
      "navy": "1F3864",
      "table_header_fill": "D9E2F3",
      "table_alt_fill": "F5F7FA",
      "code_fill": "F3F5F7",
      "border_color": "808080"
    },
    "branding": {
      "project_title": "",
      "employer_logo": null,
      "contractor_logo": null
    },
    "header": {
      "enabled": false
    },
    "footer": {
      "enabled": false
    },
    "cover": {
      "enabled": false
    },
    "toc": {
      "enabled": false
    },
    "appendix_separator_pages": false,
    "page_borders": false,
    "tender_grayscale": false,
    "metadata": {
      "subject": "",
      "author": ""
    },
    "toc_level_start_indent_cm": {
      "1": 0.0,
      "2": 0.45,
      "3": 0.9
    }
  },
  "technical": {
    "renderer_style": "standard",
    "page": {
      "width_cm": 21.0,
      "height_cm": 29.7,
      "orientation": "portrait",
      "margins_cm": {
        "left": 2.0,
        "right": 2.0,
        "top": 2.4,
        "bottom": 2.0
      }
    },
    "fonts": {
      "persian": "B Nazanin",
      "latin": "Times New Roman",
      "code": "Consolas",
      "body_size_pt": 10.5,
      "table_size_pt": 8.5,
      "font_file": null
    },
    "theme": {
      "navy": "1F3864",
      "table_header_fill": "D9E2F3",
      "table_alt_fill": "F5F7FA",
      "code_fill": "F3F5F7",
      "border_color": "808080"
    },
    "branding": {
      "project_title": "",
      "employer_logo": null,
      "contractor_logo": null
    },
    "header": {
      "enabled": false
    },
    "footer": {
      "enabled": false
    },
    "cover": {
      "enabled": false
    },
    "toc": {
      "enabled": false
    },
    "appendix_separator_pages": false,
    "page_borders": false,
    "tender_grayscale": false,
    "metadata": {
      "subject": "سند فنی",
      "author": ""
    },
    "toc_level_start_indent_cm": {
      "1": 0.0,
      "2": 0.45,
      "3": 0.9
    }
  },
  "formal": {
    "renderer_style": "standard",
    "page": {
      "width_cm": 21.0,
      "height_cm": 29.7,
      "orientation": "portrait",
      "margins_cm": {
        "left": 2.0,
        "right": 2.0,
        "top": 2.8,
        "bottom": 2.2
      }
    },
    "fonts": {
      "persian": "B Nazanin",
      "latin": "Times New Roman",
      "code": "Consolas",
      "body_size_pt": 11.0,
      "table_size_pt": 9.0,
      "font_file": null
    },
    "theme": {
      "navy": "222222",
      "table_header_fill": "E7E7E7",
      "table_alt_fill": "F7F7F7",
      "code_fill": "F4F4F4",
      "border_color": "555555"
    },
    "branding": {
      "project_title": "",
      "employer_logo": null,
      "contractor_logo": null
    },
    "header": {
      "enabled": false
    },
    "footer": {
      "enabled": true
    },
    "cover": {
      "enabled": false
    },
    "toc": {
      "enabled": false
    },
    "appendix_separator_pages": false,
    "page_borders": false,
    "tender_grayscale": false,
    "metadata": {
      "subject": "سند رسمی",
      "author": ""
    },
    "toc_level_start_indent_cm": {
      "1": 0.0,
      "2": 0.45,
      "3": 0.9
    }
  },
  "academic": {
    "renderer_style": "standard",
    "page": {
      "width_cm": 21.0,
      "height_cm": 29.7,
      "orientation": "portrait",
      "margins_cm": {
        "left": 2.5,
        "right": 2.5,
        "top": 2.5,
        "bottom": 2.5
      }
    },
    "fonts": {
      "persian": "B Nazanin",
      "latin": "Times New Roman",
      "code": "Consolas",
      "body_size_pt": 12.0,
      "table_size_pt": 9.5,
      "font_file": null
    },
    "theme": {
      "navy": "1F3864",
      "table_header_fill": "EAF0F8",
      "table_alt_fill": "F7F9FC",
      "code_fill": "F3F5F7",
      "border_color": "808080"
    },
    "branding": {
      "project_title": "",
      "employer_logo": null,
      "contractor_logo": null
    },
    "header": {
      "enabled": false
    },
    "footer": {
      "enabled": true
    },
    "cover": {
      "enabled": false
    },
    "toc": {
      "enabled": false
    },
    "appendix_separator_pages": false,
    "page_borders": false,
    "tender_grayscale": false,
    "metadata": {
      "subject": "سند پژوهشی / دانشگاهی",
      "author": ""
    },
    "toc_level_start_indent_cm": {
      "1": 0.0,
      "2": 0.45,
      "3": 0.9
    }
  },
  "tender": {
    "renderer_style": "tender",
    "page": {
      "width_cm": 21.0,
      "height_cm": 29.7,
      "orientation": "portrait",
      "margins_cm": {
        "left": 1.55,
        "right": 1.55,
        "top": 3.8,
        "bottom": 1.9
      }
    },
    "fonts": {
      "persian": "B Nazanin",
      "latin": "Times New Roman",
      "code": "Times New Roman",
      "body_size_pt": 10.5,
      "table_size_pt": 8.5,
      "font_file": null
    },
    "theme": {
      "navy": "111111",
      "table_header_fill": "EAEAEA",
      "table_alt_fill": "F7F7F7",
      "code_fill": "F7F7F7",
      "border_color": "000000"
    },
    "branding": {
      "project_title": "",
      "employer_logo": null,
      "contractor_logo": null
    },
    "header": {
      "enabled": true
    },
    "footer": {
      "enabled": true
    },
    "cover": {
      "enabled": true
    },
    "toc": {
      "enabled": true
    },
    "appendix_separator_pages": true,
    "page_borders": true,
    "tender_grayscale": true,
    "metadata": {
      "subject": "سند رسمی / مناقصه",
      "author": ""
    },
    "toc_level_start_indent_cm": {
      "1": 0.0,
      "2": 0.45,
      "3": 0.9
    }
  }
}
''')


def set_document_profile(profile: str | None = None, config_path: str | Path | None = None) -> None:
    """بارگذاری پروفایل و پیکربندی سند بدون وابسته‌کردن موتور به یک پروژه خاص."""
    global ACTIVE_DOCUMENT_PROFILE, ACTIVE_PROFILE_NAME, CURRENT_CONFIG_PATH
    global PAGE_WIDTH_CM, PAGE_HEIGHT_CM, PAGE_MARGIN_LEFT, PAGE_MARGIN_RIGHT
    global PAGE_MARGIN_TOP, PAGE_MARGIN_BOTTOM, PAGE_ORIENTATION
    global FONT_NAME, LATIN_FONT_NAME, CODE_FONT, BODY_FONT_SIZE, TABLE_FONT_SIZE
    global HEADER_PROJECT_TITLE, LOGO_Employer, LOGO_Contractor, FONT_FILE
    global HEADER_ENABLED, FOOTER_ENABLED, COVER_ENABLED, TOC_ENABLED
    global APPENDIX_SEPARATOR_PAGES, PAGE_BORDERS_ENABLED, TENDER_GRAYSCALE_ENABLED
    global DOCUMENT_SUBJECT, DOCUMENT_AUTHOR, HEADING_STYLE_SPECS, TOC_LEVEL_START_INDENT_CM
    global NAVY, TABLE_HEADER_FILL, TABLE_ALT_FILL, CODE_FILL, BORDER_COLOR
    global DOCUMENT_SETTINGS

    config_file = Path(config_path).expanduser().resolve() if config_path else DEFAULT_CONFIG_PATH
    config_dir = config_file.parent if config_file.exists() else BASE_DIR
    raw_config: dict[str, Any] = {}
    if config_file.exists():
        try:
            raw_config = json.loads(config_file.read_text(encoding="utf-8"), object_pairs_hook=unique_json_pairs)
        except Exception as exc:
            raise ValueError(f"خواندن فایل پیکربندی ناموفق بود: {config_file} | {exc}") from exc
    elif config_path is not None:
        raise FileNotFoundError(f"فایل پیکربندی پیدا نشد: {config_file}")

    validate_config(raw_config)
    if not isinstance(raw_config, dict):
        raise ValueError("پیکربندی باید یک شیء JSON باشد.")
    if "config_version" in raw_config and (type(raw_config["config_version"]) is not int or raw_config["config_version"] != 1):
        raise ValueError("config_version پشتیبانی‌نشده؛ نسخه معتبر 1 است.")
    profiles = raw_config.get("profiles", {})
    if not isinstance(profiles, dict):
        raise ValueError("profiles باید یک شیء JSON باشد.")
    if "default_profile" in raw_config and not isinstance(raw_config["default_profile"], str):
        raise ValueError("default_profile باید رشته باشد.")
    if profile is not None and not isinstance(profile, str):
        raise ValueError("نام پروفایل باید رشته باشد.")
    selected = (profile or raw_config.get("default_profile") or "general").strip().lower()
    # نام standard برای سازگاری با نسخه‌های پیشین، معادل پروفایل general است.
    if selected == "standard":
        selected = "general"
    if selected not in {"general", "technical", "formal", "academic", "tender"}:
        raise ValueError(f"پروفایل ناشناخته است: {selected}")

    selected_settings = profiles.get(selected, {}) if isinstance(profiles, dict) else {}
    if not isinstance(selected_settings, dict):
        raise ValueError(f"تعریف پروفایل {selected!r} در فایل پیکربندی باید یک شیء JSON باشد.")

    # تنظیمات پایه برای زمانی که فایل JSON همراه اسکریپت در دسترس نباشد.
    defaults: dict[str, Any] = {
        "renderer_style": "standard",
        "page": {"width_cm": 21.0, "height_cm": 29.7, "orientation": "portrait",
                  "margins_cm": {"left": 2.0, "right": 2.0, "top": 2.2, "bottom": 2.0}},
        "fonts": {"persian": "B Nazanin", "latin": "Times New Roman", "code": "Consolas",
                  "body_size_pt": 11.0, "table_size_pt": 9.0, "font_file": None},
        "theme": {},
        "branding": {"project_title": "", "employer_logo": None, "contractor_logo": None},
        "header": {"enabled": bool(DEFAULT_LOGO_EMPLOYER or DEFAULT_LOGO_CONTRACTOR)},
        "footer": {"enabled": False},
        "cover": {"enabled": False}, "toc": {"enabled": False},
        "appendix_separator_pages": False, "page_borders": False,
        "tender_grayscale": False, "metadata": {"subject": "", "author": ""},
        "toc_level_start_indent_cm": {"1": 0.0, "2": 0.45, "3": 0.90},
        "heading_styles": {},
    }
    settings = _deep_merge(_deep_merge(defaults, BUILTIN_PROFILE_SETTINGS[selected]), selected_settings)
    validate_effective_profile(settings)

    renderer_style = str(settings.get("renderer_style", "standard")).lower()
    if renderer_style not in {"standard", "tender"}:
        raise ValueError("renderer_style فقط می‌تواند standard یا tender باشد.")
    ACTIVE_DOCUMENT_PROFILE = renderer_style
    ACTIVE_PROFILE_NAME = selected
    CURRENT_CONFIG_PATH = config_file if config_file.exists() else None
    DOCUMENT_SETTINGS = settings

    page = settings.get("page", {})
    PAGE_WIDTH_CM = float(page.get("width_cm", 21.0))
    PAGE_HEIGHT_CM = float(page.get("height_cm", 29.7))
    PAGE_ORIENTATION = str(page.get("orientation", "portrait")).lower()
    if PAGE_ORIENTATION not in {"portrait", "landscape"}:
        raise ValueError("page.orientation باید portrait یا landscape باشد.")
    margins = page.get("margins_cm", {})
    PAGE_MARGIN_LEFT = float(margins.get("left", 2.0))
    PAGE_MARGIN_RIGHT = float(margins.get("right", 2.0))
    PAGE_MARGIN_TOP = float(margins.get("top", 2.2))
    PAGE_MARGIN_BOTTOM = float(margins.get("bottom", 2.0))
    if min(PAGE_WIDTH_CM, PAGE_HEIGHT_CM, PAGE_MARGIN_LEFT, PAGE_MARGIN_RIGHT,
           PAGE_MARGIN_TOP, PAGE_MARGIN_BOTTOM) <= 0:
        raise ValueError("ابعاد صفحه و حاشیه‌ها باید مقادیر مثبت باشند.")
    effective_page_width = (
        max(PAGE_WIDTH_CM, PAGE_HEIGHT_CM)
        if PAGE_ORIENTATION == "landscape"
        else min(PAGE_WIDTH_CM, PAGE_HEIGHT_CM)
    )
    if PAGE_MARGIN_LEFT + PAGE_MARGIN_RIGHT >= effective_page_width:
        raise ValueError("مجموع حاشیه‌های افقی برای ابعاد صفحه انتخاب‌شده بیش از حد بزرگ است.")

    fonts = settings.get("fonts", {})
    FONT_NAME = str(fonts.get("persian", "B Nazanin"))
    LATIN_FONT_NAME = str(fonts.get("latin", "Times New Roman"))
    CODE_FONT = str(fonts.get("code", LATIN_FONT_NAME))
    BODY_FONT_SIZE = float(fonts.get("body_size_pt", 11.0))
    TABLE_FONT_SIZE = float(fonts.get("table_size_pt", 9.0))
    FONT_FILE = _resolve_config_path(fonts.get("font_file"), config_dir)

    branding = settings.get("branding", {})
    HEADER_PROJECT_TITLE = str(branding.get("project_title", ""))
    # پیش‌فرض‌های ثابت ابتدای فایل در بارگذاری‌های مکرر پروفایل از بین نمی‌روند.
    # مسیر نسبی JSON نسبت به فایل پیکربندی و مسیر نسبی پیش‌فرض نسبت به اسکریپت است.
    LOGO_Employer = (_resolve_config_path(branding.get("employer_logo"), config_dir)
                     or _resolve_config_path(DEFAULT_LOGO_EMPLOYER, BASE_DIR))
    LOGO_Contractor = (_resolve_config_path(branding.get("contractor_logo"), config_dir)
                       or _resolve_config_path(DEFAULT_LOGO_CONTRACTOR, BASE_DIR))

    HEADER_ENABLED = bool(settings.get("header", {}).get("enabled", False))
    FOOTER_ENABLED = bool(settings.get("footer", {}).get("enabled", False))
    COVER_ENABLED = bool(settings.get("cover", {}).get("enabled", False))
    TOC_ENABLED = bool(settings.get("toc", {}).get("enabled", False))
    APPENDIX_SEPARATOR_PAGES = bool(settings.get("appendix_separator_pages", False))
    PAGE_BORDERS_ENABLED = bool(settings.get("page_borders", False))
    TENDER_GRAYSCALE_ENABLED = bool(settings.get("tender_grayscale", False))
    DOCUMENT_SUBJECT = str(settings.get("metadata", {}).get("subject", ""))
    DOCUMENT_AUTHOR = str(settings.get("metadata", {}).get("author", ""))

    theme = _deep_merge(TENDER_THEME if renderer_style == "tender" else STANDARD_THEME,
                        settings.get("theme", {}))
    NAVY = str(theme.get("navy", "1F3864"))
    TABLE_HEADER_FILL = str(theme.get("table_header_fill", "D9E2F3"))
    TABLE_ALT_FILL = str(theme.get("table_alt_fill", "F5F7FA"))
    CODE_FILL = str(theme.get("code_fill", "F3F5F7"))
    BORDER_COLOR = str(theme.get("border_color", "808080"))

    default_heading_styles = (
        {1: (14, "404040", 12, 5), 2: (12, "404040", 9, 4),
         3: (11, "404040", 7, 3), 4: (10.5, "404040", 6, 3),
         5: (10, "404040", 5, 2), 6: (10, "404040", 4, 2)}
        if renderer_style == "tender" else
        {1: (16, NAVY, 14, 7), 2: (14, NAVY, 11, 6),
         3: (12, "365F91", 8, 5), 4: (11, "404040", 7, 4),
         5: (10.5, "404040", 6, 3), 6: (10, "595959", 5, 3)}
    )
    HEADING_STYLE_SPECS = default_heading_styles
    custom_heading_styles = settings.get("heading_styles", {})
    for raw_level, spec in custom_heading_styles.items():
        try:
            level = int(raw_level)
            if level not in range(1, 7):
                continue
            HEADING_STYLE_SPECS[level] = (
                float(spec.get("size_pt", HEADING_STYLE_SPECS[level][0])),
                str(spec.get("color", HEADING_STYLE_SPECS[level][1])),
                float(spec.get("space_before_pt", HEADING_STYLE_SPECS[level][2])),
                float(spec.get("space_after_pt", HEADING_STYLE_SPECS[level][3])),
            )
        except (TypeError, ValueError, KeyError, AttributeError):
            raise ValueError(f"تنظیم Heading {raw_level!r} معتبر نیست.")

    toc_indents = settings.get("toc_level_start_indent_cm", {})
    TOC_LEVEL_START_INDENT_CM = {
        level: float(toc_indents.get(str(level), default))
        for level, default in ((1, 0.0), (2, 0.45), (3, 0.90))
    }

PERSIAN_DIGITS = str.maketrans(
    "۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩",
    "01234567890123456789"
)

# تعداد نویسه‌های ناسازگار با XML که هنگام ورود متن اصلاح شده‌اند.
XML_INVALID_CHARACTERS_REPLACED = 0


def _is_xml10_legal_character(ch: str) -> bool:
    """بررسی مجاز بودن یک نویسه طبق XML 1.0 (نسخه پنجم)."""
    cp = ord(ch)
    return (
        cp in (0x09, 0x0A, 0x0D)
        or 0x20 <= cp <= 0xD7FF
        or 0xE000 <= cp <= 0xFFFD
        or 0x10000 <= cp <= 0x10FFFF
    )


def sanitize_xml_compatible_text(value: Any, replacement: str = " ") -> str:
    """جایگزینی کنترل‌کاراکترهایی که lxml و فایل DOCX در XML نمی‌پذیرند.

    Tab، CR و LF حفظ می‌شوند. نویسه نامعتبر با فاصله جایگزین می‌شود تا
    واژه‌های مجاور بر اثر حذف یک نویسه پنهان به هم نچسبند.
    """
    global XML_INVALID_CHARACTERS_REPLACED
    if value is None:
        return ""
    text = str(value)
    result = []
    replaced = 0
    for ch in text:
        if _is_xml10_legal_character(ch):
            result.append(ch)
        else:
            result.append(replacement)
            replaced += 1
    XML_INVALID_CHARACTERS_REPLACED += replaced
    return "".join(result)


# =============================================================================
# 1.1. اعتبارسنجی پیش‌پرواز فایل Markdown (Preflight)
# =============================================================================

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


_MATH_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"


def _math_tree_signature(element):
    """Compare math structure, attributes and text; ignore font/run styling."""
    name = etree.QName(element)
    if name.namespace != _MATH_NS or name.localname in {"rPr", "ctrlPr"}:
        return None
    attributes = tuple(sorted((etree.QName(k).localname, v) for k, v in element.attrib.items()
                              if etree.QName(k).namespace == _MATH_NS))
    children = tuple(v for child in element if (v := _math_tree_signature(child)) is not None)
    return name.localname, attributes, element.text if name.localname == "t" else None, children


def _verify_math_integrity(root, source: str, spans, work_dir: Path) -> int:
    """Fail closed on lost, added, reordered or structurally changed equations."""
    actual = list(root.iter(f"{{{_MATH_NS}}}oMath"))
    if len(actual) != len(spans):
        raise RuntimeError(f"Math integrity: source={len(spans)}, output={len(actual)}; publication blocked")
    for index, ((start, end, delimiter), node) in enumerate(zip(spans, actual), 1):
        line, column = _offset_location(source, start)
        latex = source[start+len(delimiter):end-len(delimiter)]
        try:
            expected = _extract_omml_from_pandoc(latex, work_dir, use_persistent_cache=False)
        except Exception as exc:
            raise RuntimeError(f"Math integrity: equation {index}, line {line}, column {column}: {exc}") from exc
        if _math_tree_signature(expected) != _math_tree_signature(node):
            raise RuntimeError(f"Math integrity: equation {index}, line {line}, column {column}: OMML differs from source; publication blocked")
    return len(actual)


def _docx_math_signatures(path: Path):
    with zipfile.ZipFile(path, "r") as archive:
        root = etree.fromstring(archive.read("word/document.xml"),
                                parser=etree.XMLParser(resolve_entities=False, no_network=True))
    return tuple(_math_tree_signature(node) for node in root.iter(f"{{{_MATH_NS}}}oMath"))


def _verify_saved_math(path: Path, expected, stage: str) -> None:
    if _docx_math_signatures(path) != expected:
        raise RuntimeError(f"Math integrity ({stage}): serialized OMML differs; publication blocked")
    _progress(f"Math integrity ({stage}): PASS ({len(expected)} equations)")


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


def _replace_invalid_numeric_xml_entities(text: str) -> str:
    """اصلاح ارجاع‌های عددی HTML به کدپوینت‌های ممنوع XML پیش از parse."""
    pattern = re.compile(r"&#(?:x([0-9A-Fa-f]+)|([0-9]+));", re.IGNORECASE)

    def replace(match: re.Match[str]) -> str:
        global XML_INVALID_CHARACTERS_REPLACED
        try:
            cp = int(match.group(1), 16) if match.group(1) else int(match.group(2), 10)
            if not 0 <= cp <= 0x10FFFF or not _is_xml10_legal_character(chr(cp)):
                XML_INVALID_CHARACTERS_REPLACED += 1
                return " "
            return match.group(0)
        except (TypeError, ValueError, OverflowError):
            XML_INVALID_CHARACTERS_REPLACED += 1
            return " "

    return pattern.sub(replace, text)


def sanitize_markdown_tokens(tokens) -> None:
    """پاک‌سازی محتوای Tokenها و ویژگی‌ها پس از Decode شدن HTML entityها."""
    for token in tokens or []:
        content = getattr(token, "content", None)
        if isinstance(content, str):
            token.content = sanitize_xml_compatible_text(content)
        info = getattr(token, "info", None)
        if isinstance(info, str):
            token.info = sanitize_xml_compatible_text(info)
        attrs = getattr(token, "attrs", None)
        if isinstance(attrs, dict):
            token.attrs = {
                key: sanitize_xml_compatible_text(value) if isinstance(value, str) else value
                for key, value in attrs.items()
            }
        children = getattr(token, "children", None)
        if children:
            sanitize_markdown_tokens(children)



# =============================================================================
# 2. ابزارهای XML و قالب‌بندی راست‌به‌چپ
# =============================================================================

def _get_or_add(parent, tag: str):
    element = parent.find(qn(tag))
    if element is None:
        element = OxmlElement(tag)
        parent.append(element)
    return element


def _get_or_add_ordered(parent, tag: str, ordered_tags: tuple[str, ...]):
    """ساخت عنصر OOXML در جایگاه معتبر مطابق ترتیب schema ورد."""
    tag_qn = qn(tag)
    element = parent.find(tag_qn)
    if element is not None:
        return element
    element = OxmlElement(tag)
    target_rank = ordered_tags.index(tag_qn)
    for index, child in enumerate(parent):
        child_tag = child.tag
        try:
            child_rank = ordered_tags.index(child_tag)
        except ValueError:
            continue
        if child_rank > target_rank:
            parent.insert(index, element)
            return element
    parent.append(element)
    return element


_PPR_ORDER = tuple(qn(x) for x in (
    "w:pStyle", "w:keepNext", "w:keepLines", "w:pageBreakBefore",
    "w:framePr", "w:widowControl", "w:numPr", "w:suppressLineNumbers",
    "w:pBdr", "w:shd", "w:tabs", "w:suppressAutoHyphens", "w:kinsoku",
    "w:wordWrap", "w:overflowPunct", "w:topLinePunct", "w:autoSpaceDE",
    "w:autoSpaceDN", "w:bidi", "w:adjustRightInd", "w:snapToGrid",
    "w:spacing", "w:ind", "w:contextualSpacing", "w:mirrorIndents",
    "w:suppressOverlap", "w:jc", "w:textDirection", "w:textAlignment",
    "w:outlineLvl", "w:divId", "w:cnfStyle", "w:rPr", "w:sectPr", "w:pPrChange"
))
_RPR_ORDER = tuple(qn(x) for x in (
    "w:rStyle", "w:rFonts", "w:b", "w:bCs", "w:i", "w:iCs", "w:caps",
    "w:smallCaps", "w:strike", "w:dstrike", "w:outline", "w:shadow",
    "w:emboss", "w:imprint", "w:noProof", "w:snapToGrid", "w:vanish",
    "w:webHidden", "w:color", "w:spacing", "w:w", "w:kern", "w:position",
    "w:sz", "w:szCs", "w:highlight", "w:u", "w:effect", "w:bdr", "w:shd",
    "w:fitText", "w:vertAlign", "w:rtl", "w:cs", "w:em", "w:lang", "w:rPrChange"
))


def set_paragraph_rtl(paragraph, rtl: bool = True) -> None:
    """جهت پایه نوشتار را مستقل از تراز پاراگراف تنظیم می‌کند.

    RTL به‌تنهایی به معنی راست‌چین نیست؛ تراز با paragraph.alignment
    یا تابع style_paragraph به‌صورت مستقل تعیین می‌شود.
    """
    p_pr = paragraph._p.get_or_add_pPr()
    bidi = _get_or_add_ordered(p_pr, "w:bidi", _PPR_ORDER)
    bidi.set(qn("w:val"), "1" if rtl else "0")


def set_paragraph_alignment(paragraph, align, rtl: bool = False) -> None:
    """تراز فیزیکی پاراگراف را با توجه به جهت پایه تنظیم می‌کند."""
    paragraph.alignment = align
    p_pr = paragraph._p.get_or_add_pPr()
    jc = _get_or_add_ordered(p_pr, "w:jc", _PPR_ORDER)
    if align == WD_ALIGN_PARAGRAPH.RIGHT:
        value = "start" if rtl else "right"
    elif align == WD_ALIGN_PARAGRAPH.LEFT:
        value = "end" if rtl else "left"
    elif align == WD_ALIGN_PARAGRAPH.CENTER:
        value = "center"
    elif align == WD_ALIGN_PARAGRAPH.JUSTIFY:
        value = "both"
    elif align == WD_ALIGN_PARAGRAPH.DISTRIBUTE:
        value = "distribute"
    else:
        value = "start" if rtl else "left"
    jc.set(qn("w:val"), value)


def set_run_font(
    run,
    font_name: str | None = None,
    size: float | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
    rtl: bool | None = None,
    color: str | None = None,
) -> None:
    """تنظیم فونت و ویژگی‌های Complex Script هر Run."""

    # فونت‌ها بر اساس اسکریپت نویسه تعیین می‌شوند، نه جهت Run.
    # این دقیقاً رفتار مورد انتظار از تنظیم فونت‌های لاتین و Complex Script در Word است.
    if font_name in {LATIN_FONT_NAME, CODE_FONT}:
        latin_font = font_name
        complex_font = font_name
    else:
        latin_font = LATIN_FONT_NAME
        complex_font = FONT_NAME

    run.font.name = latin_font

    if size is not None:
        run.font.size = Pt(size)

    if bold is not None:
        run.bold = bold
        # برای فارسی، Word به ویژگی مستقل Complex Script نیاز دارد؛ w:b به‌تنهایی
        # در بعضی فونت‌ها/نسخه‌های Word متن فارسی را واقعاً Bold نمی‌کند.
        r_pr_for_cs = run._element.get_or_add_rPr()
        bold_cs = _get_or_add_ordered(r_pr_for_cs, "w:bCs", _RPR_ORDER)
        bold_cs.set(qn("w:val"), "1" if bold else "0")

    if size is not None:
        r_pr_for_cs = run._element.get_or_add_rPr()
        size_cs = _get_or_add_ordered(r_pr_for_cs, "w:szCs", _RPR_ORDER)
        size_cs.set(qn("w:val"), str(int(round(size * 2))))

    if italic is not None:
        run.italic = italic

    if color:
        run.font.color.rgb = RGBColor.from_string(color)

    r_pr = run._element.get_or_add_rPr()
    r_fonts = _get_or_add_ordered(r_pr, "w:rFonts", _RPR_ORDER)

    r_fonts.set(qn("w:ascii"), latin_font)
    r_fonts.set(qn("w:hAnsi"), latin_font)
    r_fonts.set(qn("w:eastAsia"), complex_font)
    r_fonts.set(qn("w:cs"), complex_font)

    language = "fa-IR" if rtl is True else "en-US"

    lang = _get_or_add_ordered(r_pr, "w:lang", _RPR_ORDER)
    lang.set(qn("w:val"), language)
    lang.set(qn("w:eastAsia"), language)
    lang.set(qn("w:bidi"), "fa-IR" if rtl is True else "en-US")

    # جهت Run صریح است؛ عنصر w:rtl باید پیش از w:cs و w:lang قرار بگیرد.
    rtl_el = _get_or_add_ordered(r_pr, "w:rtl", _RPR_ORDER)
    rtl_el.set(qn("w:val"), "1" if rtl is True else "0")



DIRECTIONAL_SYMBOL_FONT = "Segoe UI Symbol"


def set_directional_symbol_font(
    run, *, size: float | None = None, bold: bool | None = None,
    italic: bool | None = None, color: str | None = None,
) -> None:
    """Use a symbol font and an explicitly LTR OOXML run for arrow glyphs.

    No LRI/RLI/PDI characters are inserted. Segoe UI Symbol is available on
    supported Windows desktop versions and provides broad arrow-glyph coverage.
    """
    run.font.name = DIRECTIONAL_SYMBOL_FONT
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if color:
        run.font.color.rgb = RGBColor.from_string(color)

    r_pr = run._element.get_or_add_rPr()
    r_fonts = _get_or_add_ordered(r_pr, "w:rFonts", _RPR_ORDER)
    for slot in ("ascii", "hAnsi", "eastAsia", "cs"):
        r_fonts.set(qn(f"w:{slot}"), DIRECTIONAL_SYMBOL_FONT)

    lang = _get_or_add_ordered(r_pr, "w:lang", _RPR_ORDER)
    lang.set(qn("w:val"), "en-US")
    lang.set(qn("w:eastAsia"), "en-US")
    lang.set(qn("w:bidi"), "en-US")
    rtl_el = _get_or_add_ordered(r_pr, "w:rtl", _RPR_ORDER)
    rtl_el.set(qn("w:val"), "0")

def _strong_direction(char: str) -> str | None:
    """تشخیص جهت نویسه؛ ارقام فارسی باید RTL و با فونت فارسی قالب‌بندی شوند."""
    if char in "۰۱۲۳۴۵۶۷۸۹":
        return "rtl"
    bidi = unicodedata.bidirectional(char)
    if bidi in {"R", "AL", "AN"}:
        return "rtl"
    if bidi in {"L", "EN"}:
        return "ltr"
    return None


_DIGIT_CHARACTERS = frozenset("0123456789۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩")
_NUMERIC_SEPARATORS = frozenset({",", "،", "٬", ".", "٫", ":", "/"})

# بازه‌های عددیِ معمول در جدول‌ها و متن فنی باید یک واحد LTR باقی بمانند.
# مرز سمت چپ عمداً خط تیره را هم ممنوع می‌کند تا شناسه‌هایی مانند K-101-1
# به‌اشتباه به‌عنوان بازه عددی تفسیر نشوند.
_NUMERIC_RANGE_RE = re.compile(
    r"(?<![\w-])"
    r"(?P<left>[+\-−]?[0-9۰-۹٠-٩]+(?:[,.٫٬][0-9۰-۹٠-٩]+)*)"
    r"\s*(?P<separator>[-–—−])\s*"
    r"(?P<right>[+\-−]?[0-9۰-۹٠-٩]+(?:[,.٫٬][0-9۰-۹٠-٩]+)*)"
    r"(?![\w])"
)


def _is_digit_char(char: str) -> bool:
    """تشخیص رقم ASCII، فارسی یا عربی بدون وابستگی به جهت BiDi آن."""
    return bool(char) and char in _DIGIT_CHARACTERS


_DATE_TOKEN_RE = re.compile(
    r"(?<![0-9۰-۹٠-٩])"
    r"(?P<first>[0-9۰-۹٠-٩]{1,4})"
    r"(?P<sep>[/\-])"
    r"(?P<second>[0-9۰-۹٠-٩]{1,2})"
    r"(?P=sep)"
    r"(?P<third>[0-9۰-۹٠-٩]{1,4})"
    r"(?![0-9۰-۹٠-٩])"
)


def _digits_to_int(value: str) -> int:
    return int(value.translate(PERSIAN_DIGITS))


def normalize_persian_date_order(text: str) -> str:
    """تاریخ‌های روز/ماه/سال را به سال/ماه/روز تبدیل می‌کند.

    ترتیب خروجی برای متن فارسی به‌صورت صریح YYYY/MM/DD است. این تابع
    علاوه بر تغییر ترتیب در صورت نیاز، ترتیب BiDi خود تاریخ را نیز در
    split_bidi_runs مستقل از جهت پاراگراف نگه می‌دارد.
    """
    if not text:
        return text

    def replace(match: re.Match[str]) -> str:
        first = match.group("first")
        second = match.group("second")
        third = match.group("third")
        separator = match.group("sep")
        first_num = _digits_to_int(first)
        third_num = _digits_to_int(third)

        # فقط وقتی مؤلفه سال به‌وضوح قابل تشخیص است جابه‌جایی انجام می‌شود.
        if 1000 <= third_num <= 9999 and first_num < 1000:
            return separator.join((third, second, first))
        return match.group(0)

    return _DATE_TOKEN_RE.sub(replace, text)


def _is_numeric_separator_at(value: str | list[str], index: int) -> bool:
    """آیا نویسه در index جداکننده‌ای است که میان دو رقم قرار گرفته؟

    فاصله‌های افقی اطراف جداکننده‌های گروه‌بندی/اعشاری نادیده گرفته می‌شوند؛
    دونقطه فقط وقتی عددی محسوب می‌شود که مستقیماً به دو رقم چسبیده باشد.
    """
    if index < 0 or index >= len(value) or value[index] not in _NUMERIC_SEPARATORS:
        return False

    left = index - 1
    while left >= 0 and value[left] in " \t\u00a0\u202f":
        left -= 1

    right = index + 1
    while right < len(value) and value[right] in " \t\u00a0\u202f":
        right += 1

    if left < 0 or right >= len(value):
        return False
    if not (_is_digit_char(value[left]) and _is_digit_char(value[right])):
        return False

    # Colon is only considered numeric when tightly bound (12:30, 1:2).
    # A spaced colon is often a label delimiter, e.g. "Level 1: 2".
    if value[index] == ":" and (left != index - 1 or right != index + 1):
        return False
    return True


def _normalize_numeric_separator_spacing(value: str) -> str:
    """فاصله‌های ناخواسته اطراف جداکننده‌های عددی را حذف می‌کند.

    این تابع برای هزارگان، اعشار و جداکننده‌های عددیِ متداول کار می‌کند؛ اما فقط
    وقتی جداکننده واقعاً بین دو رقم باشد. ویرگول جمله و دونقطه متنی تغییر نمی‌کنند.
    """
    digit = r"[0-9۰-۹٠-٩]"
    separator = r"[,،٬.٫/]"
    horizontal_space = r"[ \t\u00A0\u202F]*"
    pattern = re.compile(
        rf"({digit}){horizontal_space}({separator}){horizontal_space}({digit})"
    )

    previous = None
    while previous != value:
        previous = value
        value = pattern.sub(r"\1\2\3", value)
    return value


def normalize_persian_parentheses(text: str) -> str:
    """یکسان‌سازی پرانتزهای تمام‌عرض و ASCII پیش از جفت‌یابی BiDi."""
    return text.replace("（", "(").replace("）", ")")


def normalize_persian_punctuation_and_spacing(text: str, default_direction: str = "rtl") -> str:
    """اصلاح فاصله و نشانه‌گذاری؛ جداکننده‌های عددی از قواعد نثر مستثنا هستند."""
    if not text:
        return text

    # در قطعه‌ای که واقعاً فارسی دارد، قواعد بافت فارسی اعمال می‌شوند؛ حتی اگر
    # جهت پیش‌فرض Renderer نمودار LTR باشد.
    has_persian = bool(re.search(r"[\u0600-\u06FF]", text))
    if default_direction != "rtl" and not has_persian:
        return text

    def nearest_direction(value: str, index: int, step: int) -> str | None:
        i = index + step
        while 0 <= i < len(value):
            direction = _strong_direction(value[i])
            if direction:
                return direction
            i += step
        return None

    chars = list(text)
    source = "".join(chars)
    for i, ch in enumerate(chars):
        left = nearest_direction(source, i, -1)
        right = nearest_direction(source, i, 1)

        # کامای میان دو رقم، جداکننده عدد است نه ویرگول جمله.
        if ch == "," and (left == "rtl" or right == "rtl"):
            if not _is_numeric_separator_at(source, i):
                chars[i] = "،"

        elif ch == ":" and (left == "rtl" or right == "rtl"):
            # در ساعت/نسبت عددی نباید بعد از دونقطه فاصله ایجاد شود.
            if not _is_numeric_separator_at(source, i):
                if i + 1 < len(chars) and not chars[i + 1].isspace():
                    chars[i] = ": "

    text = "".join(chars)
    text = _normalize_numeric_separator_spacing(text)

    persian = r"[\u0600-\u06FF]"
    latin = r"[A-Za-z0-9]"
    text = re.sub(rf"(?<={persian})(?={latin})", " ", text)
    text = re.sub(rf"(?<={latin})(?={persian})", " ", text)
    text = re.sub(rf"(?<=\))(?={persian})", " ", text)
    text = re.sub(rf"(?<={persian})(?=\()", " ", text)
    text = re.sub(r" {2,}", " ", text)

    # درج فاصله‌های مرزی نباید گروه‌بندی عددی را دوباره از هم جدا کند.
    return _normalize_numeric_separator_spacing(text)


_DIRECTIONAL_SYMBOLS = frozenset(
    "←→↔↕↑↓↖↗↘↙⇐⇒⇔⇑⇓⇖⇗⇘⇙⟵⟶⟷⟸⟹⟺➜➔➝➞⬅➡⬌⬍◄►◀▶☐☑□"
)

_CHECKBOX_PLACEHOLDER_RE = re.compile(r"\[\s*([xX✓]?)\s*\]")

def _replace_checkbox_placeholders(text: str) -> str:
    """تبدیل [ ] و گزینه‌های علامت‌خورده به گلیف مربع با فونت نماد مستقل."""
    return _CHECKBOX_PLACEHOLDER_RE.sub(
        lambda match: "☑" if match.group(1) else "☐",
        text,
    )
_ARROW_LINE_CHARS = "─━—–-="


def _normalize_composite_directional_arrows(text: str) -> str:
    """Normalize legacy multi-character arrow drawings to one Unicode arrow.

    This is a display-only normalization. It never runs for word:plain or
    programming-code blocks. The source Markdown is never modified.
    """
    if not text:
        return text

    line = r"[-─━—–=]+"
    # Bidirectional patterns are handled before one-way patterns.
    bidirectional = (
        re.compile(rf"(?:◄|◀){line}(?:►|▶)"),
        re.compile(rf"(?:►|▶){line}(?:◄|◀)"),
        re.compile(r"<[-=]{2,}>"),
    )
    for pattern in bidirectional:
        text = pattern.sub("↔", text)

    leftward = (
        re.compile(rf"(?:◄|◀){line}"),
        re.compile(rf"{line}(?:◄|◀)"),
        re.compile(r"<[-=]{2,}"),
    )
    for pattern in leftward:
        text = pattern.sub("←", text)

    rightward = (
        re.compile(rf"(?:►|▶){line}"),
        re.compile(rf"{line}(?:►|▶)"),
        re.compile(r"[-=]{2,}>"),
    )
    for pattern in rightward:
        text = pattern.sub("→", text)

    return text


def split_bidi_runs(
    text: str,
    default_direction: str = "rtl",
    *,
    normalize_directional_arrows: bool = True,
) -> list[tuple[str, str]]:
    """Split text into RTL/LTR runs and keep arrows in standalone LTR runs.

    No Unicode BiDi control characters (LRI/RLI/PDI) are inserted into text.
    The arrow's own OOXML run receives explicit w:rtl=0 through set_run_font,
    so its physical glyph direction is independent of adjacent Persian text.
    """
    if not text:
        return []

    if normalize_directional_arrows:
        text = _normalize_composite_directional_arrows(text)

    # یک LRM نامرئی در ابتدای هر بازه عددی، ترتیب بصری کران‌ها را در موتورهای
    # دوجهته تثبیت می‌کند؛ به‌ویژه وقتی ارقام فارسی/عربی (کلاس BiDi = AN) باشند.
    # برخلاف LRI/PDI، این نشانگر هیچ برچسب قابل‌چاپی تولید نمی‌کند و فقط لنگر LTR است.
    for range_match in reversed(list(_NUMERIC_RANGE_RE.finditer(text))):
        start = range_match.start()
        if start == 0 or text[start - 1] != "\u200e":
            text = text[:start] + "\u200e" + text[start:]

    directions = [_strong_direction(ch) for ch in text]
    arrow_positions = {
        i for i, ch in enumerate(text)
        if normalize_directional_arrows and ch in _DIRECTIONAL_SYMBOLS
    }
    for pos in arrow_positions:
        directions[pos] = "ltr"

    # Explicit Unicode BiDi isolates (LRI/RLI/FSI ... PDI) form their own
    # directional scope. Neutrals outside an isolate must NOT inherit the
    # direction of Latin text inside it. In particular, a full stop after
    # (FT-104/404) was incorrectly assigned LTR because its nearest strong
    # character was inside the preceding LRI/PDI span.
    isolate_start_direction = {"\u2066": "ltr", "\u2067": "rtl"}
    isolate_ranges: list[tuple[int, int, str]] = []
    isolate_stack: list[tuple[int, str]] = []
    for pos, char in enumerate(text):
        if char in isolate_start_direction:
            isolate_stack.append((pos, isolate_start_direction[char]))
        elif char == "\u2068":  # FSI: infer from the first strong character in its scope.
            inferred = next(
                (_strong_direction(text[j]) for j in range(pos + 1, len(text))
                 if text[j] != "\u2069" and _strong_direction(text[j])),
                default_direction,
            )
            isolate_stack.append((pos, inferred))
        elif char == "\u2069" and isolate_stack:
            start_pos, isolate_direction = isolate_stack.pop()
            isolate_ranges.append((start_pos, pos, isolate_direction))

    # Be defensive with malformed/unclosed isolate controls: contain them to
    # the end of this text fragment rather than leaking their direction out.
    for start_pos, isolate_direction in isolate_stack:
        isolate_ranges.append((start_pos, len(text) - 1, isolate_direction))

    isolate_mask = [False] * len(text)
    for start_pos, end_pos, isolate_direction in isolate_ranges:
        for pos in range(start_pos, end_pos + 1):
            isolate_mask[pos] = True
            directions[pos] = isolate_direction


    # رفتار دونقطه به نسخه‌ای برگردانده شده که در خروجی کاربر درست‌تر بود:
    # اگر پس از دونقطه متن فارسی بیاید، دونقطه به جریان RTL تعلق می‌گیرد؛
    # در غیر این صورت جهت نزدیک‌ترین نویسه معنادار سمت چپ حفظ می‌شود.
    # این قاعده برای «عنوان سامانه: توضیح فارسی» و «عنوان فارسی: توضیح»
    # از افتادن دونقطه به سمت نادرست جلوگیری می‌کند.
    for pos, char in enumerate(text):
        if char in {":", "：", "﹕"}:
            right_strong = next((directions[j] for j in range(pos + 1, len(text)) if directions[j]), None)
            left_strong = next((directions[j] for j in range(pos - 1, -1, -1) if directions[j]), None)
            if default_direction == "rtl" and (right_strong == "rtl" or right_strong is None):
                directions[pos] = "rtl"
            else:
                directions[pos] = left_strong or default_direction

    # نشانه‌های فارسی باید در Run مستقل RTL قرار بگیرند تا فونت Complex Script
    # یعنی فونت فارسی روی خود نشانه اعمال شود، نه فونت لاتین.
    for pos, char in enumerate(text):
        if char in {"،", "؛", "؟"}:
            directions[pos] = "rtl"

    # جفت‌یابی همه براکت‌های رایج با پشتیبانی از تو‌در‌تویی.
    # خنثی ماندن یکی از دو سوی کروشه در متن مختلط باعث می‌شد مثلاً
    # [در مدار - RUNNING] به دو جریان متفاوت تقسیم شود و کروشه بسته
    # کنار RUNNING باقی بماند. اکنون هر جفت براکت، جهت واحد خود را از
    # محتوای داخل می‌گیرد؛ متن داخلی همچنان می‌تواند Runهای RTL/LTR داشته باشد.
    pairs = _find_bracket_pairs(text)

    for left, right, _open_char in pairs:
        inner = text[left + 1:right]
        # اگر درون پرانتز شناسه/عبارت لاتین وجود دارد، خود دو پرانتز نیز
        # باید با جریان LTR همراه باشند؛ حتی اگر داخل آن واژه فارسی هم باشد.
        # در غیر این صورت، پرانتز فارسی RTL باقی می‌ماند.
        # Mixed Persian/Latin content must keep its surrounding RTL bracket
        # pair. Only Latin-only content gets an LTR pair; the Latin words inside
        # mixed content remain independent LTR runs.
        if re.search(r"[\u0600-\u06FF]", inner):
            bracket_dir = "rtl"
        elif re.search(r"[A-Za-z]", inner):
            bracket_dir = "ltr"
        else:
            bracket_dir = default_direction
        directions[left] = bracket_dir
        directions[right] = bracket_dir

    # یک گروه عددیِ دارای جداکننده نباید به‌علت تفاوت شکل رقم‌ها چند Run شود.
    # جهت کل گروه از نخستین رقم گرفته می‌شود؛ ASCII معمولاً LTR و فارسی/عربی RTL است.
    numeric_group = re.compile(r"[0-9۰-۹٠-٩]+(?:[,،٬.٫:/][0-9۰-۹٠-٩]+)+")
    for match in numeric_group.finditer(text):
        number_direction = _strong_direction(text[match.start()]) or default_direction
        for pos in range(match.start(), match.end()):
            directions[pos] = number_direction

    # تاریخ کامل باید یک واحد LTR باشد تا سال در سمت چپ، ماه در میانه و
    # روز در سمت راست دیده شود؛ حتی اگر ارقام فارسی و پاراگراف RTL باشند.
    for match in _DATE_TOKEN_RE.finditer(text):
        for pos in range(match.start(), match.end()):
            directions[pos] = "ltr"

    # شماره‌گذاری ابتدای تیتر/عبارت فقط وقتی تشخیص داده می‌شود که
    # نشانه شماره‌گذاری صریح وجود داشته باشد: 2.1 ، ۲. یا ۱).
    # این اعمال پس از گروه‌بندی عددی انجام می‌شود تا رقم‌های شماره تیتر
    # دوباره به‌اشتباه LTR نشوند.
    prefix = re.match(
        r"^\s*(?:[0-9۰-۹٠-٩]+(?:[.٫][0-9۰-۹٠-٩]+)+(?:[.)])?|[0-9۰-۹٠-٩]+[.)])(?=\s|$)",
        text,
    )
    if prefix:
        for pos in range(prefix.start(), prefix.end()):
            directions[pos] = "rtl"

    # بازه عددی مانند «58 - 81 barg» باید یک جریان واحد LTR باشد.
    # این قاعده پس از تشخیص پیشوند تیتر/عدد و گروه‌های عددی اعمال می‌شود تا
    # هیچ‌یک از دو کران یا جداکننده میان آن‌ها به جهت متن فارسی نشت نکند.
    # هم ارقام لاتین و هم فارسی/عربی پوشش داده می‌شوند؛ شناسه‌های خط‌تیره‌دار
    # به دلیل مرزهای regex عمداً از این قاعده خارج‌اند.
    for match in _NUMERIC_RANGE_RE.finditer(text):
        for pos in range(match.start(), match.end()):
            directions[pos] = "ltr"

    # Arrow runs remain LTR even when enclosed by Persian parentheses/brackets.
    for pos in arrow_positions:
        directions[pos] = "ltr"

    # فاصله در مرز دو جریان با جهت مخالف باید به جریان RTL تعلق بگیرد.
    # در غیر این صورت فاصله‌ی پس از واژه انگلیسی (مثلاً "Drum شامل")
    # به Run لاتین می‌چسبد و Word ممکن است آن را در نمایش RTL حذف/جابجا کند.
    # همین قاعده برای فاصله پیش از واژه انگلیسی نیز اعمال می‌شود تا مالکیت
    # فاصله همیشه با متن فارسی باشد، مستقل از ترتیب ظاهری جمله.
    for idx, char in enumerate(text):
        if not char.isspace():
            continue
        left_dir = next((directions[j] for j in range(idx - 1, -1, -1) if directions[j]), None)
        right_dir = next((directions[j] for j in range(idx + 1, len(text)) if directions[j]), None)
        if left_dir and right_dir and left_dir != right_dir:
            directions[idx] = "rtl"

    # فاصله‌های حاشیه‌ایِ یک قطعه Markdown باید جهت بافت بیرونی را بگیرند،
    # نه جهت اولین/آخرین واژه داخل قطعه. برای نمونه، در قطعه‌ای که با
    # " (Reset Authorization)" شروع می‌شود، فاصله متعلق به جمله فارسی است
    # و نباید همراه پرانتز انگلیسی LTR شود.
    leading = 0
    while leading < len(text) and text[leading].isspace():
        if directions[leading] is None:
            directions[leading] = default_direction
        leading += 1

    trailing = len(text) - 1
    while trailing >= 0 and text[trailing].isspace():
        if directions[trailing] is None:
            directions[trailing] = default_direction
        trailing -= 1

    # پرکردن جهت علائم خنثی بر اساس نزدیک‌ترین نویسه قوی در همان سطح BiDi.
    # هنگام تعیین جهت نقطه/ویرگول بیرون از پرانتز لاتین، محتوای داخل LRI/PDI
    # نادیده گرفته می‌شود؛ بنابراین نقطه بعد از پرانتز به بافت فارسی تعلق می‌گیرد.
    for idx, direction in enumerate(directions):
        if direction is not None:
            continue
        if isolate_mask[idx]:
            directions[idx] = default_direction
            continue
        left_dir = next(
            (directions[j] for j in range(idx - 1, -1, -1)
             if not isolate_mask[j] and directions[j]),
            None,
        )
        right_dir = next(
            (directions[j] for j in range(idx + 1, len(directions))
             if not isolate_mask[j] and directions[j]),
            None,
        )
        if left_dir == right_dir and left_dir is not None:
            directions[idx] = left_dir
        elif left_dir is not None:
            directions[idx] = left_dir
        elif right_dir is not None:
            directions[idx] = right_dir
        else:
            directions[idx] = default_direction

    # Assemble ordinary directional runs. Each arrow is its own LTR run with
    # explicit w:rtl=0, not an LRI/PDI sequence embedded in document text.
    result: list[tuple[str, str]] = []
    buffer: list[str] = []
    current_direction: str | None = None

    def flush() -> None:
        nonlocal buffer, current_direction
        if buffer:
            result.append(("".join(buffer), current_direction or default_direction))
            buffer = []
            current_direction = None

    for index, char in enumerate(text):
        if index in arrow_positions:
            flush()
            result.append((char, "ltr"))
            continue
        direction = directions[index] or default_direction
        if current_direction is None:
            current_direction = direction
        elif direction != current_direction:
            flush()
            current_direction = direction
        buffer.append(char)

    flush()
    return result


def _find_bracket_pairs(text: str) -> list[tuple[int, int, str]]:
    """جفت‌یابی یکپارچه پرانتز، کروشه و آکولاد با پشتیبانی از تو‌در‌تویی."""
    opening_to_closing = {"(": ")", "[": "]", "{": "}"}
    closing_to_opening = {value: key for key, value in opening_to_closing.items()}
    stack: list[tuple[str, int]] = []
    pairs: list[tuple[int, int, str]] = []

    for index, char in enumerate(text):
        if char in opening_to_closing:
            stack.append((char, index))
        elif char in closing_to_opening:
            expected = closing_to_opening[char]
            if stack and stack[-1][0] == expected:
                opener, left = stack.pop()
                pairs.append((left, index, opener))
    return pairs


def _last_outer_text_direction(text: str, default_direction: str = "rtl") -> str:
    """جهت آخرین نویسه معنادار بیرون از پرانتزها/کروشه‌ها را برمی‌گرداند.

    محتوای یک پرانتز انگلیسی نباید جهت نشانه‌ای را که بعد از پرانتز می‌آید
    تعیین کند؛ مثلاً دونقطه پس از (Reset Authorization) در جمله فارسی باید
    همچنان به بافت RTL بیرونی تعلق داشته باشد.
    """
    hidden = [False] * len(text)
    for left, right, _opener in _find_bracket_pairs(text):
        for index in range(left, right + 1):
            hidden[index] = True
    for index in range(len(text) - 1, -1, -1):
        if hidden[index]:
            continue
        direction = _strong_direction(text[index])
        if direction:
            return direction
    return default_direction


_BIDI_ISOLATE_CONTROLS = "\u2066\u2067\u2068\u2069"

def _strip_bidi_isolate_controls(text: str) -> str:
    """Remove Unicode isolate controls from visible document text.

    Direction is carried by explicit OOXML run properties instead. Keeping
    LRI/RLI/FSI/PDI in w:t can make some renderers print visible control labels.
    """
    if not text:
        return text
    return text.translate({ord(ch): None for ch in _BIDI_ISOLATE_CONTROLS})


def _protect_ltr_parentheses(text: str) -> str:
    """Keep Latin parenthetical phrases together without inserting BiDi controls.

    Parenthesis runs receive explicit LTR direction in split_bidi_runs. Unicode
    LRI/PDI are deliberately not inserted into document text because some
    Word-compatible renderers display their control labels as visible glyphs.
    """
    if not text:
        return text

    chars = list(_strip_bidi_isolate_controls(text))
    normalized = "".join(chars)
    for left, right, opener in _find_bracket_pairs(normalized):
        if opener != "(":
            continue
        inner = normalized[left + 1:right]
        # Only a Latin-only parenthetical phrase is kept as one unbreakable
        # LTR unit. If Persian occurs inside the same parentheses, the pair
        # belongs to the surrounding RTL sentence; Latin words inside it are
        # still split into their own explicit LTR runs by split_bidi_runs.
        has_latin = bool(re.search(r"[A-Za-z]", inner))
        has_persian = bool(re.search(r"[\u0600-\u06FF]", inner))
        if has_latin and not has_persian:
            for index in range(left + 1, right):
                if chars[index].isspace():
                    chars[index] = "\u00a0"
                elif chars[index] == "-":
                    chars[index] = "\u2011"
    return "".join(chars)


def normalize_mixed_text(text: str, default_direction: str = "rtl") -> str:
    """پیش‌پردازش واحد متن برای همه Rendererهای متن عادی و نمودارهای متنی."""
    text = _strip_bidi_isolate_controls(sanitize_xml_compatible_text(text))
    text = normalize_persian_parentheses(text)
    text = normalize_persian_date_order(text)
    effective_direction = "rtl" if re.search(r"[\u0600-\u06FF]", text) else default_direction
    text = normalize_persian_punctuation_and_spacing(text, effective_direction)
    text = _normalize_numeric_separator_spacing(text)
    return _strip_bidi_isolate_controls(_protect_ltr_parentheses(text))


def _is_script_letter_or_digit(ch: str) -> bool:
    if not ch:
        return False
    category = unicodedata.category(ch)
    return category.startswith(("L", "N"))


def normalize_run_boundaries(paragraph) -> None:
    """اصلاح فاصله مرز Runها و حفظ پیوستگی عددها در سراسر پاراگراف."""
    text_nodes = paragraph._p.xpath(".//w:t")
    if not text_nodes:
        return

    original = "".join(node.text or "" for node in text_nodes)
    if not original:
        return

    owner_map: list[int] = []
    for node_index, node in enumerate(text_nodes):
        owner_map.extend([node_index] * len(node.text or ""))

    chars = list(original)

    # فاصله‌های موجود در دو سوی جداکننده‌ای که بین دو رقم است حذف می‌شوند؛
    # این کار به‌ویژه برای جداکننده‌ای که در مرز دو Markdown Run افتاده مهم است.
    remove_positions: set[int] = set()
    i = 0
    while i < len(chars):
        if not chars[i].isspace():
            i += 1
            continue
        start = i
        while i < len(chars) and chars[i].isspace():
            i += 1
        end = i
        left = start - 1
        right = end
        if left >= 0 and right < len(chars):
            # فاصله پس از جداکننده: رقم + جداکننده + فاصله + رقم
            if (
                chars[left] in _NUMERIC_SEPARATORS
                and _is_numeric_separator_at(chars, left)
            ):
                remove_positions.update(range(start, end))
            # فاصله پیش از جداکننده: رقم + فاصله + جداکننده + رقم
            elif (
                chars[right] in _NUMERIC_SEPARATORS
                and _is_numeric_separator_at(chars, right)
            ):
                remove_positions.update(range(start, end))

    if remove_positions:
        chars = [char for pos, char in enumerate(chars) if pos not in remove_positions]
        owner_map = [owner for pos, owner in enumerate(owner_map) if pos not in remove_positions]

    # فاصله‌های مرز فارسی/لاتین ممکن است به‌علت Strong/Emphasis یا Tokenization
    # در یک Run مستقل یا در انتهای Run لاتین قرار گرفته باشند. مالکیت هر فاصله
    # بین دو جهت متفاوت را به Run فارسی منتقل می‌کنیم: برای RTL->LTR به نویسه
    # فارسی سمت چپ، و برای LTR->RTL به نویسه فارسی سمت راست. نویسه فاصله عادی
    # باقی می‌ماند؛ فقط Run مالک آن تغییر می‌کند.
    i = 0
    while i < len(chars):
        if not chars[i].isspace():
            i += 1
            continue
        start = i
        while i < len(chars) and chars[i].isspace():
            i += 1
        end = i
        left_strong = next(
            (pos for pos in range(start - 1, -1, -1) if _strong_direction(chars[pos])),
            None,
        )
        right_strong = next(
            (pos for pos in range(end, len(chars)) if _strong_direction(chars[pos])),
            None,
        )
        if left_strong is None or right_strong is None:
            continue
        left_dir = _strong_direction(chars[left_strong])
        right_dir = _strong_direction(chars[right_strong])
        if left_dir == right_dir:
            continue
        rtl_position = left_strong if left_dir == "rtl" else right_strong
        rtl_owner = owner_map[rtl_position]
        for pos in range(start, end):
            owner_map[pos] = rtl_owner

    # فاصله‌ی جداگانه‌ای که Markdown گاهی بین دو توکن (مثلاً یک Run فقط شامل
    # فاصله‌ی Bold) می‌سازد، نباید همراه Run انگلیسیِ پرانتز قرار بگیرد.
    # علاوه بر انتقال مالکیت به Run فارسی، فاصله‌ی درون پرانتز انگلیسیِ متصل
    # به آن را NBSP می‌کنیم تا عبارت در انتهای خط شکسته نشود.
    current_for_pairs = "".join(chars)
    ltr_parenthetical_openings: set[int] = set()
    ltr_parenthetical_closings: set[int] = set()
    for pair_left, pair_right, opener in _find_bracket_pairs(current_for_pairs):
        inner = current_for_pairs[pair_left + 1:pair_right]
        if opener == "(" and re.search(r"[A-Za-z]", inner) and not re.search(r"[\u0600-\u06FF]", inner):
            ltr_parenthetical_openings.add(pair_left)
            ltr_parenthetical_closings.add(pair_right)

    i = 0
    while i < len(chars):
        if not chars[i].isspace():
            i += 1
            continue
        start = i
        while i < len(chars) and chars[i].isspace():
            i += 1
        end = i
        left = start - 1
        right = end
        if left >= 0 and right < len(chars):
            left_strong = next(
                (pos for pos in range(left, -1, -1) if _strong_direction(chars[pos])),
                None,
            )
            right_strong = next(
                (pos for pos in range(right, len(chars)) if _strong_direction(chars[pos])),
                None,
            )

            # فاصله قبل از پرانتز لاتین: مالکیت فاصله با آخرین نویسه RTL است.
            if right in ltr_parenthetical_openings and left_strong is not None and _strong_direction(chars[left_strong]) == "rtl":
                target_owner = owner_map[left_strong]
                for pos in range(start, end):
                    if chars[pos] == " ":
                        chars[pos] = "\u00A0"
                    owner_map[pos] = target_owner

            # فاصله بعد از پرانتز لاتین و پیش از ادامه فارسی، متعلق به Run فارسی بعدی است.
            elif left in ltr_parenthetical_closings and right_strong is not None and _strong_direction(chars[right_strong]) == "rtl":
                target_owner = owner_map[right_strong]
                for pos in range(start, end):
                    if chars[pos] == " ":
                        chars[pos] = "\u00A0"
                    owner_map[pos] = target_owner

    insertions: dict[int, list[tuple[str, int]]] = {}

    def add_insertion(position: int, value: str, owner: int) -> None:
        bucket = insertions.setdefault(position, [])
        if not any(existing == value for existing, _ in bucket):
            bucket.append((value, owner))

    # فاصله‌گذاری مرز فارسی/لاتین و پرانتزها.
    for i in range(len(chars) - 1):
        a, b = chars[i], chars[i + 1]
        if a.isspace() or b.isspace() or a in "\u200e\u200f" or b in "\u200e\u200f":
            continue

        # هیچ‌گاه بین دو رقم، حتی از دو مجموعه Unicode متفاوت، فاصله نساز.
        if _is_digit_char(a) and _is_digit_char(b):
            continue

        da, db = _strong_direction(a), _strong_direction(b)
        script_boundary = (
            (da == "rtl" and db == "ltr")
            or (da == "ltr" and db == "rtl")
        )
        close_paren_boundary = a == ")" and db == "rtl"
        open_paren_boundary = da == "rtl" and b == "("
        punctuation_after_latin_paren = (
            a in {".", "،", ":", ";", "؛"}
            and i > 0
            and chars[i - 1] == ")"
            and db == "rtl"
        )

        if script_boundary or close_paren_boundary or open_paren_boundary or punctuation_after_latin_paren:
            owner = owner_map[i] if da == "rtl" else owner_map[i + 1]
            add_insertion(i + 1, " ", owner)

    # فاصله پس از نشانه‌های نثر؛ جداکننده عددی (مثلاً ۱۲،۰۰۰) مستثناست.
    current_text = "".join(chars)
    for i, ch in enumerate(chars[:-1]):
        if ch in {":", "،", "؛"} and not _is_numeric_separator_at(current_text, i):
            right_direction = next(
                (_strong_direction(chars[j]) for j in range(i + 1, len(chars)) if _strong_direction(chars[j])),
                None,
            )
            if right_direction == "rtl" and not chars[i + 1].isspace():
                add_insertion(i + 1, " ", owner_map[i + 1])

    # نقطه پایانی را به U+06D4 تبدیل نکن؛ فقط RLM درج می‌شود.
    has_persian = bool(re.search(r"[\u0600-\u06FF]", current_text))
    if has_persian:
        last = len(chars) - 1
        while last >= 0 and chars[last].isspace():
            last -= 1
        if last >= 0 and chars[last] == ".":
            previous = chars[last - 1] if last > 0 else ""
            following = chars[last + 1] if last + 1 < len(chars) else ""
            is_decimal = _is_digit_char(previous) and _is_digit_char(following)
            if not is_decimal:
                add_insertion(last + 1, "\u200f", owner_map[last])

    output_by_node = ["" for _ in text_nodes]
    for i, char in enumerate(chars):
        if i in insertions:
            for value, owner in insertions[i]:
                output_by_node[owner] += value
        output_by_node[owner_map[i]] += char

    if len(chars) in insertions:
        for value, owner in insertions[len(chars)]:
            output_by_node[owner] += value

    for node, value in zip(text_nodes, output_by_node):
        node.text = value
        if value.startswith(" ") or value.endswith(" ") or "  " in value:
            node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


_COLOR_EMOJI_MAP = {
    "🔴": ("F44336", "C62828"),
    "🟡": ("FFC107", "D99A00"),
    "🔵": ("2196F3", "1565C0"),
    "🟢": ("4CAF50", "2E7D32"),
    "🟠": ("FF9800", "EF6C00"),
    "⚫": ("424242", "212121"),
    "⚪": ("F5F5F5", "777777"),
}
_COLOR_EMOJI_RE = re.compile("(" + "|".join(re.escape(x) for x in _COLOR_EMOJI_MAP) + r")(?:\uFE0F)?")
_COLOR_MARKER_PNG_CACHE: dict[str, bytes] = {}


def _color_marker_png(color: str, outline: str, size_px: int = 192) -> bytes:
    """تصویر PNG شفاف و مستقل از فونت برای نشانگرهای رنگی جدول تولید می‌کند."""
    cache_key = f"{color}:{outline}:{size_px}:{ACTIVE_DOCUMENT_PROFILE}"
    cached = _COLOR_MARKER_PNG_CACHE.get(cache_key)
    if cached is not None:
        return cached

    if ACTIVE_DOCUMENT_PROFILE == "tender":
        def _gray_hex(hex_value: str) -> str:
            rgb = tuple(int(hex_value[i:i + 2], 16) for i in (0, 2, 4))
            lum = int(round(0.2126 * rgb[0] + 0.7152 * rgb[1] + 0.0722 * rgb[2]))
            return f"{lum:02X}" * 3
        color = _gray_hex(color)
        outline = _gray_hex(outline)

    image = Image.new("RGBA", (size_px, size_px), (0, 0, 0, 0))
    draw = ImageDraw.Draw(image)
    padding = 9
    draw.ellipse(
        (padding, padding, size_px - padding - 1, size_px - padding - 1),
        fill=f"#{color}",
        outline=f"#{outline}",
        width=max(3, size_px // 30),
    )
    output = BytesIO()
    image.save(output, format="PNG", optimize=True)
    data = output.getvalue()
    _COLOR_MARKER_PNG_CACHE[cache_key] = data
    return data


# Explicit hierarchical heading number, not a measurement range. The final
# ASCII period belongs to the RTL title, while the numeric label keeps its
# logical component order (e.g. ۲-۱, ۱-۲-۳, 2.1).
_HEADING_NUMBER_PREFIX_RE = re.compile(
    r"^(?P<leading>[^\S\r\n]*)(?P<number>[0-9۰-۹٠-٩]+(?:[-.–—٫][0-9۰-۹٠-٩]+)*)"
    r"(?P<delimiter>\.)(?P<space>[^\S\r\n]+|$)"
)
_HEADING_PERIOD_ANCHOR = "\u200f.\u200f"


def _is_rtl_heading_start(paragraph) -> bool:
    """Limit the special number rendering to the start of an actual heading."""
    if paragraph.runs:
        return False
    style = paragraph.style
    if style is None or not re.fullmatch(r"Heading [1-6]", style.name or ""):
        return False
    ppr = paragraph._p.pPr
    bidi = ppr.find(qn("w:bidi")) if ppr is not None else None
    return bidi is not None and bidi.get(qn("w:val"), "1") not in {"0", "false", "off"}


def add_directional_text_runs(
    paragraph,
    text: str,
    *,
    font_size: float = BODY_FONT_SIZE,
    bold: bool | None = None,
    italic: bool | None = None,
    color: str | None = None,
    font_name: str | None = None,
    default_direction: str = "rtl",
    allow_wrapping: bool = False,
) -> None:
    """درج متن فارسی/انگلیسی و نشانگرهای رنگی با Runهای کنترل‌شده.

    ایموجی‌های دایره‌ای رنگی به‌جای اتکا به پشتیبانی فونت ایموجی Word، به
    نویسه ● با فونت Arial و رنگ صریح تبدیل می‌شوند؛ بنابراین در نسخه‌های
    مختلف Office به مربعِ گلیفِ مفقود تبدیل نمی‌شوند.
    """
    # Handle the heading label BEFORE normalize_mixed_text/split_bidi_runs:
    # otherwise the range regex absorbs ۱-۱ and assigns its period to LTR.
    # LRM anchors the numeric core; the independent RTL period is surrounded
    # by RLM. These are invisible directional marks, not printed characters.
    if _is_rtl_heading_start(paragraph):
        prefix = _HEADING_NUMBER_PREFIX_RE.match(text)
        if prefix:
            remainder = text[prefix.end():]
            if not remainder or re.search(r"[\u0600-\u06FF]", remainder) or re.search(r"[۰-۹٠-٩]", prefix.group("number")):
                leading = prefix.group("leading")
                if leading:
                    run = paragraph.add_run(leading)
                    set_run_font(run, size=font_size, bold=bold, italic=italic, rtl=True, color=color)
                number_run = paragraph.add_run("\u200e" + prefix.group("number") + "\u200e")
                set_run_font(number_run, size=font_size, bold=bold, italic=italic, rtl=False, color=color)
                period_run = paragraph.add_run(_HEADING_PERIOD_ANCHOR + prefix.group("space"))
                set_run_font(period_run, size=font_size, bold=bold, italic=italic, rtl=True, color=color)
                text = remainder

    text = _replace_checkbox_placeholders(text)
    render_direction = "rtl" if re.search(r"[\u0600-\u06FF]", text) else default_direction
    text = normalize_mixed_text(text, render_direction)
    if allow_wrapping:
        # عبارت انگلیسی بلند داخل پرانتز نیز باید در عرض سلول سربرگ شکسته شود.
        text = text.replace("\u00a0", " ").replace("\u2011", "-")

    def add_plain_segment(segment: str) -> None:
        if not segment:
            return
        for chunk, direction in split_bidi_runs(segment, render_direction):
            # مربع‌های چک‌باکس ممکن است در کنار فاصله و متن فارسی در یک Run
            # تجمیع شوند؛ آن‌ها را جدا می‌کنیم تا فونت Segoe UI Symbol حتماً اعمال شود.
            for part in re.split(r"([☐☑□])", chunk):
                if not part:
                    continue
                if part in {"☐", "☑", "□"}:
                    # فاصله در همان Run نماد LTR قرار می‌گیرد؛ در نتیجه Word
                    # آن را در مرز Run فارسی/لاتین حذف یا جابه‌جا نمی‌کند.
                    run = paragraph.add_run(f"{CHECKBOX_THIN_SPACING}{part}{CHECKBOX_THIN_SPACING}")
                    set_directional_symbol_font(run, size=font_size, bold=bold, italic=italic, color=color)
                else:
                    run = paragraph.add_run(part)
                    if len(part) == 1 and part in _DIRECTIONAL_SYMBOLS:
                        set_directional_symbol_font(run, size=font_size, bold=bold, italic=italic, color=color)
                    else:
                        chosen_font = CODE_FONT if font_name == CODE_FONT else None
                        set_run_font(
                            run,
                            font_name=chosen_font,
                            size=font_size,
                            bold=bold,
                            italic=italic,
                            rtl=(direction == "rtl"),
                            color=color,
                        )

    cursor = 0
    for match in _COLOR_EMOJI_RE.finditer(text):
        add_plain_segment(text[cursor:match.start()])
        emoji = match.group(1)
        fill, outline = _COLOR_EMOJI_MAP[emoji]
        marker_run = paragraph.add_run()
        marker_shape = marker_run.add_picture(
            BytesIO(_color_marker_png(fill, outline)),
            width=Inches(0.08),
            height=Inches(0.08),
        )
        marker_shape._inline.docPr.set("descr", f"color-marker:{emoji}")
        cursor = match.end()
    add_plain_segment(text[cursor:])


def set_cell_shading(cell, fill: str) -> None:

    tc_pr = cell._tc.get_or_add_tcPr()

    shd = _get_or_add(tc_pr, "w:shd")
    shd.set(qn("w:fill"), fill)
    shd.set(qn("w:val"), "clear")


def set_cell_margins(
    cell,
    top=70,
    start=90,
    bottom=70,
    end=90,
) -> None:

    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = _get_or_add(tc_pr, "w:tcMar")

    for margin, value in (
        ("top", top),
        ("start", start),
        ("bottom", bottom),
        ("end", end),
    ):

        node = _get_or_add(tc_mar, f"w:{margin}")

        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")


def set_table_borders(
    table,
    color: str = BORDER_COLOR,
    size: int = 5,
) -> None:

    tbl_pr = table._tbl.tblPr
    borders = _get_or_add(tbl_pr, "w:tblBorders")

    for edge in (
        "top",
        "left",
        "bottom",
        "right",
        "insideH",
        "insideV",
    ):

        tag = f"w:{edge}"
        element = _get_or_add(borders, tag)

        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), str(size))
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), color)


def set_repeat_table_header(row) -> None:

    tr_pr = row._tr.get_or_add_trPr()

    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")

    tr_pr.append(tbl_header)


def set_row_cant_split(row) -> None:

    tr_pr = row._tr.get_or_add_trPr()

    cant_split = OxmlElement("w:cantSplit")
    tr_pr.append(cant_split)


def set_cell_width(cell, width_inches: float) -> None:

    cell.width = Inches(width_inches)

    tc_pr = cell._tc.get_or_add_tcPr()
    tc_w = _get_or_add(tc_pr, "w:tcW")

    tc_w.set(qn("w:w"), str(int(width_inches * 1440)))
    tc_w.set(qn("w:type"), "dxa")


def set_table_fixed_layout(table) -> None:

    tbl_pr = table._tbl.tblPr

    layout = _get_or_add(tbl_pr, "w:tblLayout")
    layout.set(qn("w:type"), "fixed")


def set_page_number_field(paragraph, field_name: str, *, size: float = 8.0) -> None:
    """درج PAGE/NUMPAGES به شکل Simple Field برای تشخیص مطمئن در Microsoft Word.

    استفاده از w:fldSimple مانع ابهام Word در تفسیر زنجیره‌ی fldChar/instrText
    می‌شود. دستور فیلد عمداً فقط PAGE یا NUMPAGES است؛ هیچ REF/PAGEREF،
    bookmark یا switch اضافی در آن وجود ندارد.
    """
    if field_name not in {"PAGE", "NUMPAGES"}:
        raise ValueError(f"Unsupported page field: {field_name}")

    # ابتدا Run نتیجه ساخته و قالب‌بندی می‌شود؛ سپس همان Run درون fldSimple
    # قرار می‌گیرد تا فونت و جهت عدد بدون تغییر باقی بمانند.
    result_run = paragraph.add_run("1")
    set_run_font(result_run, font_name=LATIN_FONT_NAME, size=size, rtl=False)

    simple_field = OxmlElement("w:fldSimple")
    simple_field.set(qn("w:instr"), f" {field_name} ")
    simple_field.set(qn("w:dirty"), "true")
    simple_field.set(qn("w:fldLock"), "false")

    paragraph._p.remove(result_run._r)
    simple_field.append(result_run._r)
    paragraph._p.append(simple_field)


def _set_cell_center(cell) -> None:

    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    for p in cell.paragraphs:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_paragraph_rtl(p, True)


def full_header_title(title: str) -> str:
    """عنوان کامل H1؛ بدون حذف معادل انگلیسی یا درج سه‌نقطه."""
    return re.sub(r"\s+", " ", title).strip()


# =============================================================================
# 3. سربرگ سازمانی
# =============================================================================

def _add_logo(
    cell,
    logo_path: Path,
    max_width: float = 0.95,
    max_height: float = 0.66,
) -> None:

    if logo_path is None:
        return
    if not logo_path.is_file():
        warnings.warn(f"فایل لوگو پیدا نشد: {logo_path}")
        return

    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_rtl(p, False)

    try:

        with Image.open(logo_path) as im:
            width_px, height_px = im.size

        if width_px <= 0 or height_px <= 0:
            return

        width_in = max_width
        height_in = width_in * height_px / width_px

        if height_in > max_height:
            height_in = max_height
            width_in = height_in * width_px / height_px

        p.add_run().add_picture(
            str(logo_path),
            width=Inches(width_in),
            height=Inches(height_in),
        )

    except Exception as exc:
        warnings.warn(f"لوگو قابل درج نیست ({logo_path}): {exc}")


def _validated_header_logo(path):
    """Return a usable image only; invalid assets do not reserve empty columns."""
    if path is None:
        return None
    try:
        with Image.open(path) as image:
            if min(image.size) <= 0:
                raise ValueError("empty image")
            image.verify()
        # Word insertion supports a narrower set of formats than Pillow.
        from docx.image.image import Image as WordImage
        WordImage.from_file(str(path))
        return path
    except Exception:
        warnings.warn(f"لوگوی نامعتبر؛ ستون آن در سربرگ ایجاد نشد: {Path(path).name}")
        return None


def build_header(
    section,
    document_title: str,
    document_date: str,
    project_title: str = HEADER_PROJECT_TITLE,
) -> None:
    """Compact header; preserve full title unless an explicit short title is configured."""
    if not HEADER_ENABLED:
        return
    header = section.header
    header.is_linked_to_previous = False
    # Rebuild idempotently; keep a minimal empty paragraph required by the story.
    for child in list(header._element):
        header._element.remove(child)
    lead = header.add_paragraph()
    lead.paragraph_format.space_before = Pt(0)
    lead.paragraph_format.space_after = Pt(0)
    lead.paragraph_format.line_spacing = Pt(1)
    contractor = _validated_header_logo(LOGO_Contractor)
    employer = _validated_header_logo(LOGO_Employer)
    title = full_header_title(str(CURRENT_DOCUMENT_METADATA.get("short_title") or DOCUMENT_SETTINGS.get("header", {}).get("short_title") or document_title))
    items = ([('logo', contractor)] if contractor else []) + [('title', title)] + ([('logo', employer)] if employer else [])
    width = section.page_width.inches-section.left_margin.inches-section.right_margin.inches
    logo_width = min(.98, width * .18)
    widths = [logo_width if kind=='logo' else width-logo_width*(len(items)-1) for kind,_ in items]
    code = CURRENT_DOCUMENT_METADATA.get('code', '')
    revision = CURRENT_DOCUMENT_METADATA.get('revision', '')
    standard = ACTIVE_DOCUMENT_PROFILE != 'tender'
    metadata = bool(document_date or code or revision or standard)
    table = header.add_table(rows=2 if metadata else 1, cols=len(items), width=Inches(width))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_fixed_layout(table)
    _set_table_border_edges(table, bottom={'color':'000000' if not standard else BORDER_COLOR, 'size':6})
    for col,w in zip(table.columns,widths):
        col.width=Inches(w)
    def prepare(p):
        p.alignment=WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before=Pt(0)
        p.paragraph_format.space_after=Pt(0)
        p.paragraph_format.line_spacing=1.0
        set_paragraph_rtl(p,True)
    for i,(kind,value) in enumerate(items):
        cell=table.cell(0,i)
        set_cell_width(cell,widths[i])
        set_cell_margins(cell,top=20,start=35,bottom=20,end=35)
        cell.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
        p=cell.paragraphs[0]
        prepare(p)
        if kind=='logo':
            _add_logo(cell,value,max_width=max(.2,widths[i]-.28),max_height=.40)
        else:
            if project_title:
                add_directional_text_runs(p,project_title,font_size=8.5,bold=True,default_direction='rtl',allow_wrapping=True)
                p=cell.add_paragraph(); prepare(p)
            add_directional_text_runs(p,title,font_size=8.8,bold=True,default_direction='rtl',allow_wrapping=True)
    if metadata:
        cell=table.cell(1,0)
        if len(items)>1:
            cell=cell.merge(table.cell(1,len(items)-1))
        set_cell_margins(cell,top=20,start=35,bottom=20,end=35)
        p=cell.paragraphs[0];prepare(p)
        for extra in list(cell.paragraphs)[1:]:
            if not extra.text:
                extra._p.getparent().remove(extra._p)
        parts=[v for v in (f'تاریخ: {document_date}' if document_date else '',f'کد سند: {code}' if code else '',f'ویرایش: {revision}' if revision else '') if v]
        if parts:
            add_directional_text_runs(p,'  |  '.join(parts),font_size=7.8,default_direction='rtl',allow_wrapping=True)
        if standard:
            add_directional_text_runs(p,('  |  ' if parts else '')+'صفحه ',font_size=7.8,default_direction='rtl')
            set_page_number_field(p,'PAGE',size=7.8)
            add_directional_text_runs(p,' از ',font_size=7.8,default_direction='rtl')
            set_page_number_field(p,'NUMPAGES',size=7.8)
    for row in table.rows:
        set_row_cant_split(row)
    # Header table has a required trailing paragraph; keep it compact.
    for p in header.paragraphs:
        if not p.text:
            p.paragraph_format.space_before=Pt(0)
            p.paragraph_format.space_after=Pt(0)
            p.paragraph_format.line_spacing=Pt(1)
    section.header_distance=Cm(.35)


def build_footer(section) -> None:
    """پابرگ اختیاری؛ نوع نمایش بر اساس پروفایل سند تعیین می‌شود."""
    if not FOOTER_ENABLED:
        return

    footer = section.footer
    footer.is_linked_to_previous = False
    if ACTIVE_DOCUMENT_PROFILE != "tender":
        paragraph = footer.paragraphs[0]
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_paragraph_rtl(paragraph, True)
        paragraph.paragraph_format.space_before = Pt(0)
        paragraph.paragraph_format.space_after = Pt(0)
        add_directional_text_runs(paragraph, "صفحه  ", font_size=8.5, default_direction="rtl")
        set_page_number_field(paragraph, "PAGE", size=8.5)
        section.footer_distance = Cm(0.7)
        return

    footer.is_linked_to_previous = False
    content_width = (
        section.page_width.inches
        - section.left_margin.inches
        - section.right_margin.inches
    )
    table = footer.add_table(rows=1, cols=2, width=Inches(content_width))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_fixed_layout(table)
    _set_table_border_edges(table, top={"color": "000000", "size": 10})
    bidi = _get_or_add(table._tbl.tblPr, "w:bidiVisual")
    bidi.set(qn("w:val"), "1")
    widths = [content_width * 0.58, content_width * 0.42]
    for index, cell in enumerate(table.rows[0].cells):
        set_cell_width(cell, widths[index])
        set_cell_margins(cell, top=55, start=85, bottom=20, end=85)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    code = CURRENT_DOCUMENT_METADATA.get("code", "")
    revision = CURRENT_DOCUMENT_METADATA.get("revision", "")
    left = table.cell(0, 0).paragraphs[0]
    left.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    set_paragraph_rtl(left, True)
    # فاصله‌گذاری صریح‌تر میان مشخصات سند؛ تمام اجزای فوتر در مرحله Word
    # نیز دوباره روی یک اندازه ثابت تنظیم می‌شوند تا Fieldها بزرگ‌تر باقی نمانند.
    identity = "   |   ".join(value for value in (f"کد سند: {code}" if code else "", f"ویرایش: {revision}" if revision else "") if value)
    if identity:
        add_directional_text_runs(left, identity, font_size=8.5, default_direction="rtl", color="111111")

    right = table.cell(0, 1).paragraphs[0]
    right.alignment = WD_ALIGN_PARAGRAPH.LEFT
    set_paragraph_rtl(right, True)
    add_directional_text_runs(right, "صفحه  ", font_size=8.5, default_direction="rtl", color="111111")
    set_page_number_field(right, "PAGE", size=8.5)
    add_directional_text_runs(right, "  از  ", font_size=8.5, default_direction="rtl", color="111111")
    set_page_number_field(right, "NUMPAGES", size=8.5)
    section.footer_distance = Cm(0.60)


# =============================================================================
# 4. استخراج اطلاعات سند
# =============================================================================

_DOCUMENT_METADATA_ALIASES = {
    "کد سند": "code",
    "کود سند": "code",  # املای رایج اما غیراستاندارد در برخی فایل‌های قدیمی
    "شماره ویرایش": "revision",
    "ویرایش": "revision",
    "تاریخ تصویب": "date",
    "تاریخ صدور": "date",
    "تاریخ تنظیم": "date",
    "تاریخ": "date",
    "واحد متولی": "owner",
    "کارفرما": "employer",
    "شرکت مجری": "contractor",
    "پیمانکار": "contractor",
}


def _metadata_alias_regex(alias: str) -> str:
    """ساخت الگوی منعطف برای برچسب Metadata با پشتیبانی از نیم‌فاصله و حروف عربی."""
    parts: list[str] = []
    for char in alias:
        if char.isspace() or char == "\u200c":
            if not parts or parts[-1] != r"[\s\u200c]+":
                parts.append(r"[\s\u200c]+")
        elif char == "ک":
            parts.append(r"[کك]")
        elif char == "ی":
            parts.append(r"[یيى]")
        else:
            parts.append(re.escape(char))
    return "".join(parts)


_METADATA_ALIASES_SORTED = sorted(
    _DOCUMENT_METADATA_ALIASES,
    key=lambda item: (-len(item), item),
)
_METADATA_LABEL_RE = re.compile(
    r"(?<![\w])(?P<label>"
    + "|".join(_metadata_alias_regex(alias) for alias in _METADATA_ALIASES_SORTED)
    + r")\s*[:：]\s*",
    re.UNICODE,
)


def _normalize_metadata_label(raw_key: str) -> str:
    return re.sub(
        r"[\s\u200c]+",
        " ",
        raw_key.strip().replace("ي", "ی").replace("ك", "ک").replace("ى", "ی"),
    ).replace("‌", "")


def _canonical_metadata_key(raw_key: str) -> str | None:
    key = _normalize_metadata_label(raw_key)
    for candidate, canonical in _DOCUMENT_METADATA_ALIASES.items():
        if _normalize_metadata_label(candidate) == key:
            return canonical
    return None


def _strip_metadata_markdown_markup(value: str) -> str:
    """حذف نشانه‌های تأکید Markdown از رشته شناسنامه، بدون دست‌زدن به متن عادی."""
    value = value.replace("**", "").replace("__", "")
    value = value.replace("`", "")
    return value.strip()


def _extract_metadata_fields_from_line(line: str) -> dict[str, str]:
    """استخراج چند فیلد شناخته‌شده از یک خط یا یک پاراگراف Markdown.

    برخلاف نسخه‌های قبلی، هر فیلد الزاماً به خط فیزیکی جدا نیاز ندارد:
    «کد سند: ... شماره ویرایش: ... تاریخ تصویب: ...» نیز تفکیک می‌شود.
    برای جلوگیری از تشخیص کاذب در متن توضیحی، اولین برچسب باید در ابتدای
    خط/پاراگراف (پس از حذف نشانه فهرست و Bold) قرار داشته باشد.
    """
    cleaned = _strip_metadata_markdown_markup(line)
    cleaned = re.sub(r"^\s*(?:[-+*]\s+)", "", cleaned)
    matches = list(_METADATA_LABEL_RE.finditer(cleaned))
    if not matches:
        return {}
    if cleaned[:matches[0].start()].strip():
        return {}

    fields: dict[str, str] = {}
    for index, match in enumerate(matches):
        canonical = _canonical_metadata_key(match.group("label"))
        if not canonical:
            continue
        value_start = match.end()
        value_end = matches[index + 1].start() if index + 1 < len(matches) else len(cleaned)
        value = cleaned[value_start:value_end]
        value = _strip_metadata_markdown_markup(value)
        # پشتیبانی از جداکننده‌های رایج بین مشخصات در یک پاراگراف.
        value = value.strip(" \t\r\n|;؛،,")
        if value and canonical not in fields:
            fields[canonical] = value
    return fields


def _find_initial_document_title(lines: list[str]) -> tuple[str, int | None]:
    """عنوان H1 ابتدای سند و شماره خط آن را پیدا می‌کند."""
    for index, line in enumerate(lines):
        if not line.strip():
            continue
        match = re.match(r"^\s*#\s+(.+?)\s*#*\s*$", line)
        if match:
            return match.group(1).strip(), index
        break
    return "بدون عنوان", None


def _extract_initial_metadata_block(
    lines: list[str], title_index: int | None,
) -> tuple[dict[str, str], set[int]]:
    """فقط بلوک شناسنامه بلافاصله پس از عنوان را استخراج می‌کند.

    خطوط خالی میان فیلدها مجازند. به‌محض رسیدن به محتوای عادی، Heading یا
    جداکننده افقی، استخراج متوقف می‌شود تا برچسب‌های داخل بدنه اشتباهاً حذف نشوند.
    """
    metadata: dict[str, str] = {}
    remove_indices: set[int] = set()
    if title_index is None:
        return metadata, remove_indices

    metadata_started = False
    for index in range(title_index + 1, len(lines)):
        line = lines[index]
        if not line.strip():
            if metadata_started:
                remove_indices.add(index)
            continue
        if re.match(r"^\s{0,3}#{1,6}\s+", line) or re.match(r"^\s{0,3}(?:-{3,}|\*{3,}|_{3,})\s*$", line):
            break

        fields = _extract_metadata_fields_from_line(line)
        if not fields:
            break

        metadata_started = True
        remove_indices.add(index)
        for key, value in fields.items():
            # اولین مقدار معتبر نگه داشته می‌شود تا تکرار ناخواسته یک برچسب
            # نتواند اطلاعات اولیه سند را بی‌صدا بازنویسی کند.
            metadata.setdefault(key, value)

    # حذف خطوط خالی‌ای که در انتهای بلوک Metadata جمع شده‌اند.
    while remove_indices and max(remove_indices) < len(lines) and not lines[max(remove_indices)].strip():
        remove_indices.remove(max(remove_indices))
    return metadata, remove_indices


def prepare_document_source(source: str) -> tuple[str, dict[str, str]]:
    """Normalize optional structured metadata to the existing identity block.

    Never silently replace a conflicting visible title or legacy identity value.
    Legacy sources are returned byte-for-byte unchanged.
    """
    structured, body = split_front_matter(source)
    if not structured:
        return source, {}
    title, index = _find_initial_document_title(body.splitlines())
    if "title" in structured:
        if index is not None and title != structured["title"]:
            raise ValueError("front matter.title conflicts with first H1")
        if index is None:
            body = "# " + structured["title"] + "\n\n" + body
    lines = body.splitlines(keepends=True)
    _, index = _find_initial_document_title(lines)
    labels = {"code": "کد سند", "revision": "ویرایش", "date": "تاریخ", "owner": "واحد متولی", "employer": "کارفرما", "contractor": "پیمانکار"}
    legacy, _ = _extract_initial_metadata_block(lines, index)
    additions = []
    for key, label in labels.items():
        if key not in structured:
            continue
        value = structured[key]
        if key in legacy and legacy[key] != value:
            raise ValueError(f"front matter.{key} conflicts with visible identity block")
        if key not in legacy:
            line = f"**{label}:** {value}"
            if _extract_metadata_fields_from_line(line) != {key: value}:
                raise ValueError(f"front matter.{key}: value cannot be represented losslessly in identity block")
            additions.append(line + "  \n")
    if additions:
        if index is None:
            raise ValueError("front matter: title or first H1 is required for visible identity fields")
        lines[index+1:index+1] = ["\n", *additions, "\n"]
        body = "".join(lines)
    return body, structured


def extract_document_metadata(markdown_text: str) -> tuple[str, str]:
    lines = markdown_text.splitlines()
    title, title_index = _find_initial_document_title(lines)
    metadata, _removed = _extract_initial_metadata_block(lines, title_index)

    date = metadata.get("date", "")
    if not date:
        # سازگاری با فایل‌های قدیمی که تاریخ را در قالبی غیر از بلوک
        # شناسنامه یا بدون عنوان H1 درج کرده‌اند.
        date_match = re.search(
            r"(?m)^\s*\*\*تاریخ(?:\s+(?:تصویب|صدور|تنظیم))?\s*:\*\*\s*(.+?)\s*$",
            markdown_text,
        )
        if not date_match:
            date_match = re.search(
                r"(?m)^\s*تاریخ\s*[:：]\s*(.+?)\s*$",
                markdown_text,
            )
        date = date_match.group(1).strip() if date_match else ""

    return title, normalize_persian_date_order(date)


def extract_tender_front_matter(markdown_text: str) -> tuple[str, dict[str, str], str, int]:
    """عنوان و شناسنامه ابتدای Markdown را برای جلد استخراج و از متن بدنه جدا می‌کند.

    فیلدهای شناخته‌شده هم به‌صورت خط‌به‌خط و هم در یک پاراگراف پیوسته
    تفکیک می‌شوند. فقط خطوط متعلق به بلوک شناسنامه حذف می‌شوند؛ سایر محتوای
    Markdown دست‌نخورده در بدنه باقی می‌ماند.
    """
    lines = markdown_text.splitlines()
    title, title_index = _find_initial_document_title(lines)
    metadata, remove_indices = _extract_initial_metadata_block(lines, title_index)
    heading_offset = 1 if title_index is not None else 0
    if title_index is not None:
        remove_indices.add(title_index)

    body_lines = [line for index, line in enumerate(lines) if index not in remove_indices]
    body_text = "\n".join(body_lines).lstrip("\n")

    if "date" not in metadata:
        _title, date = extract_document_metadata(markdown_text)
        if date:
            metadata["date"] = date
    if "date" in metadata:
        metadata["date"] = normalize_persian_date_order(metadata["date"])

    return title, metadata, body_text, heading_offset

def _split_cover_title(title: str) -> tuple[str, str]:
    match = re.search(r"\(([^()]*[A-Za-z][^()]*)\)\s*$", title)
    if not match:
        return title.strip(), ""
    return title[:match.start()].strip(), match.group(1).strip()


def _set_table_borders_hidden(table) -> None:
    """حذف خطوط جدول‌های صرفاً چیدمانی، بدون تغییر خطوط جداول محتوایی."""
    borders = _get_or_add(table._tbl.tblPr, "w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = _get_or_add(borders, f"w:{edge}")
        element.set(qn("w:val"), "nil")


def _set_table_border_edges(table, *, top=None, bottom=None, left=None, right=None) -> None:
    """تنظیم انتخابی لبه‌های جدول برای سربرگ و پابرگ."""
    borders = _get_or_add(table._tbl.tblPr, "w:tblBorders")
    for edge, spec in (("top", top), ("bottom", bottom), ("left", left), ("right", right), ("insideH", None), ("insideV", None)):
        element = _get_or_add(borders, f"w:{edge}")
        if spec is None:
            element.set(qn("w:val"), "nil")
        else:
            element.set(qn("w:val"), "single")
            element.set(qn("w:sz"), str(spec.get("size", 4)))
            element.set(qn("w:space"), str(spec.get("space", 0)))
            element.set(qn("w:color"), spec.get("color", "A6A6A6"))


def _set_toc_field(paragraph) -> None:
    """درج فیلد TOC واقعی Word با سطوح ۱ تا ۳ و لینک داخلی."""
    set_paragraph_rtl(paragraph, True)
    set_paragraph_alignment(paragraph, WD_ALIGN_PARAGRAPH.RIGHT, True)
    paragraph.paragraph_format.space_before = Pt(4)
    paragraph.paragraph_format.space_after = Pt(2)

    def add_field_char(kind: str) -> None:
        run = OxmlElement("w:r")
        rpr = OxmlElement("w:rPr")
        fonts = OxmlElement("w:rFonts")
        fonts.set(qn("w:ascii"), LATIN_FONT_NAME)
        fonts.set(qn("w:hAnsi"), LATIN_FONT_NAME)
        fonts.set(qn("w:eastAsia"), FONT_NAME)
        fonts.set(qn("w:cs"), FONT_NAME)
        rpr.append(fonts)
        run.append(rpr)
        fld = OxmlElement("w:fldChar")
        fld.set(qn("w:fldCharType"), kind)
        run.append(fld)
        paragraph._p.append(run)

    add_field_char("begin")
    instruction_run = OxmlElement("w:r")
    instruction = OxmlElement("w:instrText")
    instruction.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instruction.text = ' TOC \\o "1-3" \\h \\z \\u '
    instruction_run.append(instruction)
    paragraph._p.append(instruction_run)
    add_field_char("separate")

    placeholder = paragraph.add_run("برای ایجاد فهرست مطالب، فیلد در Microsoft Word به‌روزرسانی شود.")
    set_run_font(placeholder, size=9.5, rtl=True, color="666666")
    add_field_char("end")


def _configure_toc_styles(doc) -> None:
    """استایل‌های فهرست مطالب را با فونت و جهت فارسی تنظیم می‌کند."""
    for level, size in ((1, 11), (2, 10.5), (3, 10)):
        name = f"TOC {level}"
        try:
            style = doc.styles[name]
        except KeyError:
            style = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        style.font.name = FONT_NAME
        style.font.size = Pt(size)
        style.font.bold = (level == 1)
        style.font.color.rgb = RGBColor(45, 45, 45)
        rfonts = style._element.rPr.rFonts
        rfonts.set(qn("w:ascii"), LATIN_FONT_NAME)
        rfonts.set(qn("w:hAnsi"), LATIN_FONT_NAME)
        rfonts.set(qn("w:eastAsia"), FONT_NAME)
        rfonts.set(qn("w:cs"), FONT_NAME)
        ppr = style._element.get_or_add_pPr()
        _get_or_add_ordered(ppr, "w:bidi", _PPR_ORDER).set(qn("w:val"), "1")
        _get_or_add_ordered(ppr, "w:jc", _PPR_ORDER).set(qn("w:val"), "right")
        # هم پاراگراف و هم Runهای سبک TOC صریحاً RTL هستند؛ صرفاً right-align کافی نیست.
        spr = style._element.get_or_add_rPr()
        style_rfonts = _get_or_add_ordered(spr, "w:rFonts", _RPR_ORDER)
        style_rfonts.set(qn("w:ascii"), LATIN_FONT_NAME)
        style_rfonts.set(qn("w:hAnsi"), LATIN_FONT_NAME)
        style_rfonts.set(qn("w:eastAsia"), FONT_NAME)
        style_rfonts.set(qn("w:cs"), FONT_NAME)
        _get_or_add_ordered(spr, "w:rtl", _RPR_ORDER).set(qn("w:val"), "1")
        style_lang = _get_or_add_ordered(spr, "w:lang", _RPR_ORDER)
        style_lang.set(qn("w:val"), "fa-IR")
        style_lang.set(qn("w:eastAsia"), "fa-IR")
        style_lang.set(qn("w:bidi"), "fa-IR")
        if level == 1:
            _get_or_add_ordered(spr, "w:bCs", _RPR_ORDER).set(qn("w:val"), "1")
        style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        # در پاراگراف RTL، تورفتگی باید با ویژگی منطقی w:start تعریف شود.
        # python-docx/right_indent به w:right تبدیل می‌شود و در برخی نسخه‌های
        # Word/LibreOffice در پاراگراف bidi اثر بصری ندارد؛ اینجا w:start را مستقیم می‌نویسیم.
        ppr = style._element.get_or_add_pPr()
        ind = _get_or_add(ppr, "w:ind")
        for attr in ("w:left", "w:right", "w:firstLine", "w:hanging", "w:start", "w:end"):
            ind.attrib.pop(qn(attr), None)
        start_twips = int(round(TOC_LEVEL_START_INDENT_CM[level] * 1440 / 2.54))
        ind.set(qn("w:start"), str(start_twips))
        ind.set(qn("w:end"), "0")
        style.paragraph_format.first_line_indent = None
        style.paragraph_format.space_before = Pt(1 if level > 1 else 4)
        style.paragraph_format.space_after = Pt(1)
        style.paragraph_format.line_spacing = 1.0
        style.paragraph_format.keep_together = True


def _set_paragraph_bottom_rule(paragraph, *, color: str = "000000", size: int = 12, space: int = 7) -> None:
    """خط پایانی کنترل‌شده برای بلوک عنوان جلد؛ بدون استفاده از کاراکتر خطی."""
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = _get_or_add_ordered(p_pr, "w:pBdr", _PPR_ORDER)
    bottom = _get_or_add(p_bdr, "w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), str(space))
    bottom.set(qn("w:color"), color)


def _set_section_vertical_alignment(section, value: str) -> None:
    """تنظیم موقعیت عمودی محتوای یک Section؛ Word: top/center/both/bottom."""
    node = _get_or_add(section._sectPr, "w:vAlign")
    node.set(qn("w:val"), value)


def _continue_section_identity(section) -> None:
    """هدر/فوتر را از Section قبل بگیرد و شماره صفحه را از ابتدا شروع نکند."""
    section.different_first_page_header_footer = False
    section.header.is_linked_to_previous = True
    section.footer.is_linked_to_previous = True
    inherited_page_number = section._sectPr.find(qn("w:pgNumType"))
    if inherited_page_number is not None:
        section._sectPr.remove(inherited_page_number)


def add_cover_and_toc(doc, document_title: str, metadata: dict[str, str]) -> None:
    """جلد رسمی با سلسله‌مراتب قوی‌تر و صفحه فهرست مطالب."""
    title_fa, title_en = _split_cover_title(document_title)
    page_width_cm = (
        max(PAGE_WIDTH_CM, PAGE_HEIGHT_CM)
        if PAGE_ORIENTATION == "landscape"
        else min(PAGE_WIDTH_CM, PAGE_HEIGHT_CM)
    )
    content_width = page_width_cm / 2.54 - (PAGE_MARGIN_LEFT + PAGE_MARGIN_RIGHT) / 2.54

    logos = doc.add_table(rows=1, cols=3)
    logos.alignment = WD_TABLE_ALIGNMENT.CENTER
    logos.autofit = False
    set_table_fixed_layout(logos)
    _set_table_borders_hidden(logos)
    widths = (1.25, max(1.0, content_width - 2.5), 1.25)
    for index, width in enumerate(widths):
        set_cell_width(logos.cell(0, index), width)
        set_cell_margins(logos.cell(0, index), top=55, start=55, bottom=55, end=55)
        logos.cell(0, index).vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    _add_logo(logos.cell(0, 0), LOGO_Contractor, max_width=1.15, max_height=0.82)
    _add_logo(logos.cell(0, 2), LOGO_Employer, max_width=1.15, max_height=0.82)

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(34)
    spacer.paragraph_format.space_after = Pt(14)

    p = doc.add_paragraph()
    set_paragraph_alignment(p, WD_ALIGN_PARAGRAPH.CENTER, rtl=True)
    set_paragraph_rtl(p, True)
    p.paragraph_format.space_before = Pt(5)
    p.paragraph_format.space_after = Pt(15)
    p.paragraph_format.left_indent = Inches(0.28)
    p.paragraph_format.right_indent = Inches(0.28)
    p.paragraph_format.keep_together = True
    title_size = 25.0 if len(title_fa) <= 62 else (22.0 if len(title_fa) <= 100 else 19.5)
    add_directional_text_runs(p, title_fa, font_size=title_size, bold=True, default_direction="rtl", color="111111")
    _set_paragraph_bottom_rule(p, color="000000", size=14, space=8)

    if title_en:
        p_en = doc.add_paragraph()
        set_paragraph_alignment(p_en, WD_ALIGN_PARAGRAPH.CENTER, rtl=False)
        set_paragraph_rtl(p_en, False)
        p_en.paragraph_format.space_before = Pt(0)
        p_en.paragraph_format.space_after = Pt(25)
        p_en.paragraph_format.keep_with_next = True
        r = p_en.add_run(title_en)
        set_run_font(r, font_name=LATIN_FONT_NAME, size=12, bold=True, rtl=False, color="333333")
    else:
        p.paragraph_format.space_after = Pt(32)

    label_map = (
        ("code", "کد سند"),
        ("revision", "شماره ویرایش"),
        ("date", "تاریخ تصویب"),
        ("owner", "واحد متولی"),
        ("employer", "کارفرما"),
        ("contractor", "شرکت مجری"),
    )
    fields = [(label, metadata[key]) for key, label in label_map if metadata.get(key)]
    if fields:
        table = doc.add_table(rows=len(fields) + 1, cols=2)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        set_table_fixed_layout(table)
        set_table_borders(table, color="000000", size=8)
        bidi = _get_or_add(table._tbl.tblPr, "w:bidiVisual")
        bidi.set(qn("w:val"), "1")

        header_cell = table.cell(0, 0).merge(table.cell(0, 1))
        set_cell_margins(header_cell, top=100, start=110, bottom=100, end=110)
        set_cell_shading(header_cell, "222222")
        header_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        header_p = header_cell.paragraphs[0]
        style_paragraph(header_p, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=0, line_spacing=1.0, rtl=True)
        add_directional_text_runs(header_p, "شناسنامه سند", font_size=10.5, bold=True, default_direction="rtl", color="FFFFFF")

        label_width = 1.62
        value_width = content_width - label_width
        for row_index, (label, value) in enumerate(fields, start=1):
            row = table.rows[row_index]
            set_row_cant_split(row)
            label_cell, value_cell = row.cells
            set_cell_width(label_cell, label_width)
            set_cell_width(value_cell, value_width)
            for cell in (label_cell, value_cell):
                set_cell_margins(cell, top=100, start=115, bottom=100, end=115)
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            set_cell_shading(label_cell, "E7E7E7")
            for cell, text_value, bold in ((label_cell, label, True), (value_cell, value, False)):
                paragraph = cell.paragraphs[0]
                style_paragraph(paragraph, align=WD_ALIGN_PARAGRAPH.RIGHT, space_before=0, space_after=0, line_spacing=1.0, rtl=True)
                add_directional_text_runs(paragraph, text_value, font_size=10.0, bold=bold, default_direction="rtl")

    # جلد اصلی فاقد سربرگ/پابرگ است؛ فهرست در صفحه بعد آغاز می‌شود.
    doc.add_page_break()

    _configure_toc_styles(doc)
    toc_title = doc.add_paragraph()
    set_paragraph_alignment(toc_title, WD_ALIGN_PARAGRAPH.RIGHT, rtl=True)
    set_paragraph_rtl(toc_title, True)
    toc_title.paragraph_format.space_after = Pt(14)
    title_run = toc_title.add_run("فهرست مطالب")
    set_run_font(title_run, size=16, bold=True, rtl=True, color="111111")

    toc_paragraph = doc.add_paragraph()
    _set_toc_field(toc_paragraph)
    doc.add_page_break()

def add_appendix_separator_page(doc, heading_text: str, metadata: dict[str, str]) -> None:
    """کاور پیوست در صفحه‌ای مستقل با تراز عمودی و افقی واقعی در مرکز."""
    cover_section = doc.add_section(WD_SECTION.NEW_PAGE)
    _continue_section_identity(cover_section)
    _set_section_vertical_alignment(cover_section, "center")

    # جدول تک‌سلولی با ارتفاع دقیق، راه‌حل سازگارتر از space_before بزرگ است؛
    # هم Word و هم موتورهای نمایش DOCX محتوای سلول را عموداً در مرکز قرار می‌دهند.
    cover_table = doc.add_table(rows=1, cols=1)
    cover_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    cover_table.autofit = False
    set_table_fixed_layout(cover_table)
    _set_table_borders_hidden(cover_table)
    page_width_cm = (
        max(PAGE_WIDTH_CM, PAGE_HEIGHT_CM)
        if PAGE_ORIENTATION == "landscape"
        else min(PAGE_WIDTH_CM, PAGE_HEIGHT_CM)
    )
    content_width = page_width_cm / 2.54 - (PAGE_MARGIN_LEFT + PAGE_MARGIN_RIGHT) / 2.54
    cell = cover_table.cell(0, 0)
    set_cell_width(cell, content_width)
    set_cell_margins(cell, top=0, start=80, bottom=0, end=80)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    row = cover_table.rows[0]
    row.height = Inches(8.65)
    row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY
    set_row_cant_split(row)

    title = cell.paragraphs[0]
    title.style = doc.styles["Heading 1"]
    set_paragraph_alignment(title, WD_ALIGN_PARAGRAPH.CENTER, rtl=True)
    set_paragraph_rtl(title, True)
    title.paragraph_format.space_before = Pt(0)
    title.paragraph_format.space_after = Pt(18)
    title.paragraph_format.keep_with_next = True
    title.paragraph_format.keep_together = True
    add_directional_text_runs(title, "پیوست", font_size=44, bold=True, default_direction="rtl", color="111111")

    subtitle = re.sub(r"^\s*[0-9۰-۹٠-٩]+\s*[.)٫]\s*", "", heading_text.strip())
    subtitle = re.sub(r"^پیوست(?:‌ها|ها)\s*[:：]?\s*", "", subtitle).strip()
    if subtitle:
        p = cell.add_paragraph()
        set_paragraph_alignment(p, WD_ALIGN_PARAGRAPH.CENTER, rtl=True)
        set_paragraph_rtl(p, True)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.keep_with_next = True
        add_directional_text_runs(p, subtitle, font_size=17, bold=True, default_direction="rtl", color="333333")

    code = metadata.get("code", "")
    revision = metadata.get("revision", "")
    if code or revision:
        p = cell.add_paragraph()
        set_paragraph_alignment(p, WD_ALIGN_PARAGRAPH.CENTER, rtl=True)
        set_paragraph_rtl(p, True)
        p.paragraph_format.space_before = Pt(24)
        p.paragraph_format.space_after = Pt(0)
        info = "  |  ".join(x for x in (f"کد سند: {code}" if code else "", f"ویرایش: {revision}" if revision else "") if x)
        add_directional_text_runs(p, info, font_size=10.5, default_direction="rtl", color="333333")

    # Section بعدی مجدداً از بالای محدوده متن آغاز می‌شود.
    body_section = doc.add_section(WD_SECTION.NEW_PAGE)
    _continue_section_identity(body_section)
    _set_section_vertical_alignment(body_section, "top")

def _is_appendix_heading(heading_text: str) -> bool:
    normalized = heading_text.replace("ي", "ی").replace("ك", "ک").replace("‌", "")
    return bool(re.match(r"^\s*(?:[0-9۰-۹٠-٩]+\s*[.)٫]\s*)?پیوستها?\b", normalized)) or normalized.lstrip().startswith("پیوست‌ها")


# =============================================================================
# 5. فرمول‌های LaTeX
# =============================================================================

# گزارش فرمول‌ها برای جلوگیری از شکست بی‌صدای تبدیل سند
MATH_CONVERSION_REPORT: list[dict[str, Any]] = []
MARKDOWN_MATH_WARNINGS: list[str] = []
STRICT_MATH_MODE = False


def _unescaped_double_dollar_positions(line: str) -> list[int]:
    """موقعیت delimiterهای $$ را بدون شمردن delimiterهای escapeشده برمی‌گرداند."""
    return [match.start() for match in re.finditer(r"(?<!\\)\$\$(?!\$)", line)]


def isolate_display_math_blocks(markdown_text: str) -> str:
    """بلوک‌های $$...$$ را از پاراگراف‌های مجاور جدا می‌کند.

    Markdown parser عمومی مورد استفاده مبدل، افزونه TeX Math ندارد؛ در نتیجه
    اگر یک بلوک Display Math بدون خط خالی پس از متن بیاید، ممکن است همراه همان
    پاراگراف parse شود. این مرحله فقط delimiterهایی را که در ابتدای خط
    (با حداکثر سه فاصله تورفتگی) هستند جدا می‌کند و بلوک‌های fenced code را
    کاملاً دست‌نخورده می‌گذارد.

    متن LaTeX تغییر نمی‌کند؛ فقط در صورت نیاز، خط خالی ساختاری اضافه می‌شود.
    فرمول‌های نامتوازن به‌جای حذف یا اصلاح حدسی، حفظ و در گزارش ثبت می‌شوند.
    """
    MARKDOWN_MATH_WARNINGS.clear()
    lines = markdown_text.splitlines()
    output: list[str] = []

    in_fence = False
    fence_char: str | None = None
    fence_length = 0
    i = 0

    def append_blank_if_needed() -> None:
        if output and output[-1].strip():
            output.append("")

    while i < len(lines):
        line = lines[i]

        # بلوک‌های کد fenced باید از تشخیص $$ مستثنا باشند.
        fence_open = re.match(r"^ {0,3}(`{3,}|~{3,})(.*)$", line)
        if not in_fence and fence_open:
            in_fence = True
            fence_char = fence_open.group(1)[0]
            fence_length = len(fence_open.group(1))
            output.append(line)
            i += 1
            continue

        if in_fence:
            output.append(line)
            fence_close = re.match(r"^ {0,3}(`+|~+)\s*$", line)
            if (
                fence_close
                and fence_close.group(1)[0] == fence_char
                and len(fence_close.group(1)) >= fence_length
            ):
                in_fence = False
                fence_char = None
                fence_length = 0
            i += 1
            continue

        # فقط $$ در ابتدای خط (با حداکثر ۳ فاصله) Display Math محسوب می‌شود.
        opening = re.match(r"^( {0,3})\$\$(?!\$)", line)
        if not opening:
            output.append(line)
            i += 1
            continue

        append_blank_if_needed()
        open_end = opening.end()

        # حالت تک‌خطی: $$ formula $$
        same_line_closers = [
            pos for pos in _unescaped_double_dollar_positions(line)
            if pos >= open_end
        ]
        if same_line_closers:
            close_pos = same_line_closers[0]
            output.append(line[:close_pos + 2])
            trailing = line[close_pos + 2:]
            if trailing.strip():
                output.append("")
                output.append(trailing.lstrip())
            output.append("")
            i += 1
            continue

        # حالت چندخطی: $$ در یک خط و delimiter پایانی در خط بعد.
        output.append(line)
        i += 1
        closed = False
        while i < len(lines):
            current = lines[i]
            positions = _unescaped_double_dollar_positions(current)
            if positions:
                close_pos = positions[0]
                output.append(current[:close_pos + 2])
                trailing = current[close_pos + 2:]
                if trailing.strip():
                    output.append("")
                    output.append(trailing.lstrip())
                output.append("")
                i += 1
                closed = True
                break
            output.append(current)
            i += 1

        if not closed:
            MARKDOWN_MATH_WARNINGS.append(
                f"بلوک فرمول Display با delimiter باز $$ بسته نشده است؛ متن از محل شروع حفظ شد (نزدیک خط {i})."
            )

    return "\n".join(output)


def normalize_math(latex: str) -> str:

    latex = sanitize_xml_compatible_text(latex).strip().translate(PERSIAN_DIGITS)

    latex = re.sub(
        r"\\ge(?![A-Za-z])",
        r"\\geq",
        latex,
    )

    latex = re.sub(
        r"\\le(?![A-Za-z])",
        r"\\leq",
        latex,
    )

    latex = re.sub(
        r"(?<!\\)%",
        r"\\%",
        latex,
    )

    latex = latex.replace(
        r"\operatorname{",
        r"\mathrm{",
    )

    latex = re.sub(
        r"\\text\{([^{}]*)\}",
        r"\\mathrm{\1}",
        latex,
    )

    latex = latex.replace(
        r"\text{",
        r"\mathrm{",
    )

    return latex


def _extract_omml_from_pandoc(latex: str, work_dir: Path, *, use_persistent_cache: bool = True):
    """
    تبدیل LaTeX به Office Math Markup Language با Pandoc.
    خروجی در Word یک معادله بومی و قابل ویرایش است، نه تصویر.
    """
    pandoc = shutil.which("pandoc")
    if not pandoc:
        raise RuntimeError(
            "برای تولید فرمول بومی Word، نصب Pandoc الزامی است. "
            "Pandoc را نصب کنید و مطمئن شوید دستور pandoc در PATH ویندوز قابل اجراست."
        )

    normalized = normalize_math(latex)
    cache_key = hashlib.sha256(normalized.encode("utf-8")).hexdigest()
    cache_file = work_dir / f"omml_{cache_key}.xml"

    if cache_file.exists():
        return etree.fromstring(cache_file.read_bytes())

    persistent_file = None
    if ENABLE_PERSISTENT_MATH_CACHE and use_persistent_cache:
        try:
            exe = Path(pandoc).resolve()
            stamp = exe.stat()
            fingerprint = hashlib.sha256(f"omml-v2|{exe}|{stamp.st_size}|{stamp.st_mtime_ns}".encode()).hexdigest()[:20]
            persistent_file = MATH_CACHE_DIR / fingerprint / cache_file.name
            if persistent_file.exists():
                cached = etree.fromstring(persistent_file.read_bytes(), parser=etree.XMLParser(resolve_entities=False, no_network=True))
                if cached.tag == "{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath":
                    cache_file.write_bytes(etree.tostring(cached))
                    return cached
        except (OSError, etree.XMLSyntaxError):
            pass
    source_file = work_dir / f"math_{cache_key}.md"
    docx_file = work_dir / f"math_{cache_key}.docx"

    # Pandoc، فرمول LaTeX را مستقیماً به ساختار OMML تبدیل می‌کند.
    source_file.write_text(f"$$\n{normalized}\n$$\n", encoding="utf-8")

    result = subprocess.run(
        [
            pandoc,
            str(source_file),
            "--from=markdown+tex_math_dollars",
            "--to=docx",
            "--output",
            str(docx_file),
        ],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
        timeout=PANDOC_TIMEOUT_SECONDS,
    )

    if result.returncode != 0 or not docx_file.exists():
        raise RuntimeError(
            "تبدیل فرمول به معادله بومی Word ناموفق بود: "
            + (result.stderr.strip() or result.stdout.strip())
        )

    with zipfile.ZipFile(docx_file, "r") as archive:
        document_xml = etree.fromstring(archive.read("word/document.xml"))

    ns = {
        "m": "http://schemas.openxmlformats.org/officeDocument/2006/math"
    }
    math_nodes = document_xml.xpath(".//m:oMath", namespaces=ns)

    if not math_nodes:
        raise RuntimeError(
            f"Pandoc برای عبارت زیر معادله OMML تولید نکرد: {latex}"
        )

    # عنصر oMath را جداگانه ذخیره می‌کنیم تا هم در متن و هم در سلول جدول قابل درج باشد.
    node = copy.deepcopy(math_nodes[0])
    data = etree.tostring(node, encoding="utf-8", xml_declaration=True)
    cache_file.write_bytes(data)
    if persistent_file is not None:
        temp_name = None
        try:
            persistent_file.parent.mkdir(parents=True, exist_ok=True)
            with tempfile.NamedTemporaryFile(dir=persistent_file.parent, delete=False) as handle:
                temp_name = handle.name
                handle.write(data)
            os.replace(temp_name, persistent_file)
        except OSError:
            pass
        finally:
            if temp_name is not None:
                try:
                    Path(temp_name).unlink(missing_ok=True)
                except OSError:
                    pass
    return node


def _apply_math_font(math_node) -> None:
    """تنظیم فونت اجزای متنی معادله، بدون تبدیل معادله به تصویر."""
    ns = {"m": "http://schemas.openxmlformats.org/officeDocument/2006/math"}
    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    for run in math_node.xpath(".//m:r", namespaces=ns):
        rpr = run.find(f"{{{ns['m']}}}rPr")
        if rpr is None:
            rpr = etree.Element(f"{{{ns['m']}}}rPr")
            run.insert(0, rpr)

        # متن و نمادهای ریاضی با فونت استاندارد ریاضی Word باقی می‌مانند.
        # نام‌گذاری متغیرها و متن‌های لاتین با Times New Roman تنظیم می‌شود.
        rfonts = rpr.find(f"{{{w_ns}}}rFonts")
        if rfonts is None:
            rfonts = etree.SubElement(rpr, f"{{{w_ns}}}rFonts")

        rfonts.set(f"{{{w_ns}}}ascii", LATIN_FONT_NAME)
        rfonts.set(f"{{{w_ns}}}hAnsi", LATIN_FONT_NAME)
        rfonts.set(f"{{{w_ns}}}eastAsia", FONT_NAME)
        rfonts.set(f"{{{w_ns}}}cs", FONT_NAME)


def add_formula(
    paragraph,
    latex: str,
    work_dir: Path,
    *,
    display: bool = False,
    max_width_inches: float | None = None,
) -> bool:
    """درج معادله OMML؛ در شکست، LaTeX را به‌صورت متن حفظ و خطا را ثبت می‌کند.

    در حالت عادی شکست یک فرمول، کل سند را از بین نمی‌برد. هیچ‌گاه برای
    fallback از تصویر استفاده نمی‌شود. با --strict-math می‌توان رفتار سخت‌گیرانه
    قبلی را فعال کرد تا شکست هر فرمول کل تبدیل را متوقف کند.
    """
    try:
        math_node = _extract_omml_from_pandoc(latex, work_dir)
        _apply_math_font(math_node)
        paragraph._p.append(math_node)
        return True

    except Exception as exc:
        error_text = str(exc)
        MATH_CONVERSION_REPORT.append({
            "latex": latex,
            "display": display,
            "error": error_text,
        })

        if STRICT_MATH_MODE:
            raise RuntimeError(
                f"درج فرمول بومی Word ناموفق بود.\nفرمول: {latex}\nعلت: {error_text}"
            ) from exc

        # حفظ قابل مشاهده عبارت منبع؛ نه تصویر و نه حذف خاموش فرمول.
        if display:
            fallback_text = f"[OMML conversion failed; LaTeX source preserved]  {latex}"
        else:
            fallback_text = rf"\({latex}\)"

        add_directional_text_runs(
            paragraph,
            fallback_text,
            font_name=CODE_FONT,
            font_size=max(8.0, BODY_FONT_SIZE - 1.0),
            color="9C0006",
            default_direction="ltr",
        )
        return False


INLINE_MATH_RE = re.compile(
    # علامت دلار نباید بخشی از delimiter دو‌دلاری Display Math یا escape باشد.
    r"(?<![$\\])\$(?!\$)([^\n]+?)(?<![$\\])\$(?!\$)",
    re.DOTALL,
)


def _protect_inline_latex(state, silent: bool) -> bool:
    """Consume a complete inline math span before Markdown emphasis/escapes.

    Keep it in the surrounding text token so existing BiDi and bracket handling
    can render it as OMML. Backticks and escaped opening dollars are consumed by
    their own Markdown rules; standalone display math uses the existing block path.
    """
    # Keep a literal escaped dollar distinguishable until the text renderer.
    if state.src.startswith(r"\$", state.pos) and state.pos + 2 <= state.posMax:
        if not silent:
            state.pending += r"\$"
        state.pos += 2
        return True
    if state.src[state.pos] != "$":
        return False
    match = INLINE_MATH_RE.match(state.src, state.pos, state.posMax)
    if match is None or "\n" in match.group(1):
        return False
    if not silent:
        state.pending += match.group(0)
    state.pos = match.end()
    return True


def _extract_inline_math_brackets(
    text: str,
    cursor: int,
    match_start: int,
    match_end: int,
) -> tuple[int, int, str, str]:
    """Find balanced brackets directly enclosing an inline math span.

    Inline OMML is a separate object in a Word paragraph. Parentheses left in
    ordinary RTL text runs on either side of that object can be reordered by
    BiDi. The caller moves the paired delimiters into explicit LTR isolate runs
    around the OMML object. The delimiters remain ordinary text glyphs, avoiding
    inconsistent delimiter rendering by Word/LibreOffice math engines.

    Returns (text_before_end, text_after_start, opening_chars, closing_chars).
    Only balanced, directly adjacent delimiter pairs are consumed. Nested
    parentheses/brackets/braces are supported; punctuation stays in the source.
    """
    opening_to_closing = {"(": ")", "[": "]", "{": "}"}
    open_start = match_start
    while open_start > cursor and text[open_start - 1] in opening_to_closing:
        open_start -= 1

    close_end = match_end
    while close_end < len(text) and text[close_end] in {")", "]", "}"}:
        close_end += 1

    openers = text[open_start:match_start]
    closers = text[match_end:close_end]
    expected = "".join(opening_to_closing[ch] for ch in reversed(openers))
    if not openers or closers != expected:
        return match_start, match_end, "", ""

    return open_start, close_end, openers, closers


def _add_inline_math_delimiter_run(
    paragraph,
    value: str,
    *,
    font_size: float,
    bold: bool | None,
    italic: bool | None,
    color: str | None,
    code: bool,
    isolate_start: bool = False,
    isolate_end: bool = False,
) -> None:
    """Add plain bracket glyphs in explicit LTR runs around an inline OMML object.

    The legacy isolate flags are retained for call-site compatibility but do
    not write Unicode control characters into the document.
    """
    content = _strip_bidi_isolate_controls(value)
    if not content:
        return
    run = paragraph.add_run(content)
    set_run_font(
        run,
        font_name=CODE_FONT if code else LATIN_FONT_NAME,
        size=font_size,
        bold=bold,
        italic=italic,
        rtl=False,
        color=color,
    )


def add_text_with_math(
    paragraph,
    text: str,
    work_dir: Path,
    *,
    bold: bool | None = None,
    italic: bool | None = None,
    code: bool = False,
    font_size=BODY_FONT_SIZE,
    color: str | None = None,
    max_formula_width: float | None = None,
    default_direction: str = "rtl",
) -> None:

    cursor = 0

    for match in INLINE_MATH_RE.finditer(text):
        before_end, after_start, opening_chars, closing_chars = _extract_inline_math_brackets(
            text, cursor, match.start(), match.end()
        )
        before = text[cursor:before_end].replace(r"\$", "$")
        if before:
            add_directional_text_runs(
                paragraph,
                before,
                font_size=font_size,
                bold=bold,
                italic=italic,
                color=color,
                font_name=CODE_FONT if code else None,
                default_direction="ltr" if code else default_direction,
            )

        if opening_chars:
            # If explicit brackets surround the formula, the opening delimiter
            # starts the LTR isolate and the closing delimiter closes it below.
            _add_inline_math_delimiter_run(
                paragraph,
                opening_chars,
                font_size=font_size,
                bold=bold,
                italic=italic,
                color=color,
                code=code,
                isolate_start=True,
            )
        else:
            # An unbracketed inline OMML object also needs an explicit LTR scope.
            # Without it, adjacent RTL punctuation (especially a final full stop)
            # can be visually attached to the wrong side of the math object.
            _add_inline_math_delimiter_run(
                paragraph,
                "",
                font_size=font_size,
                bold=bold,
                italic=italic,
                color=color,
                code=code,
                isolate_start=True,
            )

        add_formula(
            paragraph,
            match.group(1),
            work_dir,
            max_width_inches=max_formula_width,
        )

        if closing_chars:
            _add_inline_math_delimiter_run(
                paragraph,
                closing_chars,
                font_size=font_size,
                bold=bold,
                italic=italic,
                color=color,
                code=code,
                isolate_end=True,
            )
        else:
            _add_inline_math_delimiter_run(
                paragraph,
                "",
                font_size=font_size,
                bold=bold,
                italic=italic,
                color=color,
                code=code,
                isolate_end=True,
            )

        cursor = after_start

    after = text[cursor:].replace(r"\$", "$")
    if after:
        add_directional_text_runs(
            paragraph,
            after,
            font_size=font_size,
            bold=bold,
            italic=italic,
            color=color,
            font_name=CODE_FONT if code else None,
            default_direction="ltr" if code else default_direction,
        )


def set_run_shading(run, fill: str = "EEF1F5") -> None:
    """پس‌زمینه ملایم برای یک Run، بدون استفاده از Highlight رنگی Word."""
    r_pr = run._element.get_or_add_rPr()
    shd = _get_or_add_ordered(r_pr, "w:shd", _RPR_ORDER)
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill)


def _set_paragraph_xml_flag(p_element, tag: str, value: bool = True) -> None:
    """تنظیم یک پرچم pPr روی پاراگراف XML، با رعایت ترتیب عناصر Word."""
    p_pr = p_element.find(qn("w:pPr"))
    if p_pr is None:
        p_pr = OxmlElement("w:pPr")
        p_element.insert(0, p_pr)
    element = _get_or_add_ordered(p_pr, tag, _PPR_ORDER)
    element.set(qn("w:val"), "1" if value else "0")


def _xml_paragraph_text(p_element) -> str:
    return "".join(p_element.xpath(".//w:t/text()"))


def _prepare_previous_content_for_next_block(doc, max_chars: int = 1200) -> bool:
    """عنوان، کپشن و توضیح کوتاه قبل از نمودار/جدول را به بلوک بعدی متصل می‌کند.

    حداکثر چهار پاراگراف کوتاهِ متوالی بررسی می‌شود. اگر Heading در همین زنجیره
    باشد، همه متن‌های بین Heading و نمودار نیز به زنجیره keepNext افزوده می‌شوند؛
    در نتیجه هنگام انتقال نمودار، عنوان و توضیح مقدماتی روی صفحه قبل置 نمی‌مانند.
    """
    children = list(doc._element.body)
    for node in reversed(children):
        if node.tag == qn("w:sectPr"):
            continue
        if node.tag != qn("w:p") or node.xpath("./w:pPr/w:sectPr|.//w:drawing|.//m:oMath|.//w:br[@w:type='page']"):
            break
        text = _xml_paragraph_text(node).strip()
        if not text:
            continue
        # A heading already has native keepNext. Bind explicit captions, not an
        # arbitrary introductory or list paragraph to a potentially tall block.
        if _is_heading_paragraph_xml(node) or _is_table_caption_paragraph_xml(node):
            _set_paragraph_xml_flag(node, "w:keepLines", True)
            _set_paragraph_xml_flag(node, "w:keepNext", True)
            return True
        break
    return False


def _is_table_caption_paragraph_xml(p_element) -> bool:
    """تشخیص عنوان/کپشن صریح جدول در پاراگرافی که بلافاصله پیش از جدول آمده است."""
    text = _xml_paragraph_text(p_element).strip()
    if not text:
        return False
    return bool(re.match(
        r"^\s*(?:جدول|table|شکل|نمودار|تصویر|figure|chart)\s*"
        r"(?:شماره\s*)?[0-9۰-۹٠-٩]+(?:[.٫-][0-9۰-۹٠-٩]+)*\s*[:：.)-]?",
        text,
        re.IGNORECASE,
    ))


def _prepare_previous_content_for_table(doc, max_headings: int = 5) -> list:
    """زنجیره عنوان‌ها و متن کوتاهِ واقعاً وابسته به جدول را به جدول متصل می‌کند.

    نسخه قبلی فقط وقتی عمل می‌کرد که آخرین پاراگراف پیش از جدول خودش Heading
    یا Caption باشد. اگر یک توضیح کوتاه بین Heading و جدول قرار می‌گرفت، زنجیره
    اصلاً شناسایی نمی‌شد. این نسخه نزدیک‌ترین زنجیره را با پنجره و سقف طول محدود
    پیدا می‌کند و از عبور از پاراگراف بلند، جدول قبلی یا Section Break خودداری
    می‌کند.
    """
    # Keep only adjacent explicit captions/headings. Do not bind list items,
    # prior images, explanatory prose or unrelated blank spacers to the table.
    selected = []
    for node in reversed(list(doc._element.body)):
        if node.tag == qn("w:sectPr"):
            continue
        if node.tag != qn("w:p") or node.xpath("./w:pPr/w:sectPr|.//w:drawing|.//m:oMath|.//w:br[@w:type='page']"):
            break
        if not _xml_paragraph_text(node).strip():
            break
        if not (_is_heading_paragraph_xml(node) or _is_table_caption_paragraph_xml(node)):
            break
        selected.append(node)
        if len(selected) >= max_headings:
            break
    # Attach a single short introduction only when bounded by a real heading
    # and an explicit table caption; stop at unrelated paragraphs and lists.
    if selected and _is_table_caption_paragraph_xml(selected[0]):
        children = list(doc._element.body)
        idx = children.index(selected[-1])
        if idx >= 2:
            intro, heading = children[idx-1], children[idx-2]
            if (intro.tag == heading.tag == qn("w:p")
                    and 0 < len(_xml_paragraph_text(intro).strip()) <= 280
                    and not intro.xpath("./w:pPr/w:numPr|./w:pPr/w:sectPr|.//w:drawing|.//m:oMath|.//w:br[@w:type='page']")
                    and _is_heading_paragraph_xml(heading)):
                selected.extend((intro, heading))
    for node in selected:
        _set_paragraph_xml_flag(node, "w:keepLines", True)
        _set_paragraph_xml_flag(node, "w:keepNext", True)
    return list(reversed(selected))


def _paragraph_style_id_from_xml(p_element) -> str:
    """شناسه Style پاراگراف را مستقیماً از OOXML می‌خواند."""
    p_pr = p_element.find(qn("w:pPr"))
    if p_pr is None:
        return ""
    style = p_pr.find(qn("w:pStyle"))
    return style.get(qn("w:val"), "") if style is not None else ""


def _is_heading_paragraph_xml(p_element) -> bool:
    """تشخیص Heading واقعی Word بدون اتکا به متن یا شماره عنوان."""
    style_id = _paragraph_style_id_from_xml(p_element)
    return style_id.startswith(("Heading", "عنوان"))


def _collect_wide_table_preamble(
    doc,
    *,
    max_total_chars: int = 1800,
    max_content_paragraphs: int = 6,
    max_single_paragraph_chars: int = 900,
) -> list:
    """جمع‌آوری زنجیره معنایی کوتاه پیش از جدول عریض.

    اگر Heading نزدیک و چند پاراگراف کوتاه توضیحی قبل از جدول وجود داشته باشد،
    همه آن‌ها با هم به Section افقی منتقل می‌شوند. در غیر این صورت فقط زنجیره
    صریح keepNext (معمولاً عنوان جدول) منتقل می‌شود. از عبور از جدول قبلی،
    پاراگراف بلند یا محتوای نامرتبط جلوگیری می‌شود.
    """
    children = list(doc._element.body)
    last_idx = None

    # آخرین پاراگراف محتوایی پس از آخرین جدول، همان نزدیک‌ترین عنوان/کپشن است.
    for idx in range(len(children) - 1, -1, -1):
        node = children[idx]
        if node.tag == qn("w:tbl"):
            break
        if node.tag == qn("w:p"):
            p_pr = node.find(qn("w:pPr"))
            if p_pr is not None and p_pr.find(qn("w:sectPr")) is not None:
                break
            if _xml_paragraph_text(node).strip():
                last_idx = idx
                break

    if last_idx is None:
        return []

    # ابتدا نزدیک‌ترین Heading را در یک پنجره محدود جست‌وجو می‌کنیم.
    heading_idx = None
    total_chars = 0
    content_count = 0
    physical_count = 0
    for idx in range(last_idx, -1, -1):
        node = children[idx]
        if node.tag != qn("w:p"):
            break
        p_pr = node.find(qn("w:pPr"))
        if p_pr is not None and p_pr.find(qn("w:sectPr")) is not None:
            break
        physical_count += 1
        if physical_count > 12:
            break
        text = _xml_paragraph_text(node).strip()
        if text:
            content_count += 1
            total_chars += len(text)
            if (
                len(text) > max_single_paragraph_chars
                or content_count > max_content_paragraphs
                or total_chars > max_total_chars
            ):
                break
            if _is_heading_paragraph_xml(node):
                heading_idx = idx
                break

    if heading_idx is not None:
        candidate = children[heading_idx:last_idx + 1]
        if (
            all(node.tag == qn("w:p") for node in candidate)
            and sum(len(_xml_paragraph_text(node).strip()) for node in candidate) <= max_total_chars
            and sum(bool(_xml_paragraph_text(node).strip()) for node in candidate) <= max_content_paragraphs
        ):
            for node in candidate:
                _set_paragraph_xml_flag(node, "w:keepLines", True)
                _set_paragraph_xml_flag(node, "w:keepNext", True)
            return candidate

    # Fallback ایمن: فقط پاراگراف آخر و زنجیره‌ای که قبلاً صریحاً به آن متصل بوده.
    start_idx = last_idx
    while start_idx > 0:
        prev = children[start_idx - 1]
        if prev.tag != qn("w:p"):
            break
        prev_ppr = prev.find(qn("w:pPr"))
        if prev_ppr is not None and prev_ppr.find(qn("w:sectPr")) is not None:
            break
        prev_text = _xml_paragraph_text(prev).strip()
        prev_ppr = prev.find(qn("w:pPr"))
        prev_keep = prev_ppr.find(qn("w:keepNext")) if prev_ppr is not None else None
        if not prev_text or prev_keep is not None:
            start_idx -= 1
        else:
            break

    fallback = [node for node in children[start_idx:last_idx + 1] if node.tag == qn("w:p")]
    for node in fallback:
        _set_paragraph_xml_flag(node, "w:keepLines", True)
        _set_paragraph_xml_flag(node, "w:keepNext", True)
    return fallback


def _compact_last_section_break_paragraph(doc) -> None:
    """پاراگراف لنگر Section Break را کم‌ارتفاع می‌کند تا صفحه خالی نسازد.

    python-docx برای Section Break یک پاراگراف مستقل درج می‌کند. پس از جدول
    عریض، این پاراگراف ممکن است به‌علت اشغال فضای انتهای صفحه به صفحه Landscape
    بعدی رانده شود و آن صفحه را خالی باقی بگذارد. ارتفاع دقیق ۱ پوینت و فاصله صفر
    فضای موردنیاز لنگر را حداقلی می‌کند؛ خود Section Break و نوع شروع صفحه حفظ می‌شود.
    """
    for paragraph in reversed(doc.paragraphs):
        p_pr = paragraph._p.find(qn("w:pPr"))
        if p_pr is None or p_pr.find(qn("w:sectPr")) is None:
            continue
        fmt = paragraph.paragraph_format
        fmt.space_before = Pt(0)
        fmt.space_after = Pt(0)
        fmt.line_spacing = Pt(1)
        fmt.keep_together = False
        fmt.keep_with_next = False
        fmt.widow_control = False
        for run in paragraph.runs:
            run.font.size = Pt(1)
        return


def _relocate_preceding_caption_after_section_break(doc, moving_nodes: list) -> None:
    """انتقال زنجیره عنوان/توضیح به بعد از Section Break تازه‌ساخته‌شده."""
    if not moving_nodes:
        return
    body = doc._element.body
    break_paragraph = None
    for node in reversed(list(body)):
        if node.tag != qn("w:p"):
            continue
        p_pr = node.find(qn("w:pPr"))
        if p_pr is not None and p_pr.find(qn("w:sectPr")) is not None:
            break_paragraph = node
            break
    if break_paragraph is None:
        return
    for node in moving_nodes:
        if node.getparent() is body:
            body.remove(node)
    insert_at = body.index(break_paragraph) + 1
    for offset, node in enumerate(moving_nodes):
        body.insert(insert_at + offset, node)


def _mark_table_rows_unsplittable(table_element) -> None:
    """جلوگیری از شکستن یک ردیف جدول میان دو صفحه."""
    for row in table_element.findall(qn("w:tr")):
        tr_pr = row.find(qn("w:trPr"))
        if tr_pr is None:
            tr_pr = OxmlElement("w:trPr")
            row.insert(0, tr_pr)
        cant_split = tr_pr.find(qn("w:cantSplit"))
        if cant_split is None:
            cant_split = OxmlElement("w:cantSplit")
            tr_pr.append(cant_split)
        cant_split.set(qn("w:val"), "1")


def _finalize_compact_layout_block(
    doc, start_child_count: int, source_line_count: int, *, atomic_rows: bool = False
) -> None:
    """زنجیره Keep برای نمودارهای جمع‌وجور و بلوک‌های ساختاری.

    در بلوک‌های کوچک، پاراگراف‌ها و جدول‌های پیاپی به هم متصل می‌شوند تا اگر
    در فضای باقیمانده صفحه جا نشدند، یکپارچه به صفحه بعد منتقل شوند. ساختارهای
    بزرگ همچنان امکان شکستن کنترل‌شده دارند؛ ردیف‌های جدول و خطوط پاراگراف
    در هر دو حالت از شکست نامناسب محافظت می‌شوند.
    """
    body = doc._element.body
    children = list(body)
    effective_start = max(0, start_child_count - 1) if children and children[-1].tag == qn("w:sectPr") else start_child_count
    added = [node for node in children[effective_start:] if node.tag in {qn("w:p"), qn("w:tbl")}]
    if not added:
        return

    # حذف پاراگراف خالی انتهایی از زنجیره؛ این پاراگراف فقط فاصله بصری است.
    chain_nodes = list(added)
    while chain_nodes and chain_nodes[-1].tag == qn("w:p") and not _xml_paragraph_text(chain_nodes[-1]).strip():
        chain_nodes.pop()

    # تخمین محافظه‌کارانه اندازه: نمودارهای خیلی بلند نباید به یک زنجیره غیرقابل‌شکست تبدیل شوند.
    compact = source_line_count <= 42 and len(chain_nodes) <= 55

    for index, node in enumerate(chain_nodes):
        has_following = index < len(chain_nodes) - 1
        if node.tag == qn("w:p"):
            _set_paragraph_xml_flag(node, "w:keepLines", True)
            if compact and has_following:
                _set_paragraph_xml_flag(node, "w:keepNext", True)
        elif node.tag == qn("w:tbl"):
            # در نمودارهای چندبخشی هر ردیف/لایه یک واحد بصری است؛ در بلوک کوتاه
            # تک‌جدولی نیز ردیف واحد نباید به دو صفحه شکسته شود. کد طولانی آزاد می‌ماند.
            row_count = len(node.findall(qn("w:tr")))
            if atomic_rows or compact or row_count > 1:
                _mark_table_rows_unsplittable(node)
            # پاراگراف پایانی آخرین سلول، جدول را به بلوک بعدی در همان نمودار متصل می‌کند.
            if compact and has_following:
                paragraphs = node.xpath("./w:tr[last()]/w:tc[last()]//w:p")
                if paragraphs:
                    _set_paragraph_xml_flag(paragraphs[-1], "w:keepLines", True)
                    _set_paragraph_xml_flag(paragraphs[-1], "w:keepNext", True)


DIAGRAM_BOOKMARK_COUNTER = 0


def _mark_diagram_block_for_pagination(doc, start_child_count: int) -> str | None:
    """برای بلوک نمودار یک Bookmark با لنگر مستقل پیش از کل بلوک می‌سازد.

    لنگر یک پاراگراف تقریباً بدون ارتفاع است؛ Word می‌تواند PageBreakBefore را
    روی آن اعمال کند، بنابراین شکست صفحه داخل اولین سلول جدول رخ نمی‌دهد.
    """
    global DIAGRAM_BOOKMARK_COUNTER
    body = doc._element.body
    children = list(body)
    # تعداد اولیه body شامل sectPr انتهایی است؛ اما python-docx عناصر جدید را
    # پیش از همین sectPr درج می‌کند. بنابراین شروع محدوده یک خانه زودتر است.
    effective_start = start_child_count
    if children and children[-1].tag == qn("w:sectPr"):
        effective_start = max(0, start_child_count - 1)
    added = [
        node for node in children[effective_start:]
        if node.tag in {qn("w:p"), qn("w:tbl")}
    ]
    if not added:
        return None

    first_node = added[0]
    if first_node.tag == qn("w:p"):
        first_paragraph = first_node
    else:
        paragraphs = first_node.xpath(".//w:p")
        if not paragraphs:
            return None
        first_paragraph = paragraphs[0]

    # عنوان داخلی نمودار و هر پاراگراف مقدماتی renderer باید به اولین جدول/گره
    # متصل باشد؛ وگرنه خود عنوان ممکن است پس از PageBreak از نمودار جدا شود.
    for node in added:
        if node.tag == qn("w:tbl"):
            break
        if node.tag == qn("w:p"):
            _set_paragraph_xml_flag(node, "w:keepLines", True)
            _set_paragraph_xml_flag(node, "w:keepNext", True)

    last_node = added[-1]
    if last_node.tag == qn("w:p"):
        last_paragraph = last_node
    else:
        paragraphs = last_node.xpath(".//w:p")
        if not paragraphs:
            return None
        last_paragraph = paragraphs[-1]

    DIAGRAM_BOOKMARK_COUNTER += 1
    bookmark_id = str(DIAGRAM_BOOKMARK_COUNTER)
    bookmark_name = f"diag_{DIAGRAM_BOOKMARK_COUNTER:05d}"

    # پاراگراف لنگر بیرون از جدول‌هاست تا شکست صفحه، کل بلوک را جابه‌جا کند.
    anchor = OxmlElement("w:p")
    p_pr = OxmlElement("w:pPr")
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:before"), "0")
    spacing.set(qn("w:after"), "0")
    spacing.set(qn("w:line"), "20")
    spacing.set(qn("w:lineRule"), "exact")
    p_pr.append(spacing)
    anchor.append(p_pr)
    _set_paragraph_xml_flag(anchor, "w:keepNext", True)
    start_mark = OxmlElement("w:bookmarkStart")
    start_mark.set(qn("w:id"), bookmark_id)
    start_mark.set(qn("w:name"), bookmark_name)
    anchor.append(start_mark)
    end_mark = OxmlElement("w:bookmarkEnd")
    end_mark.set(qn("w:id"), bookmark_id)
    last_paragraph.append(end_mark)

    body.insert(body.index(first_node), anchor)
    return bookmark_name


def _wrap_diagram_block_in_atomic_container(doc, start_child_count: int) -> bool:
    """تمام اجزای یک نمودار را در یک ردیف غیرقابل‌شکست Word محصور می‌کند.

    جداول/پاراگراف‌های داخلی renderer به‌صورت nested content در یک سلول قرار
    می‌گیرند؛ ردیف بیرونی cantSplit است، بنابراین نمودار کوتاه یا متوسط به دو
    صفحه تقسیم نمی‌شود. این wrapper قاب یا پس‌زمینه قابل‌مشاهده ندارد.
    """
    body = doc._element.body
    children = list(body)
    effective_start = start_child_count
    if children and children[-1].tag == qn("w:sectPr"):
        effective_start = max(0, start_child_count - 1)

    block_nodes = [
        node for node in children[effective_start:]
        if node.tag in {qn("w:p"), qn("w:tbl")}
    ]
    if not block_nodes:
        return False

    first_node = block_nodes[0]
    wrapper = doc.add_table(rows=1, cols=1)
    wrapper.alignment = WD_TABLE_ALIGNMENT.CENTER
    wrapper.autofit = False
    set_table_fixed_layout(wrapper)

    # عرض wrapper با عرض واقعی بخش جاری (Portrait یا Landscape) هم‌خوان می‌شود.
    section = doc.sections[-1]
    available_width = (
        section.page_width.inches
        - section.left_margin.inches
        - section.right_margin.inches
    )
    wrapper.columns[0].width = Inches(available_width)
    cell = wrapper.cell(0, 0)
    set_cell_width(cell, available_width)
    set_cell_margins(cell, top=0, start=0, bottom=0, end=0)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
    # Explicit physical margins for Word/LibreOffice compatibility (start/end alone
    # can be interpreted differently in nested tables).
    mar = _get_or_add(cell._tc.get_or_add_tcPr(), "w:tcMar")
    for side in ("left", "right"):
        node = _get_or_add(mar, "w:" + side)
        node.set(qn("w:w"), "0")
        node.set(qn("w:type"), "dxa")
    _get_or_add(wrapper._tbl.tblPr, "w:bidiVisual").set(qn("w:val"), "0")
    tbl_width = _get_or_add(wrapper._tbl.tblPr, "w:tblW")
    tbl_width.set(qn("w:type"), "dxa")
    tbl_width.set(qn("w:w"), str(round(available_width * 1440)))

    # wrapper به ابتداي بلوک منتقل می‌شود و اجزای اصلی به ترتیب درون آن قرار می‌گیرند.
    body.remove(wrapper._tbl)
    body.insert(body.index(first_node), wrapper._tbl)

    for child in list(cell._tc):
        if child.tag == qn("w:p"):
            cell._tc.remove(child)

    for node in block_nodes:
        cell._tc.append(node)  # lxml گره را از بدنه اصلی به سلول منتقل می‌کند.

    # OOXML به یک پاراگراف پایانی پس از جدول nested درون سلول نیاز دارد.
    if len(cell._tc) == 0 or cell._tc[-1].tag != qn("w:p"):
        trailing = OxmlElement("w:p")
        trailing_ppr = OxmlElement("w:pPr")
        spacing = OxmlElement("w:spacing")
        spacing.set(qn("w:before"), "0")
        spacing.set(qn("w:after"), "0")
        spacing.set(qn("w:line"), "20")
        spacing.set(qn("w:lineRule"), "exact")
        trailing_ppr.append(spacing)
        trailing.append(trailing_ppr)
        cell._tc.append(trailing)

    # هیچ قاب بصری به wrapper اضافه نمی‌شود.
    tbl_borders = _get_or_add(wrapper._tbl.tblPr, "w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        border = _get_or_add(tbl_borders, f"w:{edge}")
        border.set(qn("w:val"), "nil")

    _mark_table_rows_unsplittable(wrapper._tbl)
    return True


def _finalize_atomic_diagram_block(doc, start_child_count: int, source_line_count: int) -> None:
    """نهایی‌سازی و محصورکردن یک بلوک نمودار به‌عنوان واحد صفحه‌بندی."""
    _finalize_compact_layout_block(
        doc, start_child_count, source_line_count, atomic_rows=True
    )
    _wrap_diagram_block_in_atomic_container(doc, start_child_count)
    _mark_diagram_block_for_pagination(doc, start_child_count)


# =============================================================================
# 6. پردازش عناصر Inline در Markdown
# =============================================================================

def add_inline_tokens(
    paragraph,
    inline_token,
    work_dir: Path,
    *,
    font_size=BODY_FONT_SIZE,
    max_formula_width: float | None = None,
    default_bold: bool | None = None,
) -> None:

    if not inline_token or not inline_token.children:

        if inline_token and inline_token.content:

            add_text_with_math(
                paragraph,
                inline_token.content,
                work_dir,
                bold=default_bold,
                font_size=font_size,
                max_formula_width=max_formula_width,
            )

        return

    bold_stack = 0
    italic_stack = 0
    strike_stack = 0
    link_stack = 0

    for child in inline_token.children:

        typ = child.type

        if typ == "strong_open":
            bold_stack += 1

        elif typ == "strong_close":
            bold_stack = max(0, bold_stack - 1)

        elif typ == "em_open":
            italic_stack += 1

        elif typ == "em_close":
            italic_stack = max(0, italic_stack - 1)

        elif typ == "s_open":
            strike_stack += 1

        elif typ == "s_close":
            strike_stack = max(0, strike_stack - 1)

        elif typ == "code_inline":

            first_new_run = len(paragraph.runs)
            add_directional_text_runs(
                paragraph,
                child.content,
                font_name=CODE_FONT,
                font_size=max(8, font_size - 1),
                default_direction="ltr",
            )

            # Inline Code به‌جای Highlight زرد با پس‌زمینه خاکستری بسیار روشن نمایش داده می‌شود.
            for run in paragraph.runs[first_new_run:]:
                run.font.color.rgb = RGBColor.from_string("344054")
                set_run_shading(run, "EEF1F5")

        elif typ == "link_open":
            link_stack += 1

        elif typ == "link_close":
            link_stack = max(0, link_stack - 1)

        elif typ in ("text", "html_inline"):

            value = child.content

            if (
                typ == "html_inline"
                and re.fullmatch(r"\s*<br\s*/?>\s*", value, flags=re.I)
            ):

                paragraph.add_run().add_break()
                continue

            # جهت خنثی‌هایی مانند دونقطه از بافت Run قبلی نیز ارث‌بری می‌شود.
            # این موضوع مخصوصاً وقتی یک واژه انگلیسی Bold و دونقطه در Run بعدی است مهم است.
            previous_text = "".join(run.text for run in paragraph.runs)
            previous_direction = _last_outer_text_direction(previous_text, "rtl")

            add_text_with_math(
                paragraph,
                value,
                work_dir,
                bold=True if bold_stack else default_bold,
                italic=True if italic_stack else None,
                font_size=font_size,
                color="0563C1" if link_stack else None,
                max_formula_width=max_formula_width,
                default_direction=previous_direction,
            )

            if strike_stack and paragraph.runs:
                paragraph.runs[-1].font.strike = True

            if link_stack and paragraph.runs:
                paragraph.runs[-1].underline = True

        elif typ in ("softbreak", "hardbreak"):
            paragraph.add_run().add_break()

        elif typ == "image":

            src = child.attrGet("src") or ""

            image_path = Path(src)

            if not image_path.is_absolute():
                image_path = BASE_DIR / image_path

            if image_path.is_file():

                paragraph.add_run().add_picture(
                    str(image_path),
                    width=Inches(4.5),
                )

            else:

                warnings.warn(
                    f"تصویر Markdown پیدا نشد: {src}"
                )

    normalize_run_boundaries(paragraph)


# =============================================================================
# 7. پاراگراف‌ها، تیترها و فهرست‌ها
# =============================================================================

def _should_justify_body_paragraph(inline_token, text_value: str) -> bool:
    """تشخیص پاراگراف نثر اصلی برای Justify؛ عناصر نمایشی کوتاه مستثنا هستند.

    فقط نثر فارسیِ پیوسته را Justify می‌کند. عنوان‌ها، کپشن جدول/شکل،
    خطوط دارای شکست دستی، قطعه‌های کوتاه، کد/شناسه و متن‌های مستقل کوتاه
    تراز طبیعی خود را حفظ می‌کنند. این تابع هرگز روی Heading، سلول جدول
    یا متن داخلی نمودار فراخوانی نمی‌شود.
    """
    if not text_value:
        return False

    raw = str(text_value)
    normalized = re.sub(r"\s+", " ", raw).strip()
    if not normalized:
        return False

    # خطوطی که نویسنده با شکست صریح جدا کرده است، نباید فاصله‌گذاری کشیده بگیرند.
    if "\n" in raw or "\r" in raw:
        return False
    if inline_token is not None:
        children = getattr(inline_token, "children", None) or []
        if any(getattr(child, "type", "") in {"softbreak", "hardbreak"} for child in children):
            return False

    # فقط پاراگراف‌های دارای متن فارسی و نثر کافی؛ عبارات صرفاً لاتین یا عددی مستثنا.
    if not re.search(r"[\u0600-\u06FF]", normalized):
        return False
    if len(normalized) < 65 or len(normalized.split()) < 9:
        return False

    # سرفصل‌ها و کپشن‌ها حتی اگر طولانی باشند باید راست‌چین باقی بمانند.
    caption_or_label = re.compile(
        r"^\s*(?:جدول|شکل|نمودار|تصویر|منبع|یادداشت|مثال|کادر|پیوست)\s*"
        r"(?:[0-9۰-۹٠-٩]+(?:[.٫-][0-9۰-۹٠-٩]+)*)?\s*[:：]",
        re.I,
    )
    if caption_or_label.match(normalized):
        return False

    # متادیتا و برچسب‌های شناسنامه‌ای نباید Justify شوند.
    metadata_label = re.compile(
        r"^\s*(?:کد\s*سند|شماره\s*ویرایش|تاریخ\s*(?:تصویب|سند)|واحد\s*متولی|کارفرما|شرکت\s*مجری)\s*[:：]",
        re.I,
    )
    if metadata_label.match(normalized):
        return False

    # یک متن فنی دوزبانه در صورتی که نثر پیوسته باشد، مانند نثر فارسی Justify می‌شود.
    return True


def style_paragraph(
    paragraph,
    *,
    align=WD_ALIGN_PARAGRAPH.RIGHT,
    font_size=BODY_FONT_SIZE,
    space_before=0,
    space_after=5,
    line_spacing=1.18,
    rtl=True,
) -> None:

    # جهت نوشتار و تراز مستقل‌اند و هر دو در OOXML ثبت می‌شوند.
    set_paragraph_rtl(paragraph, rtl)
    set_paragraph_alignment(paragraph, align, rtl)

    paragraph.paragraph_format.space_before = Pt(space_before)
    paragraph.paragraph_format.space_after = Pt(space_after)
    paragraph.paragraph_format.line_spacing = line_spacing
    paragraph.paragraph_format.widow_control = True


def add_heading(
    doc,
    level: int,
    inline_token,
    work_dir: Path,
):

    level = max(1, min(6, level))

    p = doc.add_paragraph(style=f"Heading {level}")

    size, heading_color, space_before, space_after = HEADING_STYLE_SPECS[level]

    style_paragraph(
        p,
        align=WD_ALIGN_PARAGRAPH.RIGHT,
        font_size=size,
        space_before=space_before,
        space_after=space_after,
        line_spacing=1.05,
        rtl=True,
    )

    p.paragraph_format.keep_with_next = True

    if inline_token:

        add_inline_tokens(
            p,
            inline_token,
            work_dir,
            font_size=size,
            default_bold=True,
        )

    for run in p.runs:

        if run._r.xpath(".//w:drawing"):
            continue

        run.bold = True

        run.font.color.rgb = RGBColor.from_string(heading_color)

    return p


def add_horizontal_rule(doc) -> None:

    p = doc.add_paragraph()

    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(5)

    p_pr = p._p.get_or_add_pPr()

    p_bdr = _get_or_add(p_pr, "w:pBdr")
    bottom = _get_or_add(p_bdr, "w:bottom")

    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "5")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "A6A6A6")


# =============================================================================
# 8. پردازش بلوک‌های کد و نمودارها
# =============================================================================

def add_code_text_runs(
    paragraph,
    text: str,
    *,
    font_size: float = 7.6,
    default_direction: str = "ltr",
    normalize_text: bool = True,
) -> None:
    """درج متن نمودار/کد با موتور مشترک BiDi و نرمال‌سازی متن مختلط.

    برای بلوک‌های برنامه‌نویسی واقعی، normalize_text=False متن منبع را حفظ می‌کند؛
    نمودارها و بلوک‌های متنی از همان قواعد متن عادی استفاده می‌کنند.
    """
    if (
        any(symbol in text for symbol in ("├──", "└──", "│"))
        or re.search(r"\[Level\s+\d+", text)
    ):
        text = re.sub(
            r"\[Level\s+(\d+)\s*:\s*(.*?)\]",
            r"Level \1: \2",
            text,
        )

    if normalize_text:
        text = _replace_checkbox_placeholders(text)
        render_direction = "rtl" if re.search(r"[\u0600-\u06FF]", text) else default_direction
        text = normalize_mixed_text(text, render_direction)
    else:
        # Code / word:plain: sanitize XML-only characters, but do not normalize
        # punctuation, spaces, parentheses, arrows, or inject BiDi controls.
        render_direction = default_direction
        text = sanitize_xml_compatible_text(text)

    for chunk, direction in split_bidi_runs(
        text, render_direction, normalize_directional_arrows=normalize_text
    ):
        for part in re.split(r"([☐☑□])", chunk):
            if not part:
                continue
            if normalize_text and part in {"☐", "☑", "□"}:
                run = paragraph.add_run(f"{CHECKBOX_THIN_SPACING}{part}{CHECKBOX_THIN_SPACING}")
                set_directional_symbol_font(run, size=font_size)
            else:
                run = paragraph.add_run(part)
                if normalize_text and len(part) == 1 and part in _DIRECTIONAL_SYMBOLS:
                    set_directional_symbol_font(run, size=font_size)
                else:
                    set_run_font(
                        run,
                        font_name=None,
                        size=font_size,
                        rtl=(direction == "rtl"),
                    )

    if normalize_text:
        normalize_run_boundaries(paragraph)


def _ensure_checkbox_glyph_spacing(doc) -> int:
    """فاصله‌گذاری نهایی و یکنواخت مربع‌های چک‌باکس در تمام متن سند.

    بعضی مسیرهای خاص رندر جدول ممکن است یک مربع را خارج از Renderer عمومی
    درج کنند. این مرحله تمام Runهای Word را اسکن می‌کند، هر مربع را به Run
    مستقل Segoe UI Symbol تبدیل می‌کند و فاصله باریک را در همان Run قرار می‌دهد.
    """
    changed = 0
    roots = [doc.element.body]
    seen_roots = {id(roots[0])}

    # متن داخل Header/Footer نیز ممکن است شامل چک‌لیست باشد.
    for section in doc.sections:
        for story_name in (
            "header", "first_page_header", "even_page_header",
            "footer", "first_page_footer", "even_page_footer",
        ):
            try:
                story = getattr(section, story_name)
                root = story._element
                if id(root) not in seen_roots:
                    seen_roots.add(id(root))
                    roots.append(root)
            except Exception:
                continue

    checkbox_chars = {"☐", "☑", "□"}
    for root in roots:
        for paragraph in root.xpath(".//w:p"):
            for original_run in list(paragraph.findall(qn("w:r"))):
                text_elements = original_run.findall(qn("w:t"))
                if not text_elements:
                    continue
                # فقط Runهای متنی ساده را بازسازی می‌کنیم؛ Run دارای تصویر،
                # Break یا Field را دست‌نخورده می‌گذاریم.
                allowed_tags = {qn("w:rPr"), qn("w:t")}
                if any(child.tag not in allowed_tags for child in original_run):
                    continue
                value = "".join(element.text or "" for element in text_elements)
                if not any(char in value for char in checkbox_chars):
                    continue

                tokens = re.split(r"([☐☑□])", value)
                if len(tokens) == 1:
                    continue

                original_rpr = original_run.find(qn("w:rPr"))
                replacements = []
                for token in tokens:
                    if not token:
                        continue
                    is_checkbox = token in checkbox_chars
                    rendered = (
                        f"{CHECKBOX_THIN_SPACING}{token}{CHECKBOX_THIN_SPACING}"
                        if is_checkbox else token
                    )
                    new_run = OxmlElement("w:r")
                    for key, item_value in original_run.attrib.items():
                        new_run.set(key, item_value)
                    if original_rpr is not None:
                        new_run.append(pycopy.deepcopy(original_rpr))
                    if is_checkbox:
                        rpr = new_run.find(qn("w:rPr"))
                        if rpr is None:
                            rpr = OxmlElement("w:rPr")
                            new_run.insert(0, rpr)
                        rfonts = _get_or_add_ordered(rpr, "w:rFonts", _RPR_ORDER)
                        for slot in ("ascii", "hAnsi", "eastAsia", "cs"):
                            rfonts.set(qn(f"w:{slot}"), DIRECTIONAL_SYMBOL_FONT)
                        rtl = _get_or_add_ordered(rpr, "w:rtl", _RPR_ORDER)
                        rtl.set(qn("w:val"), "0")
                        lang = _get_or_add_ordered(rpr, "w:lang", _RPR_ORDER)
                        lang.set(qn("w:val"), "en-US")
                        lang.set(qn("w:eastAsia"), "en-US")
                        lang.set(qn("w:bidi"), "en-US")
                    text_element = OxmlElement("w:t")
                    text_element.text = rendered
                    if rendered[:1].isspace() or rendered[-1:].isspace():
                        text_element.set(qn("xml:space"), "preserve")
                    new_run.append(text_element)
                    replacements.append(new_run)

                for replacement in replacements:
                    original_run.addprevious(replacement)
                original_run.getparent().remove(original_run)
                changed += sum(1 for token in tokens if token in checkbox_chars)

    return changed


def _is_ascii_grid_border(line: str) -> bool:
    """تشخیص مرز جدول‌های شبکه‌ای ASCII و Unicode."""
    stripped = line.strip()
    junctions = "+┌┐└┘├┤┬┴┼╔╗╚╝╠╣╦╩╬"
    rules = "-=─━═"
    return (
        len(stripped) >= 5
        and sum(ch in junctions for ch in stripped) >= 2
        and all(ch in junctions + rules + " " for ch in stripped)
        and any(ch in rules for ch in stripped)
    )


def _split_ascii_grid_row(line: str) -> list[str] | None:
    stripped = line.strip()
    if not any(ch in stripped for ch in "|│║"):
        return None
    parts = re.split(r"[|│║]", stripped)
    if parts and not parts[0].strip():
        parts = parts[1:]
    if parts and not parts[-1].strip():
        parts = parts[:-1]
    return [part.strip() for part in parts]


def _is_ascii_grid_table(lines: list[str]) -> bool:

    junctions = "+┌┐└┘├┤┬┴┼╔╗╚╝╠╣╦╩╬"
    borders = [
        line for line in lines
        if _is_ascii_grid_border(line)
        and sum(ch in junctions for ch in line.strip()) >= 3
    ]

    content_rows = [
        _split_ascii_grid_row(line)
        for line in lines
    ]

    multi_cell_rows = [
        row for row in content_rows
        if row and len(row) >= 2
    ]
    if len(borders) < 2 or not multi_cell_rows:
        return False
    column_count = max(len(row) for row in multi_cell_rows)
    nonempty_by_column = [
        sum(1 for row in multi_cell_rows if col < len(row) and row[col].strip())
        for col in range(column_count)
    ]
    # شکاف خالی میان دو جعبه موازی، ستون واقعی جدول محسوب نمی‌شود.
    minimum_occupancy = max(2, int(len(multi_cell_rows) * 0.45 + 0.999))
    return all(count >= minimum_occupancy for count in nonempty_by_column)


def _add_ascii_cell_text(
    cell,
    text: str,
    *,
    is_title: bool = False,
    font_size: float = 8.5,
) -> None:

    cell.text = ""

    content = text.strip()

    is_bullet = content.startswith("*")

    if is_bullet:
        content = content[1:].strip()

    if content.endswith("*"):
        content = content[:-1].strip()

    p = cell.paragraphs[0]

    # راست‌چین واقعی محتوای فارسی در Word
    requested_alignment = (
        WD_ALIGN_PARAGRAPH.CENTER
        if is_title
        else WD_ALIGN_PARAGRAPH.RIGHT
    )

    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.05

    contains_persian = bool(re.search(r"[\u0600-\u06FF]", content))
    set_paragraph_rtl(p, contains_persian)
    set_paragraph_alignment(p, requested_alignment, contains_persian)

    if is_bullet:

        bullet = p.add_run("• ")

        set_run_font(
            bullet,
            size=font_size,
            bold=False,
            rtl=True,
        )

    add_directional_text_runs(
        p,
        content,
        font_size=font_size,
        bold=is_title,
        color="FFFFFF" if is_title else None,
        default_direction="rtl",
    )

    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def _render_ascii_grid_table(
    doc,
    lines: list[str],
) -> bool:
    """تبدیل جدول‌های ASCII چندستونی به جدول واقعی Word."""

    if not _is_ascii_grid_table(lines):
        return False

    parsed_rows = []

    for line in lines:

        if _is_ascii_grid_border(line):
            continue

        row = _split_ascii_grid_row(line)

        if row is not None and any(part.strip() for part in row):
            parsed_rows.append(row)

    if not parsed_rows:
        return False

    column_count = max(len(row) for row in parsed_rows)

    table = doc.add_table(
        rows=len(parsed_rows),
        cols=column_count,
    )

    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    set_table_fixed_layout(table)
    set_table_borders(table, color="7F8C99", size=6)

    # ترتیب دیداری ستون‌ها برای جدول فارسی از راست به چپ است.
    bidi_visual = _get_or_add(
        table._tbl.tblPr,
        "w:bidiVisual",
    )

    bidi_visual.set(qn("w:val"), "1")

    width = 7.05 / column_count

    for c in range(column_count):
        table.columns[c].width = Inches(width)

    for r_idx, source_row in enumerate(parsed_rows):

        row = table.rows[r_idx]

        set_row_cant_split(row)

        if r_idx == 0:
            set_repeat_table_header(row)

        if len(source_row) == 1 and column_count > 1:

            target = row.cells[0].merge(
                row.cells[column_count - 1]
            )

            set_cell_width(target, 7.05)

            set_cell_margins(
                target,
                top=110,
                start=130,
                bottom=110,
                end=130,
            )

            set_cell_shading(target, "1F3864")

            _add_ascii_cell_text(
                target,
                source_row[0],
                is_title=True,
                font_size=9.2,
            )

            continue

        for c_idx in range(column_count):

            cell = row.cells[c_idx]

            set_cell_width(cell, width)

            set_cell_margins(
                cell,
                top=90,
                start=110,
                bottom=90,
                end=110,
            )

            content = (
                source_row[c_idx]
                if c_idx < len(source_row)
                else ""
            )

            if r_idx == 0:

                set_cell_shading(cell, "1F3864")

                _add_ascii_cell_text(
                    cell,
                    content,
                    is_title=True,
                    font_size=9.0,
                )

            elif r_idx == 1:

                set_cell_shading(cell, "D9E2F3")

                _add_ascii_cell_text(
                    cell,
                    content,
                    is_title=True,
                    font_size=8.7,
                )

                for run in cell.paragraphs[0].runs:

                    if not run._r.xpath(".//w:drawing"):
                        run.font.color.rgb = RGBColor.from_string(
                            "203864"
                        )

            else:

                if r_idx % 2 == 0:
                    set_cell_shading(cell, "F5F7FA")

                _add_ascii_cell_text(
                    cell,
                    content,
                    font_size=8.3,
                )

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(4)

    return True


def _is_flowchart_border(line: str) -> bool:

    return bool(
        re.match(r"^\s*\+[-=]{3,}\+\s*$", line)
    )


def _add_flowchart_box(
    doc,
    text_lines: list[str],
) -> None:

    _prepare_previous_content_for_next_block(doc)
    table = doc.add_table(rows=1, cols=1)

    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    set_table_fixed_layout(table)
    set_table_borders(table, color="606060", size=9)
    _mark_table_rows_unsplittable(table._tbl)

    cell = table.cell(0, 0)

    cell.width = Inches(7.05)

    set_cell_shading(cell, "F7F9FC")

    set_cell_margins(
        cell,
        top=95,
        start=140,
        bottom=95,
        end=140,
    )

    cell.text = ""

    clean_lines = []

    for line in text_lines:

        content = line.strip()

        if content.startswith("|") and content.endswith("|"):
            content = content[1:-1].strip()

        if content:
            clean_lines.append(content)

    for idx, content in enumerate(clean_lines or [""]):

        p = (
            cell.paragraphs[0]
            if idx == 0
            else cell.add_paragraph()
        )

        p.alignment = WD_ALIGN_PARAGRAPH.CENTER

        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.05

        set_paragraph_rtl(
            p,
            bool(re.search(r"[\u0600-\u06FF]", content)),
        )

        add_code_text_runs(
            p,
            content,
            font_size=8.3,
            default_direction="rtl",
        )


def _render_horizontal_flowchart(
    doc,
    lines: list[str],
) -> bool:
    """تبدیل فلوچارت افقی به جعبه‌های عمودی Word."""

    box_line = None

    for line in lines:

        if re.search(r"(?:-{2,}>|→|➜|⟶)", line):

            raw_candidates = re.findall(
                r"\|([^|]+)\|",
                line,
            )

            candidates = [
                c.strip()
                for c in raw_candidates
                if not re.fullmatch(
                    r"(?:-{2,}>|→|➜|⟶)",
                    c.strip(),
                )
            ]

            if len(candidates) >= 2:
                box_line = candidates
                break

    if not box_line:
        return False

    for idx, content in enumerate(box_line):

        _add_flowchart_box(doc, [content])

        if idx < len(box_line) - 1:

            p = doc.add_paragraph()

            p.alignment = WD_ALIGN_PARAGRAPH.CENTER

            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)

            r = p.add_run("↓")

            set_run_font(
                r,
                font_name="DejaVu Sans",
                size=12,
                rtl=False,
            )

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(4)

    return True



# =============================================================================
# 10. لایه عمومی تشخیص معنایی و Registry برای Rendererها
# =============================================================================

@dataclass
class SemanticCandidate:
    """نتیجه تشخیص یک ساختار؛ مستقل از موضوع، واژگان و صنعت."""
    kind: str
    confidence: float
    payload: dict[str, Any] = field(default_factory=dict)
    evidence: tuple[str, ...] = ()


SEMANTIC_RECOGNIZERS: list[tuple[str, Any]] = []
SEMANTIC_RENDERERS: dict[str, Any] = {}
SEMANTIC_LAYOUT_REPORT: dict[str, int] = {}
DIAGRAM_CONVERSION_REPORT: list[dict[str, Any]] = []


# شناسه‌های نوع نمودار بخشی از قرارداد ورودی Markdown هستند. این فهرست
# عمداً مستقل از واژگان و موضوع سند نگه داشته شده و با Alias قابل توسعه است.
_DIAGRAM_TYPE_ALIASES = {
    "hierarchy": "hierarchy",
    "hierarchy_tree": "hierarchy",
    "tree": "hierarchy",
    "organization_chart": "organization_chart",
    "org_chart": "organization_chart",
    "layered_architecture": "layered_architecture",
    "architecture": "layered_architecture",
    "process_flow": "process_flow",
    "flowchart": "process_flow",
    "decision_flow": "process_flow",
    "swimlane": "swimlane",
    "system_network": "system_network",
    "network": "system_network",
    "dependency_graph": "system_network",
    "state_machine": "system_network",
    "data_flow": "system_network",
    "dashboard": "dashboard",
    "conceptual_model": "conceptual_model",
    "concept_model": "conceptual_model",
}


def register_semantic_recognizer(name: str, recognizer) -> None:
    """ثبت یک تشخیص‌دهنده مستقل؛ ترتیب ثبت در تساوی امتیاز مؤثر است."""
    SEMANTIC_RECOGNIZERS.append((name, recognizer))


def register_semantic_renderer(kind: str, renderer) -> None:
    """ثبت Renderer متناظر با نوع ساختار معنایی."""
    SEMANTIC_RENDERERS[kind] = renderer


def _is_ascii_rule_line(line: str) -> bool:
    stripped = line.strip()
    return len(stripped) >= 12 and bool(re.fullmatch(r"[=\-_─━\s]+", stripped))


def _nonempty_indexed_lines(lines: list[str]) -> list[tuple[int, str]]:
    return [(i, line) for i, line in enumerate(lines) if line.strip()]


def _split_aligned_columns(line: str) -> list[str]:
    """تقسیم سطرهای هم‌تراز بر اساس فاصله‌های چندتایی؛ فاصله در عبارت‌ها حفظ می‌شود."""
    return [part.strip() for part in re.split(r"\s{2,}", line.strip()) if part.strip()]


def _metric_group_at(lines: list[str], start: int) -> dict[str, Any] | None:
    """تشخیص عمومی کارت‌های شاخص: برچسب‌های کروشه‌ای + مقادیر key=value."""
    if start >= len(lines):
        return None

    label_line = lines[start]
    labels = [m.group(1).strip() for m in re.finditer(r"\[([^\[\]]{2,})\]", label_line)]
    if len(labels) < 2:
        return None

    next_nonempty = []
    for idx in range(start + 1, min(len(lines), start + 4)):
        if lines[idx].strip():
            next_nonempty.append((idx, lines[idx].strip()))
    if not next_nonempty:
        return None

    value_index, value_line = next_nonempty[0]
    values = _split_aligned_columns(value_line)
    if len(values) != len(labels):
        return None

    assignment_count = sum(
        1 for value in values
        if re.search(r"(?<![<>])(?:=|:)\s*\S", value)
    )
    if assignment_count < max(2, len(labels) - 1):
        return None

    statuses: list[str] = []
    status_index = None
    if len(next_nonempty) > 1:
        possible_index, possible_line = next_nonempty[1]
        possible_statuses = _split_aligned_columns(possible_line)
        if len(possible_statuses) == len(labels):
            statuses = possible_statuses
            status_index = possible_index

    consumed = {start, value_index}
    if status_index is not None:
        consumed.add(status_index)

    return {
        "labels": labels,
        "values": values,
        "statuses": statuses,
        "consumed_indices": consumed,
        "end_index": max(consumed),
    }


def _parse_paired_card_rows(lines: list[str]) -> dict[str, Any] | None:
    """Parse parallel bracket-label/arrow/detail rows into semantic cards.

    This pattern represents a set of peers (pillars, techniques, capabilities),
    not a sequential process. The arrow in the source associates a label with
    its supporting detail; it does not imply a dependency between cards.
    """
    meaningful = [
        (idx, line.strip())
        for idx, line in enumerate(lines)
        if line.strip() and not _is_ascii_rule_line(line)
    ]
    if len(meaningful) < 4:
        return None

    title_idx, title = meaningful[0]
    row_re = re.compile(
        r"^\[\s*(?P<label>\d+[.)٫]?\s*.+?)\s*\]\s*(?:➔|→|->|=>)\s*"
        r"\(\s*(?P<detail>.+)\s*\)\s*$"
    )
    items: list[dict[str, Any]] = []
    used = {title_idx}
    for idx, line in meaningful[1:]:
        match = row_re.match(line)
        if not match:
            return None
        label = match.group("label").strip()
        detail = match.group("detail").strip()
        if not label or not detail:
            return None
        items.append({"label": label, "detail": detail, "source_line": idx})
        used.add(idx)

    if not 3 <= len(items) <= 8:
        return None

    # Require sequential numbering so ordinary bracketed prose is not mistaken
    # for a card group. Accept Persian, Arabic-Indic and ASCII digits.
    def to_int(value: str) -> int:
        return int(value.translate(str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")))

    numbers = []
    for item in items:
        m = re.match(r"\s*([0-9۰-۹٠-٩]+)", item["label"])
        if not m:
            return None
        numbers.append(to_int(m.group(1)))
    if numbers != list(range(numbers[0], numbers[0] + len(numbers))):
        return None

    return {"title": title, "items": items, "used_lines": sorted(used)}


def _recognize_paired_cards(lines: list[str]) -> SemanticCandidate | None:
    payload = _parse_paired_card_rows(lines)
    if not payload:
        return None
    return SemanticCandidate(
        kind="paired_cards",
        confidence=0.985,
        payload=payload,
        evidence=("repeated numbered bracket labels", "consistent arrow-to-detail pairs", "parallel peer items"),
    )


def _recognize_metric_cards(lines: list[str]) -> SemanticCandidate | None:
    for idx in range(len(lines)):
        payload = _metric_group_at(lines, idx)
        if not payload:
            continue
        consumed = set(payload.get("consumed_indices", set()))
        has_other_content = any(
            line.strip() and line_index not in consumed and not _is_ascii_rule_line(line)
            for line_index, line in enumerate(lines)
        )
        if has_other_content:
            # کارت‌ها بخشی از یک داشبورد بزرگ‌ترند؛ Renderer پنل آن‌ها را درون خودش درج می‌کند.
            continue
        return SemanticCandidate(
            kind="metric_cards",
            confidence=0.96,
            payload=payload,
            evidence=("multiple bracketed labels", "aligned key-value row"),
        )
    return None


def _extract_pipe_records(lines: list[str]) -> list[dict[str, Any]]:
    """استخراج ردیف‌های چندفیلدی از خطوط دارای pipe؛ بدون اتکا به واژگان."""
    records = []
    for line_index, line in enumerate(lines):
        stripped = line.strip()
        if stripped.count("|") < 2:
            continue
        if _is_ascii_rule_line(stripped):
            continue

        cells = [part.strip() for part in stripped.split("|")]
        if cells and not cells[0]:
            cells = cells[1:]
        if cells and not cells[-1]:
            cells = cells[:-1]
        if len(cells) < 3 or not any(cells):
            continue

        # علامت فهرست فقط از ابتدای نخستین فیلد حذف می‌شود.
        cells[0] = re.sub(r"^(?:[-*•●▪◦–—])\s+", "", cells[0])
        records.append({"line_index": line_index, "cells": cells})

    if len(records) < 2:
        return []

    # تعداد ستون‌ها باید در همه ردیف‌های منتخب یکسان باشد؛ ردیف‌های نامنطبق
    # عمداً کنار گذاشته می‌شوند تا داده‌ها به‌اشتباه در ستون دیگری ننشینند.
    counts: dict[int, int] = {}
    for record in records:
        counts[len(record["cells"])] = counts.get(len(record["cells"]), 0) + 1
    modal_count = max(counts, key=counts.get)
    if modal_count < 3 or counts[modal_count] < 2:
        return []
    return [r for r in records if len(r["cells"]) == modal_count]



def _is_pipe_alignment_row(cells: list[str]) -> bool:
    if not cells:
        return False
    return all(bool(re.fullmatch(r":?-{3,}:?", cell.replace(" ", ""))) for cell in cells)


def _extract_consecutive_pipe_records(
    lines: list[str], start: int
) -> list[dict[str, Any]]:
    """استخراج یک جدول Pipe پیوسته؛ ردیف تراز Markdown را داده تلقی نمی‌کند."""
    raw_records: list[dict[str, Any]] = []
    headers: list[str] | None = None
    consumed_line_indices: set[int] = set()
    i = start
    expected_columns = None
    while i < len(lines):
        stripped = lines[i].strip()
        if not stripped:
            if raw_records:
                break
            i += 1
            continue
        if not any(ch in stripped for ch in "|│║"):
            if raw_records:
                break
            i += 1
            continue
        cells = _split_ascii_grid_row(stripped)
        if cells is None or len(cells) < 2:
            if raw_records:
                break
            i += 1
            continue
        consumed_line_indices.add(i)
        if _is_pipe_alignment_row(cells):
            if headers is None and raw_records and len(raw_records[-1]["cells"]) == len(cells):
                header_record = raw_records.pop()
                headers = header_record["cells"]
                header_line_index = header_record["line_index"]
            i += 1
            continue
        if expected_columns is None:
            expected_columns = len(cells)
        previous_is_numbered_step = bool(
            raw_records
            and re.match(r"^\s*[0-9۰-۹٠-٩]+[.)]", raw_records[-1]["cells"][0])
        )
        current_is_new_step = bool(re.match(r"^\s*[0-9۰-۹٠-٩]+[.)]", cells[0]))
        source_is_indented = len(lines[i]) - len(lines[i].lstrip()) >= 1
        is_wrapped_step_line = (
            raw_records
            and len(cells) == expected_columns
            and any(value.strip() for value in cells)
            and previous_is_numbered_step
            and not current_is_new_step
            and (not cells[0].strip() or source_is_indented)
        )
        if is_wrapped_step_line:
            previous = raw_records[-1]["cells"]
            for col, value in enumerate(cells):
                if value.strip():
                    previous[col] = (previous[col] + "\n" + value.strip()).strip() if previous[col] else value.strip()
            i += 1
            continue
        if raw_records and len(cells) == expected_columns and not cells[0].strip() and any(value.strip() for value in cells[1:]):
            previous = raw_records[-1]["cells"]
            for col, value in enumerate(cells):
                if value.strip():
                    previous[col] = (previous[col] + "\n" + value.strip()).strip() if previous[col] else value.strip()
            i += 1
            continue
        if len(cells) != expected_columns:
            # سطرهای wrap شده با تعداد delimiter کمتر به انتهای ردیف قبلی افزوده می‌شوند.
            # برای جلوگیری از جابه‌جایی ستون، در ابهام ساختاری از ادغام خودداری می‌شود.
            if raw_records and len(cells) < expected_columns and len(cells) >= 2:
                prev = raw_records[-1]["cells"]
                for col, value in enumerate(cells):
                    if value:
                        prev[col] = (prev[col] + "\n" + value).strip() if prev[col] else value
                i += 1
                continue
            break
        raw_records.append({"line_index": i, "cells": cells})
        i += 1
    if len(raw_records) < 1:
        return []
    # دو ردیف داده یا یک header به‌همراه حداقل یک ردیف داده لازم است.
    if len(raw_records) < 2 and headers is None:
        return []
    if headers:
        raw_records[0]["headers"] = headers
        raw_records[0]["header_line_index"] = locals().get("header_line_index")
    if raw_records:
        raw_records[0]["consumed_line_indices"] = sorted(consumed_line_indices)
    return raw_records

def _recognize_pipe_records(lines: list[str]) -> SemanticCandidate | None:
    # فقط بزرگ‌ترین گروهِ پیوسته انتخاب می‌شود؛ چند جدول جدا یا متن میان آن‌ها
    # به اشتباه در یک مجموعه داده ادغام نمی‌شوند.
    groups = [
        _extract_consecutive_pipe_records(lines, start)
        for start in range(len(lines))
    ]
    records = max(groups, key=len, default=[])
    if not records:
        return None

    count = len(records)
    columns = len(records[0]["cells"])
    headers = records[0].get("headers")
    consumed = {record["line_index"] for record in records}
    if headers and records[0].get("header_line_index") is not None:
        consumed.add(records[0]["header_line_index"])
    has_non_table_content = any(
        line.strip()
        and idx not in consumed
        and not _is_ascii_rule_line(line)
        and not _is_pipe_alignment_row(_split_ascii_grid_row(line) or [])
        for idx, line in enumerate(lines)
    )
    if has_non_table_content:
        return None
    return SemanticCandidate(
        kind="pipe_records",
        confidence=0.95 if headers else (0.94 if count >= 3 else 0.88),
        payload={"records": records, "columns": columns, "headers": headers},
        evidence=("repeated rows", "consistent pipe-delimited field count"),
    )


def _bullet_payload(lines: list[str]) -> list[dict[str, Any]]:
    result = []
    for index, line in enumerate(lines):
        stripped = line.strip()
        match = re.match(r"^(?:[-*•●▪◦–—])\s+(.+)$", stripped)
        if match:
            result.append({"line_index": index, "text": match.group(1).strip()})
    return result


def _recognize_bullet_block(lines: list[str]) -> SemanticCandidate | None:
    content = [line for line in lines if line.strip() and not _is_ascii_rule_line(line)]
    bullets = _bullet_payload(lines)
    # خطوط فهرست‌مانند که چند فیلد Pipe دارند، رکورد داده‌اند نه بولت متنی.
    has_pipe_records = any(line.count("|") >= 2 for line in lines)
    if len(bullets) >= 2 and len(bullets) == len(content) and not has_pipe_records:
        return SemanticCandidate(
            kind="native_bullet_list",
            confidence=0.90,
            payload={"items": bullets},
            evidence=("all content lines use a consistent list marker",),
        )
    return None



@dataclass
class StructuralNode:
    """یک گره محتوایی استخراج‌شده از نمودار متنی."""
    label: str
    source_line_indices: tuple[int, ...]
    level: int = 0
    x_center: float | None = None
    y_start: int | None = None
    y_end: int | None = None
    branch: str = ""


@dataclass
class StructuralEdge:
    """رابطه جهت‌دار میان دو گره؛ مستقل از قالب نمایش Word."""
    source: int
    target: int
    direction: str = "forward"
    label: str = ""


@dataclass
class StructuralModel:
    """مدل میانی مشترک برای بازسازی ساختارهای درختی و جریانی."""
    kind: str
    nodes: list[StructuralNode] = field(default_factory=list)
    edges: list[StructuralEdge] = field(default_factory=list)
    layers: list[list[int]] = field(default_factory=list)
    annotations: list[dict[str, Any]] = field(default_factory=list)
    source_line_count: int = 0


def _parse_tree_model(lines: list[str]) -> StructuralModel | None:
    """استخراج درخت از شاخه‌نماهای متداول ASCII/Unicode؛ بدون واژگان موضوعی."""
    model = StructuralModel(kind="tree", source_line_count=len(lines))
    branch_re = re.compile(r"(?P<prefix>[\s│┃┆┊¦]*)(?P<branch>├──|└──|├─|└─|┣━━|┗━━|├━━|└━━)\s*(?P<label>.+)$")
    tree_chars = "├└│┃┆┊¦"
    for idx, raw in enumerate(lines):
        line = raw.rstrip()
        match = branch_re.match(line)
        if match:
            prefix = match.group("prefix")
            spaces = len(prefix.replace("│", "").replace("┃", "").replace("┆", "").replace("┊", "").replace("¦", ""))
            vertical_depth = sum(prefix.count(ch) for ch in "│┃┆┊¦")
            level = max(1, vertical_depth + 1, (spaces + 3) // 4)
            model.nodes.append(StructuralNode(
                label=match.group("label").strip(),
                source_line_indices=(idx,),
                level=level,
                branch=match.group("branch"),
            ))
        elif line.strip() and not any(ch in line for ch in "┌┐└┘╔╗╚╝"):
            # ریشه‌های بدون شاخه و annotationهای روی connectorها.
            stripped = line.strip()
            if re.search(r"\[[^\]]{2,}\]", stripped) and not re.search(r"(?:──>|<──|→|←|▼|\bv\b)", stripped):
                model.nodes.append(StructuralNode(
                    label=stripped,
                    source_line_indices=(idx,),
                    level=0,
                ))
            elif any(ch in line for ch in "│┃┆┊¦▼↓↑◄►→←") and re.search(r"[\w\u0600-\u06FF]", stripped):
                model.annotations.append({"line_index": idx, "text": stripped})
    branch_count = sum(1 for n in model.nodes if n.level > 0)
    if branch_count < 2:
        return None
    model.nodes.sort(key=lambda n: n.source_line_indices[0])
    return model


_BOX_TOP_RE = re.compile(r"(?P<left>[+┌╔])(?P<rule>[-=─━═]{3,})(?P<right>[+┐╗])")
_BOX_EDGE_CHARS = "|│║"


def _extract_rectangular_nodes(lines: list[str]) -> list[StructuralNode]:
    """استخراج مستطیل‌های مستقل از خطوط افقی/عمودی هم‌مختصات."""
    nodes: list[StructuralNode] = []
    used: set[tuple[int, int, int, int]] = set()
    for top_idx, top_line in enumerate(lines):
        for match in _BOX_TOP_RE.finditer(top_line):
            x1, x2 = match.start(), match.end() - 1
            if x2 - x1 < 4:
                continue
            bottom_idx = None
            for y in range(top_idx + 2, len(lines)):
                candidate = lines[y]
                if x2 < len(candidate) and candidate[x1] in "+└╚" and candidate[x2] in "+┘╝":
                    segment = candidate[x1:x2 + 1]
                    if len(segment) >= 5 and all(ch in "+-=_─━═└┘╚╝┴┼" for ch in segment):
                        bottom_idx = y
                        break
            if bottom_idx is None:
                continue
            interior: list[str] = []
            source_indices: list[int] = []
            valid = True
            for y in range(top_idx + 1, bottom_idx):
                row = lines[y]
                if not row.strip():
                    interior.append("")
                    source_indices.append(y)
                    continue
                left_positions = [pos for pos in range(max(0, x1 - 1), min(len(row), x1 + 2)) if row[pos] in _BOX_EDGE_CHARS]
                right_positions = [pos for pos in range(max(0, x2 - 2), min(len(row), x2 + 21)) if row[pos] in _BOX_EDGE_CHARS]
                if not left_positions or not right_positions:
                    valid = False
                    break
                left_pos = min(left_positions, key=lambda pos: abs(pos - x1))
                right_pos = min(right_positions, key=lambda pos: abs(pos - x2))
                if right_pos <= left_pos:
                    valid = False
                    break
                interior.append(row[left_pos + 1:right_pos].rstrip())
                source_indices.append(y)
            if not valid or not any(part.strip() for part in interior):
                continue
            key = (top_idx, bottom_idx, x1, x2)
            if key in used:
                continue
            used.add(key)
            label = "\n".join(interior).strip("\n")
            nodes.append(StructuralNode(
                label=label,
                source_line_indices=tuple(source_indices),
                x_center=(x1 + x2) / 2,
                y_start=top_idx,
                y_end=bottom_idx,
            ))
    # در صورت هم‌پوشانی، قاب بزرگ‌تر اولویت دارد تا محتوای تو‌در‌تو دوباره‌کاری نشود.
    nodes.sort(key=lambda n: (n.y_start or 0, n.x_center or 0, -(n.y_end or 0)))
    filtered: list[StructuralNode] = []
    for node in nodes:
        contained = False
        for other in nodes:
            if other is node:
                continue
            if (other.y_start is not None and node.y_start is not None
                and other.y_end is not None and node.y_end is not None
                and other.y_start <= node.y_start and other.y_end >= node.y_end
                and other.x_center is not None and node.x_center is not None
                and abs(other.x_center - node.x_center) < 1.0
                and (other.y_start, other.y_end) != (node.y_start, node.y_end)):
                contained = True
                break
        if not contained:
            filtered.append(node)
    return filtered


def _parse_box_flow_model(lines: list[str]) -> StructuralModel | None:
    """تشخیص جریان جعبه‌ای فقط بر پایه اتصال عمودیِ صریح در متن منبع.

    هم‌ترازی افقی جعبه‌ها به‌تنهایی رابطه ایجاد نمی‌کند. برای پذیرش نمودار،
    باید بین هر دو لایه متوالی پیکان رو به پایین (▼ یا ↓) وجود داشته باشد و
    محل پیکان با مرکز جعبه مبدأ و مقصد هم‌راستا باشد. در غیر این صورت مدل
    رد می‌شود تا مسیرهای بعدی، متن ASCII اصلی را بدون افزودن رابطه حدسی حفظ کنند.
    """
    nodes = _extract_rectangular_nodes(lines)
    if len(nodes) < 2:
        return None

    by_y: dict[int, list[int]] = {}
    model = StructuralModel(kind="box_flow", nodes=nodes, source_line_count=len(lines))
    for idx, node in enumerate(nodes):
        by_y.setdefault(node.y_start or 0, []).append(idx)
    model.layers = [by_y[y] for y in sorted(by_y)]
    if len(model.layers) < 2:
        return None

    for layer_pos in range(len(model.layers) - 1):
        upper = model.layers[layer_pos]
        lower = model.layers[layer_pos + 1]

        # این renderer فعلاً فقط جریان‌های عمودیِ یک‌به‌یک یا چندمسیره‌ی
        # کاملاً هم‌راستا را بازسازی می‌کند. انشعاب/ادغام مبهم باید به‌صورت
        # ASCII اصلی باقی بماند، نه اینکه ارتباط آن حدس زده شود.
        if len(upper) != len(lower):
            return None

        y_start = max((nodes[idx].y_end or 0) for idx in upper) + 1
        y_end = min((nodes[idx].y_start or len(lines)) for idx in lower)
        connector_lines = lines[y_start:y_end]
        arrow_positions: list[int] = []
        for raw in connector_lines:
            arrow_positions.extend(match.start() for match in re.finditer(r"[▼↓]", raw))

        if len(arrow_positions) != len(upper):
            return None

        # هر پیکان باید دقیقاً به یک جفت مبدأ/مقصد متصل شود. تلورانس محدود
        # برای اختلاف چند ستون ناشی از فاصله‌گذاری ASCII در نظر گرفته شده است.
        tolerance = 4
        matched_pairs: list[tuple[int, int]] = []
        used_sources: set[int] = set()
        used_targets: set[int] = set()
        for arrow_x in arrow_positions:
            candidates = []
            for source_idx in upper:
                source_x = nodes[source_idx].x_center or 0
                for target_idx in lower:
                    target_x = nodes[target_idx].x_center or 0
                    if abs(arrow_x - source_x) <= tolerance and abs(arrow_x - target_x) <= tolerance:
                        candidates.append((source_idx, target_idx))
            if len(candidates) != 1:
                return None
            source_idx, target_idx = candidates[0]
            if source_idx in used_sources or target_idx in used_targets:
                return None
            used_sources.add(source_idx)
            used_targets.add(target_idx)
            matched_pairs.append((source_idx, target_idx))

        if used_sources != set(upper) or used_targets != set(lower):
            return None

        for source_idx, target_idx in matched_pairs:
            model.edges.append(StructuralEdge(source=source_idx, target=target_idx))

    return model if model.edges else None


_ARROW_TOKEN_RE = re.compile(r"(?:[-=─━]{1,}\s*>|<\s*[-=─━]{1,}|◄[─━-]{1,}|[─━-]{1,}►|[←↔→⟵⟶➜➔➝⬅])")


def _parse_arrow_flow_model(lines: list[str]) -> StructuralModel | None:
    """تحلیل دنباله‌های پیکانی، جهت حرکت، برچسب یال و انشعاب‌های متنی."""
    model = StructuralModel(kind="arrow_flow", source_line_count=len(lines))
    branch_groups: dict[int, list[int]] = {}
    consumed_branch_lines: set[int] = set()

    for idx, line in enumerate(lines):
        matches = list(_ARROW_TOKEN_RE.finditer(line))
        if not matches:
            continue
        bracket_matches = list(re.finditer(r"\[([^\[\]]{3,})\]", line))
        is_tree_branch = bool(re.match(r"^\s*[├└┣┗]", line))

        # شاخه‌های متنیِ دارای فقط یک گره مقصد، به گره انتهایی مسیر قبلی متصل می‌شوند.
        if is_tree_branch and len(bracket_matches) == 1:
            parent_layer = model.layers[-1] if model.layers else []
            if parent_layer:
                parent_idx = parent_layer[-1]
                target_idx = len(model.nodes)
                target_match = bracket_matches[0]
                model.nodes.append(StructuralNode(
                    label=target_match.group(1).strip(),
                    source_line_indices=(idx,),
                    x_center=(target_match.start() + target_match.end()) / 2,
                ))
                prefix = line[:target_match.start()]
                note = _ARROW_TOKEN_RE.sub(" ", prefix)
                note = re.sub(r"[├└┣┗│┃┆┊¦\-_=─━<>►◄]+", " ", note)
                note = re.sub(r"\s{2,}", " ", note).strip(" \t،,؛;")
                model.edges.append(StructuralEdge(
                    source=parent_idx,
                    target=target_idx,
                    direction="forward",
                    label=note,
                ))
                branch_groups.setdefault(parent_idx, []).append(target_idx)
                consumed_branch_lines.add(idx)
                continue
            model.annotations.append({"line_index": idx, "text": line.strip()})
            consumed_branch_lines.add(idx)
            continue

        if len(bracket_matches) >= 2:
            labels = [match.group(1).strip() for match in bracket_matches]
            base_index = len(model.nodes)
            for label, match in zip(labels, bracket_matches):
                model.nodes.append(StructuralNode(
                    label=label,
                    source_line_indices=(idx,),
                    x_center=(match.start() + match.end()) / 2,
                ))
            for j in range(len(bracket_matches) - 1):
                gap = line[bracket_matches[j].end():bracket_matches[j + 1].start()]
                arrow_match = _ARROW_TOKEN_RE.search(gap)
                arrow = arrow_match.group(0) if arrow_match else "→"
                note = _ARROW_TOKEN_RE.sub(" ", gap)
                note = re.sub(r"[\-_=─━◄►<>]+", " ", note)
                note = re.sub(r"\s{2,}", " ", note).strip(" \t،,؛;")
                leftward = bool(re.search(r"(?:<|◄|←|⬅|⟵)", arrow))
                model.edges.append(StructuralEdge(
                    source=base_index + j,
                    target=base_index + j + 1,
                    direction="reverse" if leftward else "forward",
                    label=note,
                ))
            # گاهی برچسب یک شرط پس از آخرین گره می‌آید و به گره دیگری ختم نمی‌شود.
            # این بخش به‌عنوان یادداشت مستقل حفظ می‌شود، نه اینکه حذف یا به گره چسبانده شود.
            tail = line[bracket_matches[-1].end():].strip()
            if tail:
                tail_note = _ARROW_TOKEN_RE.sub(" ", tail)
                tail_note = re.sub(r"[\-_=─━◄►<>]+", " ", tail_note)
                tail_note = re.sub(r"\s{2,}", " ", tail_note).strip(" \t،,؛;")
                if re.search(r"[A-Za-z\u0600-\u06FF0-9]", tail_note):
                    model.annotations.append({
                        "line_index": idx,
                        "text": tail_note,
                        "role": "incoming_edge_note",
                        "target": base_index + len(labels) - 1,
                    })
            model.layers.append(list(range(base_index, base_index + len(labels))))
            continue

        # دنباله‌های بدون کروشه فقط در صورت وجود دست‌کم دو اتصال معتبرند.
        if len(matches) < 2:
            continue
        parts: list[str] = []
        arrows: list[str] = []
        cursor = 0
        for arrow in matches:
            part = line[cursor:arrow.start()].strip()
            if part:
                parts.append(part)
                arrows.append(arrow.group(0))
            cursor = arrow.end()
        tail = line[cursor:].strip()
        if tail:
            parts.append(tail)
        if len(parts) < 3:
            continue
        base_index = len(model.nodes)
        for part in parts:
            model.nodes.append(StructuralNode(label=part, source_line_indices=(idx,)))
        for j, arrow in enumerate(arrows[:len(parts) - 1]):
            leftward = bool(re.search(r"(?:<|◄|←|⬅|⟵)", arrow))
            model.edges.append(StructuralEdge(
                source=base_index + j,
                target=base_index + j + 1,
                direction="reverse" if leftward else "forward",
                label="",
            ))
        model.layers.append(list(range(base_index, base_index + len(parts))))

    # شاخه‌های یک گره والد در یک لایه موازی قرار می‌گیرند.
    for _parent, children in branch_groups.items():
        model.layers.append(children)

    if not model.layers:
        return None

    # متن‌های زمینه‌ای خارج از گره‌ها (مثلاً عنوان فلوچارت) حفظ می‌شوند.
    used_node_lines = {
        line_index
        for node in model.nodes
        for line_index in node.source_line_indices
    }
    used_lines = used_node_lines | consumed_branch_lines
    for idx, raw in enumerate(lines):
        stripped = raw.strip()
        if not stripped or idx in used_lines or _is_ascii_rule_line(stripped):
            continue
        # خطوط اتصال صرف، اطلاعات متنی مستقلی ندارند.
        if re.fullmatch(r"[\s|│║¦┃┆┊vV▼↓↑┬┴┼+\-_=─━═<>◄►]+", raw):
            continue
        if re.search(r"[A-Za-z\u0600-\u06FF0-9]", stripped):
            if not any(a.get("line_index") == idx for a in model.annotations):
                model.annotations.append({
                    "line_index": idx,
                    "text": stripped,
                    "role": "heading" if idx < min(used_node_lines or {idx}) else "context",
                })
    model.annotations.sort(key=lambda item: item.get("line_index", 0))
    return model

def _parse_layered_architecture_ascii(lines: list[str]) -> StructuralModel | None:
    """تشخیص لایه‌های مستقل با عنوان قاب‌دار و اجزای درونی؛ بدون اتکا به واژگان."""
    headers: list[tuple[int, str]] = []
    header_re = re.compile(r"^\s*\[([^\[\]]{3,})\]\s*$")
    for idx, line in enumerate(lines):
        match = header_re.match(line)
        if match and not re.search(r"(?:──>|<──|->|←|→)", match.group(1)):
            headers.append((idx, match.group(1).strip()))
    if len(headers) < 2:
        return None

    model = StructuralModel(kind="layered_architecture", source_line_count=len(lines))
    for position, (header_line, header_label) in enumerate(headers):
        end_line = headers[position + 1][0] if position + 1 < len(headers) else len(lines)
        body_parts: list[str] = []
        connector_present = False
        edge_notes: list[str] = []
        for idx in range(header_line + 1, end_line):
            raw = lines[idx]
            stripped = raw.strip()
            if not stripped:
                continue
            if re.fullmatch(r"[│┃┆┊¦|vV▼↓↑┬┴┼+\-_=─━═\s]+", raw):
                if any(ch in raw for ch in "│┃┆┊¦|vV▼↓↑┬┴┼"):
                    connector_present = True
                continue
            # متن روی رابط لایه‌ها به‌صورت توضیح یال حفظ می‌شود.
            if any(ch in raw for ch in "│┃┆┊¦|▼↓↑") and not re.search(r"[├└]", raw):
                note = re.sub(r"[│┃┆┊¦|▼↓↑◄►←→<>\-_=─━\s]+", " ", raw).strip(" ()،,؛")
                if note:
                    edge_notes.append(note)
                    connector_present = True
                continue
            # اجزای درون لایه، با نشانگرهای درختی یا بولت، به محتوای همان لایه تعلق دارند.
            cleaned = re.sub(r"^\s*[├└]─+\s*", "• ", raw)
            cleaned = re.sub(r"^\s*│\s*", "", cleaned)
            cleaned = cleaned.strip()
            if cleaned and re.search(r"[A-Za-z\u0600-\u06FF0-9]", cleaned):
                body_parts.append(cleaned)
        if not body_parts and position < len(headers) - 1:
            return None
        label = header_label
        if body_parts:
            label += "\n" + "\n".join(body_parts)
        model.nodes.append(StructuralNode(
            label=label,
            source_line_indices=(header_line,),
            level=position,
        ))
        if position < len(headers) - 1:
            # بین دو لایه باید دست‌کم یک نشانه اتصال عمودی وجود داشته باشد.
            if not connector_present:
                return None
            model.edges.append(StructuralEdge(
                source=position,
                target=position + 1,
                direction="forward",
                label="؛ ".join(edge_notes),
            ))
    model.layers = [[idx] for idx in range(len(model.nodes))]
    return model


def _recognize_layered_architecture(lines: list[str]) -> SemanticCandidate | None:
    model = _parse_layered_architecture_ascii(lines)
    if not model:
        return None
    return SemanticCandidate(
        kind="layered_architecture_ascii",
        confidence=0.992,
        payload={"model": model},
        evidence=("multiple framed layer headings", "repeated internal component lists", "vertical inter-layer connectors"),
    )


def _recognize_tree_hierarchy(lines: list[str]) -> SemanticCandidate | None:
    # اگر اتصال جهت‌دار بین nodeها وجود دارد، ساختار Flow است نه درخت صرف.
    if _parse_arrow_flow_model(lines):
        return None
    model = _parse_tree_model(lines)
    if not model:
        return None
    return SemanticCandidate(
        kind="tree_hierarchy", confidence=0.985,
        payload={"model": model},
        evidence=("repeated branch glyphs", "consistent indentation/vertical ancestry"),
    )


def _recognize_box_flow(lines: list[str]) -> SemanticCandidate | None:
    model = _parse_box_flow_model(lines)
    if not model:
        return None
    return SemanticCandidate(
        kind="box_flow", confidence=0.94,
        payload={"model": model},
        evidence=("repeated rectangular nodes", "multiple aligned flow layers"),
    )


def _parse_framed_phase_flow_model(lines: list[str]) -> dict[str, Any] | None:
    """Parse a framed, multi-phase ASCII flowchart with explicit vertical connectors.

    This recognizer has precedence over inline-arrow parsing because arrows inside a
    phase box describe that phase's internal steps, not separate top-level nodes.
    """
    rectangles = _extract_rectangular_nodes(lines)
    if len(rectangles) < 3:
        return None

    # Recover horizontal box bounds from each rectangle's top border.
    framed: list[dict[str, Any]] = []
    for node in rectangles:
        y = node.y_start
        if y is None:
            return None
        matches = list(_BOX_TOP_RE.finditer(lines[y]))
        if not matches:
            return None
        match = min(matches, key=lambda m: abs(((m.start() + m.end() - 1) / 2) - (node.x_center or 0)))
        x_left, x_right = match.start(), match.end() - 1

        content_lines = [part.strip() for part in node.label.splitlines() if part.strip()]
        if not content_lines:
            return None
        title = content_lines[0]
        action_lines = content_lines[1:]
        # The phase box must contain an explicit title and at least one action line.
        if not action_lines:
            return None
        framed.append({
            "title": title,
            "action_lines": action_lines,
            "x_left": x_left,
            "x_right": x_right,
            "x_center": (x_left + x_right) / 2,
            "y_start": node.y_start,
            "y_end": node.y_end,
        })

    # Group rectangles into horizontal layers in source order.
    layer_map: dict[int, list[dict[str, Any]]] = {}
    for node in framed:
        layer_map.setdefault(int(node["y_start"]), []).append(node)
    layers = [sorted(layer_map[y], key=lambda n: n["x_center"]) for y in sorted(layer_map)]
    if len(layers) < 3:
        return None

    # This structural family is intentionally conservative:
    # a single incoming phase, followed by a single phase, then a true branch.
    if len(layers[0]) != 1 or len(layers[1]) != 1 or len(layers[-1]) < 2:
        return None
    if any(len(layer) != 1 for layer in layers[2:-1]):
        return None

    # Each layer transition must be represented by explicit downward arrows.
    edge_layers: list[list[dict[str, Any]]] = []
    for layer_idx in range(len(layers) - 1):
        upper = layers[layer_idx]
        lower = layers[layer_idx + 1]
        y_start = max(int(n["y_end"] or 0) for n in upper) + 1
        y_end = min(int(n["y_start"] or len(lines)) for n in lower)
        connector_lines = lines[y_start:y_end]
        arrow_positions: list[int] = []
        for raw in connector_lines:
            arrow_positions.extend(m.start() for m in re.finditer(r"(?<![A-Za-z])[vV▼↓](?![A-Za-z])", raw))
        if len(arrow_positions) != len(lower):
            return None

        # Topological pattern: one-to-one until the final split; the final
        # arrows must fall inside the corresponding child rectangles.
        if len(upper) == 1:
            parent = upper[0]
            if len(lower) == 1:
                arrow_x = arrow_positions[0]
                child = lower[0]
                if not (parent["x_left"] - 3 <= arrow_x <= parent["x_right"] + 3):
                    return None
                if not (child["x_left"] - 3 <= arrow_x <= child["x_right"] + 3):
                    return None
            else:
                paired = sorted(zip(arrow_positions, lower), key=lambda pair: pair[0])
                if not all(
                    child["x_left"] - 3 <= arrow_x <= child["x_right"] + 3
                    for arrow_x, child in paired
                ):
                    return None
                if not all(
                    parent["x_left"] - 3 <= child["x_center"] <= parent["x_right"] + 3
                    for child in lower
                ):
                    return None
        else:
            # No implicit many-to-many or ambiguous fan-in/fan-out.
            return None

        labels: list[str] = []
        if len(lower) > 1:
            for raw in connector_lines:
                if "|" not in raw:
                    continue
                chunks = [
                    re.sub(r"\s{2,}", " ", chunk).strip(" \t|")
                    for chunk in raw.split("|")
                ]
                chunks = [
                    chunk for chunk in chunks
                    if chunk and re.search(r"[\u0600-\u06FFA-Za-z0-9]", chunk)
                    and not _is_ascii_rule_line(chunk)
                ]
                if len(chunks) == len(lower):
                    labels = chunks
                    break
        edge_layers.append([
            {"label": labels[i] if i < len(labels) else ""}
            for i in range(len(lower))
        ])

    return {
        "layers": layers,
        "edge_layers": edge_layers,
        "source_line_count": len(lines),
    }


def _recognize_framed_phase_flow(lines: list[str]) -> SemanticCandidate | None:
    model = _parse_framed_phase_flow_model(lines)
    if not model:
        return None
    return SemanticCandidate(
        kind="framed_phase_flow",
        confidence=0.999,
        payload={"model": model},
        evidence=(
            "multiple framed phase nodes",
            "explicit downward connectors",
            "explicit terminal branching",
        ),
    )


def _recognize_arrow_flow(lines: list[str]) -> SemanticCandidate | None:
    model = _parse_arrow_flow_model(lines)
    if not model:
        return None
    return SemanticCandidate(
        kind="arrow_flow", confidence=0.975,
        payload={"model": model},
        evidence=("repeated node delimiters", "explicit directional connectors"),
    )



def _parse_bracket_grid_model(lines: list[str]) -> StructuralModel | None:
    """استخراج لایه‌های موازی از nodeهای کروشه‌ای و connectorهای متنی."""
    model = StructuralModel(kind="bracket_grid", source_line_count=len(lines))
    by_line: dict[int, list[int]] = {}
    for line_idx, line in enumerate(lines):
        matches = list(re.finditer(r"\[([^\[\]]{3,})\]", line))
        labels = []
        for match in matches:
            label = match.group(1).strip()
            if not label or re.fullmatch(r"[ xX✓_.,-]+", label):
                continue
            labels.append((match, label))
        if len(labels) >= 1:
            indices = []
            for match, label in labels:
                idx = len(model.nodes)
                model.nodes.append(StructuralNode(
                    label=label,
                    source_line_indices=(line_idx,),
                    x_center=(match.start() + match.end()) / 2,
                    y_start=line_idx,
                    y_end=line_idx,
                ))
                indices.append(idx)
            by_line[line_idx] = indices
    if len(model.nodes) < 4 or len(by_line) < 2:
        return None
    # وجود connector میان لایه‌ها مانع اشتباه گرفتن برچسب‌های عادی/کارت‌ها می‌شود.
    connector_lines = []
    for y in range(min(by_line), max(by_line) + 1):
        if y in by_line:
            continue
        line = lines[y]
        if any(ch in line for ch in "│┃┆┊¦▼↓↑┌┬┐└┴┘├┼┤╭╮╰╯"):
            connector_lines.append(y)
    if not connector_lines:
        return None
    model.layers = [by_line[y] for y in sorted(by_line)]
    model.annotations = [{"line_index": y, "text": lines[y].strip()} for y in connector_lines if lines[y].strip()]
    return model


def _recognize_bracket_grid(lines: list[str]) -> SemanticCandidate | None:
    if _parse_arrow_flow_model(lines):
        return None
    model = _parse_bracket_grid_model(lines)
    if not model:
        return None
    # اگر توالی پیکانی صریح در همان خطوط وجود دارد، recognizer مربوط به flow دقیق‌تر است.
    return SemanticCandidate(
        kind="bracket_grid", confidence=0.965,
        payload={"model": model},
        evidence=("multiple bracket-delimited nodes", "vertically separated node layers", "connector glyphs"),
    )


# -----------------------------------------------------------------------------
# الگوی معنایی مستقل برای تحلیل «۵ چرا» و زنجیره‌های Why متوالی
# -----------------------------------------------------------------------------
_WHY_QUESTION_RE = re.compile(
    r"(?:چرا|why)\s*(?P<number>[0-9۰-۹٠-٩]+)\s*(?:[؟?:：])\s*(?P<body>.*)$",
    re.I,
)
_WHY_PREFIX_GLYPHS_RE = re.compile(r"[\s│┃┆┊¦|➔→➜➝←⬅⟵⇢<>+\-_=─━═]*$")


def _recognize_why_analysis(lines: list[str]) -> SemanticCandidate | None:
    """تشخیص ساختاری زنجیره Why با یک معلول/مسئله قاب‌دار و پرسش‌های شماره‌دار.

    تشخیص به وجود یک قاب آغازین و حداقل سه پرسش شماره‌دار متوالی متکی است؛
    واژگان صنعتی یا محتوای پاسخ‌ها در انتخاب الگو دخالت ندارند.
    """
    root_nodes = _extract_rectangular_nodes(lines)
    if not root_nodes:
        return None
    root = min(root_nodes, key=lambda n: (n.y_start if n.y_start is not None else 10**9))
    root_text = (root.label or "").strip()
    if not root_text:
        return None

    items: list[dict[str, Any]] = []
    first_item_line = None
    last_item = None
    for line_index, raw in enumerate(lines):
        match = _WHY_QUESTION_RE.search(raw)
        if match:
            prefix = raw[:match.start()]
            if not _WHY_PREFIX_GLYPHS_RE.fullmatch(prefix):
                return None
            body = (match.group("body") or "").strip()
            if not body:
                return None
            number = int(match.group("number").translate(PERSIAN_DIGITS))
            item = {
                "number": number,
                "question": raw[match.start():match.start("body")].strip(),
                "body": body,
                "text": raw[match.start():].strip(),
                "line_index": line_index,
            }
            items.append(item)
            first_item_line = line_index if first_item_line is None else first_item_line
            last_item = item
            continue

        stripped = raw.strip()
        if not stripped:
            continue
        # فقط خطوط تزئینی/اتصالِ بین سؤال‌ها نادیده گرفته می‌شوند.
        if re.fullmatch(r"[\s│┃┆┊¦|▼↓↑┬┴┼+\-_=─━═<>➔→➜➝←⬅⟵⇢]+", raw):
            continue
        # خطِ ادامه‌ی پاسخ به سؤال قبلی، بدون تغییر به متن همان سؤال افزوده می‌شود.
        if last_item is not None and line_index > last_item["line_index"]:
            continuation = re.sub(r"^[\s│┃┆┊¦|➔→➜➝←⬅⟵]+", "", raw).strip()
            if continuation:
                last_item["body"] += " " + continuation
                last_item["text"] += " " + continuation
            continue

    if len(items) < 3 or first_item_line is None:
        return None
    if root.y_end is None or root.y_end >= first_item_line:
        return None

    numbers = [item["number"] for item in items]
    if numbers != list(range(1, len(numbers) + 1)):
        return None

    # وجود متن قبل از قاب یا بین قاب و اولین سؤال، این الگوی اختصاصی را مبهم می‌کند.
    root_start = root.y_start or 0
    for idx, raw in enumerate(lines):
        if idx <= root_start or idx >= first_item_line or idx in root.source_line_indices:
            continue
        stripped = raw.strip()
        if stripped and not re.fullmatch(r"[\s+\-_=─━═│┃┆┊¦|]+", raw):
            return None

    return SemanticCandidate(
        kind="why_analysis",
        confidence=0.999,
        payload={"root": root_text, "items": items},
        evidence=("one framed initiating condition", "sequentially numbered Why questions", "vertical causal-chain markers"),
    )

def _recognize_form_panel(lines: list[str]) -> SemanticCandidate | None:
    """فرم‌های متنی را از روی کنترل‌های ورودی/جای‌خالی تشخیص می‌دهد، نه عنوان فرم."""
    nonempty = [line for line in lines if line.strip()]
    rule_count = sum(1 for line in nonempty if _is_ascii_rule_line(line))
    checkboxes = sum(len(re.findall(r"\[\s?[xX✓]?\s?\]", line)) for line in nonempty)
    dotted = sum(len(re.findall(r"(?:\.{5,}|_{5,}|…{3,})", line)) for line in nonempty)
    keyed = sum(bool(re.search(r"[^:：]{1,45}[:：]\s*\S", line)) for line in nonempty)
    has_pipe_grid = any(
        len(_extract_consecutive_pipe_records(lines, start)) >= 2
        for start in range(len(lines))
    )
    if len(nonempty) >= 5 and rule_count >= 2 and not has_pipe_grid and (checkboxes >= 2 or dotted >= 2 or (keyed >= 4 and checkboxes >= 1)):
        return SemanticCandidate(
            kind="form_panel", confidence=0.935,
            payload={"checkbox_count": checkboxes, "placeholder_count": dotted},
            evidence=("repeated field/option markers", "form-like separator structure"),
        )
    return None

def _recognize_framed_panel(lines: list[str]) -> SemanticCandidate | None:
    """تشخیص پنل متنی چندبخشی؛ ساختارمحور است و واژه‌های محتوا را نمی‌خواند."""
    rule_indices = [i for i, line in enumerate(lines) if _is_ascii_rule_line(line)]
    if len(rule_indices) < 2:
        return None

    nonempty = _nonempty_indexed_lines(lines)
    if len(nonempty) < 4:
        return None

    inner_lines = [
        line for i, line in nonempty
        if i not in {rule_indices[0], rule_indices[-1]}
    ]
    has_bracket_heading = any(
        re.fullmatch(r"\s*\[[^\[\]]{3,}\]\s*", line) for line in inner_lines
    )
    has_metric = _recognize_metric_cards(lines) is not None
    has_pipe_records = _recognize_pipe_records(lines) is not None
    has_bullets = len(_bullet_payload(lines)) >= 2

    structural_signals = sum((has_bracket_heading, has_metric, has_pipe_records, has_bullets))
    # پنل‌های متنی ممکن است صرفاً از عنوان، جداکننده و چند ردیف محتوایی تشکیل شده باشند.
    # آن‌ها را به‌عنوان fallback می‌پذیریم، اما confidence از تشخیص‌دهنده‌های اختصاصی کمتر است.
    if len(nonempty) < 4 or (structural_signals == 0 and len(rule_indices) < 3):
        return None

    return SemanticCandidate(
        kind="structured_panel",
        confidence=0.905 if structural_signals else 0.875,
        payload={
            "rule_indices": rule_indices,
            "has_metric": has_metric,
            "has_pipe_records": has_pipe_records,
        },
        evidence=("framed block", "multiple independent structural patterns"),
    )


# -----------------------------------------------------------------------------
# 10.1. موتور نمودار ساختاریافته (بدون وابستگی به LLM)
# -----------------------------------------------------------------------------

_DIAGRAM_ID_RE = re.compile(r"(?:^|\s)diagram\s*=\s*([A-Za-z][A-Za-z0-9_-]*)", re.I)
_DIAGRAM_NODE_RE = re.compile(
    r"^\s*node\s+([A-Za-z][A-Za-z0-9_.-]*)(?:\s*\[(.*?)\])?\s*[:：]\s*(.*)$", re.I
)
_DIAGRAM_EDGE_RE = re.compile(
    r"^\s*edge\s+([A-Za-z][A-Za-z0-9_.-]*)\s*(<->|->|<-|-->)\s*"
    r"([A-Za-z][A-Za-z0-9_.-]*)(?:\s*\[(.*?)\])?(?:\s*[:：]\s*(.*))?$", re.I
)
_DIAGRAM_GROUP_RE = re.compile(r"^\s*group\s+([A-Za-z][A-Za-z0-9_.-]*)\s*[:：]\s*(.*)$", re.I)
_DIAGRAM_LANE_RE = re.compile(r"^\s*lane\s+([A-Za-z][A-Za-z0-9_.-]*)\s*[:：]\s*(.*)$", re.I)
_DIAGRAM_NOTE_RE = re.compile(r"^\s*note\s+([A-Za-z][A-Za-z0-9_.-]*)\s*[:：]\s*(.*)$", re.I)


def _diagram_type_from_fence_info(fence_info: str) -> str | None:
    """استخراج و نرمال‌سازی شناسه diagram=... از Info String بلوک کد."""
    match = _DIAGRAM_ID_RE.search(fence_info or "")
    if not match:
        return None
    raw_type = match.group(1).strip().lower().replace("-", "_")
    return _DIAGRAM_TYPE_ALIASES.get(raw_type, f"__unsupported__:{raw_type}")


def _diagram_direction_from_fence_info(fence_info: str) -> str:
    match = re.search(r"(?:^|\s)direction\s*=\s*(LR|TB)(?:\s|$)", fence_info or "", re.I)
    return match.group(1).upper() if match else "TB"


def _parse_diagram_attributes(raw: str) -> dict[str, str]:
    """خواندن ویژگی‌های ساده key=value؛ مقادیر نقل‌قول‌شده فاصله‌دار پشتیبانی می‌شوند."""
    if not raw or not raw.strip():
        return {}
    normalized = raw
    result: dict[str, str] = {}
    try:
        lexer = shlex.shlex(normalized, posix=True)
        lexer.whitespace += ";"
        lexer.whitespace_split = True
        lexer.commenters = ""
        parts = list(lexer)
    except ValueError as exc:
        raise ValueError(f"ویژگی‌های نمودار از نظر نقل‌قول معتبر نیستند: {exc}") from exc
    for part in parts:
        if "=" not in part:
            raise ValueError(f"ویژگی نمودار باید به شکل key=value باشد: {part}")
        key, value = part.split("=", 1)
        key = key.strip().lower()
        value = value.strip()
        if not key or not value:
            raise ValueError(f"ویژگی نمودار ناقص است: {part}")
        if key in result:
            raise ValueError(f"ویژگی تکراری نمودار: {key}")
        result[key] = value
    return result


def _parse_declared_diagram(lines: list[str], fence_info: str) -> tuple[dict[str, Any] | None, str | None]:
    """تبدیل DSL نمودار به IR؛ هیچ برداشت معنایی با مدل زبانی انجام نمی‌شود.

    دستورهای پشتیبانی‌شده:
      title: عنوان
      direction: TB | LR
      group id: عنوان گروه
      lane id: عنوان مسیر مسئولیت
      node id [shape=process; group=g; lane=l; rank=0]: برچسب گره
      edge a -> b [label="شرط"]
      note node_id: توضیح وابسته به گره
    """
    diagram_type = _diagram_type_from_fence_info(fence_info)
    if not diagram_type or diagram_type.startswith("__unsupported__:"):
        return None, f"شناسه نوع نمودار پشتیبانی نمی‌شود: {diagram_type}"

    direction_match = re.search(r"(?:^|\s)direction\s*=\s*([^\s]+)", fence_info or "", re.I)
    if direction_match and direction_match.group(1).upper() not in {"LR", "TB"}:
        return None, f"جهت چیدمان نامعتبر: {direction_match.group(1)}"
    spec: dict[str, Any] = {
        "type": diagram_type,
        "direction": _diagram_direction_from_fence_info(fence_info),
        "title": "",
        "nodes": [],
        "edges": [],
        "groups": {},
        "lanes": {},
        "notes": [],
        "source_lines": len(lines),
    }
    node_by_id: dict[str, dict[str, Any]] = {}
    pending_node_index: int | None = None
    saw_directive = False

    for line_no, raw in enumerate(lines, start=1):
        if not raw.strip():
            pending_node_index = None
            continue
        stripped = raw.strip()
        if stripped.startswith(("# ", "//")):
            pending_node_index = None
            continue

        match = re.match(r"^\s*(?:title|عنوان)\s*[:：]\s*(.*)$", raw, re.I)
        if match:
            spec["title"] = match.group(1).strip()
            pending_node_index = None
            saw_directive = True
            continue

        match = re.match(r"^\s*direction\s*[:：]\s*(LR|TB)\s*$", raw, re.I)
        if match:
            spec["direction"] = match.group(1).upper()
            pending_node_index = None
            saw_directive = True
            continue

        match = _DIAGRAM_GROUP_RE.match(raw)
        if match:
            group_id, label = match.group(1), match.group(2).strip()
            if group_id in spec["groups"]:
                return None, f"شناسه گروه تکراری است: {group_id} (خط {line_no})"
            spec["groups"][group_id] = label
            pending_node_index = None
            saw_directive = True
            continue

        match = _DIAGRAM_LANE_RE.match(raw)
        if match:
            lane_id, label = match.group(1), match.group(2).strip()
            if lane_id in spec["lanes"]:
                return None, f"شناسه Swimlane تکراری است: {lane_id} (خط {line_no})"
            spec["lanes"][lane_id] = label
            pending_node_index = None
            saw_directive = True
            continue

        match = _DIAGRAM_NODE_RE.match(raw)
        if match:
            node_id, raw_attrs, label = match.group(1), match.group(2) or "", match.group(3).strip()
            if node_id in node_by_id:
                return None, f"شناسه گره تکراری است: {node_id} (خط {line_no})"
            try:
                attrs = _parse_diagram_attributes(raw_attrs)
            except ValueError as exc:
                return None, f"{exc} (خط {line_no})"
            node = {
                "id": node_id,
                "label": label,
                "shape": attrs.pop("shape", "process").lower(),
                "group": attrs.pop("group", ""),
                "lane": attrs.pop("lane", ""),
                "rank": attrs.pop("rank", ""),
                "attrs": attrs,
                "source_line": line_no,
            }
            if not label:
                return None, f"برچسب گره خالی است: {node_id} (خط {line_no})"
            if node["rank"]:
                try:
                    node["rank"] = int(node["rank"])
                except ValueError:
                    return None, f"rank گره باید عدد صحیح باشد: {node_id} (خط {line_no})"
            else:
                node["rank"] = None
            spec["nodes"].append(node)
            node_by_id[node_id] = node
            pending_node_index = len(spec["nodes"]) - 1
            saw_directive = True
            continue

        match = _DIAGRAM_EDGE_RE.match(raw)
        if match:
            source, operator, target = match.group(1), match.group(2), match.group(3)
            raw_attrs, trailing_label = match.group(4) or "", (match.group(5) or "").strip()
            try:
                attrs = _parse_diagram_attributes(raw_attrs)
            except ValueError as exc:
                return None, f"{exc} (خط {line_no})"
            label = attrs.pop("label", trailing_label)
            edge = {
                "source": source,
                "target": target,
                "label": label,
                "style": attrs.pop("style", "solid").lower(),
                "kind": attrs.pop("kind", "directed").lower(),
                "attrs": attrs,
                "source_line": line_no,
            }
            if operator == "<-":
                edge["source"], edge["target"] = target, source
            spec["edges"].append(edge)
            if operator == "<->":
                reverse = dict(edge)
                reverse["source"], reverse["target"] = edge["target"], edge["source"]
                spec["edges"].append(reverse)
            pending_node_index = None
            saw_directive = True
            continue

        match = _DIAGRAM_NOTE_RE.match(raw)
        if match:
            spec["notes"].append({"target": match.group(1), "text": match.group(2).strip(), "source_line": line_no})
            pending_node_index = None
            saw_directive = True
            continue

        # ادامه برچسب گره فقط با پیشوند روشن «|» مجاز است تا تورفتگی تصادفی
        # یا متن نامرتبط به‌اشتباه جزئی از گره تلقی نشود.
        continuation = re.match(r"^\s*\|\s?(.*)$", raw)
        if continuation and pending_node_index is not None:
            spec["nodes"][pending_node_index]["label"] += "\n" + continuation.group(1)
            continue

        return None, f"دستور DSL ناشناخته یا ناقص است (خط {line_no}): {stripped[:100]}"

    if not saw_directive or not spec["nodes"]:
        return None, "بلوک دارای شناسه diagram است، اما دستور node معتبر برای DSL پیدا نشد."

    for node in spec["nodes"]:
        if node["group"] and node["group"] not in spec["groups"]:
            return None, f"گروه معرفی‌نشده در گره {node['id']}: {node['group']}"
        if node["lane"] and node["lane"] not in spec["lanes"]:
            return None, f"مسیر مسئولیت معرفی‌نشده در گره {node['id']}: {node['lane']}"

    for edge in spec["edges"]:
        if edge["source"] not in node_by_id or edge["target"] not in node_by_id:
            return None, (
                f"یال به گره تعریف‌نشده اشاره می‌کند: "
                f"{edge['source']} -> {edge['target']} (خط {edge['source_line']})"
            )

    for note in spec["notes"]:
        if note["target"] not in node_by_id:
            return None, f"یادداشت به گره تعریف‌نشده اشاره می‌کند: {note['target']}"

    if spec["type"] == "swimlane":
        if not spec["lanes"]:
            return None, "نمودار swimlane باید دست‌کم یک lane تعریف کند."
        unassigned = [n["id"] for n in spec["nodes"] if not n["lane"]]
        if unassigned:
            return None, "تمام گره‌های swimlane باید lane داشته باشند: " + ", ".join(unassigned)

    if spec["type"] in {"hierarchy", "organization_chart", "layered_architecture", "process_flow", "system_network"} and not spec["edges"]:
        return None, f"برای نمودار {spec['type']} هیچ edge صریحی تعریف نشده است."

    if spec["type"] == "conceptual_model" and len(spec["nodes"]) < 2:
        return None, "conceptual_model باید دست‌کم دو مؤلفه مفهومی داشته باشد."

    if spec["type"] == "conceptual_model":
        empty_groups = [group_id for group_id in spec["groups"] if not any(n["group"] == group_id for n in spec["nodes"])]
        if empty_groups:
            return None, "گروه مفهومی بدون گره تعریف شده است: " + ", ".join(empty_groups)

    if spec["type"] == "layered_architecture" and not spec["groups"]:
        # گروه‌ها در این نوع نمودار معادل لایه‌ها هستند؛ rank صریح هم مجاز است.
        if not any(node["rank"] is not None for node in spec["nodes"]):
            return None, "برای layered_architecture باید group یا rank گره‌ها مشخص شود."

    spec["node_by_id"] = node_by_id
    return spec, None


def _diagram_compute_ranks(spec: dict[str, Any]) -> tuple[dict[str, int], bool]:
    """محاسبه رتبه لایه‌ها با topological sort؛ در گراف دوری، از حدس اتصال خودداری می‌شود."""
    nodes = spec["nodes"]
    ids = [node["id"] for node in nodes]
    edges = spec["edges"]
    explicit_ranks = all(node["rank"] is not None for node in nodes)

    indegree = {node_id: 0 for node_id in ids}
    outgoing: dict[str, list[str]] = {node_id: [] for node_id in ids}
    for edge in edges:
        source, target = edge["source"], edge["target"]
        if target not in outgoing[source]:
            outgoing[source].append(target)
            indegree[target] += 1

    order_index = {node_id: i for i, node_id in enumerate(ids)}
    queue = sorted([node_id for node_id in ids if indegree[node_id] == 0], key=order_index.get)
    if explicit_ranks:
        ranks = {node["id"]: int(node["rank"]) for node in nodes}
    else:
        ranks = {node_id: 0 for node_id in ids}
    visited = 0
    while queue:
        current = queue.pop(0)
        visited += 1
        for target in outgoing[current]:
            ranks[target] = max(ranks[target], ranks[current] + 1)
            indegree[target] -= 1
            if indegree[target] == 0:
                queue.append(target)
                queue.sort(key=order_index.get)

    if visited != len(ids):
        # در گراف چرخه‌دار، ترتیب خطی مصنوعی تولید نمی‌کنیم؛ رتبه‌های صریح
        # حفظ می‌شوند و همه edgeها در ماتریس ارتباطات نمایش داده می‌شوند.
        if explicit_ranks:
            return ranks, True
        return {node_id: 0 for node_id in ids}, True

    # rank صریح بخشی از قید چیدمان است، اما هرگز ترتیب توپولوژیک را وارونه نمی‌کند.
    explicit = {node["id"]: node["rank"] for node in nodes if node["rank"] is not None}
    if explicit:
        for node in nodes:
            if node["id"] in explicit:
                ranks[node["id"]] = max(ranks[node["id"]], int(explicit[node["id"]]))
        for _ in range(len(nodes)):
            changed = False
            for edge in edges:
                minimum = ranks[edge["source"]] + 1
                if ranks[edge["target"]] < minimum:
                    ranks[edge["target"]] = minimum
                    changed = True
            if not changed:
                break
    return ranks, False


def _diagram_add_text(paragraph, text_value: str, size: float = 8.5, bold: bool = False, color: str | None = None) -> None:
    rtl = bool(re.search(r"[\u0600-\u06FF]", text_value))
    style_paragraph(
        paragraph,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        font_size=size,
        space_before=0,
        space_after=1,
        line_spacing=1.02,
        rtl=rtl,
    )
    add_code_text_runs(paragraph, text_value, font_size=size, default_direction="rtl" if rtl else "ltr")
    for run in paragraph.runs:
        if bold:
            run.bold = True
        if color:
            run.font.color.rgb = RGBColor.from_string(color)


def _diagram_render_node_cell(cell, node: dict[str, Any], *, compact: bool = False) -> None:
    shape = node.get("shape", "process")
    fills = {
        "terminator": "1F3864",
        "decision": "FFF2CC",
        "event": "E2F0D9",
        "data": "E4DFEC",
        "document": "DDEBF7",
        "subprocess": "D9EAD3",
        "process": "EAF0F7",
    }
    fill = fills.get(shape, "EAF0F7")
    set_cell_shading(cell, fill)
    set_cell_margins(cell, top=75 if compact else 115, start=85 if compact else 130, bottom=75 if compact else 115, end=85 if compact else 130)
    cell.text = ""
    label = node["label"]
    if shape == "decision":
        label = "◇  " + label
    elif shape == "terminator":
        label = "●  " + label
    for idx, line in enumerate(label.splitlines() or [label]):
        p = cell.paragraphs[0] if idx == 0 else cell.add_paragraph()
        color = "FFFFFF" if shape == "terminator" else "1F2937"
        _diagram_add_text(p, line.strip(), size=8.0 if compact else 8.8, bold=(idx == 0), color=color)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def _diagram_make_table(doc, node_list: list[dict[str, Any]], *, max_columns: int = 4, compact: bool = False):
    """جدول کارت‌های گره؛ ترتیب گره‌ها عین ترتیب تعریف‌شده حفظ می‌شود."""
    if not node_list:
        return None
    columns = min(max_columns, len(node_list))
    rows = (len(node_list) + columns - 1) // columns
    table = doc.add_table(rows=rows, cols=columns)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_fixed_layout(table)
    set_table_borders(table, color="8292A5", size=6)
    bidi = _get_or_add(table._tbl.tblPr, "w:bidiVisual")
    bidi.set(qn("w:val"), "0")
    width = _diagram_available_width(doc) / columns
    for row in range(rows):
        set_row_cant_split(table.rows[row])
        for col in range(columns):
            cell = table.cell(row, col)
            set_cell_width(cell, width)
            index = row * columns + col
            if index < len(node_list):
                _diagram_render_node_cell(cell, node_list[index], compact=compact)
            else:
                cell.text = ""
                set_cell_shading(cell, "FFFFFF")
    return table


def _diagram_edge_lines(spec: dict[str, Any], source_ids: set[str] | None = None, target_ids: set[str] | None = None) -> list[str]:
    """نمایش متنی یال‌های واقعی؛ برای چندشاخه‌ها از تولید فلش حدسی جلوگیری می‌کند."""
    node_by_id = spec["node_by_id"]
    result = []
    for edge in spec["edges"]:
        if source_ids is not None and edge["source"] not in source_ids:
            continue
        if target_ids is not None and edge["target"] not in target_ids:
            continue
        source_label = node_by_id[edge["source"]]["label"].replace("\n", " / ")
        target_label = node_by_id[edge["target"]]["label"].replace("\n", " / ")
        source_label = source_label[:75] + ("…" if len(source_label) > 75 else "")
        target_label = target_label[:75] + ("…" if len(target_label) > 75 else "")
        label = f"  ({edge['label']})" if edge.get("label") else ""
        result.append(f"{source_label}  →  {target_label}{label}")
    return result


def _diagram_render_edge_ledger(doc, spec: dict[str, Any], edges: list[dict[str, Any]], heading: str = "ارتباطات صریح") -> None:
    if not edges:
        return
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(1)
    _diagram_add_text(p, heading, size=8.2, bold=True, color="526273")
    node_by_id = spec["node_by_id"]
    table = doc.add_table(rows=len(edges), cols=3)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_fixed_layout(table)
    set_table_borders(table, color="D5DCE5", size=4)
    bidi = _get_or_add(table._tbl.tblPr, "w:bidiVisual")
    bidi.set(qn("w:val"), "0")
    widths = [2.75, 1.55, 2.75]
    for row_idx, edge in enumerate(edges):
        set_row_cant_split(table.rows[row_idx])
        source = node_by_id[edge["source"]]["label"].replace("\n", " / ")
        target = node_by_id[edge["target"]]["label"].replace("\n", " / ")
        relation = "→" + (f"\n{edge['label']}" if edge.get("label") else "")
        for col, value in enumerate((source, relation, target)):
            cell = table.cell(row_idx, col)
            set_cell_width(cell, widths[col])
            set_cell_margins(cell, top=50, start=65, bottom=50, end=65)
            if col == 1:
                set_cell_shading(cell, "F3F6F9")
            cell.text = ""
            _diagram_add_text(cell.paragraphs[0], value, size=7.4, bold=(col == 1), color="526273" if col == 1 else None)


def _diagram_set_cell_borders(cell, *, color: str = "000000", size: int = 8, val: str = "single") -> None:
    """Set explicit borders on one diagram cell."""
    tc_pr = cell._tc.get_or_add_tcPr()
    borders = _get_or_add(tc_pr, "w:tcBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = _get_or_add(borders, f"w:{edge}")
        element.set(qn("w:val"), val)
        if val != "nil":
            element.set(qn("w:sz"), str(size))
            element.set(qn("w:space"), "0")
            element.set(qn("w:color"), color)


def _diagram_set_table_borders_none(table) -> None:
    """Remove default table gridlines; only hierarchy node cells get borders."""
    tbl_pr = table._tbl.tblPr
    borders = _get_or_add(tbl_pr, "w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = _get_or_add(borders, f"w:{edge}")
        element.set(qn("w:val"), "nil")


def _diagram_build_tree_layout(spec: dict[str, Any]) -> dict[str, Any] | None:
    """Build a deterministic tree layout for a true organization chart.

    The chart is eligible only when every non-root node has exactly one parent
    and the directed graph is an acyclic forest. Edge order follows node order.
    """
    nodes = spec["nodes"]
    node_ids = [node["id"] for node in nodes]
    node_order = {node_id: index for index, node_id in enumerate(node_ids)}
    children: dict[str, list[str]] = {node_id: [] for node_id in node_ids}
    parents: dict[str, list[str]] = {node_id: [] for node_id in node_ids}

    for edge in spec["edges"]:
        source, target = edge["source"], edge["target"]
        if target not in children[source]:
            children[source].append(target)
            parents[target].append(source)

    # A conventional org chart is a tree/forest, not a general dependency graph.
    if any(len(parent_list) > 1 for parent_list in parents.values()):
        return None

    # The first declared child is the primary/leftmost-in-source item and
    # should appear on the RIGHT in an RTL document. The visual grid is laid
    # out left-to-right, so DFS visits siblings in reverse declaration order.
    for node_id in children:
        children[node_id].sort(key=node_order.get, reverse=True)

    roots = [node_id for node_id in node_ids if not parents[node_id]]
    roots.reverse()
    if not roots:
        return None

    intervals: dict[str, tuple[int, int]] = {}
    levels: dict[int, list[str]] = {}
    visiting: set[str] = set()
    visited: set[str] = set()
    cursor = 0

    def assign(node_id: str, depth: int) -> tuple[int, int] | None:
        nonlocal cursor
        if node_id in visiting:
            return None
        if node_id in visited:
            return None
        visiting.add(node_id)
        levels.setdefault(depth, []).append(node_id)
        if not children[node_id]:
            start = cursor
            cursor += 1
            end = cursor
        else:
            child_intervals = []
            for child_id in children[node_id]:
                child_interval = assign(child_id, depth + 1)
                if child_interval is None:
                    return None
                child_intervals.append(child_interval)
            start = child_intervals[0][0]
            end = child_intervals[-1][1]
        visiting.remove(node_id)
        visited.add(node_id)
        intervals[node_id] = (start, end)
        return start, end

    for root_id in roots:
        if assign(root_id, 0) is None:
            return None
    if len(visited) != len(nodes) or cursor < 1:
        return None

    return {
        "children": children,
        "parents": parents,
        "roots": roots,
        "intervals": intervals,
        "levels": levels,
        "leaf_slots": cursor,
        "node_order": node_order,
    }


def _diagram_make_org_connector_image(
    children: dict[str, list[str]],
    intervals: dict[str, tuple[int, int]],
    parent_ids: list[str],
    leaf_slots: int,
    *,
    width_px: int = 1500,
    height_px: int = 92,
) -> BytesIO:
    """Draw only the connector geometry between two tree levels (no text)."""
    image = Image.new("RGBA", (width_px, height_px), (255, 255, 255, 0))
    draw = ImageDraw.Draw(image)
    line_color = (0, 0, 0, 255)
    line_width = 5
    mid_y = height_px // 2

    def center_x(node_id: str) -> int:
        start, end = intervals[node_id]
        return int(round(((start + end) / 2.0) * width_px / leaf_slots))

    for parent_id in parent_ids:
        child_ids = children[parent_id]
        if not child_ids:
            continue
        parent_x = center_x(parent_id)
        child_centers = [center_x(child_id) for child_id in child_ids]
        if len(child_centers) == 1:
            draw.line((parent_x, 0, child_centers[0], height_px - 1), fill=line_color, width=line_width)
            continue
        draw.line((parent_x, 0, parent_x, mid_y), fill=line_color, width=line_width)
        draw.line((min(child_centers), mid_y, max(child_centers), mid_y), fill=line_color, width=line_width)
        for child_x in child_centers:
            draw.line((child_x, mid_y, child_x, height_px - 1), fill=line_color, width=line_width)

    output = BytesIO()
    image.save(output, format="PNG", optimize=True)
    output.seek(0)
    return output


def _diagram_org_label_lines(label: str) -> list[str]:
    """Separate Persian role, English title and Persian descriptor for legibility.

    Mixed-script content inside one pair of parentheses is a common source of
    confusing visual BiDi ordering in Word. In org charts, separate lines retain
    the complete label while making each script independently readable.
    """
    value = (label or "").strip()
    match = re.match(r"^(.*?)\s*[（(](.*)[）)]\s*$", value, re.DOTALL)
    if not match:
        return [value] if value else [""]

    primary = match.group(1).strip()
    inner = match.group(2).strip()
    if not primary or not re.search(r"[\u0600-\u06FF]", primary) or not re.search(r"[A-Za-z]", inner):
        return [value]

    parts = re.split(r"\s+[–—-]\s+", inner, maxsplit=1)
    lines = [primary, parts[0].strip()]
    if len(parts) > 1 and parts[1].strip():
        lines.append(parts[1].strip())
    return [line for line in lines if line]


def _diagram_render_org_node_cell(
    cell,
    node: dict[str, Any],
    *,
    is_root: bool,
    depth: int,
    relationship_label: str = "",
) -> None:
    """Render one organization-chart role with clear visual hierarchy."""
    cell.text = ""
    if is_root:
        fill, text_color, font_size = "202020", "FFFFFF", 10.0
    else:
        fill = "EAEAEA" if depth == 1 else "F7F7F7"
        text_color, font_size = "111111", 9.0
    set_cell_shading(cell, fill)
    set_cell_margins(cell, top=130, start=125, bottom=130, end=125)
    _diagram_set_cell_borders(cell, color="000000", size=10 if is_root else 8)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    label_lines = _diagram_org_label_lines(node["label"])
    for line_index, line in enumerate(label_lines):
        paragraph = cell.paragraphs[0] if line_index == 0 else cell.add_paragraph()
        line_is_persian = bool(re.search(r"[\u0600-\u06FF]", line))
        line_size = font_size if line_index == 0 else (font_size - 0.5 if line_is_persian else font_size - 0.8)
        _diagram_add_text(
            paragraph,
            line,
            size=line_size,
            bold=(line_index == 0 or not line_is_persian),
            color=text_color,
        )
        paragraph.paragraph_format.space_before = Pt(0)
        paragraph.paragraph_format.space_after = Pt(0)
        paragraph.paragraph_format.keep_together = True

    # Edge labels in an organization chart describe the direct reporting
    # relationship. Keep each label inside its child box instead of creating
    # a separate connection ledger that visually detaches it from the role.
    if relationship_label and not is_root:
        rel_p = cell.add_paragraph()
        _diagram_add_text(rel_p, relationship_label, size=7.4, bold=False, color="444444")
        rel_p.paragraph_format.space_before = Pt(2)
        rel_p.paragraph_format.space_after = Pt(0)
        rel_p.paragraph_format.keep_together = True


def _diagram_render_organization_chart(doc, spec: dict[str, Any], *, width_inches: float = 7.05) -> bool:
    """Render a tree organization chart as boxes plus true branch connectors.

    Unlike the generic graph renderer, this does not create a redundant edge
    ledger. It is intentionally limited to directed forests with one parent per
    non-root node; non-tree graphs continue through the generic safe fallback.
    """
    layout = _diagram_build_tree_layout(spec)
    if layout is None:
        return False

    children = layout["children"]
    intervals = layout["intervals"]
    levels = layout["levels"]
    leaf_slots = layout["leaf_slots"]
    slot_width = width_inches / leaf_slots
    relationship_labels = {
        edge["target"]: edge.get("label", "")
        for edge in spec["edges"]
        if edge.get("label")
    }

    for depth in sorted(levels):
        level_ids = levels[depth]
        table = doc.add_table(rows=1, cols=leaf_slots)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        set_table_fixed_layout(table)
        _diagram_set_table_borders_none(table)
        bidi = _get_or_add(table._tbl.tblPr, "w:bidiVisual")
        bidi.set(qn("w:val"), "0")
        set_row_cant_split(table.rows[0])

        # Define every grid column before merging so all levels share identical geometry.
        for col in range(leaf_slots):
            cell = table.cell(0, col)
            set_cell_width(cell, slot_width)
            set_cell_margins(cell, top=0, start=0, bottom=0, end=0)
            _diagram_set_cell_borders(cell, val="nil")

        for node_id in level_ids:
            start, end = intervals[node_id]
            cell = table.cell(0, start) if end - start == 1 else table.cell(0, start).merge(table.cell(0, end - 1))
            set_cell_width(cell, slot_width * (end - start))
            node = spec["node_by_id"][node_id]
            _diagram_render_org_node_cell(
                cell,
                node,
                is_root=(node_id in layout["roots"]),
                depth=depth,
                relationship_label=relationship_labels.get(node_id, ""),
            )

        if depth < max(levels):
            next_ids = [node_id for node_id in level_ids if children[node_id]]
            # Connector image has the same fixed width as each tier table,
            # which keeps branch points aligned with the node-box centers.
            connector_stream = _diagram_make_org_connector_image(
                children,
                intervals,
                next_ids,
                leaf_slots,
            )
            connector_p = doc.add_paragraph()
            connector_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_paragraph_rtl(connector_p, False)
            connector_p.paragraph_format.space_before = Pt(0)
            connector_p.paragraph_format.space_after = Pt(0)
            connector_p.paragraph_format.line_spacing = 1.0
            connector_p.paragraph_format.keep_together = True
            connector_p.add_run().add_picture(
                connector_stream,
                width=Inches(width_inches),
                height=Inches(0.43),
            )

    return True


def _diagram_render_flow_arrow_cell(cell, arrow: str) -> None:
    """Render one explicit left/right flow arrow in an unboxed cell."""
    cell.text = ""
    set_cell_margins(cell, top=0, start=0, bottom=0, end=0)
    _diagram_set_cell_borders(cell, val="nil")
    paragraph = cell.paragraphs[0]
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_rtl(paragraph, False)
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    run = paragraph.add_run(arrow)
    set_directional_symbol_font(run, size=14, bold=True, color="111111")
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def _diagram_render_wrapped_lr_chain(doc, ordered_nodes: list[dict[str, Any]], spec: dict[str, Any], *, width_inches: float = 7.05) -> None:
    """Render a long LR process chain as readable three-node serpentine rows."""
    node_by_id = spec["node_by_id"]
    edge_by_pair = {(edge["source"], edge["target"]): edge for edge in spec["edges"]}
    nodes_per_row = 3
    arrow_width = 0.30
    node_width = (width_inches - 2 * arrow_width) / 3
    row_chunks = [ordered_nodes[i:i + nodes_per_row] for i in range(0, len(ordered_nodes), nodes_per_row)]

    for row_index, chronological_chunk in enumerate(row_chunks):
        direction_lr = (row_index % 2 == 0)
        physical_nodes = chronological_chunk if direction_lr else list(reversed(chronological_chunk))
        table = doc.add_table(rows=1, cols=5)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        set_table_fixed_layout(table)
        _diagram_set_table_borders_none(table)
        set_row_cant_split(table.rows[0])
        widths = [node_width, arrow_width, node_width, arrow_width, node_width]

        for col, col_width in enumerate(widths):
            cell = table.cell(0, col)
            set_cell_width(cell, col_width)
            set_cell_margins(cell, top=0, start=0, bottom=0, end=0)
            _diagram_set_cell_borders(cell, val="nil")

        node_columns = (0, 2, 4)
        offset = 0 if direction_lr else (3 - len(physical_nodes))
        for position, node in enumerate(physical_nodes):
            physical_position = position + offset
            cell = table.cell(0, node_columns[physical_position])
            set_cell_width(cell, node_width)
            set_cell_margins(cell, top=110, start=85, bottom=110, end=85)
            _diagram_set_cell_borders(cell, color="000000", size=8)
            _diagram_render_node_cell(cell, node, compact=True)

        for position in range(len(physical_nodes) - 1):
            left_node = physical_nodes[position]
            right_node = physical_nodes[position + 1]
            if direction_lr:
                arrow = "→"
                edge_key = (left_node["id"], right_node["id"])
            else:
                arrow = "←"
                edge_key = (right_node["id"], left_node["id"])
            _diagram_render_flow_arrow_cell(table.cell(0, node_columns[position + offset] + 1), arrow)
            edge = edge_by_pair.get(edge_key)
            if edge and edge.get("label"):
                # Edge labels cannot fit legibly in the narrow connector cell.
                # Keep the complete relation in a compact note below this row.
                label_p = doc.add_paragraph()
                _diagram_add_text(label_p, edge["label"], size=7.2, color="333333")

        # Empty node slots remain unboxed and preserve the three-column grid.
        occupied_positions = {position + offset for position in range(len(physical_nodes))}
        for position in range(3):
            if position in occupied_positions:
                continue
            blank = table.cell(0, node_columns[position])
            blank.text = ""
            _diagram_set_cell_borders(blank, val="nil")

        if row_index < len(row_chunks) - 1:
            # A down connector is aligned with the end of the current serpentine row.
            connector = doc.add_table(rows=1, cols=5)
            connector.alignment = WD_TABLE_ALIGNMENT.CENTER
            connector.autofit = False
            set_table_fixed_layout(connector)
            _diagram_set_table_borders_none(connector)
            for col, col_width in enumerate(widths):
                set_cell_width(connector.cell(0, col), col_width)
                set_cell_margins(connector.cell(0, col), top=0, start=0, bottom=0, end=0)
                _diagram_set_cell_borders(connector.cell(0, col), val="nil")
            end_node_column = 4 if direction_lr else 0
            down_cell = connector.cell(0, end_node_column)
            paragraph = down_cell.paragraphs[0]
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_paragraph_rtl(paragraph, False)
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            run = paragraph.add_run("↓")
            set_directional_symbol_font(run, size=14, bold=True, color="111111")
            spacer = doc.add_paragraph()
            spacer.paragraph_format.space_before = Pt(0)
            spacer.paragraph_format.space_after = Pt(0)


def _diagram_render_concept_group(cell, group_title: str, group_nodes: list[dict[str, Any]]) -> None:
    """Render a conceptual group as a peer container, never as a sequence layer."""
    set_cell_shading(cell, "F7F9FC")
    set_cell_margins(cell, top=95, start=95, bottom=95, end=95)
    cell.text = ""
    heading = cell.paragraphs[0]
    _diagram_add_text(heading, group_title, size=9.0, bold=True, color="1F3864")
    heading.paragraph_format.space_after = Pt(4)

    if not group_nodes:
        return
    # Keep members vertically stacked inside their group container; this is a
    # neutral list, not a sequence, because no arrows or ordering are implied.
    columns = 1
    rows = len(group_nodes)
    nested = cell.add_table(rows=rows, cols=columns)
    nested.alignment = WD_TABLE_ALIGNMENT.CENTER
    nested.autofit = False
    set_table_fixed_layout(nested)
    set_table_borders(nested, color="AAB8C8", size=5)
    nested_bidi = _get_or_add(nested._tbl.tblPr, "w:bidiVisual")
    nested_bidi.set(qn("w:val"), "1")
    width = 3.35 / columns
    for row_idx in range(rows):
        set_row_cant_split(nested.rows[row_idx])
        for col_idx in range(columns):
            node_index = row_idx * columns + col_idx
            inner = nested.cell(row_idx, col_idx)
            set_cell_width(inner, width)
            if node_index < len(group_nodes):
                _diagram_render_node_cell(inner, group_nodes[node_index], compact=True)
            else:
                inner.text = ""
                set_cell_shading(inner, "FFFFFF")


def _render_conceptual_model(doc, spec: dict[str, Any]) -> None:
    """Render grouped concepts as peer groups; group order never creates edges."""
    groups = list(spec["groups"].items())
    ungrouped = [node for node in spec["nodes"] if not node.get("group")]
    if ungrouped:
        groups.append(("__ungrouped__", "سایر مؤلفه‌های مدل"))

    if not groups:
        groups = [("__all__", "مؤلفه‌های مدل")]

    group_nodes_map: dict[str, list[dict[str, Any]]] = {}
    for group_id, _label in groups:
        if group_id == "__ungrouped__":
            group_nodes_map[group_id] = ungrouped
        elif group_id == "__all__":
            group_nodes_map[group_id] = list(spec["nodes"])
        else:
            group_nodes_map[group_id] = [n for n in spec["nodes"] if n.get("group") == group_id]

    columns = min(2, len(groups))
    rows = (len(groups) + columns - 1) // columns
    table = doc.add_table(rows=rows, cols=columns)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_fixed_layout(table)
    set_table_borders(table, color="8292A5", size=7)
    bidi = _get_or_add(table._tbl.tblPr, "w:bidiVisual")
    # RTL visual order: the first declared conceptual group appears in the right column.
    bidi.set(qn("w:val"), "1")
    width = _diagram_available_width(doc) / columns

    for row_idx in range(rows):
        set_row_cant_split(table.rows[row_idx])
        for col_idx in range(columns):
            group_index = row_idx * columns + col_idx
            cell = table.cell(row_idx, col_idx)
            set_cell_width(cell, width)
            if group_index < len(groups):
                group_id, group_title = groups[group_index]
                _diagram_render_concept_group(cell, group_title, group_nodes_map[group_id])
            else:
                cell.text = ""
                set_cell_shading(cell, "FFFFFF")

    # Explicit edges, if any, are shown separately. No relation is inferred from groups.
    _diagram_render_edge_ledger(doc, spec, spec["edges"], heading="روابط صریح میان مؤلفه‌های مدل")



def _diagram_render_node_cell_in_paragraph(paragraph, node: dict[str, Any]) -> None:
    """Render a node label as a peer component within a common layer container."""
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_paragraph_rtl(paragraph, bool(re.search(r"[\u0600-\u06FF]", node["label"])))
    paragraph.paragraph_format.space_before = Pt(2)
    paragraph.paragraph_format.space_after = Pt(2)
    label = node["label"]
    line_is_persian = bool(re.search(r"[\u0600-\u06FF]", label))
    add_directional_text_runs(paragraph, label, font_size=9.0, bold=True, default_direction="rtl" if line_is_persian else "ltr")


def _diagram_render_layered_architecture(
    doc, spec: dict[str, Any], *, width_inches: float = 7.05
) -> bool:
    """Render grouped architecture tiers as real containers with explicit links.

    Each declared group becomes one bounded layer: a visible layer header and
    its node(s) inside the same table. Explicit inter-tier edges are drawn in
    the gap between containers and aligned to their actual target node. A
    simple two-node same-tier edge is embedded between the two peer nodes.
    No dependency is inferred from group order or co-membership.

    The renderer intentionally falls back when a graph cannot be represented
    without ambiguity; every unrendered explicit edge is preserved in a ledger.
    """
    if spec.get("direction", "TB") != "TB" or not spec.get("groups"):
        return False

    group_order = list(spec["groups"].keys())
    group_nodes: dict[str, list[dict[str, Any]]] = {
        group_id: [node for node in spec["nodes"] if node.get("group") == group_id]
        for group_id in group_order
    }
    if any(not group_nodes[group_id] for group_id in group_order):
        return False

    ungrouped = [node for node in spec["nodes"] if not node.get("group")]
    if ungrouped:
        group_order.append("__ungrouped__")
        group_nodes["__ungrouped__"] = ungrouped

    node_group = {
        node["id"]: (node.get("group") or "__ungrouped__")
        for node in spec["nodes"]
    }
    edge_items = list(enumerate(spec["edges"]))
    consumed_edges: set[int] = set()
    layouts: dict[str, dict[str, Any]] = {}

    def _set_layer_header(cell, group_id: str) -> None:
        cell.text = ""
        set_cell_shading(cell, "D9D9D9")
        set_cell_margins(cell, top=65, start=90, bottom=65, end=90)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        p = cell.paragraphs[0]
        _diagram_add_text(
            p,
            spec["groups"].get(group_id, "اجزای بدون تخصیص به لایه"),
            size=9.0,
            bold=True,
            color="111111",
        )
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)

    def _render_card(cell, node: dict[str, Any]) -> None:
        _diagram_set_cell_borders(cell, color="000000", size=7)
        _diagram_render_node_cell(cell, node, compact=False)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    def _render_relation(cell, edge: dict[str, Any]) -> None:
        cell.text = ""
        set_cell_margins(cell, top=35, start=25, bottom=35, end=25)
        _diagram_set_cell_borders(cell, val="nil")
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        set_paragraph_rtl(p, False)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        arrow = p.add_run("←")
        set_directional_symbol_font(arrow, size=14, bold=True, color="111111")
        if edge.get("label"):
            label_p = cell.add_paragraph()
            _diagram_add_text(label_p, edge["label"], size=7.2, color="444444")
            label_p.paragraph_format.space_before = Pt(0)
            label_p.paragraph_format.space_after = Pt(0)

    def _new_layer_table(group_id: str, columns: int, widths: list[float]):
        table = doc.add_table(rows=2, cols=columns)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        set_table_fixed_layout(table)
        _diagram_set_table_borders_none(table)
        set_row_cant_split(table.rows[0])
        set_row_cant_split(table.rows[1])

        for col, col_width in enumerate(widths):
            for row_idx in (0, 1):
                cell = table.cell(row_idx, col)
                set_cell_width(cell, col_width)
                set_cell_margins(cell, top=0, start=0, bottom=0, end=0)
                _diagram_set_cell_borders(cell, val="nil")

        header = table.cell(0, 0) if columns == 1 else table.cell(0, 0).merge(table.cell(0, columns - 1))
        set_cell_width(header, width_inches)
        _set_layer_header(header, group_id)
        _diagram_set_cell_borders(header, color="000000", size=7)
        return table

    # Determine each layer's visual geometry before adding the incoming
    # connector so the arrow lands over the exact target component.
    for group_id in group_order:
        nodes_in_group = group_nodes[group_id]
        ids = {node["id"] for node in nodes_in_group}
        internal = [
            (edge_index, edge)
            for edge_index, edge in edge_items
            if edge["source"] in ids and edge["target"] in ids
        ]
        if len(nodes_in_group) == 2 and len(internal) == 1:
            edge_index, edge = internal[0]
            layouts[group_id] = {
                "columns": 3,
                "widths": [2.78, 1.49, 2.78],
                "node_columns": {edge["target"]: 0, edge["source"]: 2},
            }
        else:
            # A layer with multiple peer nodes and no single unambiguous
            # internal relation is displayed as a vertical list within one
            # full-width container. This avoids implying an order between peers.
            layouts[group_id] = {
                "columns": 1,
                "widths": [width_inches],
                "node_columns": {node["id"]: 0 for node in nodes_in_group},
            }

    def _render_incoming_connector(target_group: str, edges: list[tuple[int, dict[str, Any]]]) -> None:
        target_layout = layouts[target_group]
        if len(edges) != 1:
            _diagram_render_edge_ledger(
                doc, spec, [edge for _, edge in edges],
                heading="ارتباطات صریح ورودی به این لایه",
            )
            consumed_edges.update(index for index, _ in edges)
            return

        edge_index, edge = edges[0]
        columns = target_layout["columns"]
        widths = target_layout["widths"]
        target_col = target_layout["node_columns"].get(edge["target"], 0)
        connector = doc.add_table(rows=1, cols=columns)
        connector.alignment = WD_TABLE_ALIGNMENT.CENTER
        connector.autofit = False
        set_table_fixed_layout(connector)
        _diagram_set_table_borders_none(connector)
        set_row_cant_split(connector.rows[0])
        for col, col_width in enumerate(widths):
            cell = connector.cell(0, col)
            set_cell_width(cell, col_width)
            set_cell_margins(cell, top=0, start=0, bottom=0, end=0)
            _diagram_set_cell_borders(cell, val="nil")
            cell.text = ""
            if col != target_col:
                continue
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_paragraph_rtl(p, False)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            arrow = p.add_run("↓")
            set_directional_symbol_font(arrow, size=13, bold=True, color="111111")
            if edge.get("label"):
                label_p = cell.add_paragraph()
                _diagram_add_text(label_p, edge["label"], size=7.2, color="444444")
                label_p.paragraph_format.space_before = Pt(0)
                label_p.paragraph_format.space_after = Pt(0)
        consumed_edges.add(edge_index)

    for index, group_id in enumerate(group_order):
        current_ids = {node["id"] for node in group_nodes[group_id]}
        if index > 0:
            previous_ids = {node["id"] for node in group_nodes[group_order[index - 1]]}
            connecting = [
                (edge_index, edge)
                for edge_index, edge in edge_items
                if edge_index not in consumed_edges
                and edge["source"] in previous_ids
                and edge["target"] in current_ids
            ]
            if connecting:
                _render_incoming_connector(group_id, connecting)

        nodes_in_group = group_nodes[group_id]
        ids = {node["id"] for node in nodes_in_group}
        internal = [
            (edge_index, edge)
            for edge_index, edge in edge_items
            if edge_index not in consumed_edges
            and edge["source"] in ids and edge["target"] in ids
        ]

        layout = layouts[group_id]
        if len(nodes_in_group) == 2 and len(internal) == 1:
            edge_index, edge = internal[0]
            table = _new_layer_table(group_id, 3, layout["widths"])
            source_node = next(node for node in nodes_in_group if node["id"] == edge["source"])
            target_node = next(node for node in nodes_in_group if node["id"] == edge["target"])
            # RTL visual sequence: source at right, destination at left.
            _render_card(table.cell(1, 0), target_node)
            _render_relation(table.cell(1, 1), edge)
            _render_card(table.cell(1, 2), source_node)
            consumed_edges.add(edge_index)
        else:
            table = _new_layer_table(group_id, 1, [width_inches])
            body = table.cell(1, 0)
            body.text = ""
            set_cell_margins(body, top=35, start=35, bottom=35, end=35)
            _diagram_set_cell_borders(body, color="000000", size=7)
            body.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            # Preserve node declaration order. Multiple components in one
            # layer are peers unless a directed edge explicitly relates them.
            for node_index, node in enumerate(nodes_in_group):
                if node_index:
                    sep = body.add_paragraph()
                    _diagram_add_text(sep, "", size=2)
                    sep.paragraph_format.space_before = Pt(0)
                    sep.paragraph_format.space_after = Pt(1)
                p = body.paragraphs[0] if node_index == 0 else body.add_paragraph()
                _diagram_render_node_cell_in_paragraph(p, node)
            # _diagram_render_node_cell_in_paragraph draws the node label in the
            # containing layer body while keeping all peer components unsequenced.
            # Do not consume any internal edges here: if present, they will be
            # represented in the explicit relation ledger below.

        # Internal multi-edge groups are not collapsed to a guessed single arrow.
        # Their exact edges are retained in the precise ledger below.

    remaining = [(edge_index, edge) for edge_index, edge in edge_items if edge_index not in consumed_edges]
    if remaining:
        _diagram_render_edge_ledger(
            doc, spec, [edge for _, edge in remaining],
            heading="سایر ارتباطات صریح میان اجزای معماری",
        )
    return True

def _diagram_render_layered_chain(doc, spec: dict[str, Any], *, width_inches: float = 7.05) -> bool:
    """Render a simple grouped layered-architecture chain as connected RTL tiers.

    This renderer is intentionally conservative: it is used only when every
    declared group contains one node and the explicit edges connect each group
    to the next group in declaration order. Other graph shapes use the general
    relationship renderer without inferred links.
    """
    group_order = list(spec["groups"].keys())
    if len(group_order) < 2:
        return False

    group_nodes: dict[str, list[dict[str, Any]]] = {
        group_id: [node for node in spec["nodes"] if node.get("group") == group_id]
        for group_id in group_order
    }
    if any(len(group_nodes[group_id]) != 1 for group_id in group_order):
        return False
    if sum(len(items) for items in group_nodes.values()) != len(spec["nodes"]):
        return False

    expected_edges = []
    for index in range(len(group_order) - 1):
        source = group_nodes[group_order[index]][0]["id"]
        target = group_nodes[group_order[index + 1]][0]["id"]
        expected_edges.append((source, target))
    actual_edges = [(edge["source"], edge["target"]) for edge in spec["edges"]]
    if actual_edges != expected_edges:
        return False

    for index, group_id in enumerate(group_order):
        heading = doc.add_paragraph()
        _diagram_add_text(heading, spec["groups"][group_id], size=9.2, bold=True, color="111111")
        heading.paragraph_format.space_before = Pt(2)
        heading.paragraph_format.space_after = Pt(2)

        table = doc.add_table(rows=1, cols=1)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        set_table_fixed_layout(table)
        set_table_borders(table, color="000000", size=8)
        set_row_cant_split(table.rows[0])
        cell = table.cell(0, 0)
        set_cell_width(cell, width_inches)
        _diagram_render_node_cell(cell, group_nodes[group_id][0], compact=False)

        if index < len(group_order) - 1:
            edge = spec["edges"][index]
            arrow_p = doc.add_paragraph()
            arrow_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_paragraph_rtl(arrow_p, False)
            arrow_p.paragraph_format.space_before = Pt(0)
            arrow_p.paragraph_format.space_after = Pt(0)
            arrow_run = arrow_p.add_run("↓")
            set_directional_symbol_font(arrow_run, size=14, bold=True, color="111111")
            if edge.get("label"):
                label_p = doc.add_paragraph()
                _diagram_add_text(label_p, edge["label"], size=8.0, bold=False, color="444444")
                label_p.paragraph_format.space_before = Pt(0)
                label_p.paragraph_format.space_after = Pt(2)

    return True


def _diagram_render_process_flow_with_terminal_bypass(
    doc, spec: dict[str, Any], *, width_inches: float = 7.05
) -> bool:
    """Render a single-source/single-terminal DAG with explicit shortcuts.

    A longest main path is shown vertically (top-to-bottom for Persian page
    reading). Explicit edges that bypass an intermediate stage and reach the
    terminal node are displayed as dedicated branch callouts at their source.
    No edge is inferred, omitted, or repeated in a separate ledger.
    """
    nodes = spec["nodes"]
    edges = spec["edges"]
    ids = [node["id"] for node in nodes]
    incoming = {node_id: [] for node_id in ids}
    outgoing = {node_id: [] for node_id in ids}
    edge_by_pair = {}
    for edge in edges:
        source, target = edge["source"], edge["target"]
        outgoing[source].append(target)
        incoming[target].append(source)
        edge_by_pair[(source, target)] = edge

    roots = [node_id for node_id in ids if not incoming[node_id]]
    sinks = [node_id for node_id in ids if not outgoing[node_id]]
    if len(roots) != 1 or len(sinks) != 1 or len(ids) < 3:
        return False
    root, sink = roots[0], sinks[0]

    # Topological order; reject cycles and ambiguous multiple main paths.
    indegree = {node_id: len(incoming[node_id]) for node_id in ids}
    order_index = {node_id: index for index, node_id in enumerate(ids)}
    queue = sorted([node_id for node_id in ids if indegree[node_id] == 0], key=order_index.get)
    topo = []
    while queue:
        current = queue.pop(0)
        topo.append(current)
        for target in outgoing[current]:
            indegree[target] -= 1
            if indegree[target] == 0:
                queue.append(target)
                queue.sort(key=order_index.get)
    if len(topo) != len(ids):
        return False

    # Longest distance to the unique sink determines the principal sequence.
    distance = {node_id: (-10**6) for node_id in ids}
    distance[sink] = 0
    for node_id in reversed(topo):
        if node_id == sink:
            continue
        if outgoing[node_id]:
            distance[node_id] = max(1 + distance[target] for target in outgoing[node_id])
    if distance[root] < 2:
        return False

    path = [root]
    current = root
    while current != sink:
        candidates = [target for target in outgoing[current] if 1 + distance[target] == distance[current]]
        if len(candidates) != 1:
            return False
        current = candidates[0]
        path.append(current)
        if len(path) > len(ids):
            return False
    if len(path) != len(ids):
        return False

    path_edges = {(path[index], path[index + 1]) for index in range(len(path) - 1)}
    bypass_edges = [edge for edge in edges if (edge["source"], edge["target"]) not in path_edges]
    path_index = {node_id: index for index, node_id in enumerate(path)}
    if any(
        edge["target"] != sink
        or edge["source"] not in path_index
        or path_index[edge["source"]] >= path_index[sink] - 1
        for edge in bypass_edges
    ):
        return False

    node_by_id = spec["node_by_id"]
    bypass_by_source: dict[str, list[dict[str, Any]]] = {}
    for edge in bypass_edges:
        bypass_by_source.setdefault(edge["source"], []).append(edge)

    for index, node_id in enumerate(path):
        node_table = doc.add_table(rows=1, cols=1)
        node_table.alignment = WD_TABLE_ALIGNMENT.CENTER
        node_table.autofit = False
        set_table_fixed_layout(node_table)
        set_table_borders(node_table, color="000000", size=8)
        set_row_cant_split(node_table.rows[0])
        cell = node_table.cell(0, 0)
        set_cell_width(cell, width_inches)
        _diagram_render_node_cell(cell, node_by_id[node_id], compact=False)

        # Show every explicit shortcut at the node from which it branches.
        for edge in bypass_by_source.get(node_id, []):
            branch_table = doc.add_table(rows=1, cols=1)
            branch_table.alignment = WD_TABLE_ALIGNMENT.CENTER
            branch_table.autofit = False
            set_table_fixed_layout(branch_table)
            set_table_borders(branch_table, color="777777", size=5)
            set_row_cant_split(branch_table.rows[0])
            branch_cell = branch_table.cell(0, 0)
            set_cell_width(branch_cell, width_inches)
            set_cell_shading(branch_cell, "F7F7F7")
            set_cell_margins(branch_cell, top=75, start=100, bottom=75, end=100)
            branch_text = (
                f"مسیر مستقیم از «{node_by_id[node_id]['label']}» به "
                f"«{node_by_id[sink]['label']}»"
            )
            if edge.get("label"):
                branch_text += f" — {edge['label']}"
            _diagram_add_text(branch_cell.paragraphs[0], branch_text, size=7.8, bold=False, color="333333")

        if index < len(path) - 1:
            edge = edge_by_pair[(node_id, path[index + 1])]
            arrow_p = doc.add_paragraph()
            arrow_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_paragraph_rtl(arrow_p, False)
            arrow_p.paragraph_format.space_before = Pt(0)
            arrow_p.paragraph_format.space_after = Pt(0)
            arrow_run = arrow_p.add_run("↓")
            set_directional_symbol_font(arrow_run, size=14, bold=True, color="111111")
            if edge.get("label"):
                label_p = doc.add_paragraph()
                _diagram_add_text(label_p, edge["label"], size=7.8, bold=False, color="444444")
                label_p.paragraph_format.space_before = Pt(0)
                label_p.paragraph_format.space_after = Pt(2)

    return True


def _diagram_available_width(doc):
    """Usable section width, with a small allowance for Word cell borders."""
    sec = doc.sections[-1]
    return max(0.35, sec.page_width.inches - sec.left_margin.inches
               - sec.right_margin.inches - sec.gutter.inches - 0.12)


def _diagram_grid(doc, widths, rows=1, *, rtl=False, borders=False):
    table = doc.add_table(rows=rows, cols=len(widths))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_fixed_layout(table)
    _get_or_add(table._tbl.tblPr, 'w:bidiVisual').set(qn('w:val'), '1' if rtl else '0')
    tw = _get_or_add(table._tbl.tblPr, 'w:tblW')
    tw.set(qn('w:type'), 'dxa')
    tw.set(qn('w:w'), str(round(sum(widths)*1440)))
    for col, width in zip(table.columns, widths):
        col.width = Inches(width)
    if borders:
        set_table_borders(table, color='A5B2C2', size=4)
    else:
        _diagram_set_table_borders_none(table)
    for row in table.rows:
        set_row_cant_split(row)
        for cell, width in zip(row.cells, widths):
            set_cell_width(cell, width)
            set_cell_margins(cell, top=0, start=0, bottom=0, end=0)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    return table


def _diagram_heading(doc, value, size=9.5):
    p = doc.add_paragraph()
    _diagram_add_text(p, value, size=size, bold=True, color='1F3864')
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(4)
    return p


def _diagram_gap(doc, points=5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = Pt(points)
    return p


def _render_declared_diagram(doc, spec):
    """Deterministic DSL renderer. Explicit connections only; complex graphs use a relation matrix.

    Audit events are collected when the corresponding node/relation is emitted,
    not when parsed. No network, additional packages or external executables.
    """
    from collections import Counter
    width = _diagram_available_width(doc)
    nodes, edges = spec['nodes'], spec['edges']
    by_id = spec['node_by_id']
    emitted_nodes, emitted_edges, emitted_groups, emitted_lanes, emitted_notes = [], [], [], [], []
    warnings_local = []
    mode = 'cards'
    # Distinct IDs are visible in a matrix when labels are ambiguous.
    duplicate_labels = {s for s, count in Counter(n['label'] for n in nodes).items() if count > 1}
    def node_ref(n):
        return n['label'].replace('\n', ' / ') + (f" [{n['id']}]" if n['label'] in duplicate_labels else '')
    def node_cell(cell, n, *, org=False, depth=0, root=False):
        display = dict(n)
        if n['label'] in duplicate_labels:
            display['label'] += f"\n[{n['id']}]"
        if org:
            _diagram_render_org_node_cell(cell, display, is_root=root, depth=depth)
        else:
            _diagram_render_node_cell(cell, display, compact=False)
            _diagram_set_cell_borders(cell, color='8292A5', size=6)
        emitted_nodes.append(n['id'])
    def cards(items, maximum=3, rtl=True):
        if not items:
            return
        count = min(maximum, len(items), max(1, int(width/1.65)))
        gap = 0.10 if count > 1 else 0
        w = (width-gap*(count-1))/count
        widths = [w if j%2==0 else gap for j in range(2*count-1)]
        for start in range(0, len(items), count):
            table = _diagram_grid(doc, widths, rtl=rtl)
            for i,n in enumerate(items[start:start+count]):
                node_cell(table.cell(0, 2*i), n)
            _diagram_gap(doc, 4)
    def edge_key(e):
        return (e['source'],e['target'],e.get('label',''),e.get('style','solid'),e.get('kind','directed'),e['source_line'])
    def edge_text(e):
        text = e.get('label','')
        extras = [f"{k}={e[k]}" for k,v in [('style','solid'),('kind','directed')] if e.get(k,v)!=v]
        if extras:
            text += ('\n' if text else '') + '; '.join(extras)
        return text
    def ledger():
        if not edges:
            return
        _diagram_heading(doc, 'ارتباطات صریح (مبدأ، شرط، مقصد)')
        table = _diagram_grid(doc,[width*.35,width*.30,width*.35],rows=len(edges)+1,borders=True)
        set_repeat_table_header(table.rows[0])
        for c, text in zip(table.rows[0].cells, ('مبدأ','رابطه / شرط','مقصد')):
            set_cell_shading(c,'D9E2F3')
            _diagram_add_text(c.paragraphs[0],text, size=8.8,bold=True)
            c.paragraphs[0].paragraph_format.keep_with_next = True
        for i,e in enumerate(edges,1):
            cells=table.rows[i].cells
            for c,n in [(cells[0],by_id[e['source']]),(cells[2],by_id[e['target']])]:
                set_cell_margins(c,top=75,start=90,bottom=75,end=90)
                _diagram_add_text(c.paragraphs[0],node_ref(n),size=8.5)
            c=cells[1]
            set_cell_shading(c,'F3F6F9')
            _diagram_render_flow_arrow_cell(c,'→')
            if edge_text(e):
                _diagram_add_text(c.add_paragraph(),edge_text(e),size=8.2)
            emitted_edges.append(edge_key(e))
        _diagram_gap(doc, 5)
    if spec['type'] == 'process_flow':
        try:
            # Keep Graphviz optional; legacy native renderer remains available.
            from graphviz_backend import render as render_graphviz
            sec = doc.sections[-1]
            available_height = sec.page_height.inches - sec.top_margin.inches - sec.bottom_margin.inches - 0.6
            rendered = render_graphviz(spec, FONT_NAME, width, available_height)
        except Exception as exc:
            warnings_local.append(f'Graphviz visual renderer unavailable: {exc}; legacy layout used.')
        else:
            if spec.get('title'):
                _diagram_heading(doc, spec['title'], 11)
            picture = doc.add_paragraph()
            picture.alignment = WD_ALIGN_PARAGRAPH.CENTER
            set_paragraph_rtl(picture, False)
            picture.paragraph_format.keep_together = True
            picture.paragraph_format.keep_with_next = False
            picture.paragraph_format.space_before = Pt(0)
            picture.paragraph_format.space_after = Pt(0)
            picture.paragraph_format.line_spacing = 1.0
            image = picture.add_run().add_picture(BytesIO(rendered['png']), width=Inches(rendered['width']), height=Inches(rendered['height']))
            image._inline.docPr.set('descr', spec.get('title') or 'Process flow diagram')
            counts = rendered['counts']
            return {'mode':'graphviz_png','integrity':'PASS','checks':{'layout_graph':True,'node_bounds':True},
                    'nodes_rendered':counts['nodes'],'edges_rendered':counts['edges'],'labels_rendered':counts['labels'],
                    'width_inches':round(rendered['width'],3),'height_inches':round(rendered['height'],3),
                    'effective_font_pt':rendered['effective_font_pt'],'pixel_size':rendered['pixel_size'],
                    'font_requested':rendered['font'],'visual_layout':'rendered_pending_review', 'warnings':warnings_local}
    if spec.get('title'):
        _diagram_heading(doc,spec['title'],11)
    # The branch renderer is used only for a true forest with no extra
    # membership/rank/shape semantics or multiple distinct edges to one child.
    plain = (not spec['groups'] and not spec['lanes'] and
             all(n['rank'] is None and not n['attrs'] for n in nodes) and
             all(e.get('style','solid')=='solid' and e.get('kind','directed')=='directed' and not e['attrs'] for e in edges))
    tree = (_diagram_build_tree_layout(spec) if plain and spec['type'] in {'hierarchy','organization_chart'}
            and spec['direction']=='TB' and all(n['shape']=='process' for n in nodes)
            and len({(e['source'],e['target']) for e in edges})==len(edges) else None)
    if tree and width/tree['leaf_slots'] >= 1.65 and len(tree['levels']) <= 4 and len(nodes) <= 12 and sum(len(n['label']) for n in nodes) <= 650 and all(len(e['label']) <= 75 for e in edges):
        mode='tree'
        # Single native Word grid: the box borders and connector borders share
        # the exact same column coordinates. No raster overlay or independent
        # alignment assumptions are involved.
        slots=tree['leaf_slots']; pitch=width/slots
        gap=min(.14,pitch*.10) if slots>1 else 0.0
        def interval(nid):
            a,b=tree['intervals'][nid]
            return (round(a*pitch+gap/2,6),round(b*pitch-gap/2,6))
        def center(nid):
            a,b=tree['intervals'][nid]
            return round((a+b)*pitch/2,6)
        positions=sorted({0.0,round(width,6)} | {x for n in nodes for x in (*interval(n['id']),center(n['id']))})
        widths=[b-a for a,b in zip(positions,positions[1:])]
        column={x:i for i,x in enumerate(positions)}
        edge_by_target={e['target']:e for e in edges}
        row_plan=[]
        for depth,ids in sorted(tree['levels'].items()):
            if depth:
                row_plan.extend([('branch_top',depth,ids),('branch_bottom',depth,ids)])
                if any(edge_by_target[n]['label'] for n in ids):
                    row_plan.extend([('label',depth,ids),('stem',depth,ids)])
            row_plan.append(('nodes',depth,ids))
        table=_diagram_grid(doc,widths,rows=len(row_plan))
        def line_border(row,col,side):
            if 0<=col<len(widths):
                c=table.cell(row,col)
                border=_get_or_add(_get_or_add(c._tc.get_or_add_tcPr(),'w:tcBorders'),'w:'+side)
                border.set(qn('w:val'),'single'); border.set(qn('w:sz'),'10')
                border.set(qn('w:color'),'333333'); border.set(qn('w:space'),'0')
        def vertical(row,x):
            i=column[x]; line_border(row,i-1,'right'); line_border(row,i,'left')
        def horizontal(row,a,b,side):
            for i in range(column[a],column[b]): line_border(row,i,side)
        for r,(kind,depth,ids) in enumerate(row_plan):
            row=table.rows[r]
            # Blank grid cells must not inherit Normal's full line height.
            for c in row.cells:
                p=c.paragraphs[0]; p.paragraph_format.space_before=Pt(0); p.paragraph_format.space_after=Pt(0)
                p.paragraph_format.line_spacing=Pt(1)
            if kind in ('branch_top','branch_bottom','stem'):
                row.height=Inches(.105 if kind!='stem' else .075)
                row.height_rule=WD_ROW_HEIGHT_RULE.EXACTLY
                if kind=='stem':
                    for nid in ids: vertical(r,center(nid))
                else:
                    for pid in tree['levels'][depth-1]:
                        child_ids=tree['children'][pid]
                        if not child_ids: continue
                        centers=[center(cid) for cid in child_ids]
                        if kind=='branch_top': vertical(r,center(pid))
                        else:
                            for x in centers: vertical(r,x)
                        horizontal(r,min(centers+[center(pid)]),max(centers+[center(pid)]),'bottom' if kind=='branch_top' else 'top')
                continue
            for nid in ids:
                a,b=interval(nid); first,last=column[a],column[b]-1
                c=table.cell(r,first)
                if first!=last: c=c.merge(table.cell(r,last))
                set_cell_width(c,b-a)
                c.text=''
                c.paragraphs[0].paragraph_format.line_spacing=1.0
                if kind=='label':
                    label=edge_by_target[nid]['label']
                    if label: _diagram_add_text(c.paragraphs[0],label,size=8.2,color='526273')
                else:
                    node_cell(c,by_id[nid],org=True,depth=depth,root=(nid in tree['roots']))
                    if depth: emitted_edges.append(edge_key(edge_by_target[nid]))
    else:
        # A short true chain gets a graph; all other cases get a faithful
        # node layout and explicit edge matrix (including loops/parallel edges).
        incoming=Counter(e['target'] for e in edges); outgoing=Counter(e['source'] for e in edges)
        roots=[n['id'] for n in nodes if not incoming[n['id']]]
        chain=[]
        if plain and spec['type']=='process_flow' and len(edges)==len(nodes)-1 and len(roots)==1 and all(v==1 for v in incoming.values()) and all(v==1 for v in outgoing.values()):
            next_edge={e['source']:e for e in edges}; cursor=roots[0]
            while cursor not in chain:
                chain.append(cursor)
                if cursor not in next_edge: break
                cursor=next_edge[cursor]['target']
        if len(chain)==len(nodes) and 1<len(chain)<=3 and spec['direction']=='LR' and width>=len(chain)*1.25+(len(chain)-1)*.85 and all(len(e['label'])<=45 for e in edges):
            mode='linear_lr'; connector_width=min(1.35,width*.19)
            node_width=(width-connector_width*(len(chain)-1))/len(chain)
            table=_diagram_grid(doc,[node_width if i%2==0 else connector_width for i in range(len(chain)*2-1)])
            for i,nid in enumerate(chain):
                node_cell(table.cell(0,i*2),by_id[nid])
                if i<len(chain)-1:
                    e=next_edge[nid]; c=table.cell(0,i*2+1)
                    _diagram_render_flow_arrow_cell(c,'→')
                    if e['label']:
                        _diagram_add_text(c.add_paragraph(),e['label'],size=8.2)
                    emitted_edges.append(edge_key(e))
        elif len(chain)==len(nodes) and 1<len(chain)<=6 and spec['direction']=='TB' and all(len(e['label'])<=75 for e in edges):
            mode='linear_tb'
            for i,nid in enumerate(chain):
                table=_diagram_grid(doc,[min(width,4.2)])
                node_cell(table.cell(0,0),by_id[nid])
                if i<len(chain)-1:
                    e=next_edge[nid]
                    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
                    set_paragraph_rtl(p,False)
                    p.paragraph_format.space_before=Pt(0); p.paragraph_format.space_after=Pt(0)
                    set_directional_symbol_font(p.add_run('↓'),size=13,bold=True,color='526273')
                    if e['label']:
                        _diagram_add_text(doc.add_paragraph(),e['label'],size=8.2)
                    emitted_edges.append(edge_key(e))
        else:
            if edges:
                mode='explicit_matrix'
                warnings_local.append('چیدمان ایمن: روابط پیچیده/عریض به‌صورت ماتریس صریح نمایش داده شده‌اند؛ فلش حدسی ایجاد نشده است.')
            if spec['lanes']:
                lane_ids=list(spec['lanes']); max_lanes=max(1,min(3,int(width/1.65)))
                for start in range(0,len(lane_ids),max_lanes):
                    batch=lane_ids[start:start+max_lanes]
                    contents=[[n for n in nodes if n['lane']==lid] for lid in batch]
                    table=_diagram_grid(doc,[width/len(batch)]*len(batch),rows=1+max(map(len,contents)),rtl=True,borders=True)
                    set_repeat_table_header(table.rows[0])
                    for j,lid in enumerate(batch):
                        c=table.cell(0,j); set_cell_shading(c,'1F3864')
                        _diagram_add_text(c.paragraphs[0],spec['lanes'][lid],size=9,bold=True,color='FFFFFF')
                        c.paragraphs[0].paragraph_format.keep_with_next=True
                        emitted_lanes.append(lid)
                        for i,n in enumerate(contents[j],1):
                            node_cell(table.cell(i,j),n)
                            if n['group']:
                                _diagram_add_text(table.cell(i,j).add_paragraph(),spec['groups'][n['group']],size=8)
                    _diagram_gap(doc)
                cards([n for n in nodes if not n['lane']])
                for gid,label in spec['groups'].items():
                    _diagram_heading(doc,label); emitted_groups.append(gid)
                    members=[node_ref(n) for n in nodes if n['group']==gid]
                    if members: _diagram_add_text(doc.add_paragraph(),' / '.join(members),size=8.5)
            elif spec['type']=='conceptual_model' and 1<len(spec['groups'])<=min(3,int(width/1.9)):
                # Peer groups in parallel columns, with no inferred sequence.
                gids=list(spec['groups']); contents=[[n for n in nodes if n['group']==gid] for gid in gids]
                table=_diagram_grid(doc,[width/len(gids)]*len(gids),rows=1+max(map(len,contents)),rtl=True,borders=True)
                set_repeat_table_header(table.rows[0])
                for j,gid in enumerate(gids):
                    c=table.cell(0,j); set_cell_shading(c,'D9E2F3')
                    _diagram_add_text(c.paragraphs[0],spec['groups'][gid],size=9,bold=True,color='1F3864')
                    c.paragraphs[0].paragraph_format.keep_with_next=True
                    emitted_groups.append(gid)
                    for i,n in enumerate(contents[j],1):
                        node_cell(table.cell(i,j),n)
                _diagram_gap(doc)
                cards([n for n in nodes if not n['group']])
            elif spec['groups']:
                for gid,label in spec['groups'].items():
                    _diagram_heading(doc,label); emitted_groups.append(gid)
                    cards([n for n in nodes if n['group']==gid])
                others=[n for n in nodes if not n['group']]
                if others:
                    _diagram_heading(doc,'گره‌های بدون گروه'); cards(others)
            else:
                ranks,cycle=_diagram_compute_ranks(spec)
                if all(n['rank'] is not None for n in nodes):
                    ranks={n['id']:n['rank'] for n in nodes}
                    cycle=False
                if spec['type'] in {'organization_chart','hierarchy','layered_architecture','process_flow'} and not cycle:
                    for rank in sorted(set(ranks.values())):
                        cards([n for n in nodes if ranks[n['id']]==rank],rtl=spec['direction']!='LR')
                else:
                    cards(nodes,rtl=spec['direction']!='LR')
            ledger()
    if spec['notes']:
        _diagram_heading(doc,'یادداشت‌ها',9)
        for note in spec['notes']:
            _diagram_add_text(doc.add_paragraph(),f"{node_ref(by_id[note['target']])}: {note['text']}",size=8.5)
            emitted_notes.append((note['target'],note['text']))
    _diagram_gap(doc,7)
    checks={
        'nodes': Counter(emitted_nodes)==Counter(n['id'] for n in nodes),
        'edges': Counter(emitted_edges)==Counter(edge_key(e) for e in edges),
        'groups': Counter(emitted_groups)==Counter(spec['groups'].keys()),
        'lanes': Counter(emitted_lanes)==Counter(spec['lanes'].keys()),
        'notes': Counter(emitted_notes)==Counter((n['target'],n['text']) for n in spec['notes']),
    }
    if not all(checks.values()):
        raise ValueError(f'Diagram emission mismatch: {checks}')
    if any(n['attrs'] or n['shape'] not in {'process','decision','terminator','event','data','document','subprocess'} for n in nodes) or any(e['attrs'] for e in edges):
        warnings_local.append('ویژگی خارج از قرارداد استاندارد DSL: بلوک خام حفظ می‌شود.')
        raise ValueError(warnings_local[-1])
    return {'mode':mode,'integrity':'PASS','checks':checks,'nodes_rendered':len(emitted_nodes),
            'edges_rendered':len(emitted_edges),'labels_rendered':sum(bool(k[2]) for k in emitted_edges),
            'width_inches':round(width,3),'visual_layout': 'fallback_matrix' if mode=='explicit_matrix' else 'legacy_native', 'warnings':warnings_local}


def _finalize_validated_diagram(doc,start_child_count,spec,audit):
    """Only compact charts get the atomic wrapper; larger matrices paginate by row."""
    if audit.get('mode') == 'graphviz_png':
        # Single inline picture is already indivisible in Word; avoid the
        # legacy table wrapper and keep only the caption linked to the image.
        audit['pagination'] = 'single_inline_picture'
        spacer = _diagram_gap(doc, 8)
        spacer.paragraph_format.keep_with_next = False
        return
    body=doc._element.body
    start=max(0,start_child_count-1) if list(body)[-1].tag==qn('w:sectPr') else start_child_count
    added=[n for n in list(body)[start:] if n.tag in {qn('w:p'),qn('w:tbl')}]
    sec=doc.sections[-1]
    available=(sec.page_height.inches-sec.top_margin.inches-sec.bottom_margin.inches)*72
    # Conservative size estimate; long content can span pages without a giant row.
    estimated=0
    for elem in added:
        if elem.tag==qn('w:p'):
            estimated+=26 if elem.xpath('.//w:drawing') else 18+12*(len(_xml_paragraph_text(elem))//65)
        else:
            for row in elem.xpath('./w:tr'):
                cells=row.xpath('./w:tc')
                estimated+=max([24]+[18+14*max(1,(len(''.join(c.xpath('.//w:t/text()')))+max(10,int(23*audit['width_inches']/max(1,len(cells))))-1)//max(10,int(23*audit['width_inches']/max(1,len(cells)))))+10*max(0,len(c.xpath('./w:p'))-1) for c in cells])
    compact=estimated<available*.80 and len(spec['nodes'])<=12 and len(spec['edges'])<=12
    if compact:
        _finalize_atomic_diagram_block(doc,start_child_count,spec['source_lines'])
    else:
        for elem in added:
            if elem.tag==qn('w:tbl'):
                _mark_table_rows_unsplittable(elem)
        audit['warnings'].append('نمودار بزرگ: صفحه‌بندی بر اساس ردیف‌ها، بدون محصورکردن کل نمودار در یک ردیف.')
    audit['pagination']='atomic' if compact else 'row_based'
    # A body-level separator prevents Word/LibreOffice from merging the diagram
    # wrapper with the next Markdown table (which also loses repeated headers).
    spacer = _diagram_gap(doc,8)
    spacer.paragraph_format.keep_with_next = False



def _recognize_declared_ascii_diagram(lines: list[str], diagram_type: str) -> SemanticCandidate | None:
    """سازگاری با ASCII Art قدیمی در صورت وجود شناسه صریح؛ نوع انتخابی را تحمیل می‌کند."""
    if diagram_type == "hierarchy":
        model = _parse_tree_model(lines)
        return SemanticCandidate("tree_hierarchy", 1.0, {"model": model, "declared": True}) if model else None
    if diagram_type == "organization_chart":
        model = _parse_tree_model(lines)
        if model:
            return SemanticCandidate("tree_hierarchy", 1.0, {"model": model, "declared": True})
        model = _parse_bracket_grid_model(lines)
        return SemanticCandidate("bracket_grid", 1.0, {"model": model, "declared": True}) if model else None
    if diagram_type == "layered_architecture":
        model = _parse_layered_architecture_ascii(lines)
        if model:
            return SemanticCandidate("layered_architecture_ascii", 1.0, {"model": model, "declared": True})
        model = _parse_tree_model(lines)
        if model:
            return SemanticCandidate("tree_hierarchy", 1.0, {"model": model, "declared": True})
        model = _parse_arrow_flow_model(lines)
        return SemanticCandidate("arrow_flow", 1.0, {"model": model, "declared": True}) if model else None
    if diagram_type == "process_flow":
        model = _parse_arrow_flow_model(lines)
        if model:
            return SemanticCandidate("arrow_flow", 1.0, {"model": model, "declared": True})
        model = _parse_box_flow_model(lines)
        return SemanticCandidate("box_flow", 1.0, {"model": model, "declared": True}) if model else None
    if diagram_type == "system_network":
        model = _parse_arrow_flow_model(lines) or _parse_bracket_grid_model(lines)
        if model:
            kind = "arrow_flow" if model.kind == "arrow_flow" else "bracket_grid"
            return SemanticCandidate(kind, 1.0, {"model": model, "declared": True})
    if diagram_type == "dashboard":
        candidate = _recognize_metric_cards(lines) or _recognize_framed_panel(lines)
        return candidate
    return None


def _recognize_explicit_layout(
    lines: list[str], directive: str
) -> SemanticCandidate | None:
    """نشانه‌گذاری اختیاری در info string بلوک fenced."""
    directive = (directive or "").strip().lower()
    match = re.search(r"(?:word|docx)\s*:\s*(panel|table|list|plain)", directive)
    if not match:
        match = re.search(r"(?:word|docx)[-_ ]layout\s*=\s*(panel|table|list|plain)", directive)
    if not match:
        return None

    kind = match.group(1)
    if kind == "plain":
        return SemanticCandidate(kind="force_plain", confidence=1.0)
    if kind == "panel":
        return SemanticCandidate(kind="structured_panel", confidence=1.0, payload={"forced": True})
    if kind == "table":
        records = _extract_pipe_records(lines)
        if records:
            return SemanticCandidate(kind="pipe_records", confidence=1.0, payload={"records": records, "columns": len(records[0]["cells"]), "forced": True})
        return None
    if kind == "list":
        bullets = _bullet_payload(lines)
        if bullets:
            return SemanticCandidate(kind="native_bullet_list", confidence=1.0, payload={"items": bullets, "forced": True})
    return None


def recognize_semantic_layout(
    lines: list[str], directive: str = "", enabled: bool = True
) -> SemanticCandidate | None:
    """انتخاب مطمئن‌ترین Renderer؛ در نبود اطمینان، None یعنی حفظ متن اصلی."""
    if not enabled:
        return None

    explicit = _recognize_explicit_layout(lines, directive)
    if explicit:
        return None if explicit.kind == "force_plain" else explicit
    if re.search(r"(?:word|docx)\s*:\s*plain", directive or "", re.I):
        return None

    candidates = []
    for _name, recognizer in SEMANTIC_RECOGNIZERS:
        try:
            candidate = recognizer(lines)
            if candidate:
                candidates.append(candidate)
        except Exception as exc:
            warnings.warn(f"Semantic recognizer {_name} skipped: {exc}")

    if not candidates:
        return None

    candidate = max(candidates, key=lambda item: item.confidence)
    if candidate.confidence < 0.86:
        return None
    return candidate


def _semantic_paragraph(
    doc, text: str, *, size: float = 9.0, bold: bool = False,
    align=WD_ALIGN_PARAGRAPH.RIGHT, color: str | None = None,
    space_before: float = 0, space_after: float = 3,
):
    p = doc.add_paragraph()
    contains_rtl = bool(re.search(r"[\u0600-\u06FF]", text))
    style_paragraph(
        p,
        align=align,
        font_size=size,
        space_before=space_before,
        space_after=space_after,
        line_spacing=1.05,
        rtl=contains_rtl,
    )
    add_code_text_runs(
        p,
        text,
        font_size=size,
        default_direction="rtl" if contains_rtl else "ltr",
    )
    if bold or color:
        for run in p.runs:
            if bold:
                run.bold = True
            if color:
                run.font.color.rgb = RGBColor.from_string(color)
    return p


def _semantic_table_base(doc, rows: int, cols: int, width_inches: float = 7.05):
    table = doc.add_table(rows=rows, cols=cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_fixed_layout(table)
    set_table_borders(table, color="AAB4C0", size=5)

    tbl_pr = table._tbl.tblPr
    bidi_visual = _get_or_add(tbl_pr, "w:bidiVisual")
    bidi_visual.set(qn("w:val"), "1")

    widths = [width_inches / cols] * cols
    if cols >= 4:
        widths[0] = width_inches * 0.30
        rest = (width_inches - widths[0]) / (cols - 1)
        widths[1:] = [rest] * (cols - 1)

    for row in table.rows:
        set_row_cant_split(row)
        for column_index, cell in enumerate(row.cells):
            set_cell_width(cell, widths[column_index])
            set_cell_margins(cell, top=75, start=90, bottom=75, end=90)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    return table


def _semantic_cell_text(
    cell, text: str, *, size: float = 8.8, bold: bool = False,
    color: str | None = None, align=WD_ALIGN_PARAGRAPH.CENTER,
):
    cell.text = ""
    p = cell.paragraphs[0]
    contains_rtl = bool(re.search(r"[\u0600-\u06FF]", text))
    style_paragraph(
        p,
        align=align,
        font_size=size,
        space_before=0,
        space_after=0,
        line_spacing=1.0,
        rtl=contains_rtl,
    )
    add_code_text_runs(p, text, font_size=size, default_direction="rtl" if contains_rtl else "ltr")
    for run in p.runs:
        if bold:
            run.bold = True
        if color:
            run.font.color.rgb = RGBColor.from_string(color)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def _render_metric_cards(doc, payload: dict[str, Any]) -> None:
    labels = payload["labels"]
    values = payload["values"]
    statuses = payload.get("statuses") or []
    cols = len(labels)
    rows_count = 3 if statuses else 2

    table = _semantic_table_base(doc, rows_count, cols, width_inches=7.05)
    for col, label in enumerate(labels):
        cell = table.cell(0, col)
        set_cell_shading(cell, "1F3864")
        _semantic_cell_text(cell, label, size=8.8, bold=True, color="FFFFFF")
        cell = table.cell(1, col)
        set_cell_shading(cell, "EAF0F7")
        _semantic_cell_text(cell, values[col], size=10.2, bold=True, color="1F3864")
        if statuses:
            cell = table.cell(2, col)
            set_cell_shading(cell, "F2F5F8")
            _semantic_cell_text(cell, statuses[col], size=8.3)


def _field_prefix_value(value: str) -> tuple[str | None, str]:
    match = re.match(r"^\s*([^:：]{1,50}?)\s*[:：]\s*(.*?)\s*$", value)
    if not match:
        return None, value.strip()
    return match.group(1).strip(), match.group(2).strip()


def _render_pipe_records(doc, payload: dict[str, Any]) -> None:
    records = payload["records"]
    cols = payload["columns"]
    source_headers = payload.get("headers") or (records[0].get("headers") if records else None)

    prefixes_by_col = []
    for col in range(cols):
        prefixes = [_field_prefix_value(record["cells"][col])[0] for record in records]
        nonempty = [prefix for prefix in prefixes if prefix]
        if nonempty:
            normalized = {}
            for prefix in nonempty:
                normalized[prefix.casefold()] = normalized.get(prefix.casefold(), 0) + 1
            dominant = max(normalized, key=normalized.get)
            dominant_count = normalized[dominant]
            stable = (
                dominant_count >= max(2, int(len(records) * 0.60 + 0.999))
            )
            chosen = next(prefix for prefix in nonempty if prefix.casefold() == dominant)
            prefixes_by_col.append(chosen if stable else None)
        else:
            prefixes_by_col.append(None)

    headers = list(source_headers) if source_headers else []
    if not headers:
        for col in range(cols):
            if prefixes_by_col[col]:
                headers.append(prefixes_by_col[col])
            elif col == 0:
                headers.append("مورد")
            else:
                headers.append(f"فیلد {col + 1}")

    table = _semantic_table_base(doc, len(records) + 1, cols, width_inches=7.05)

    for col, header in enumerate(headers[:cols]):
        cell = table.cell(0, col)
        set_cell_shading(cell, "1F3864")
        _semantic_cell_text(
            cell, header, size=8.6, bold=True, color="FFFFFF",
            align=WD_ALIGN_PARAGRAPH.CENTER,
        )

    for row_index, record in enumerate(records, start=1):
        for col, raw_value in enumerate(record["cells"]):
            prefix, value = _field_prefix_value(raw_value)
            if not source_headers and prefixes_by_col[col] and prefix and prefix.casefold() == prefixes_by_col[col].casefold():
                display_value = value
            else:
                display_value = raw_value
            cell = table.cell(row_index, col)
            if row_index % 2 == 0:
                set_cell_shading(cell, "F4F6F9")
            _semantic_cell_text(
                cell,
                display_value,
                size=8.4,
                bold=(col == 0),
                align=WD_ALIGN_PARAGRAPH.RIGHT if col == 0 else WD_ALIGN_PARAGRAPH.CENTER,
            )


def _render_native_bullet_items(doc, items: list[dict[str, Any]]) -> None:
    num_id = create_word_numbering(doc, ordered=False)
    for item in items:
        p = doc.add_paragraph()
        style_paragraph(
            p,
            align=WD_ALIGN_PARAGRAPH.RIGHT,
            space_before=0,
            space_after=2.5,
            line_spacing=1.05,
            rtl=True,
        )
        apply_word_numbering(p, num_id)
        add_code_text_runs(
            p,
            item["text"],
            font_size=9.0,
            default_direction="rtl",
        )



def _split_aligned_labeled_fields(line: str) -> list[str]:
    """تشخیص سطر چندفیلدیِ هم‌تراز؛ هر بخش باید ساختار کلید:مقدار یا کلید=مقدار داشته باشد."""
    parts = [part.strip() for part in re.split(r"\s{3,}", line.strip()) if part.strip()]
    if len(parts) < 2:
        return []
    valid = 0
    for part in parts:
        match = re.match(r"^(.{1,45}?)\s*[:：=]\s*(\S.*)$", part)
        if match:
            valid += 1
    return parts if valid == len(parts) else []


def _render_aligned_labeled_fields(doc, fields: list[str]) -> None:
    """تبدیل چند جفت کلید/مقدار هم‌تراز به یک ردیف جدول Word."""
    table = _semantic_table_base(doc, 1, len(fields), width_inches=7.05)
    for col, value in enumerate(fields):
        cell = table.cell(0, col)
        set_cell_shading(cell, "F3F6F9")
        _semantic_cell_text(
            cell,
            value,
            size=8.7,
            bold=False,
            color="263746",
            align=WD_ALIGN_PARAGRAPH.RIGHT,
        )

def _render_semantic_heading(doc, text: str) -> None:
    clean = re.sub(r"^\s*\[(.*?)\]\s*$", r"\1", text).strip()
    p = doc.add_paragraph(style="Heading 3")
    style_paragraph(
        p,
        align=WD_ALIGN_PARAGRAPH.RIGHT,
        font_size=11.5,
        space_before=7,
        space_after=4,
        line_spacing=1.05,
        rtl=True,
    )
    p.paragraph_format.keep_with_next = True
    add_directional_text_runs(p, clean, font_size=11.5, bold=True, color="1F3864", default_direction="rtl")


def _render_structured_panel(doc, lines: list[str], payload: dict[str, Any], work_dir: Path) -> None:
    """Renderer عمومی پنل؛ از ساختار تشخیص‌داده‌شده استفاده می‌کند، نه از متن موضوعی."""
    stripped_indices = {
        i for i, line in enumerate(lines) if _is_ascii_rule_line(line)
    }
    content_indices = [i for i, line in enumerate(lines) if line.strip() and i not in stripped_indices]

    # اولین خط محتوایی در صورت وجود عنوان آزاد، عنوان پنل محسوب می‌شود.
    first_content = content_indices[0] if content_indices else None
    if first_content is not None:
        first_text = lines[first_content].strip()
        if not re.fullmatch(r"\s*\[[^\[\]]+\]\s*", first_text) and not first_text.startswith(("-", "•", "*")) and "|" not in first_text:
            _semantic_paragraph(
                doc, first_text, size=12, bold=True,
                align=WD_ALIGN_PARAGRAPH.CENTER, color="1F3864",
                space_before=2, space_after=5,
            )
            stripped_indices.add(first_content)

    i = 0
    while i < len(lines):
        if i in stripped_indices:
            i += 1
            continue
        if not lines[i].strip():
            i += 1
            continue

        line = lines[i].strip()

        if _is_ascii_rule_line(line):
            add_horizontal_rule(doc)
            i += 1
            continue

        # گروه کارت‌ها ممکن است مستقل از عنوان پنل در هر جای بلوک قرار بگیرد.
        metric_payload = _metric_group_at(lines, i)
        if metric_payload:
            _render_metric_cards(doc, metric_payload)
            stripped_indices.update(metric_payload["consumed_indices"])
            i = metric_payload["end_index"] + 1
            continue

        if re.fullmatch(r"\[[^\[\]]{3,}\]", line):
            _render_semantic_heading(doc, line)
            i += 1
            continue

        # سطرهای دارای دو یا چند جفت کلید/مقدار که با فاصله ستونی جدا شده‌اند.
        aligned_fields = _split_aligned_labeled_fields(line)
        if aligned_fields:
            _render_aligned_labeled_fields(doc, aligned_fields)
            i += 1
            continue

        # ردیف‌های Pipe تکرارشونده به جدول داده تبدیل می‌شوند.
        pipe_rows = _extract_consecutive_pipe_records(lines, i)
        if pipe_rows:
            header_line_index = pipe_rows[0].get("header_line_index")
            pipe_start_index = header_line_index if header_line_index is not None else pipe_rows[0]["line_index"]
            if pipe_start_index == i:
                adjusted = {
                    "records": pipe_rows,
                    "columns": len(pipe_rows[0]["cells"]),
                    "headers": pipe_rows[0].get("headers"),
                }
                _render_pipe_records(doc, adjusted)
                # ردیف‌های جداکننده و خطوط ادامه‌یافته داخل همین بازه متعلق به جدول‌اند.
                consumed_lines = set(pipe_rows[0].get("consumed_line_indices", []))
                consumed_lines.update(range(pipe_start_index, max(record["line_index"] for record in pipe_rows) + 1))
                stripped_indices.update(consumed_lines)
                i = max(consumed_lines) + 1
                continue

        # گروه پیوسته بولت‌ها به Numbering واقعی Word تبدیل می‌شود.
        bullet_group = []
        j = i
        while j < len(lines):
            if j in stripped_indices or not lines[j].strip():
                if bullet_group:
                    break
                j += 1
                continue
            match = re.match(r"^\s*(?:[-*•●▪◦–—])\s+(.+)$", lines[j])
            if not match:
                break
            bullet_group.append({"text": match.group(1).strip(), "line_index": j})
            j += 1
        if len(bullet_group) >= 2:
            _render_native_bullet_items(doc, bullet_group)
            stripped_indices.update(item["line_index"] for item in bullet_group)
            i = j
            continue

        # تک‌بولت نیز به فهرست واقعی تبدیل می‌شود، نه متن دارای خط تیره.
        single_bullet = re.match(r"^\s*(?:[-*•●▪◦–—])\s+(.+)$", line)
        if single_bullet:
            _render_native_bullet_items(doc, [{"text": single_bullet.group(1).strip()}])
            i += 1
            continue

        # متن آزاد/فراداده بدون دست‌کاری محتوایی حفظ می‌شود.
        _semantic_paragraph(
            doc, line, size=8.8, align=WD_ALIGN_PARAGRAPH.RIGHT,
            space_before=0, space_after=3,
        )
        i += 1




def _render_why_analysis(doc, lines: list[str], payload: dict[str, Any], work_dir: Path) -> None:
    """Render Why-chain as a readable top-to-bottom causal sequence for RTL documents.

    Horizontal arrows are intentionally avoided: the causal progression is vertical,
    so a downward connector remains unambiguous in both RTL and LTR text runs.
    """
    root_text = payload["root"]
    items = payload["items"]

    def add_card(text_value: str, *, root: bool = False, root_cause: bool = False,
                 question: str = "", body: str = "", index: int = 0) -> None:
        table = _semantic_table_base(doc, 1, 1, width_inches=7.05)
        set_table_borders(
            table,
            color="111111" if (root or root_cause) else "555555",
            size=10 if root else (9 if root_cause else 6),
        )
        row = table.rows[0]
        set_row_cant_split(row)
        cell = table.cell(0, 0)
        set_cell_width(cell, 7.05)
        set_cell_margins(
            cell,
            top=125 if root else 95,
            start=165,
            bottom=125 if root else 95,
            end=165,
        )
        if root:
            set_cell_shading(cell, "303030")
        elif root_cause:
            set_cell_shading(cell, "E2E2E2")
        else:
            set_cell_shading(cell, "F3F3F3" if index % 2 else "FAFAFA")

        paragraph = cell.paragraphs[0]
        style_paragraph(
            paragraph,
            align=WD_ALIGN_PARAGRAPH.CENTER if root else WD_ALIGN_PARAGRAPH.RIGHT,
            font_size=10.0 if root else 9.4,
            space_before=0,
            space_after=0,
            line_spacing=1.08,
            rtl=True,
        )

        if root:
            # عنوان/معلول اولیه از متن قاب منبع عیناً حفظ می‌شود.
            add_directional_text_runs(
                paragraph, text_value, font_size=10.0, bold=True,
                color="FFFFFF", default_direction="rtl",
            )
        else:
            add_directional_text_runs(
                paragraph, question + "  ", font_size=9.4,
                bold=True, color="111111", default_direction="rtl",
            )
            cause_marker = re.search(r"\(\s*علت\s*ریشه[‌ ]ای\s*\)", body)
            if cause_marker:
                add_directional_text_runs(
                    paragraph, body[:cause_marker.start()], font_size=9.4,
                    color="111111", default_direction="rtl",
                )
                add_directional_text_runs(
                    paragraph, body[cause_marker.start():cause_marker.end()],
                    font_size=9.4, bold=True, color="111111", default_direction="rtl",
                )
                add_directional_text_runs(
                    paragraph, body[cause_marker.end():], font_size=9.4,
                    color="111111", default_direction="rtl",
                )
            else:
                add_directional_text_runs(
                    paragraph, body, font_size=9.4,
                    color="111111", default_direction="rtl",
                )
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    def add_down_connector() -> None:
        paragraph = doc.add_paragraph()
        set_paragraph_alignment(paragraph, WD_ALIGN_PARAGRAPH.CENTER, rtl=False)
        set_paragraph_rtl(paragraph, False)
        paragraph.paragraph_format.space_before = Pt(0)
        paragraph.paragraph_format.space_after = Pt(0)
        paragraph.paragraph_format.line_spacing = 1.0
        run = paragraph.add_run("↓")
        set_directional_symbol_font(run, size=12.5, bold=True, color="333333")

    add_card(root_text, root=True)
    for index, item in enumerate(items):
        add_down_connector()
        add_card(
            item["text"],
            root_cause=bool(re.search(r"علت\s*ریشه[‌ ]ای", item["text"])),
            question=item["question"],
            body=item["body"],
            index=index,
        )

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(2)

def _render_layered_architecture_ascii(doc, lines: list[str], payload: dict[str, Any], work_dir: Path) -> None:
    """نمایش معماری لایه‌ای ASCII به‌صورت کارت‌های لایه‌ای با ترتیب حفظ‌شده."""
    model: StructuralModel = payload["model"]
    for index, node in enumerate(model.nodes):
        table = doc.add_table(rows=1, cols=1)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        set_table_fixed_layout(table)
        set_table_borders(table, color="718096", size=7)
        cell = table.cell(0, 0)
        set_cell_width(cell, 7.05)
        cell.text = ""
        for line_index, value in enumerate(node.label.splitlines()):
            paragraph = cell.paragraphs[0] if line_index == 0 else cell.add_paragraph()
            rtl = bool(re.search(r"[\u0600-\u06FF]", value))
            style_paragraph(
                paragraph,
                align=WD_ALIGN_PARAGRAPH.CENTER if line_index == 0 else (WD_ALIGN_PARAGRAPH.RIGHT if rtl else WD_ALIGN_PARAGRAPH.LEFT),
                font_size=9.0 if line_index == 0 else 8.0,
                space_before=0,
                space_after=2,
                line_spacing=1.03,
                rtl=rtl,
            )
            add_code_text_runs(paragraph, value, font_size=9.0 if line_index == 0 else 8.0, default_direction="rtl" if rtl else "ltr")
            if line_index == 0:
                for run in paragraph.runs:
                    run.bold = True
                    run.font.color.rgb = RGBColor.from_string("1F3864")
        set_cell_shading(cell, "EAF0F7" if index % 2 == 0 else "F4F7FA")
        set_cell_margins(cell, top=100, start=130, bottom=100, end=130)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        if index < len(model.nodes) - 1:
            edge = model.edges[index] if index < len(model.edges) else None
            p = doc.add_paragraph()
            label = "↓" + (f"  ({edge.label})" if edge and edge.label else "")
            _diagram_add_text(p, label, size=8.8, bold=True, color="526273")
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(3)


def _render_tree_hierarchy(doc, lines: list[str], payload: dict[str, Any], work_dir: Path) -> None:
    model: StructuralModel = payload["model"]
    used = {idx for node in model.nodes for idx in node.source_line_indices}
    used.update(item["line_index"] for item in model.annotations)
    for node in model.nodes:
        content = node.label
        p = doc.add_paragraph()
        rtl = bool(re.search(r"[\u0600-\u06FF]", content))
        style_paragraph(
            p,
            align=WD_ALIGN_PARAGRAPH.RIGHT if rtl else WD_ALIGN_PARAGRAPH.LEFT,
            font_size=9.1 if node.level == 0 else 8.7,
            space_before=2 if node.level == 0 else 0,
            space_after=2.5,
            line_spacing=1.02,
            rtl=rtl,
        )
        indent = Inches(min(node.level, 8) * 0.18)
        if rtl:
            p.paragraph_format.right_indent = indent
        else:
            p.paragraph_format.left_indent = indent
        if node.branch:
            marker = p.add_run(node.branch + " ")
            set_run_font(marker, font_name=CODE_FONT, size=8.7, bold=True, rtl=False, color="55718D")
        add_code_text_runs(
            p, content, font_size=9.1 if node.level == 0 else 8.7,
            default_direction="rtl" if rtl else "ltr",
        )
        if node.level == 0:
            for run in p.runs:
                run.bold = True
                run.font.color.rgb = RGBColor.from_string("1F3864")
    for annotation in model.annotations:
        text_value = annotation["text"]
        # نشانه‌های اتصال حفظ می‌شوند؛ توضیح متنی روی یال نیز حذف نمی‌شود.
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1.5)
        set_paragraph_rtl(p, bool(re.search(r"[\u0600-\u06FF]", text_value)))
        add_code_text_runs(p, text_value.strip(), font_size=7.8, default_direction="rtl")
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(3)


def _render_diagram_node_cell(cell, node: StructuralNode, *, header: bool = False) -> None:
    cell.text = ""
    set_cell_shading(cell, "1F3864" if header else "EAF0F7")
    set_cell_margins(cell, top=110, start=130, bottom=110, end=130)
    for idx, text_value in enumerate(node.label.split("\n")):
        p = cell.paragraphs[0] if idx == 0 else cell.add_paragraph()
        rtl = bool(re.search(r"[\u0600-\u06FF]", text_value))
        style_paragraph(
            p,
            align=WD_ALIGN_PARAGRAPH.CENTER,
            font_size=9.0 if header else 8.6,
            space_before=0,
            space_after=1.5,
            line_spacing=1.03,
            rtl=rtl,
        )
        add_code_text_runs(p, text_value.strip(), font_size=9.0 if header else 8.6, default_direction="rtl" if rtl else "ltr")
        if header:
            for run in p.runs:
                run.bold = True
                run.font.color.rgb = RGBColor.from_string("FFFFFF")
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def _render_box_flow(doc, lines: list[str], payload: dict[str, Any], work_dir: Path) -> None:
    """بازسازی نمودار جعبه‌ای به‌صورت لایه‌های موازی از جدول‌های قابل ویرایش Word."""
    model: StructuralModel = payload["model"]
    node_indices = {idx for layer in model.layers for idx in layer}
    used_line_indices = set()
    for node in model.nodes:
        used_line_indices.update(node.source_line_indices)
    first_band = True
    for layer_pos, layer in enumerate(model.layers):
        # جدول هر لایه، هم‌زمانی/موازی‌بودن گره‌ها را با سلول‌های مجاور نمایش می‌دهد.
        table = doc.add_table(rows=1, cols=len(layer))
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        set_table_fixed_layout(table)
        set_table_borders(table, color="718096", size=8)
        tbl_pr = table._tbl.tblPr
        bidi_visual = _get_or_add(tbl_pr, "w:bidiVisual")
        bidi_visual.set(qn("w:val"), "0")
        col_width = 7.05 / max(1, len(layer))
        for col, node_idx in enumerate(layer):
            cell = table.cell(0, col)
            set_cell_width(cell, col_width)
            _render_diagram_node_cell(cell, model.nodes[node_idx], header=first_band)
        first_band = False

        if layer_pos < len(model.layers) - 1:
            current_nodes = layer
            next_nodes = model.layers[layer_pos + 1]
            # Annotationهای متنی بین دو لایه را مستقل از خطوط رسم حفظ می‌کنیم.
            y_start = max((model.nodes[idx].y_end or 0) for idx in current_nodes) + 1
            y_end = min((model.nodes[idx].y_start or len(lines)) for idx in next_nodes)
            connector_lines = lines[y_start:y_end]
            annotations = []
            connector_seen = False
            for connector_index, raw in enumerate(connector_lines, start=y_start):
                has_connector = any(ch in raw for ch in "|│║vV▼↓↑┬┴┼+")
                if has_connector:
                    connector_seen = True
                    # این سطر پس از استخراج متن شرط/شاخه، نباید دوباره به‌صورت خام درج شود.
                    used_line_indices.add(connector_index)
                cleaned = re.sub(r"[|│║vV▼↓↑┬┴┼+\-=_─━═<>◄►]", " ", raw).strip()
                cleaned = re.sub(r"\s{2,}", " ", cleaned)
                if cleaned and re.search(r"[A-Za-z\u0600-\u06FF]", cleaned):
                    annotations.append(cleaned)
            if annotations:
                for note in annotations:
                    _semantic_paragraph(doc, note, size=8.0, align=WD_ALIGN_PARAGRAPH.CENTER, color="526273", space_after=1)
            # فقط پیکان‌های صریح و هم‌راستای موجود در ASCII منبع نمایش داده می‌شوند.
            # هیچ متن رابطه‌ای از روی نزدیکی یا هم‌ترازی جعبه‌ها تولید نمی‌شود.
            layer_edges = [
                edge for edge in model.edges
                if edge.source in current_nodes and edge.target in next_nodes
            ]
            if layer_edges:
                arrow_row = doc.add_paragraph()
                arrow_row.alignment = WD_ALIGN_PARAGRAPH.CENTER
                arrow_row.paragraph_format.space_before = Pt(0)
                arrow_row.paragraph_format.space_after = Pt(0)
                arrow_text = "     ".join("↓" for _ in layer_edges)
                add_code_text_runs(
                    arrow_row, arrow_text, font_size=12.0,
                    default_direction="ltr",
                )
    # متن‌های بیرون قاب‌ها نیز از دست نمی‌روند؛ خطوط صرفاً تزئینی کنار گذاشته می‌شوند.
    for idx, raw in enumerate(lines):
        if idx in used_line_indices or not raw.strip():
            continue
        if _is_ascii_rule_line(raw) or re.fullmatch(r"\s*[|│║+\-=_─━═vV▼↓↑<>◄►\s]+", raw):
            continue
        if any(ch in raw for ch in "|│║") and not re.search(r"[A-Za-z\u0600-\u06FF]", raw):
            continue
        _semantic_paragraph(doc, raw.strip(), size=8.2, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=1)
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(3)


def _phase_flow_card(
    doc,
    phase: dict[str, Any],
    *,
    width_inches: float,
    branch_label: str = "",
):
    """Render one phase as a title band plus its original internal action sequences."""
    table = doc.add_table(rows=2, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_fixed_layout(table)
    set_table_borders(table, color="000000", size=9)
    set_cell_width(table.cell(0, 0), width_inches)
    set_cell_width(table.cell(1, 0), width_inches)
    set_row_cant_split(table.rows[0])
    set_row_cant_split(table.rows[1])

    title_cell = table.cell(0, 0)
    set_cell_shading(title_cell, "333333")
    set_cell_margins(title_cell, top=90, start=110, bottom=90, end=110)
    title_cell.text = ""
    title_p = title_cell.paragraphs[0]
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_p.paragraph_format.space_before = Pt(0)
    title_p.paragraph_format.space_after = Pt(0)
    set_paragraph_rtl(title_p, True)
    add_directional_text_runs(
        title_p,
        phase["title"],
        font_size=10.0,
        bold=True,
        default_direction="rtl",
        color="FFFFFF",
    )

    body_cell = table.cell(1, 0)
    set_cell_shading(body_cell, "F1F1F1")
    set_cell_margins(body_cell, top=85, start=120, bottom=85, end=120)
    body_cell.text = ""
    first = True
    for source_line in phase["action_lines"]:
        # The ASCII source uses -> in logical sequence order. In a Persian
        # paragraph the corresponding visual arrow must point to the left.
        parts = re.split(r"\s*(?:->|→|➜|➔)\s*", source_line.strip())
        normalized = "  ←  ".join(part.strip() for part in parts if part.strip())
        if not normalized:
            continue
        p = body_cell.paragraphs[0] if first else body_cell.add_paragraph()
        first = False
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.keep_together = True
        set_paragraph_rtl(p, True)
        add_directional_text_runs(
            p,
            normalized,
            font_size=8.6,
            default_direction="rtl",
            color="111111",
        )
    return table


def _phase_flow_connector(doc, edge_labels: list[str], width_inches: float) -> None:
    """Render a vertical continuation or a clearly aligned branch connector."""
    cols = max(1, len(edge_labels))
    table = doc.add_table(rows=1, cols=cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_fixed_layout(table)
    tbl_borders = _get_or_add(table._tbl.tblPr, "w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        border = _get_or_add(tbl_borders, f"w:{edge}")
        border.set(qn("w:val"), "nil")
    bidi = _get_or_add(table._tbl.tblPr, "w:bidiVisual")
    bidi.set(qn("w:val"), "0")
    for idx, label in enumerate(edge_labels):
        cell = table.cell(0, idx)
        set_cell_width(cell, width_inches / cols)
        set_cell_margins(cell, top=5, start=20, bottom=5, end=20)
        cell.text = ""
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        set_paragraph_rtl(p, True)
        add_directional_text_runs(
            p,
            "↓" + (f"\n{label}" if label else ""),
            font_size=9.0 if not label else 8.0,
            bold=bool(label),
            default_direction="rtl",
            color="333333",
        )


def _render_framed_phase_flow(doc, lines: list[str], payload: dict[str, Any], work_dir: Path) -> None:
    """Render framed ASCII phases as a process with explicit continuation and split."""
    model = payload["model"]
    layers: list[list[dict[str, Any]]] = model["layers"]
    edge_layers: list[list[dict[str, Any]]] = model["edge_layers"]
    width = 7.05

    for layer_idx, layer in enumerate(layers):
        if layer_idx > 0:
            labels = [edge.get("label", "") for edge in edge_layers[layer_idx - 1]]
            _phase_flow_connector(doc, labels, width)

        if len(layer) == 1:
            _phase_flow_card(doc, layer[0], width_inches=width)
        else:
            table = doc.add_table(rows=1, cols=len(layer))
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            table.autofit = False
            set_table_fixed_layout(table)
            set_table_borders(table, color="000000", size=9)
            bidi = _get_or_add(table._tbl.tblPr, "w:bidiVisual")
            # In a Persian document, the first declared alternative is shown
            # in the right-hand column; these are parallel branches, not sequence.
            bidi.set(qn("w:val"), "0")
            col_width = width / len(layer)
            for col, phase in enumerate(layer):
                cell = table.cell(0, col)
                set_cell_width(cell, col_width)
                # Word requires a paragraph before a nested table in a cell;
                # collapse that mandatory paragraph so it does not create a
                # visually empty band between the branch label and its phase card.
                cell.text = ""
                placeholder = cell.paragraphs[0]
                placeholder.paragraph_format.space_before = Pt(0)
                placeholder.paragraph_format.space_after = Pt(0)
                placeholder.paragraph_format.line_spacing = Pt(1)
                placeholder_run = placeholder.add_run()
                placeholder_run.font.size = Pt(1)
                # Reuse the same title/body treatment within each branch cell.
                nested = cell.add_table(rows=2, cols=1)
                nested.alignment = WD_TABLE_ALIGNMENT.CENTER
                nested.autofit = False
                set_table_fixed_layout(nested)
                set_table_borders(nested, color="000000", size=0)
                set_cell_width(nested.cell(0, 0), col_width - 0.08)
                set_cell_width(nested.cell(1, 0), col_width - 0.08)
                set_row_cant_split(nested.rows[0])
                set_row_cant_split(nested.rows[1])

                title_cell = nested.cell(0, 0)
                set_cell_shading(title_cell, "333333")
                set_cell_margins(title_cell, top=85, start=80, bottom=85, end=80)
                title_cell.text = ""
                p = title_cell.paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.space_after = Pt(0)
                set_paragraph_rtl(p, True)
                add_directional_text_runs(p, phase["title"], font_size=9.0, bold=True, default_direction="rtl", color="FFFFFF")

                body_cell = nested.cell(1, 0)
                set_cell_shading(body_cell, "F1F1F1")
                set_cell_margins(body_cell, top=75, start=80, bottom=75, end=80)
                body_cell.text = ""
                first = True
                for source_line in phase["action_lines"]:
                    parts = re.split(r"\s*(?:->|→|➜|➔)\s*", source_line.strip())
                    normalized = "  ←  ".join(part.strip() for part in parts if part.strip())
                    if not normalized:
                        continue
                    p = body_cell.paragraphs[0] if first else body_cell.add_paragraph()
                    first = False
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p.paragraph_format.space_before = Pt(1)
                    p.paragraph_format.space_after = Pt(1)
                    p.paragraph_format.keep_together = True
                    set_paragraph_rtl(p, True)
                    add_directional_text_runs(p, normalized, font_size=8.0, default_direction="rtl", color="111111")
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(3)


def _render_arrow_flow(doc, lines: list[str], payload: dict[str, Any], work_dir: Path) -> None:
    """نمایش مسیرهای پیکانی، سیر رفت‌وبرگشتی و شاخه‌های موازی به‌صورت اجزای Word."""
    model: StructuralModel = payload["model"]

    # عنوان یا توضیح آزادِ قبل از نمودار در بالای ساختار درج می‌شود.
    first_node_line = min(
        (line_index for node in model.nodes for line_index in node.source_line_indices),
        default=0,
    )
    for annotation in model.annotations:
        if annotation.get("role") == "heading" and annotation.get("line_index", 0) < first_node_line:
            _semantic_paragraph(
                doc, annotation["text"], size=11.2, bold=True,
                align=WD_ALIGN_PARAGRAPH.CENTER, color="1F3864", space_after=5,
            )

    for layer_index, layer in enumerate(model.layers):
        previous_layer = model.layers[layer_index - 1] if layer_index > 0 else []
        if layer_index > 0:
            incoming_notes = [
                annotation["text"] for annotation in model.annotations
                if annotation.get("role") == "incoming_edge_note"
                and annotation.get("target") in layer
            ]
            connector_text = "↓"
            if incoming_notes:
                connector_text += "  " + "؛ ".join(incoming_notes)
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            _diagram_add_text(p, connector_text, size=9.2, bold=False, color="526273")
        incoming_branch_edges = [
            edge for edge in model.edges
            if edge.target in layer and edge.source in previous_layer
        ]

        # انشعاب واقعی: چند مقصد از یک گره والد به‌صورت ستون‌های موازی نمایش داده می‌شوند.
        if len(incoming_branch_edges) >= 2 and len(layer) >= 2:
            table = doc.add_table(rows=1, cols=len(layer))
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            table.autofit = False
            set_table_fixed_layout(table)
            set_table_borders(table, color="718096", size=7)
            bidi_visual = _get_or_add(table._tbl.tblPr, "w:bidiVisual")
            bidi_visual.set(qn("w:val"), "1")
            width = 7.05 / len(layer)
            edge_by_target = {edge.target: edge for edge in incoming_branch_edges}
            for col, node_idx in enumerate(layer):
                cell = table.cell(0, col)
                set_cell_width(cell, width)
                cell.text = ""
                edge = edge_by_target.get(node_idx)
                if edge and edge.label:
                    combined_node = StructuralNode(
                        label=f"{edge.label}\n{model.nodes[node_idx].label}",
                        source_line_indices=model.nodes[node_idx].source_line_indices,
                    )
                    _render_diagram_node_cell(cell, combined_node, header=False)
                else:
                    _render_diagram_node_cell(cell, model.nodes[node_idx], header=False)
            continue

        internal_edges = [
            edge for edge in model.edges
            if edge.source in layer and edge.target in layer
        ]
        reverse_all = bool(internal_edges) and all(edge.direction == "reverse" for edge in internal_edges)
        ordered = list(reversed(layer)) if reverse_all else list(layer)

        for node_pos, node_idx in enumerate(ordered):
            table = doc.add_table(rows=1, cols=1)
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            table.autofit = False
            set_table_fixed_layout(table)
            set_table_borders(table, color="718096", size=7)
            cell = table.cell(0, 0)
            set_cell_width(cell, 7.05)
            _render_diagram_node_cell(cell, model.nodes[node_idx], header=(node_pos == 0 and layer_index == 0))
            if node_pos < len(ordered) - 1:
                edge = internal_edges[len(ordered) - 2 - node_pos] if reverse_all else internal_edges[node_pos]
                arrow_text = "↓"
                if edge.label:
                    clean_label = edge.label.strip()
                    if clean_label.startswith(("(", "[")):
                        arrow_text += f"  {clean_label}"
                    else:
                        arrow_text += f"  ({clean_label})"
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(0)
                _diagram_add_text(p, arrow_text, size=9.6, bold=False, color="526273")

    for annotation in model.annotations:
        if annotation.get("role") == "heading" and annotation.get("line_index", 0) < first_node_line:
            continue
        if annotation.get("role") == "incoming_edge_note":
            continue
        _semantic_paragraph(
            doc, annotation["text"], size=8.0,
            align=WD_ALIGN_PARAGRAPH.CENTER, color="526273", space_after=1,
        )
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(3)


def _render_bracket_grid(doc, lines: list[str], payload: dict[str, Any], work_dir: Path) -> None:
    """نمایش ساختارهای کروشه‌ای چندلایه؛ ستون‌ها شاخه‌های موازی را نگه می‌دارند."""
    model: StructuralModel = payload["model"]
    used_lines = {node.source_line_indices[0] for node in model.nodes}
    first_node_line = min(used_lines) if used_lines else 0
    for idx, raw in enumerate(lines[:first_node_line]):
        if not raw.strip() or _is_ascii_rule_line(raw):
            continue
        title_text = raw.strip()
        _semantic_paragraph(doc, title_text, size=11.2, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, color="1F3864", space_after=4)
        used_lines.add(idx)
    for layer_pos, layer in enumerate(model.layers):
        table = doc.add_table(rows=1, cols=len(layer))
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        set_table_fixed_layout(table)
        set_table_borders(table, color="8292A5", size=7)
        bidi_visual = _get_or_add(table._tbl.tblPr, "w:bidiVisual")
        bidi_visual.set(qn("w:val"), "1")
        width = 7.05 / max(1, len(layer))
        for col, node_idx in enumerate(layer):
            cell = table.cell(0, col)
            set_cell_width(cell, width)
            _render_diagram_node_cell(cell, model.nodes[node_idx], header=(layer_pos == 0))
        if layer_pos < len(model.layers) - 1:
            next_count = len(model.layers[layer_pos + 1])
            arrow_count = max(len(layer), next_count)
            if arrow_count >= 3:
                arrow_line = "   ".join("↙" if i == 0 else "↘" if i == arrow_count - 1 else "↓" for i in range(arrow_count))
            elif arrow_count == 2:
                arrow_line = "↙       ↘"
            else:
                arrow_line = "↓"
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(0)
            _diagram_add_text(p, arrow_line, size=10.5, bold=False, color="526273")
    # سطرهای فهرستی/توضیحی اطراف nodeها نیز حفظ می‌شوند و در صورت هم‌ترازی چندستونی، جدول می‌شوند.
    for idx, raw in enumerate(lines):
        if idx in used_lines or not raw.strip():
            continue
        if re.fullmatch(r"[\s│┃┆┊¦▼↓↑┌┬┐└┴┘├┼┤╭╮╰╯+\-=_─━═]+", raw):
            continue
        fields = [part.strip() for part in re.split(r"\s{4,}", raw.strip()) if part.strip()]
        if len(fields) >= 2 and all(len(field) > 1 for field in fields):
            table = _semantic_table_base(doc, 1, len(fields), width_inches=7.05)
            for col, value in enumerate(fields):
                cell = table.cell(0, col)
                set_cell_shading(cell, "F5F7FA")
                _semantic_cell_text(cell, value, size=8.0, align=WD_ALIGN_PARAGRAPH.RIGHT)
        else:
            text_value = re.sub(r"^[│┃┆┊¦▼↓↑\s]+", "", raw).strip()
            if text_value:
                _semantic_paragraph(doc, text_value, size=8.0, align=WD_ALIGN_PARAGRAPH.RIGHT, space_after=1)
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(3)

def _render_form_panel(doc, lines: list[str], payload: dict[str, Any], work_dir: Path) -> None:
    """فرم متنی را به جدول تک‌ستونی چندردیفه تبدیل می‌کند تا فیلدها قابل تکمیل بمانند."""
    content = [line for line in lines if line.strip()]
    if not content:
        return
    table = doc.add_table(rows=len(content), cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_fixed_layout(table)
    set_table_borders(table, color="AAB4C0", size=4)
    first_content_index = next(
        (idx for idx, value in enumerate(content) if not _is_ascii_rule_line(value.strip())),
        None,
    )
    for row_idx, raw in enumerate(content):
        row = table.rows[row_idx]
        set_row_cant_split(row)
        cell = row.cells[0]
        set_cell_width(cell, 7.05)
        set_cell_margins(cell, top=65, start=100, bottom=65, end=100)
        text_value = raw.strip()
        if _is_ascii_rule_line(text_value):
            set_cell_shading(cell, "D9E2F3")
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━")
            set_run_font(run, font_name=CODE_FONT, size=6.5, rtl=False, color="718096")
            continue
        is_title = row_idx == first_content_index
        if is_title:
            set_cell_shading(cell, "1F3864")
        elif row_idx % 2 == 0:
            set_cell_shading(cell, "F5F7FA")
        cell.text = ""
        p = cell.paragraphs[0]
        rtl = bool(re.search(r"[\u0600-\u06FF]", text_value))
        style_paragraph(
            p,
            align=WD_ALIGN_PARAGRAPH.CENTER if is_title else (WD_ALIGN_PARAGRAPH.RIGHT if rtl else WD_ALIGN_PARAGRAPH.LEFT),
            font_size=9.1 if is_title else 8.5,
            space_before=0,
            space_after=0,
            line_spacing=1.03,
            rtl=rtl,
        )
        add_code_text_runs(p, text_value, font_size=9.1 if is_title else 8.5, default_direction="rtl" if rtl else "ltr")
        if is_title:
            for run in p.runs:
                run.bold = True
                run.font.color.rgb = RGBColor.from_string("FFFFFF")
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(3)

def _render_semantic_candidate(
    doc, lines: list[str], candidate: SemanticCandidate, work_dir: Path
) -> bool:
    renderer = SEMANTIC_RENDERERS.get(candidate.kind)
    if renderer is None:
        return False
    renderer(doc, lines, candidate.payload, work_dir)
    SEMANTIC_LAYOUT_REPORT[candidate.kind] = SEMANTIC_LAYOUT_REPORT.get(candidate.kind, 0) + 1
    return True


def _render_metric_candidate(doc, lines, payload, work_dir):
    _render_metric_cards(doc, payload)


def _render_paired_cards(doc, lines: list[str], payload: dict[str, Any], work_dir: Path) -> None:
    """Render parallel numbered concepts as a balanced RTL card grid."""
    title = payload.get("title", "").strip()
    if title:
        title_p = _semantic_paragraph(
            doc, title, size=11.0, bold=True,
            align=WD_ALIGN_PARAGRAPH.CENTER, color="202020", space_after=7,
        )
        title_p.paragraph_format.keep_with_next = True
        title_p.paragraph_format.keep_together = True

    items = payload["items"]
    columns = 2 if len(items) > 1 else 1
    rows_count = (len(items) + columns - 1) // columns
    table = doc.add_table(rows=rows_count, cols=columns)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_fixed_layout(table)
    set_table_borders(table, color="9AA4B2", size=7)
    bidi = _get_or_add(table._tbl.tblPr, "w:bidiVisual")
    bidi.set(qn("w:val"), "1")
    cell_width = _diagram_available_width(doc) / columns

    for row_idx in range(rows_count):
        set_row_cant_split(table.rows[row_idx])
        for col_idx in range(columns):
            item_idx = row_idx * columns + col_idx
            cell = table.cell(row_idx, col_idx)
            set_cell_width(cell, cell_width)
            set_cell_margins(cell, top=150, start=155, bottom=145, end=155)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            if item_idx >= len(items):
                cell.text = ""
                set_cell_shading(cell, "FFFFFF")
                continue

            item = items[item_idx]
            set_cell_shading(cell, "F3F5F7" if row_idx % 2 == 0 else "F8F9FA")
            cell.text = ""

            heading = cell.paragraphs[0]
            style_paragraph(
                heading,
                align=WD_ALIGN_PARAGRAPH.RIGHT,
                font_size=10.0,
                space_before=0,
                space_after=2,
                line_spacing=1.05,
                rtl=True,
            )
            heading.paragraph_format.keep_with_next = True
            add_code_text_runs(heading, item["label"], font_size=10.0, default_direction="rtl")
            for run in heading.runs:
                run.bold = True
                run.font.color.rgb = RGBColor.from_string("202020")

            # The source arrow denotes an association between the technique and
            # its instruments/methods. A vertical separator inside each card
            # expresses that association without implying a process sequence.
            separator = cell.add_paragraph()
            separator.alignment = WD_ALIGN_PARAGRAPH.CENTER
            separator.paragraph_format.space_before = Pt(0)
            separator.paragraph_format.space_after = Pt(2)
            separator.paragraph_format.line_spacing = 0.9
            add_code_text_runs(separator, "↓", font_size=9.0, default_direction="ltr")
            for run in separator.runs:
                run.font.color.rgb = RGBColor.from_string("667085")

            detail = cell.add_paragraph()
            style_paragraph(
                detail,
                align=WD_ALIGN_PARAGRAPH.RIGHT,
                font_size=8.9,
                space_before=0,
                space_after=0,
                line_spacing=1.08,
                rtl=True,
            )
            detail.paragraph_format.keep_together = True
            add_code_text_runs(detail, item["detail"], font_size=8.9, default_direction="rtl")
            for run in detail.runs:
                run.font.color.rgb = RGBColor.from_string("404854")

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_after = Pt(3)


def _render_pipe_candidate(doc, lines, payload, work_dir):
    _render_pipe_records(doc, payload)


def _render_bullet_candidate(doc, lines, payload, work_dir):
    _render_native_bullet_items(doc, payload["items"])


def _render_panel_candidate(doc, lines, payload, work_dir):
    _render_structured_panel(doc, lines, payload, work_dir)


# Register recognizers and renderers centrally. New patterns can be added
# without inserting topic-specific conditions into add_code_block().
register_semantic_recognizer("paired_cards", _recognize_paired_cards)
register_semantic_recognizer("why_analysis", _recognize_why_analysis)
register_semantic_recognizer("layered_architecture_ascii", _recognize_layered_architecture)
register_semantic_recognizer("box_flow", _recognize_box_flow)
register_semantic_recognizer("framed_phase_flow", _recognize_framed_phase_flow)
register_semantic_recognizer("tree_hierarchy", _recognize_tree_hierarchy)
register_semantic_recognizer("arrow_flow", _recognize_arrow_flow)
register_semantic_recognizer("bracket_grid", _recognize_bracket_grid)
register_semantic_recognizer("form_panel", _recognize_form_panel)
register_semantic_recognizer("framed_panel", _recognize_framed_panel)
register_semantic_recognizer("metric_cards", _recognize_metric_cards)
register_semantic_recognizer("pipe_records", _recognize_pipe_records)
register_semantic_recognizer("native_bullet_list", _recognize_bullet_block)

register_semantic_renderer("paired_cards", _render_paired_cards)
register_semantic_renderer("why_analysis", _render_why_analysis)
register_semantic_renderer("layered_architecture_ascii", _render_layered_architecture_ascii)
register_semantic_renderer("box_flow", _render_box_flow)
register_semantic_renderer("framed_phase_flow", _render_framed_phase_flow)
register_semantic_renderer("tree_hierarchy", _render_tree_hierarchy)
register_semantic_renderer("arrow_flow", _render_arrow_flow)
register_semantic_renderer("bracket_grid", _render_bracket_grid)
register_semantic_renderer("form_panel", _render_form_panel)
register_semantic_renderer("structured_panel", _render_panel_candidate)
register_semantic_renderer("metric_cards", _render_metric_candidate)
register_semantic_renderer("pipe_records", _render_pipe_candidate)
register_semantic_renderer("native_bullet_list", _render_bullet_candidate)


def _allow_auto_semantic_recognition(fence_info: str) -> bool:
    """زبان‌های برنامه‌نویسی به‌صورت خودکار به جدول/پنل تبدیل نمی‌شوند."""
    info = (fence_info or "").strip().lower()
    if not info:
        return True
    if re.search(r"(?:word|docx)\s*:\s*(?:panel|table|list|plain)", info):
        return True
    if re.search(r"(?:word|docx)[-_ ]layout\s*=", info):
        return True
    language = re.split(r"[\s{]", info, maxsplit=1)[0]
    return language in {"text", "txt", "plain", "md", "markdown", "console", "output"}

def add_code_block(
    doc,
    code_text: str,
    work_dir: Path,
    fence_info: str = "",
    semantic_layout: bool = True,
) -> None:
    """پردازش نمودارها، فلوچارت‌ها و بلوک‌های کد؛ شناسه صریح بر تشخیص خودکار مقدم است."""

    lines = code_text.rstrip("\n").splitlines() or [""]
    declared_diagram_type = _diagram_type_from_fence_info(fence_info)
    force_plain = bool(re.search(r"(?:word|docx)\s*:\s*plain", fence_info or "", re.I))
    auto_layout = not force_plain and _allow_auto_semantic_recognition(fence_info)
    if auto_layout:
        _prepare_previous_content_for_next_block(doc)
    layout_start = len(list(doc._element.body))

    # شناسه نمودار بر هر تشخیص ظاهری اولویت دارد. ابتدا DSL قطعی بررسی می‌شود؛
    # سپس فقط recognizer سازگار با همان نوع مجاز است. در صورت شکست، متن خام حفظ می‌شود.
    if declared_diagram_type and not force_plain:
        if declared_diagram_type.startswith("__unsupported__:"):
            DIAGRAM_CONVERSION_REPORT.append({"type": declared_diagram_type, "status": "unsupported", "message": "شناسه نمودار ناشناخته است؛ بلوک به‌صورت متن حفظ شد."})
            auto_layout = False
        else:
            diagram_spec, diagram_error = _parse_declared_diagram(lines, fence_info)
            if diagram_spec is not None:
                try:
                    audit = _render_declared_diagram(doc, diagram_spec)
                    _finalize_validated_diagram(doc, layout_start, diagram_spec, audit)
                except Exception as exc:
                    # Transactional fallback: remove only newly rendered elements.
                    body = doc._element.body
                    for element in list(body)[max(0,layout_start-1):]:
                        if element.tag != qn("w:sectPr"):
                            body.remove(element)
                    diagram_error = f"خطای کنترل کیفیت/رندر: {exc}"
                    auto_layout = False
                    diagram_spec = None
                else:
                    key = "declared_diagram:" + diagram_spec["type"]
                    SEMANTIC_LAYOUT_REPORT[key] = SEMANTIC_LAYOUT_REPORT.get(key,0)+1
                    _, has_cycle = _diagram_compute_ranks(diagram_spec)
                    DIAGRAM_CONVERSION_REPORT.append({"type":diagram_spec["type"],"status":"converted","nodes":len(diagram_spec["nodes"]),"edges":len(diagram_spec["edges"]),"cycle_detected":has_cycle,**audit})
                    return
            contains_dsl_directive = any(
                re.match(r"^\s*(?:title|direction|group|lane|node|edge|note)\b", line, re.I)
                for line in lines if line.strip()
            )
            legacy_candidate = None if contains_dsl_directive else _recognize_declared_ascii_diagram(lines, declared_diagram_type)
            if legacy_candidate and _render_semantic_candidate(doc, lines, legacy_candidate, work_dir):
                DIAGRAM_CONVERSION_REPORT.append({"type": declared_diagram_type, "status": "legacy_ascii_converted", "message": "DSL وجود نداشت؛ مسیر سازگار ASCII استفاده شد."})
                _finalize_atomic_diagram_block(doc, layout_start, len(lines))
                return
            DIAGRAM_CONVERSION_REPORT.append({"type": declared_diagram_type, "status": "preserved_as_code", "message": diagram_error or "ساختار ASCII برای نوع اعلام‌شده قابل بازسازی مطمئن نبود."})
            auto_layout = False

    # نشانه‌گذاری صریح word:plain یا زبان فنی مشخص یعنی محتوای منبع نباید به نمودار تبدیل شود.
    if auto_layout:
        # تشخیص جدول ASCII
        if _render_ascii_grid_table(doc, lines):
            _finalize_compact_layout_block(doc, layout_start, len(lines), atomic_rows=True)
            return

    # موتور تشخیص ساختاری باید پیش از shortcutهای قدیمی اجرا شود؛
    # در غیر این صورت نمودار شاخه‌ای ممکن است به جعبه‌های مستقل و بی‌ارتباط تبدیل شود.
    if auto_layout and semantic_layout:
        candidate = recognize_semantic_layout(lines, fence_info, enabled=True)
        if candidate and _render_semantic_candidate(doc, lines, candidate, work_dir):
            if candidate.kind in {
                "paired_cards", "why_analysis", "layered_architecture_ascii", "box_flow", "framed_phase_flow", "tree_hierarchy",
                "arrow_flow", "bracket_grid",
            }:
                _finalize_atomic_diagram_block(doc, layout_start, len(lines))
            else:
                _finalize_compact_layout_block(doc, layout_start, len(lines), atomic_rows=True)
            return

    # اگر چند قاب مستطیلی وجود دارد اما هیچ الگوی اتصال صریح و قابل‌اعتماد
    # تشخیص داده نشده، مسیرهای legacy نباید از روی فاصله یا هم‌ترازی جعبه‌ها
    # فلش یا رابطه بسازند. متن ASCII بدون تفسیر حفظ می‌شود.
    if auto_layout and semantic_layout and len(_extract_rectangular_nodes(lines)) >= 2:
        auto_layout = False
        DIAGRAM_CONVERSION_REPORT.append({
            "type": "box_flow",
            "status": "preserved_as_code",
            "message": "اتصال صریح و بدون ابهام بین جعبه‌ها تشخیص داده نشد؛ نمودار بدون استنباط رابطه حفظ شد.",
        })

    # مسیر سازگاری نسخه‌های قبلی فقط وقتی ساختار عمومی مطمئنی تشخیص داده نشد.
    if auto_layout and _render_horizontal_flowchart(doc, lines):
        _finalize_atomic_diagram_block(doc, layout_start, len(lines))
        return

    # تشخیص فلوچارت جعبه‌ای
    border_indices = [
        idx for idx, line in enumerate(lines)
        if _is_flowchart_border(line)
    ]

    if auto_layout and len(border_indices) >= 2:

        i = 0
        converted_any = False

        while i < len(lines):

            if not _is_flowchart_border(lines[i]):

                if re.match(r"^\s*[|│]\s*$", lines[i]) or re.match(
                    r"^\s*[vV↓]\s*$",
                    lines[i],
                ):

                    if i == 0 or not re.match(
                        r"^\s*[|│vV↓]\s*$",
                        lines[i - 1],
                    ):

                        p = doc.add_paragraph()

                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER

                        p.paragraph_format.space_before = Pt(0)
                        p.paragraph_format.space_after = Pt(0)

                        r = p.add_run("↓")

                        set_run_font(
                            r,
                            font_name="DejaVu Sans",
                            size=12,
                            rtl=False,
                        )

                    converted_any = True
                    i += 1
                    continue

                if lines[i].strip():

                    _add_plain_code_line(doc, lines[i])
                    converted_any = True

                i += 1
                continue

            j = i + 1
            content_lines = []

            while j < len(lines) and not _is_flowchart_border(lines[j]):

                if (
                    lines[j].strip()
                    and not re.match(r"^\s*[|│]\s*$", lines[j])
                    and not re.match(r"^\s*[vV↓]\s*$", lines[j])
                ):

                    content_lines.append(lines[j])

                j += 1

            if j < len(lines) and content_lines:

                _add_flowchart_box(doc, content_lines)

                converted_any = True
                i = j + 1

            else:

                _add_plain_code_line(doc, lines[i])

                converted_any = True
                i += 1

        if converted_any:
            _finalize_atomic_diagram_block(doc, layout_start, len(lines))
            return

    # بلوک کد عمومی
    table = doc.add_table(rows=1, cols=1)

    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    set_table_fixed_layout(table)
    set_table_borders(table, color="B7C3D0", size=4)

    cell = table.cell(0, 0)

    set_cell_shading(cell, CODE_FILL)

    set_cell_margins(
        cell,
        top=90,
        start=120,
        bottom=90,
        end=120,
    )

    cell.width = Inches(7.05)
    cell.text = ""

    for idx, line in enumerate(lines):

        p = (
            cell.paragraphs[0]
            if idx == 0
            else cell.add_paragraph()
        )

        contains_persian = bool(re.search(r"[\u0600-\u06FF]", line))
        # متن‌های فارسیِ داخل بلوک کد/داشبورد همچنان RTL و راست‌چین‌اند؛
        # خطوط صرفاً فنی و ASCII، LTR باقی می‌مانند.
        set_paragraph_alignment(
            p,
            WD_ALIGN_PARAGRAPH.RIGHT if contains_persian else WD_ALIGN_PARAGRAPH.LEFT,
            contains_persian,
        )

        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0

        set_paragraph_rtl(p, contains_persian)

        tree_line = any(
            symbol in line
            for symbol in ("├──", "└──", "│")
        )

        add_code_text_runs(
            p,
            line if line else " ",
            font_size=8.0 if tree_line else 7.2,
            default_direction="rtl" if contains_persian else "ltr",
            normalize_text=(not force_plain and _allow_auto_semantic_recognition(fence_info)),
        )

    spacer = doc.add_paragraph()

    spacer.paragraph_format.space_after = Pt(2)
    spacer.paragraph_format.space_before = Pt(0)
    if auto_layout:
        _finalize_compact_layout_block(doc, layout_start, len(lines))


def _add_plain_code_line(doc, line: str) -> None:

    p = doc.add_paragraph()

    contains_persian = bool(re.search(r"[\u0600-\u06FF]", line))
    set_paragraph_alignment(
        p,
        WD_ALIGN_PARAGRAPH.RIGHT if contains_persian else WD_ALIGN_PARAGRAPH.LEFT,
        contains_persian,
    )

    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0

    set_paragraph_rtl(p, contains_persian)

    add_code_text_runs(
        p,
        line,
        font_size=7.2,
        default_direction="rtl" if contains_persian else "ltr",
    )


def add_display_math(
    doc,
    latex: str,
    work_dir: Path,
) -> None:

    p = doc.add_paragraph()

    style_paragraph(
        p,
        align=WD_ALIGN_PARAGRAPH.CENTER,
        space_before=4,
        space_after=7,
        line_spacing=1.0,
        rtl=False,
    )

    p.paragraph_format.keep_together = True

    add_formula(
        p,
        latex,
        work_dir,
        display=True,
        max_width_inches=6.8,
    )


# =============================================================================
# 9. جدول‌های Markdown
# =============================================================================

def _cell_alignment(token) -> int:

    style = (token.attrGet("style") or "").lower()

    if "center" in style:
        return WD_ALIGN_PARAGRAPH.CENTER

    if "left" in style:
        return WD_ALIGN_PARAGRAPH.LEFT

    if "right" in style:
        return WD_ALIGN_PARAGRAPH.RIGHT

    return WD_ALIGN_PARAGRAPH.RIGHT


def _inline_has_rtl(inline_token) -> bool:

    if inline_token is None:
        return False

    content = getattr(inline_token, "content", "") or ""

    if re.search(r"[\u0600-\u06FF]", content):
        return True

    for child in getattr(inline_token, "children", []) or []:

        if re.search(
            r"[\u0600-\u06FF]",
            getattr(child, "content", "") or "",
        ):
            return True

    return False


_EQUIPMENT_TAG_RE = re.compile(
    r"[A-Za-z]{1,12}-[A-Za-z0-9]{1,12}(?:-[A-Za-z0-9]{1,12})*",
    re.IGNORECASE,
)
_TAG_LIST_RE = re.compile(
    rf"^\s*{_EQUIPMENT_TAG_RE.pattern}(?:\s*/\s*{_EQUIPMENT_TAG_RE.pattern})+\s*$",
    re.IGNORECASE,
)
_TAG_LIST_SEPARATOR_RE = re.compile(
    rf"({_EQUIPMENT_TAG_RE.pattern})\s*/\s*(?={_EQUIPMENT_TAG_RE.pattern})",
    re.IGNORECASE,
)


def _is_equipment_tag_list(value: str) -> bool:
    """فقط فهرست کامل شناسه‌های تجهیز را تشخیص می‌دهد، نه Pass/Fail یا نسبت‌ها."""
    return bool(value and _TAG_LIST_RE.fullmatch(value.strip()))


def _stack_equipment_tags_inline(inline_token):
    """نسخه‌ای از Inline Token می‌سازد که شناسه‌های تگ را در سطرهای جدا می‌چیند.

    MarkdownIt مقدار inline.content را با نشانه‌های قالب‌بندی مانند ** نگه می‌دارد؛
    بنابراین تشخیص فهرست تگ باید بر متن قابل‌مشاهده فرزندان Token انجام شود.
    این تبدیل فقط برای سلول‌هایی اجرا می‌شود که تمام محتوایشان فهرست تگ تجهیز باشد؛
    اسلش در Pass/Fail، مسیرها، تاریخ‌ها و نثر عادی تغییر نمی‌کند.
    """
    if inline_token is None:
        return inline_token

    children = getattr(inline_token, "children", []) or []
    visible_text = "".join(
        getattr(child, "content", "") or ""
        for child in children
        if getattr(child, "type", "") in {"text", "code_inline", "html_inline"}
    )
    if not visible_text:
        visible_text = getattr(inline_token, "content", "") or ""
    if not _is_equipment_tag_list(visible_text):
        return inline_token

    cloned = copy.deepcopy(inline_token)
    for child in getattr(cloned, "children", []) or []:
        if getattr(child, "type", "") in {"text", "code_inline"}:
            child_text = child.content or ""
            # حالت معمول: تمام فهرست داخل یک Strong/Text Token است.
            child_text = _TAG_LIST_SEPARATOR_RE.sub(
                lambda match: match.group(1) + "\n", child_text
            )
            # حالت جایگزین: هر تگ جداگانه Bold/Code شده و اسلش در Token مستقل است.
            if re.fullmatch(r"\s*/\s*", child_text):
                child_text = "\n"
            child.content = child_text
    cloned.content = _TAG_LIST_SEPARATOR_RE.sub(lambda match: match.group(1) + "\n", visible_text)
    return cloned


_TABLE_THRESHOLD_OPERATOR_RE = re.compile(
    r"(?:<=|>=|<|>|≤|≥|±|\\(?:leq?|geq?|lt|gt|pm))\s*\$?\s*(?:[0-9۰-۹]|[A-Za-z])",
    re.IGNORECASE,
)


def _condition_slash_offsets(value: str) -> list[int]:
    """اسلش‌های بیرون از فرمول را فقط وقتی جداکننده شرط مستقل می‌داند
    که تمام قطعات حاصل، هرکدام یک عملگر حد/آستانه داشته باشند.

    نمونه قابل تبدیل:
      $>98.0$ (Pump A) / $>108$ (Pump B)
      >= 5.0 (Train A) / >= 7.0 (Train B)
      ±0.25 / ±0.40

    مسیرها، واحدهایی مثل Nm³/h، Pass/Fail، تاریخ‌ها و نسبت‌ها تغییر نمی‌کنند.
    """
    if not value or "/" not in value:
        return []

    slash_positions: list[int] = []
    in_math = False
    escaped = False
    for index, char in enumerate(value):
        if char == "$" and not escaped:
            in_math = not in_math
        elif char == "/" and not in_math:
            slash_positions.append(index)
        if char == "\\" and not escaped:
            escaped = True
        else:
            escaped = False

    if not slash_positions:
        return []

    boundaries = [-1, *slash_positions, len(value)]
    segments = [
        value[boundaries[i] + 1:boundaries[i + 1]].strip()
        for i in range(len(boundaries) - 1)
    ]
    if len(segments) < 2 or any(not segment for segment in segments):
        return []

    # از حدس زدن برای رشته‌های عمومیِ دارای slash خودداری می‌شود.
    if not all(_TABLE_THRESHOLD_OPERATOR_RE.search(segment) for segment in segments):
        return []

    return slash_positions


def _stack_slash_separated_conditions_inline(inline_token):
    """شرط‌های مستقلِ دارای slash را در یک سلول به خطوط جدا تبدیل می‌کند.

    این تبدیل فقط وقتی فعال است که هر طرف slash یک عملگر حد مستقل داشته باشد.
    در نتیجه یک slash معمولی در شناسه، واحد، مسیر یا عبارت لاتین تغییر نمی‌کند.
    قالب‌بندی Markdown (مانند Bold) و فرمول‌های LaTeX حفظ می‌شوند.
    """
    if inline_token is None:
        return inline_token

    original_children = getattr(inline_token, "children", []) or []
    text_children = []
    visible_parts = []
    owner_map: list[tuple[int, int]] = []
    for child_index, child in enumerate(original_children):
        if getattr(child, "type", "") not in {"text", "code_inline", "html_inline"}:
            continue
        content = getattr(child, "content", "") or ""
        if not content:
            continue
        start = sum(len(part) for part in visible_parts)
        visible_parts.append(content)
        owner_map.extend((child_index, local_index) for local_index in range(len(content)))
        text_children.append((child_index, start, start + len(content)))

    visible_text = "".join(visible_parts)
    if not visible_text:
        visible_text = getattr(inline_token, "content", "") or ""
        if not visible_text:
            return inline_token
        # Fallback is allowed only when the inline token has one editable text child.
        if len(original_children) != 1 or getattr(original_children[0], "type", "") not in {"text", "code_inline"}:
            return inline_token
        owner_map = [(0, pos) for pos in range(len(visible_text))]

    separators = _condition_slash_offsets(visible_text)
    if not separators:
        return inline_token

    # Map each separator to its own source token. This also supports Markdown
    # where the two conditions have separate emphasis/strong spans and the slash
    # consequently lives in a different inline token.
    local_breaks: dict[int, list[int]] = {}
    for position in separators:
        if position >= len(owner_map):
            continue
        owner_index, local_position = owner_map[position]
        if owner_index >= len(original_children):
            continue
        if getattr(original_children[owner_index], "type", "") not in {"text", "code_inline"}:
            continue
        local_breaks.setdefault(owner_index, []).append(local_position)
    if not local_breaks:
        return inline_token

    cloned = copy.deepcopy(inline_token)
    # Process each token's separators right-to-left so earlier offsets remain
    # stable. Whitespace adjacent to the slash in the same token is removed.
    for owner_index, local_positions in local_breaks.items():
        target = cloned.children[owner_index]
        content = target.content or ""
        for position in sorted(local_positions, reverse=True):
            left = position
            right = position + 1
            while left > 0 and content[left - 1] in " \t\u00a0\u202f":
                left -= 1
            while right < len(content) and content[right] in " \t\u00a0\u202f":
                right += 1
            content = content[:left] + "\n" + content[right:]
        target.content = content
    # Also update the aggregate content for diagnostics and any downstream consumer.
    cloned.content = re.sub(r"[ \t\u00a0\u202f]*/[ \t\u00a0\u202f]*", "\n", visible_text)
    return cloned


def _blank_form_widths(rows, total_width: float) -> list[float] | None:
    """Estimate fit for a completely blank logsheet, preserving writing space.

    This is not a general text-fit algorithm; dense wide tables still use
    landscape. Measurements are conservative, not a Word line-layout oracle.
    """
    n = len(rows[0])
    if n < 7 or len(rows) < 2 or any(len(row) != n for row in rows):
        return None
    if any((getattr(cell.get("inline"), "content", "") or "").strip() for row in rows[1:] for cell in row):
        return None
    floors = []
    for cell in rows[0]:
        text = str(getattr(cell.get("inline"), "content", "") or "")
        plain = re.sub(r"\$[^$]*\$", "", text)
        longest = max((len(word) for word in plain.split()), default=1)
        minimum = max(.64, longest * TABLE_FONT_SIZE * .46 / 72 + .13)
        if re.search(r"امضا|امضاء|signature", plain, re.I):
            minimum = max(minimum, .96)
        floors.append(minimum)
    if sum(floors) > total_width:
        return None
    extra = (total_width - sum(floors)) / n
    return [w + extra for w in floors]


def _wide_table_widths(rows, total_width: float) -> list[float] | None:
    """Estimate role-aware widths for populated wide tables; None means no fit.

    This is a conservative planning heuristic, not Word's layout engine. It
    does not change content or font size. The existing blank-form policy is
    separate so that writing space is not treated as unused capacity.
    """
    n = max(len(row) for row in rows)
    if n < 7 or len(rows) < 2:
        return None
    floors, demands = [], []
    for c in range(n):
        texts = [str(getattr(row[c].get("inline"), "content", "") or "") if c < len(row) else "" for row in rows]
        filled = [t.strip() for t in texts[1:] if t.strip()]
        numeric = bool(filled) and all(re.fullmatch(r"[+−-]?[0-9۰-۹٠-٩][0-9۰-۹٠-٩.,٫]*\s*(?:%|[A-Za-z°µ²³/]{1,9})?", t) for t in filled)
        formula = any("$" in t for t in texts)
        plain = [re.sub(r"\\(?:mathrm|text|operatorname|left|right)\b|[${}*_`]+", "", t) for t in texts]
        longest = max((len(word) for t in plain for word in t.split()), default=1)
        floor = max(.54 if numeric else (1.0 if not filled else .92), longest * TABLE_FONT_SIZE * .56 / 72 + .18)
        if formula:
            floor = max(floor, 1.04)
        lengths = sorted(len(t) for t in plain[1:] if t.strip())
        demand = max(6., len(plain[0]) * .60, lengths[int((len(lengths)-1)*.8)] if lengths else 0)
        if not numeric and demand > 45:
            floor = max(floor, 1.35)
        if not filled:
            demand = max(demand, 22.)
        if numeric:
            demand = min(demand, 12.)
        floors.append(floor)
        demands.append(demand ** .65)
    if sum(floors) > total_width:
        return None
    surplus = total_width - sum(floors)
    widths = [lo + surplus*d/sum(demands) for lo, d in zip(floors, demands)]
    widths[-1] += total_width - sum(widths)
    return widths


def _adaptive_table_widths(rows, total_width: float) -> list[float]:
    """Allocate width by text demand without shrinking fonts or dropping data.

    Keep wide forms' blank writing columns usable. Estimates are deliberately
    conservative; actual line breaking remains a Word layout responsibility.
    """
    n = max(len(row) for row in rows)
    if n < 2 or n >= 7:
        return [total_width / n] * n
    demands = []
    minimums = []
    for c in range(n):
        texts = [str(getattr(row[c].get("inline"), "content", "") or "") if c < len(row) else "" for row in rows]
        filled = [t for t in texts[1:] if t.strip()]
        # Prefer narrow numeric/ordinal columns, wide narrative columns.
        numeric = bool(filled) and all(re.fullmatch(r"[\s0-9۰-۹٠-٩.,٫%+−-]+", t) for t in filled)
        lengths = sorted(len(t) for t in filled)
        demand = max(8., len(texts[0]) * .60, lengths[int((len(lengths)-1)*.80)] if lengths else 0)
        if numeric: demand = min(demand, 11.)
        blank_form = len(texts)>1 and not filled
        if blank_form: demand = max(demand, 27.)
        minimums.append(.50 if numeric else (1.05 if blank_form else .78))
        demands.append(demand ** .65)
    if sum(minimums) >= total_width:
        return [total_width / n] * n
    surplus=total_width-sum(minimums)
    widths=[lo+surplus*d/sum(demands) for lo,d in zip(minimums,demands)]
    widths[-1] += total_width-sum(widths)
    return widths


def render_markdown_table(
    doc,
    tokens: list,
    start_idx: int,
    work_dir: Path,
    usable_width_inches: float,
    document_title: str,
    document_date: str,
    project_title: str,
) -> int:
    """تبدیل جدول Markdown به جدول واقعی Word."""

    rows = []

    current_row = None
    current_cell = None
    in_header = False

    i = start_idx + 1

    while i < len(tokens):

        tok = tokens[i]

        if tok.type == "thead_open":

            in_header = True

        elif tok.type == "tbody_open":

            in_header = False

        elif tok.type == "tr_open":

            current_row = []

        elif tok.type in ("th_open", "td_open"):

            current_cell = {
                "align": _cell_alignment(tok),
                "inline": None,
                "is_header": tok.type == "th_open" or in_header,
            }

        elif tok.type == "inline" and current_cell is not None:

            current_cell["inline"] = tok

        elif tok.type in ("th_close", "td_close") and current_cell is not None:

            current_row.append(current_cell)
            current_cell = None

        elif tok.type == "tr_close" and current_row is not None:

            rows.append(current_row)
            current_row = None

        elif tok.type == "table_close":

            break

        i += 1

    if not rows:
        return i + 1

    column_count = max(len(row) for row in rows)

    # تمام Headingهای متوالی و کپشن جدول به خود جدول متصل می‌شوند.
    _prepare_previous_content_for_table(doc)

    # Wide populated tables use a content-fit estimate, not column count alone.
    form_widths = _blank_form_widths(rows, usable_width_inches)
    wide_widths = _wide_table_widths(rows, usable_width_inches) if form_widths is None else None
    landscape_used = column_count >= 7 and form_widths is None and wide_widths is None and PAGE_ORIENTATION != "landscape"

    if landscape_used:

        # تمام زنجیره کوتاه و مرتبط (Heading + توضیح + کپشن جدول) به Section افقی
        # منتقل می‌شود؛ نه فقط آخرین کپشن بلافاصله قبل از جدول.
        preamble_nodes = _collect_wide_table_preamble(doc)

        # If the whole initial section is the table's preamble, reuse it.
        # Moving every preceding paragraph into a new section creates a blank
        # portrait page. Never reuse a section containing cover/TOC/other content.
        body_nodes = [node for node in doc._element.body if node.tag != qn("w:sectPr")]
        reuse_initial = (len(doc.sections) == 1 and not COVER_ENABLED and not TOC_ENABLED
                         and all(node in preamble_nodes for node in body_nodes))
        if reuse_initial:
            landscape = doc.sections[0]
        else:
            landscape = doc.add_section(WD_SECTION.NEW_PAGE)
            _compact_last_section_break_paragraph(doc)
            _relocate_preceding_caption_after_section_break(doc, preamble_nodes)
        if COVER_ENABLED:
            landscape.different_first_page_header_footer = False
            # شماره‌گذاری صفر فقط برای جلدِ Section اول است؛ Sectionهای بعدی باید ادامه دهند.
            inherited_page_number = landscape._sectPr.find(qn("w:pgNumType"))
            if inherited_page_number is not None:
                landscape._sectPr.remove(inherited_page_number)

        landscape.orientation = WD_ORIENT.LANDSCAPE

        landscape.page_width = Cm(max(PAGE_WIDTH_CM, PAGE_HEIGHT_CM))
        landscape.page_height = Cm(min(PAGE_WIDTH_CM, PAGE_HEIGHT_CM))

        landscape.left_margin = Cm(PAGE_MARGIN_LEFT)
        landscape.right_margin = Cm(PAGE_MARGIN_RIGHT)

        landscape.top_margin = Cm(PAGE_MARGIN_TOP)
        landscape.bottom_margin = Cm(PAGE_MARGIN_BOTTOM)

        landscape.gutter = Cm(0)

        build_header(
            landscape,
            document_title,
            document_date,
            project_title,
        )
        build_footer(landscape)

        usable_width_inches = (
            landscape.page_width.inches
            - landscape.left_margin.inches
            - landscape.right_margin.inches
        )

    table = doc.add_table(
        rows=len(rows),
        cols=column_count,
    )

    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    set_table_fixed_layout(table)
    # زمینه سرستون‌ها خاکستری می‌ماند، اما شبکه و قاب جدول با مشکی ضخیم‌تر
    # چاپ‌پذیر است تا مرز سلول‌ها در نسخه کاغذی نیز واضح باشد.
    table_border_color = "000000" if ACTIVE_DOCUMENT_PROFILE == "tender" else BORDER_COLOR
    table_border_size = 8 if ACTIVE_DOCUMENT_PROFILE == "tender" else 4
    set_table_borders(table, color=table_border_color, size=table_border_size)
    _mark_table_rows_unsplittable(table._tbl)

    # ترتیب بصری ستون‌های جدول فارسی از راست به چپ
    tbl_pr = table._tbl.tblPr

    bidi_visual = _get_or_add(
        tbl_pr,
        "w:bidiVisual",
    )

    bidi_visual.set(qn("w:val"), "1")

    form_widths = _blank_form_widths(rows, usable_width_inches)
    wide_widths = _wide_table_widths(rows, usable_width_inches) if form_widths is None else None
    if column_count >= 7 and form_widths is None and wide_widths is None:
        warnings.warn("Wide table exceeds estimated readable column widths; review actual Word/PDF layout.", RuntimeWarning)
    column_widths = form_widths or wide_widths or _adaptive_table_widths(rows, usable_width_inches)
    # Short checklists should not leave one isolated data row on a prior
    # page. Use conservative height estimation, not a blanket keep-all rule.
    body_texts = [str(getattr(cell.get("inline"), "content", "") or "") for row in rows[1:] for cell in row]
    checklist = any(re.search(r"\[[ xX]\]", value) for value in body_texts)
    estimated_height = 0.0
    for source_row in rows:
        line_counts = []
        for c, cell in enumerate(source_row):
            value = str(getattr(cell.get("inline"), "content", "") or "")
            # Estimate with a relatively wide character and reserve padding.
            chars_per_line = max(5, int((column_widths[c] * 72 - 10) / (TABLE_FONT_SIZE * .65)))
            line_counts.append(max(1, (len(value) + chars_per_line - 1) // chars_per_line))
        estimated_height += max(line_counts, default=1) * TABLE_FONT_SIZE * 1.45 + 8
    section = doc.sections[-1]
    usable_height_pt = (section.page_height.inches-section.top_margin.inches-section.bottom_margin.inches)*72
    keep_short_form = checklist and len(rows) <= 9 and estimated_height <= usable_height_pt * .62

    for c, width in enumerate(column_widths):
        table.columns[c].width = Inches(width)

    for r_idx, source_row in enumerate(rows):

        row = table.rows[r_idx]

        set_row_cant_split(row)
        if r_idx > 0 and form_widths is not None:
            row.height = Inches(.30)
            row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST

        if r_idx == 0:
            set_repeat_table_header(row)
            if len(rows) > 1:
                # کمک به Word برای انتقال ردیف عنوان همراه با اولین ردیف داده.
                # کنترل نهایی صفحه در مرحله COM انجام می‌شود.
                for header_cell in row.cells:
                    for header_paragraph in header_cell.paragraphs:
                        _set_paragraph_xml_flag(header_paragraph._p, "w:keepNext", True)

        for c_idx in range(column_count):

            cell = row.cells[c_idx]

            col_width = column_widths[c_idx]
            set_cell_width(cell, col_width)
            set_cell_margins(cell)

            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

            if r_idx == 0:

                set_cell_shading(cell, TABLE_HEADER_FILL)

            elif r_idx % 2 == 0:

                set_cell_shading(cell, TABLE_ALT_FILL)

            p = cell.paragraphs[0]

            if c_idx < len(source_row):

                requested_align = source_row[c_idx]["align"]

                has_rtl = _inline_has_rtl(
                    source_row[c_idx]["inline"]
                )

                # محتوای فارسی یا ترکیبی در Word راست‌چین می‌شود.
                # ترتیب ستون‌ها نیز با bidiVisual کنترل می‌شود.

                if requested_align == WD_ALIGN_PARAGRAPH.CENTER:

                    effective_align = WD_ALIGN_PARAGRAPH.CENTER

                elif has_rtl:

                    effective_align = WD_ALIGN_PARAGRAPH.RIGHT

                else:

                    effective_align = requested_align

            else:

                effective_align = WD_ALIGN_PARAGRAPH.RIGHT

            p.alignment = effective_align

            paragraph_is_rtl = (
                _inline_has_rtl(source_row[c_idx]["inline"])
                if c_idx < len(source_row)
                else False
            )

            style_paragraph(
                p,
                align=effective_align,
                space_before=0,
                space_after=0,
                line_spacing=1.0,
                rtl=paragraph_is_rtl,
            )
            p.paragraph_format.keep_together = True
            if keep_short_form and r_idx < len(rows)-1:
                p.paragraph_format.keep_with_next = True
            # تنظیم جهت سلول مستقل از ترتیب دیداری ستون‌هاست.
            if paragraph_is_rtl:
                set_paragraph_rtl(p, True)

            if c_idx < len(source_row):

                inline_for_render = _stack_equipment_tags_inline(
                    source_row[c_idx]["inline"]
                )
                inline_for_render = _stack_slash_separated_conditions_inline(
                    inline_for_render
                )
                add_inline_tokens(
                    p,
                    inline_for_render,
                    work_dir,
                    font_size=TABLE_FONT_SIZE,
                    max_formula_width=max(0.65, col_width - 0.16),
                )

                if source_row[c_idx]["is_header"]:

                    for run in p.runs:

                        run.bold = True

                        if not run._r.xpath(".//w:drawing"):

                            run.font.color.rgb = RGBColor.from_string(
                                "203864"
                            )

    # جدول‌های معمولی به یک فاصله‌گذار کوچک نیاز دارند؛ برای جدول Landscape
    # پاراگراف اضافه نمی‌سازیم، چون ممکن است در انتهای صفحه جا نشود و یک صفحه
    # خالی در Orientation قبلی ایجاد کند. Section Break خودش پاراگراف لنگر دارد.
    if not landscape_used:
        spacer = doc.add_paragraph()
        spacer.paragraph_format.space_before = Pt(0)
        spacer.paragraph_format.space_after = Pt(3)
        spacer.paragraph_format.line_spacing = Pt(1)
        spacer.paragraph_format.keep_with_next = False

    # بازگشت به حالت Portrait پس از جدول عریض
    if landscape_used and i + 1 < len(tokens):

        portrait = doc.add_section(WD_SECTION.NEW_PAGE)
        _compact_last_section_break_paragraph(doc)
        if COVER_ENABLED:
            portrait.different_first_page_header_footer = False
            inherited_page_number = portrait._sectPr.find(qn("w:pgNumType"))
            if inherited_page_number is not None:
                portrait._sectPr.remove(inherited_page_number)

        if PAGE_ORIENTATION == "landscape":
            portrait.orientation = WD_ORIENT.LANDSCAPE
            portrait.page_width = Cm(max(PAGE_WIDTH_CM, PAGE_HEIGHT_CM))
            portrait.page_height = Cm(min(PAGE_WIDTH_CM, PAGE_HEIGHT_CM))
        else:
            portrait.orientation = WD_ORIENT.PORTRAIT
            portrait.page_width = Cm(min(PAGE_WIDTH_CM, PAGE_HEIGHT_CM))
            portrait.page_height = Cm(max(PAGE_WIDTH_CM, PAGE_HEIGHT_CM))

        portrait.left_margin = Cm(PAGE_MARGIN_LEFT)
        portrait.right_margin = Cm(PAGE_MARGIN_RIGHT)

        portrait.top_margin = Cm(PAGE_MARGIN_TOP)
        portrait.bottom_margin = Cm(PAGE_MARGIN_BOTTOM)

        portrait.gutter = Cm(0)

        build_header(
            portrait,
            document_title,
            document_date,
            project_title,
        )
        build_footer(portrait)

    return i + 1


# =============================================================================
# 10. تنظیم استایل‌های سند Word
# =============================================================================

def configure_document(doc: Document) -> None:

    for section in doc.sections:

        if PAGE_ORIENTATION == "landscape":
            section.orientation = WD_ORIENT.LANDSCAPE
            section.page_width = Cm(max(PAGE_WIDTH_CM, PAGE_HEIGHT_CM))
            section.page_height = Cm(min(PAGE_WIDTH_CM, PAGE_HEIGHT_CM))
        else:
            section.orientation = WD_ORIENT.PORTRAIT
            section.page_width = Cm(min(PAGE_WIDTH_CM, PAGE_HEIGHT_CM))
            section.page_height = Cm(max(PAGE_WIDTH_CM, PAGE_HEIGHT_CM))

        section.left_margin = Cm(PAGE_MARGIN_LEFT)
        section.right_margin = Cm(PAGE_MARGIN_RIGHT)

        section.top_margin = Cm(PAGE_MARGIN_TOP)
        section.bottom_margin = Cm(PAGE_MARGIN_BOTTOM)

        section.gutter = Cm(0)

    # استایل متن عادی
    normal = doc.styles["Normal"]

    normal.font.name = FONT_NAME
    normal.font.size = Pt(BODY_FONT_SIZE)

    normal.font.color.rgb = RGBColor(35, 35, 35)

    normal_rfonts = normal._element.rPr.rFonts
    normal_rfonts.set(qn("w:ascii"), LATIN_FONT_NAME)
    normal_rfonts.set(qn("w:hAnsi"), LATIN_FONT_NAME)
    normal_rfonts.set(qn("w:eastAsia"), FONT_NAME)
    normal_rfonts.set(qn("w:cs"), FONT_NAME)

    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    _get_or_add_ordered(normal._element.get_or_add_pPr(), "w:bidi", _PPR_ORDER).set(qn("w:val"), "1")
    _get_or_add_ordered(normal._element.get_or_add_pPr(), "w:jc", _PPR_ORDER).set(qn("w:val"), "start")
    normal.paragraph_format.space_after = Pt(4.5 if ACTIVE_DOCUMENT_PROFILE == "tender" else 5)
    normal.paragraph_format.line_spacing = 1.15 if ACTIVE_DOCUMENT_PROFILE == "tender" else 1.18

    normal_ppr = normal._element.get_or_add_pPr()

    _get_or_add_ordered(
        normal_ppr, "w:bidi", _PPR_ORDER
    ).set(qn("w:val"), "1")

    # استایل تیترهای Heading 1 تا Heading 6
    heading_specs = HEADING_STYLE_SPECS

    for level, (size, color, before, after) in heading_specs.items():

        style = doc.styles[f"Heading {level}"]

        style.font.name = FONT_NAME
        style.font.size = Pt(size)
        style.font.bold = True

        style.font.color.rgb = RGBColor.from_string(color)

        style_rfonts = style._element.rPr.rFonts
        style_rfonts.set(qn("w:ascii"), LATIN_FONT_NAME)
        style_rfonts.set(qn("w:hAnsi"), LATIN_FONT_NAME)
        style_rfonts.set(qn("w:eastAsia"), FONT_NAME)
        style_rfonts.set(qn("w:cs"), FONT_NAME)

        style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        _get_or_add_ordered(style._element.get_or_add_pPr(), "w:bidi", _PPR_ORDER).set(qn("w:val"), "1")
        _get_or_add_ordered(style._element.get_or_add_pPr(), "w:jc", _PPR_ORDER).set(qn("w:val"), "start")

        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)

        style.paragraph_format.keep_with_next = True
        style.paragraph_format.line_spacing = 1.05

        ppr = style._element.get_or_add_pPr()

        _get_or_add_ordered(
            ppr, "w:bidi", _PPR_ORDER
        ).set(qn("w:val"), "1")

    # به‌روزرسانی خودکار فیلدهای صفحه در Word
    settings = doc.settings._element

    update_fields = _get_or_add(
        settings,
        "w:updateFields",
    )

    update_fields.set(qn("w:val"), "true")

    if TOC_ENABLED:
        _configure_toc_styles(doc)


def create_word_numbering(doc, ordered: bool, depth: int = 0) -> int:
    """ساخت شماره‌گذاری واقعی Word (نه درج کاراکتر بولت/عدد به‌صورت متن)."""
    numbering = doc.part.numbering_part.element
    abstract_ids = [int(x.get(qn("w:abstractNumId"))) for x in numbering.findall(qn("w:abstractNum"))]
    num_ids = [int(x.get(qn("w:numId"))) for x in numbering.findall(qn("w:num"))]
    abstract_id = max(abstract_ids, default=-1) + 1
    num_id = max(num_ids, default=0) + 1

    abstract = OxmlElement("w:abstractNum")
    abstract.set(qn("w:abstractNumId"), str(abstract_id))
    multi = OxmlElement("w:multiLevelType")
    multi.set(qn("w:val"), "singleLevel")
    abstract.append(multi)

    lvl = OxmlElement("w:lvl")
    lvl.set(qn("w:ilvl"), "0")
    start = OxmlElement("w:start")
    start.set(qn("w:val"), "1")
    lvl.append(start)
    num_fmt = OxmlElement("w:numFmt")
    num_fmt.set(qn("w:val"), "decimal" if ordered else "bullet")
    lvl.append(num_fmt)
    lvl_text = OxmlElement("w:lvlText")
    lvl_text.set(qn("w:val"), "%1." if ordered else "•")
    lvl.append(lvl_text)
    lvl_jc = OxmlElement("w:lvlJc")
    lvl_jc.set(qn("w:val"), "right")
    lvl.append(lvl_jc)
    # فاصله کوتاه و کنترل‌شده میان نشانگر و متن؛ tab باعث فاصله بیش از حد می‌شد.
    suff = OxmlElement("w:suff")
    suff.set(qn("w:val"), "space")
    lvl.append(suff)

    ppr = OxmlElement("w:pPr")
    bidi = OxmlElement("w:bidi")
    bidi.set(qn("w:val"), "1")
    ppr.append(bidi)
    # تورفتگی منطقی RTL: متن حدود 0.625 اینچ به داخل صفحه می‌آید.
    # hanging=240 و suff=space فاصله نشانگر تا متن را کوتاه نگه می‌دارند.
    list_indent = 900 + depth * 300
    hanging_indent = 240
    ind = OxmlElement("w:ind")
    ind.set(qn("w:start"), str(list_indent))
    ind.set(qn("w:right"), str(list_indent))
    ind.set(qn("w:hanging"), str(hanging_indent))
    ppr.append(ind)
    lvl.append(ppr)

    rpr = OxmlElement("w:rPr")
    rfonts = OxmlElement("w:rFonts")
    for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
        rfonts.set(qn(f"w:{attr}"), FONT_NAME)
    rpr.append(rfonts)
    lang = OxmlElement("w:lang")
    lang.set(qn("w:val"), "fa-IR")
    lang.set(qn("w:eastAsia"), "fa-IR")
    lang.set(qn("w:bidi"), "fa-IR")
    rpr.append(lang)
    rtl = OxmlElement("w:rtl")
    rtl.set(qn("w:val"), "1")
    rpr.append(rtl)
    lvl.append(rpr)

    abstract.append(lvl)
    # در numbering.xml همه abstractNumها باید پیش از w:numها قرار بگیرند.
    first_num = numbering.find(qn("w:num"))
    if first_num is None:
        numbering.append(abstract)
    else:
        numbering.insert(numbering.index(first_num), abstract)

    num = OxmlElement("w:num")
    num.set(qn("w:numId"), str(num_id))
    abstract_ref = OxmlElement("w:abstractNumId")
    abstract_ref.set(qn("w:val"), str(abstract_id))
    num.append(abstract_ref)
    numbering.append(num)
    return num_id


def apply_word_numbering(paragraph, num_id: int, depth: int = 0) -> None:
    ppr = paragraph._p.get_or_add_pPr()
    numpr = _get_or_add_ordered(ppr, "w:numPr", _PPR_ORDER)
    ilvl = _get_or_add(numpr, "w:ilvl")
    ilvl.set(qn("w:val"), "0")
    numid = _get_or_add(numpr, "w:numId")
    numid.set(qn("w:val"), str(num_id))
    set_paragraph_rtl(paragraph, True)
    set_paragraph_alignment(paragraph, WD_ALIGN_PARAGRAPH.RIGHT, True)

    # تنظیم مستقیم باید با numbering.xml یکسان باشد؛ از left-indent استفاده نمی‌کنیم.
    list_indent = 900 + depth * 300
    hanging_indent = 240
    ind = _get_or_add_ordered(ppr, "w:ind", _PPR_ORDER)
    ind.attrib.pop(qn("w:left"), None)
    ind.set(qn("w:start"), str(list_indent))
    ind.set(qn("w:right"), str(list_indent))
    ind.set(qn("w:hanging"), str(hanging_indent))


# =============================================================================
# 11. تبدیل اصلی Markdown به Word
# =============================================================================

def normalize_markdown_ordered_lists(markdown_text: str) -> str:
    """نرمال‌سازی شماره‌گذاری فارسی و بولت‌های تایپی برای parser استاندارد Markdown."""
    digit_map = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")
    pattern = re.compile(r"(?m)^([ \t]*)([۰-۹٠-٩]+)([.)])([ \t]+)")
    markdown_text = pattern.sub(
        lambda m: m.group(1) + m.group(2).translate(digit_map) + m.group(3) + m.group(4),
        markdown_text,
    )
    # اگر نویسنده به‌جای '-' از بولت نمایشی استفاده کرده باشد، آن را به
    # syntax واقعی Markdown تبدیل می‌کنیم؛ داخل fenced code دست‌کاری نمی‌شود.
    lines = markdown_text.splitlines()
    in_fence = False
    fence_char = None
    for idx, line in enumerate(lines):
        fence = re.match(r"^\s*(```+|~~~+)", line)
        if fence:
            marker = fence.group(1)[0]
            if not in_fence:
                in_fence, fence_char = True, marker
            elif marker == fence_char:
                in_fence, fence_char = False, None
            continue
        if in_fence:
            continue
        lines[idx] = re.sub(r"^(\s*)[•●▪◦]\s+", r"\1- ", line)
    return "\n".join(lines)


def convert_markdown_to_docx(
    input_path: Path,
    output_path: Path,
    project_title: str | None = None,
    semantic_layout: bool = True,
    *,
    markdown_source: str | None = None,
    profile: str | None = None,
    config_path: str | Path | None = None,
) -> Path:

    set_document_profile(profile, config_path)
    if project_title is None:
        project_title = HEADER_PROJECT_TITLE

    if not input_path.is_file():

        raise FileNotFoundError(
            f"فایل Markdown پیدا نشد: {input_path}"
        )

    global XML_INVALID_CHARACTERS_REPLACED
    XML_INVALID_CHARACTERS_REPLACED = 0

    if markdown_source is None:
        markdown_text, _ = read_markdown_with_preflight(input_path)
    else:
        markdown_text = markdown_source.replace("\r\n", "\n")
        source_issues = inspect_markdown_source(markdown_text)
        if source_issues:
            raise MarkdownPreflightError(source_issues)
    # کنترل‌کاراکترهای مخفی و ارجاع‌های عددی HTML ناسازگار با XML را
    # پیش از ورود متن به python-docx/lxml اصلاح می‌کنیم.
    markdown_text = _replace_invalid_numeric_xml_entities(markdown_text)
    markdown_text = sanitize_xml_compatible_text(markdown_text)
    project_title = sanitize_xml_compatible_text(project_title)

    SEMANTIC_LAYOUT_REPORT.clear()
    DIAGRAM_CONVERSION_REPORT.clear()
    MATH_CONVERSION_REPORT.clear()
    MARKDOWN_MATH_WARNINGS.clear()

    markdown_text, structured_metadata = prepare_document_source(markdown_text)
    strict_math_source = markdown_text
    strict_math_spans = _strict_math_source_spans(strict_math_source) if STRICT_MATH_MODE else []

    document_title, document_date = extract_document_metadata(markdown_text)
    heading_level_offset = 0
    # Standard profiles can use header metadata without removing the source lines.
    source_lines = markdown_text.splitlines()
    _, title_index = _find_initial_document_title(source_lines)
    document_metadata, _ = _extract_initial_metadata_block(source_lines, title_index)

    if COVER_ENABLED and TOC_ENABLED:
        document_title, document_metadata, markdown_text, heading_level_offset = (
            extract_tender_front_matter(markdown_text)
        )
        document_date = document_metadata.get("date", document_date)
        document_date = normalize_persian_date_order(document_date)

    global CURRENT_DOCUMENT_METADATA
    CURRENT_DOCUMENT_METADATA = {**document_metadata, **structured_metadata}

    doc = Document()
    configure_document(doc)

    if COVER_ENABLED:
        # جلد بدون سربرگ/پابرگ است؛ شماره‌گذاری از صفحه فهرست مطالب با ۱ آغاز می‌شود.
        first_section = doc.sections[0]
        first_section.different_first_page_header_footer = True
        page_number_type = _get_or_add_ordered(
            first_section._sectPr,
            "w:pgNumType",
            tuple(qn(name) for name in (
                "w:headerReference", "w:footerReference", "w:footnotePr", "w:endnotePr",
                "w:type", "w:pgSz", "w:pgMar", "w:paperSrc", "w:pgBorders",
                "w:lnNumType", "w:pgNumType", "w:cols", "w:formProt", "w:vAlign",
                "w:noEndnote", "w:titlePg", "w:textDirection", "w:bidi", "w:rtlGutter",
                "w:docGrid", "w:printerSettings", "w:sectPrChange",
            )),
        )
        page_number_type.set(qn("w:start"), "0")

    for section in doc.sections:
        build_header(section, document_title, document_date, project_title)
        build_footer(section)

    doc.core_properties.title = document_title[:255]  # محدودیت ویژگی داخلی Word؛ سربرگ کامل است.
    doc.core_properties.subject = DOCUMENT_SUBJECT or ""
    doc.core_properties.author = DOCUMENT_AUTHOR or ""
    doc.core_properties.keywords = f"Markdown-to-Word; Profile={ACTIVE_PROFILE_NAME}; Engine=12.2.3"
    if structured_metadata.get("document_type"):
        doc.core_properties.keywords += "; DocumentType=" + structured_metadata["document_type"]
    if structured_metadata.get("language"):
        doc.core_properties.language = structured_metadata["language"]

    if (COVER_ENABLED and TOC_ENABLED and document_title
            and document_title != "بدون عنوان"):
        add_cover_and_toc(doc, document_title, document_metadata)
    elif COVER_ENABLED != TOC_ENABLED:
        warnings.warn(
            "در این نسخه، جلد و فهرست مطالب به‌صورت یک مجموعه تولید می‌شوند؛ "
            "برای فعال‌سازی آن‌ها هر دو گزینه cover.enabled و toc.enabled را True کنید."
        )

    md = MarkdownIt(
        "commonmark",
        {"html": True},
    ).enable([
        "table",
        "strikethrough",
    ])

    # جداکردن بلوک‌های فرمول مستقل از پاراگراف‌های قبل/بعد؛
    # بلوک‌های کد و فرمول‌های Inline دست‌نخورده باقی می‌مانند.
    markdown_text = isolate_display_math_blocks(markdown_text)
    markdown_text = normalize_markdown_ordered_lists(markdown_text)
    md.inline.ruler.before("escape", "protect_inline_latex", _protect_inline_latex)
    markdown_text = _protect_math_table_pipes(md, markdown_text)
    tokens = md.parse(markdown_text)
    sanitize_markdown_tokens(tokens)

    configured_width_cm = (
        max(PAGE_WIDTH_CM, PAGE_HEIGHT_CM)
        if PAGE_ORIENTATION == "landscape"
        else min(PAGE_WIDTH_CM, PAGE_HEIGHT_CM)
    )
    usable_width = (
        configured_width_cm / 2.54
        - (PAGE_MARGIN_LEFT + PAGE_MARGIN_RIGHT) / 2.54
    )

    # وضعیت فهرست‌ها
    list_stack: list[dict[str, Any]] = []
    item_stack: list[dict[str, Any]] = []

    i = 0

    with tempfile.TemporaryDirectory(
        prefix="md2docx_math_"
    ) as temp_dir:

        work_dir = Path(temp_dir)

        next_progress = 0
        while i < len(tokens):
            percent = i * 100 // max(1, len(tokens))
            if percent >= next_progress:
                _progress(f"  رندر Markdown: {percent}% (بر اساس توکن‌ها)")
                next_progress = (percent // 10 + 1) * 10
            tok = tokens[i]

            # جدول Markdown
            if tok.type == "table_open":

                i = render_markdown_table(
                    doc,
                    tokens,
                    i,
                    work_dir,
                    usable_width,
                    document_title,
                    document_date,
                    project_title,
                )

                continue

            # شروع فهرست
            if tok.type in (
                "bullet_list_open",
                "ordered_list_open",
            ):

                ordered = tok.type == "ordered_list_open"

                start = (
                    int(tok.attrGet("start") or 1)
                    if ordered
                    else 1
                )

                list_stack.append({
                    "ordered": ordered,
                    "counter": start,
                    "depth": len(list_stack),
                    "num_id": create_word_numbering(
                        doc, ordered=ordered, depth=len(list_stack)
                    ),
                })

            # پایان فهرست
            elif tok.type in (
                "bullet_list_close",
                "ordered_list_close",
            ):

                if list_stack:
                    list_stack.pop()

            # شروع آیتم فهرست
            elif tok.type == "list_item_open":

                if list_stack:
                    current_list = list_stack[-1]
                    item_stack.append({
                        "marker": "",
                        "num_id": current_list["num_id"],
                        "depth": current_list.get("depth", 0),
                        "pending": True,
                    })
                else:
                    item_stack.append({
                        "marker": "",
                        "num_id": create_word_numbering(doc, ordered=False, depth=0),
                        "depth": 0,
                        "pending": True,
                    })

            elif tok.type == "list_item_close":

                if item_stack:
                    item_stack.pop()

            # Heading
            elif tok.type == "heading_open":

                source_level = int(tok.tag[1])
                level = max(1, source_level - heading_level_offset)

                inline = (
                    tokens[i + 1]
                    if i + 1 < len(tokens)
                    else None
                )

                heading_text = (getattr(inline, "content", "") or "").strip()
                if APPENDIX_SEPARATOR_PAGES and _is_appendix_heading(heading_text):
                    add_appendix_separator_page(doc, heading_text, document_metadata)
                    i += 2
                    if i < len(tokens) and tokens[i].type == "heading_close":
                        i += 1
                    continue

                add_heading(
                    doc,
                    level,
                    inline,
                    work_dir,
                )

                i += 2

                if (
                    i < len(tokens)
                    and tokens[i].type == "heading_close"
                ):

                    i += 1

                continue

            # پاراگراف عادی
            elif tok.type == "paragraph_open":

                inline = (
                    tokens[i + 1]
                    if i + 1 < len(tokens)
                    else None
                )

                content = (
                    inline.content.strip()
                    if inline and inline.type == "inline"
                    else ""
                )

                # فرمول مستقل
                display_match = re.fullmatch(
                    r"\$\$\s*(.*?)\s*\$\$",
                    content,
                    flags=re.S,
                )

                if display_match:

                    add_display_math(
                        doc,
                        display_match.group(1),
                        work_dir,
                    )

                    i += 3
                    continue

                p = doc.add_paragraph()

                if (
                    item_stack
                    and item_stack[-1]["pending"]
                ):

                    item_stack[-1]["pending"] = False

                    # آیتم‌های فهرست، حتی اگر طولانی باشند، راست‌چین می‌مانند؛
                    # تراز دوطرفه فقط برای نثر پیوسته بدنه سند اعمال می‌شود.
                    style_paragraph(
                        p,
                        align=WD_ALIGN_PARAGRAPH.RIGHT,
                        space_before=0,
                        space_after=3,
                        rtl=True,
                    )
                    apply_word_numbering(
                        p,
                        item_stack[-1]["num_id"],
                        item_stack[-1].get("depth", 0),
                    )

                else:

                    body_alignment = (
                        WD_ALIGN_PARAGRAPH.JUSTIFY
                        if _should_justify_body_paragraph(inline, content)
                        else WD_ALIGN_PARAGRAPH.RIGHT
                    )
                    style_paragraph(
                        p,
                        align=body_alignment,
                        space_before=0,
                        space_after=5,
                        rtl=True,
                    )

                if inline and inline.type == "inline":

                    add_inline_tokens(
                        p,
                        inline,
                        work_dir,
                        font_size=BODY_FONT_SIZE,
                    )

                i += 3
                continue

            # بلوک کد
            elif tok.type == "fence":

                add_code_block(
                    doc,
                    tok.content,
                    work_dir,
                    fence_info=getattr(tok, "info", "") or "",
                    semantic_layout=semantic_layout,
                )

            # خط جداکننده
            elif tok.type == "hr":

                add_horizontal_rule(doc)

            elif tok.type == "blockquote_open":

                pass

            i += 1

    output_path.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    # آخرین کنترل یکنواختی چک‌باکس‌ها پس از رندر همه جدول‌ها و بلوک‌ها؛
    # این مرحله مسیرهای خاصی را که از Renderer عمومی عبور نکرده‌اند نیز پوشش می‌دهد.
    checkbox_runs_normalized = _ensure_checkbox_glyph_spacing(doc)

    if PAGE_BORDERS_ENABLED:
        _apply_page_borders_to_all_sections(doc)

    # Safety net: no Unicode isolate controls may remain in visible Word text.
    # All mixed-direction handling is represented with explicit OOXML run properties.
    for root in [doc.element] + [
        story._element
        for section in doc.sections
        for story in (section.header, section.footer, section.first_page_header, section.first_page_footer, section.even_page_header, section.even_page_footer)
    ]:
        for element in root.iter():
            if element.text and any(ch in element.text for ch in _BIDI_ISOLATE_CONTROLS):
                element.text = _strip_bidi_isolate_controls(element.text)
            if element.tail and any(ch in element.tail for ch in _BIDI_ISOLATE_CONTROLS):
                element.tail = _strip_bidi_isolate_controls(element.tail)

    if STRICT_MATH_MODE:
        with tempfile.TemporaryDirectory(prefix="md2docx_math_integrity_") as verify_dir:
            verified_count = _verify_math_integrity(doc.element, strict_math_source, strict_math_spans, Path(verify_dir))
        _progress(f"Math integrity (pre-save): PASS ({verified_count} equations)")

    if STRICT_MATH_MODE:
        expected = tuple(_math_tree_signature(node) for node in doc.element.iter(f"{{{_MATH_NS}}}oMath"))
        with tempfile.TemporaryDirectory(prefix=".dpe-save-", dir=output_path.parent) as stage_dir:
            staged = Path(stage_dir) / output_path.name
            doc.save(staged)
            if TENDER_GRAYSCALE_ENABLED:
                _apply_tender_grayscale_theme(staged)
            _verify_saved_math(staged, expected, "serialized")
            os.replace(staged, output_path)
    else:
        doc.save(output_path)
        if TENDER_GRAYSCALE_ENABLED:
            _apply_tender_grayscale_theme(output_path)

    if DIAGRAM_CONVERSION_REPORT:
        report_path = output_path.with_suffix(".diagram-report.json")
        try:
            report_path.write_text(json.dumps({"engine":"12.2.3", "source":str(input_path),
                "output":str(output_path), "scope":"DSL emission audit, not visual or COM validation",
                "diagrams":DIAGRAM_CONVERSION_REPORT}, ensure_ascii=False, indent=2), encoding="utf-8")
        except OSError as exc:
            warnings.warn(f"ذخیره گزارش نمودار ناموفق بود: {exc}")

    return output_path





def _utf16_units(value: str) -> int:
    """تعداد واحدهای UTF-16؛ مبنای موقعیت Range در Word COM."""
    return len(value.encode("utf-16-le")) // 2


def _nearest_bidi_direction(value: str, index: int, step: int) -> str | None:
    i = index + step
    while 0 <= i < len(value):
        direction = _strong_direction(value[i])
        if direction:
            return direction
        i += step
    return None


def _word_select_and_replace(app, word_range, find_text: str, replace_text: str) -> None:
    """Find/Replace واقعی در محدوده انتخاب‌شده Word؛ محدود به همان Story/Paragraph."""
    word_range.Select()
    finder = app.Selection.Find
    finder.ClearFormatting()
    finder.Replacement.ClearFormatting()
    finder.Text = find_text
    finder.Replacement.Text = replace_text
    finder.Forward = True
    finder.Wrap = 0  # wdFindStop: از محدوده انتخاب‌شده خارج نشود
    finder.Format = False
    finder.MatchCase = False
    finder.MatchWholeWord = False
    finder.MatchWildcards = False
    finder.MatchSoundsLike = False
    finder.MatchAllWordForms = False
    finder.Execute(Replace=2)  # wdReplaceAll


def _word_force_retype(app, word_range, source_char: str, marker: str) -> None:
    """نویسه را موقتاً به Private Use تبدیل و سپس دقیقاً به همان نویسه برمی‌گرداند."""
    _word_select_and_replace(app, word_range, source_char, marker)
    _word_select_and_replace(app, word_range, marker, source_char)


def _word_add_bidi_boundary_spaces(paragraph_range, paragraph_text: str) -> int:
    """در مرز واقعی فارسی/لاتین و دو سوی پرانتزهای دوجهته، فاصله درج می‌کند."""
    visible = paragraph_text.rstrip("\r\x07")
    positions: set[int] = set()

    def wordish(ch: str) -> bool:
        return bool(ch) and unicodedata.category(ch)[0] in {"L", "N"}

    for i in range(len(visible) - 1):
        a, b = visible[i], visible[i + 1]
        if a.isspace() or b.isspace():
            continue

        # مرز مستقیم نویسه‌های فارسی و لاتین/عدد
        da, db = _strong_direction(a), _strong_direction(b)
        if wordish(a) and wordish(b) and da and db and da != db:
            positions.add(i + 1)
            continue

        # گروه پرانتزی: جهت محتوا با واژه بیرون پرانتز مقایسه می‌شود.
        if a == ")":
            left_dir = _nearest_bidi_direction(visible, i, -1)
            right_dir = _nearest_bidi_direction(visible, i + 1, 1)
            if left_dir and right_dir and left_dir != right_dir and wordish(b):
                positions.add(i + 1)

        if b == "(":
            left_dir = _nearest_bidi_direction(visible, i, -1)
            right_dir = _nearest_bidi_direction(visible, i + 1, 1)
            if left_dir and right_dir and left_dir != right_dir and wordish(a):
                positions.add(i + 1)

    # درج از انتهای پاراگراف به ابتدا، تا موقعیت‌های قبلی جابه‌جا نشوند.
    base = paragraph_range.Start
    for char_position in sorted(positions, reverse=True):
        offset = _utf16_units(visible[:char_position])
        insertion = paragraph_range.Duplicate
        insertion.SetRange(base + offset, base + offset)
        insertion.Text = " "
        # Word فضای درج‌شده را معمولاً از نویسه سمت چپ ارث می‌برد؛ اگر آن
        # نویسه لاتین باشد، فاصله در Run انگلیسی می‌ماند. زبان و فونت Complex
        # Script خود فاصله را صریحاً فارسی می‌کنیم.
        try:
            insertion.SetRange(base + offset, base + offset + 1)
            insertion.LanguageID = 1065  # wdPersian
            insertion.Font.NameBi = FONT_NAME
        except Exception:
            pass

    return len(positions)



def _word_refresh_non_english_spaces(paragraph_range, paragraph_text: str, marker: str) -> int:
    """فقط فاصله‌های بیرون از عبارت‌های کاملاً LTR را در Word بازپردازش می‌کند.

    فاصله میان دو نویسه با جهت LTR (مانند Mean Time Between Failures)
    اصلاً لمس نمی‌شود. فاصله‌های فارسی و مرز فارسی/لاتین به‌صورت موقت
    به PUA و بلافاصله به U+0020 اصلی برگردانده می‌شوند.
    """
    visible = paragraph_text.rstrip("\r\x07")
    positions = []

    for i, ch in enumerate(visible):
        if ch != " ":
            continue
        left_dir = _nearest_bidi_direction(visible, i, -1)
        right_dir = _nearest_bidi_direction(visible, i, 1)

        # فاصله‌های داخل عبارت لاتین/کدهای LTR دست‌نخورده باقی می‌مانند.
        if left_dir == "ltr" and right_dir == "ltr":
            continue
        # فاصله مرزی LTR/RTL باید مالکیت Run فارسی خود را حفظ کند؛ Replace/Restore
        # در Word ممکن است قالب Run را از سمت چپ (لاتین) به ارث ببرد.
        if left_dir and right_dir and left_dir != right_dir:
            continue
        positions.append(i)

    base = paragraph_range.Start
    # از انتها به ابتدا؛ جایگاه بقیه نویسه‌ها ثابت می‌ماند.
    for char_position in reversed(positions):
        offset = _utf16_units(visible[:char_position])
        space_range = paragraph_range.Duplicate
        space_range.SetRange(base + offset, base + offset + 1)
        space_range.Text = marker
        space_range.Text = " "

    return len(positions)


def _persian_sentence_final_period_positions(paragraph_text: str) -> list[int]:
    """نقطه ASCII انتهای جمله فارسی را پیدا می‌کند، نه نقطه اعشار یا داخل شناسه‌ها."""
    visible = paragraph_text.rstrip("\r\x07")
    if not any(_strong_direction(ch) == "rtl" for ch in visible):
        return []

    closing = set(')]}»”’"\'')
    positions: list[int] = []

    for i, ch in enumerate(visible):
        if ch != ".":
            continue

        # نقطه اعشار بین دو رقم، حتی اگر متن پیرامون فارسی باشد، هرگز تغییر نمی‌کند.
        if i > 0 and i + 1 < len(visible):
            if visible[i - 1].isdigit() and visible[i + 1].isdigit():
                continue

        # از نقطه به بعد فقط فاصله و نشانه‌های بسته‌کننده مجاز است؛
        # بنابراین نقطه‌های داخل کد، نسخه و نام فایل انتخاب نمی‌شوند.
        tail = visible[i + 1:].strip()
        while tail and tail[0] in closing:
            tail = tail[1:].lstrip()
        if tail:
            continue

        # نقطه‌های متوالی/سه‌نقطه را به‌عنوان پایان جمله معمولی دست‌کاری نکن.
        if i > 0 and visible[i - 1] == ".":
            continue

        positions.append(i)

    return positions


def _word_set_persian_sentence_final_periods(
    paragraph_range, paragraph_text: str, persian_language_id: int = 1065
) -> int:
    """نقطه ASCII پایان جمله فارسی را حفظ می‌کند، اما آن را در Word به زبان فارسی نسبت می‌دهد.

    خود نویسه همچنان U+002E است؛ فقط LanguageID نویسه در Word فارسی می‌شود
    تا رفتار دوجهته آن مشابه تایپ نقطه با صفحه‌کلید فارسی باشد.
    """
    visible = paragraph_text.rstrip("\r\x07")
    positions = _persian_sentence_final_period_positions(paragraph_text)
    base = paragraph_range.Start

    for char_position in reversed(positions):
        offset = _utf16_units(visible[:char_position])
        period_range = paragraph_range.Duplicate
        period_range.SetRange(base + offset, base + offset + 1)

        # همان نقطه ASCII را دوباره وارد می‌کنیم و زبان نویسه را فارسی می‌کنیم.
        period_range.Text = "."
        period_range.LanguageID = persian_language_id
        try:
            period_range.Font.NameBi = FONT_NAME
        except Exception:
            pass

    return len(positions)

def _word_convert_persian_commas(paragraph_range, paragraph_text: str) -> int:
    """کاماهای ASCII را فقط در بافت فارسی به ویرگول فارسی تبدیل می‌کند."""
    visible = paragraph_text.rstrip("\r\x07")
    positions = []

    for i, ch in enumerate(visible):
        if ch != ",":
            continue
        left_dir = _nearest_bidi_direction(visible, i, -1)
        right_dir = _nearest_bidi_direction(visible, i, 1)

        # comma داخل جمله/عبارت لاتین (LTR در هر دو طرف) دست‌نخورده می‌ماند.
        if left_dir == "ltr" and right_dir == "ltr":
            continue
        if left_dir == "rtl" or right_dir == "rtl":
            positions.append(i)

    base = paragraph_range.Start
    for char_position in reversed(positions):
        offset = _utf16_units(visible[:char_position])
        comma_range = paragraph_range.Duplicate
        comma_range.SetRange(base + offset, base + offset + 1)
        comma_range.Text = "،"

    return len(positions)



def _set_run_as_persian_rtl(run_element) -> None:
    """جهت خود Run را RTL می‌کند؛ نویسه نقطه همچنان ASCII باقی می‌ماند."""
    ns_w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    q = lambda name: f"{{{ns_w}}}{name}"

    rpr = run_element.find(q("rPr"))
    if rpr is None:
        rpr = etree.Element(q("rPr"))
        run_element.insert(0, rpr)

    rtl = rpr.find(q("rtl"))
    if rtl is None:
        rtl = etree.SubElement(rpr, q("rtl"))
    rtl.set(q("val"), "1")

    fonts = rpr.find(q("rFonts"))
    if fonts is None:
        fonts = etree.SubElement(rpr, q("rFonts"))
    fonts.set(q("ascii"), LATIN_FONT_NAME)
    fonts.set(q("hAnsi"), LATIN_FONT_NAME)
    fonts.set(q("eastAsia"), FONT_NAME)
    fonts.set(q("cs"), FONT_NAME)

    lang = rpr.find(q("lang"))
    if lang is None:
        lang = etree.SubElement(rpr, q("lang"))
    lang.set(q("val"), "fa-IR")
    lang.set(q("bidi"), "fa-IR")


def _split_run_for_final_period(run_element, text_element, local_pos: int):
    """یک نقطه را از Run انگلیسی جدا می‌کند و Run مستقلی برای آن می‌سازد."""
    ns_w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    q = lambda name: f"{{{ns_w}}}{name}"

    # برای حفظ قالب‌بندی دقیق، این مسیر امن برای Runهای دارای یک w:t اجرا می‌شود.
    text_nodes = run_element.findall(q("t"))
    non_property_children = [
        child for child in run_element
        if child.tag != q("rPr")
    ]
    if len(text_nodes) != 1 or len(non_property_children) != 1 or text_nodes[0] is not text_element:
        # اگر Run پیچیده باشد، فقط وقتی نقطه آخرین نویسه آن است همان Run RTL می‌شود؛
        # اما هرگز متن انگلیسی قبل از نقطه به Run RTL منتقل نمی‌شود.
        if local_pos == len(text_element.text or "") - 1:
            before = (text_element.text or "")[:local_pos]
            if before:
                text_element.text = before
                parent = run_element.getparent()
                insert_at = parent.index(run_element) + 1
                dot_run = etree.Element(q("r"))
                if run_element.find(q("rPr")) is not None:
                    dot_run.append(pycopy.deepcopy(run_element.find(q("rPr"))))
                dot_text = etree.SubElement(dot_run, q("t"))
                dot_text.text = "."
                _set_run_as_persian_rtl(dot_run)
                parent.insert(insert_at, dot_run)
                return True
        return False

    original_text = text_element.text or ""
    before_text = original_text[:local_pos]
    after_text = original_text[local_pos + 1:]
    parent = run_element.getparent()
    run_index = parent.index(run_element)
    template_rpr = run_element.find(q("rPr"))

    pieces = []
    if before_text:
        before_run = etree.Element(q("r"))
        if template_rpr is not None:
            before_run.append(pycopy.deepcopy(template_rpr))
        before_t = etree.SubElement(before_run, q("t"))
        before_t.text = before_text
        if before_text.startswith(" ") or before_text.endswith(" "):
            before_t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        pieces.append(before_run)

    dot_run = etree.Element(q("r"))
    if template_rpr is not None:
        dot_run.append(pycopy.deepcopy(template_rpr))
    dot_t = etree.SubElement(dot_run, q("t"))
    dot_t.text = "."
    _set_run_as_persian_rtl(dot_run)
    pieces.append(dot_run)

    if after_text:
        after_run = etree.Element(q("r"))
        if template_rpr is not None:
            after_run.append(pycopy.deepcopy(template_rpr))
        after_t = etree.SubElement(after_run, q("t"))
        after_t.text = after_text
        if after_text.startswith(" ") or after_text.endswith(" "):
            after_t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        pieces.append(after_run)

    parent.remove(run_element)
    for offset, piece in enumerate(pieces):
        parent.insert(run_index + offset, piece)
    return True


def _patch_docx_persian_sentence_periods(path: Path) -> int:
    """پس از ذخیره Word، نقطه پایانی جمله فارسی را به Run مستقل RTL تبدیل می‌کند.

    این کار از نظر رفتار بصری معادل تایپ همان نقطه با صفحه‌کلید فارسی است:
    کاراکتر '.' عوض نمی‌شود؛ فقط ویژگی w:rtl روی Run نقطه اعمال می‌شود.
    نقطه اعشار مانند 3.14 چون در انتهای جمله نیست، انتخاب نمی‌شود.
    """
    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    q = lambda name: f"{{{w_ns}}}{name}"
    trailing_ignorable = {
        "\u200e", "\u200f", "\u202a", "\u202b", "\u202c",
        "\u202d", "\u202e", "\u2066", "\u2067", "\u2068", "\u2069",
        "\ufeff", "\u00ad",
    }
    closers = set(")]}»”’")

    fd, temp_name = tempfile.mkstemp(
        prefix=f"{path.stem}_rtlperiod_",
        suffix=".docx",
        dir=str(path.parent),
    )
    os.close(fd)
    temp_path = Path(temp_name)
    patched_count = 0

    try:
        with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(temp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                name = item.filename

                is_story_xml = (
                    name == "word/document.xml"
                    or re.fullmatch(r"word/(?:header|footer)\d+\.xml", name)
                    or name in {
                        "word/footnotes.xml", "word/endnotes.xml", "word/comments.xml"
                    }
                )

                if is_story_xml and data:
                    try:
                        root = etree.fromstring(data)
                    except Exception:
                        zout.writestr(item, data)
                        continue

                    for paragraph in root.iter(q("p")):
                        text_nodes = list(paragraph.iter(q("t")))
                        if not text_nodes:
                            continue

                        full_text = "".join(node.text or "" for node in text_nodes)
                        if not re.search(r"[\u0600-\u06FF]", full_text):
                            continue

                        # انتهای منطقی پاراگراف را از کنترل‌های نامرئی و فاصله پاک می‌کنیم.
                        end = len(full_text)
                        while end > 0 and (
                            full_text[end - 1].isspace()
                            or full_text[end - 1] in trailing_ignorable
                            or full_text[end - 1] in closers
                        ):
                            end -= 1

                        if end == 0 or full_text[end - 1] != ".":
                            continue

                        period_index = end - 1

                        # نقطه در متن نهایی پاراگراف است؛ نقطه اعشاری بین دو رقم
                        # در این موقعیت قرار نمی‌گیرد، اما برای اطمینان بررسی می‌شود.
                        if (
                            period_index > 0
                            and period_index + 1 < len(full_text)
                            and full_text[period_index - 1].isdigit()
                            and full_text[period_index + 1].isdigit()
                        ):
                            continue

                        cumulative = 0
                        target_node = None
                        local_pos = -1
                        for node in text_nodes:
                            node_text = node.text or ""
                            node_end = cumulative + len(node_text)
                            if cumulative <= period_index < node_end:
                                target_node = node
                                local_pos = period_index - cumulative
                                break
                            cumulative = node_end

                        if target_node is None or target_node.text[local_pos] != ".":
                            continue

                        run = target_node.getparent()
                        if run is None or run.tag != q("r"):
                            continue

                        if _split_run_for_final_period(run, target_node, local_pos):
                            patched_count += 1

                    data = etree.tostring(
                        root,
                        xml_declaration=True,
                        encoding="UTF-8",
                        standalone=True,
                    )

                zout.writestr(item, data)

        # جایگزینی اتمی بسته DOCX؛ در صورت خطا فایل اصلی دست‌نخورده می‌ماند.
        os.replace(temp_path, path)
        return patched_count

    except Exception:
        temp_path.unlink(missing_ok=True)
        raise


def _compact_word_field_code(value: str) -> str:
    """حذف فاصله‌ها و کنترل‌های BiDi برای مقایسه کد فیلد Word."""
    return re.sub(r"[\s\u200e\u200f\u202a-\u202e\u2066-\u2069]+", "", str(value or "")).upper()


def _word_field_identity(field) -> str | None:
    """تشخیص PAGE/NUMPAGES از نوع واقعی یا متن کد فیلد Word."""
    try:
        field_type = int(field.Type)
    except Exception:
        field_type = -1

    # مقادیر رسمی WdFieldType در Microsoft Word.
    if field_type == 33:  # wdFieldPage
        return "PAGE"
    if field_type == 26:  # wdFieldNumPages
        return "NUMPAGES"

    try:
        code = _compact_word_field_code(field.Code.Text)
    except Exception:
        code = ""

    # NUMPAGES باید پیش از PAGE بررسی شود تا با PAGE اشتباه نشود.
    if code.startswith("NUMPAGES"):
        return "NUMPAGES"
    if code.startswith("PAGE"):
        return "PAGE"
    return None


def _iter_existing_header_footer_stories(document):
    """پیمایش Header/Footerهای موجود در همه Sectionها، بدون دوباره‌کاری لینک‌ها."""
    seen: set[tuple[int, str, int, int, int]] = set()
    for section_index in range(1, int(document.Sections.Count) + 1):
        section = document.Sections.Item(section_index)
        for collection_name in ("Headers", "Footers"):
            collection = getattr(section, collection_name)
            for header_footer_index in (1, 2, 3):  # primary, first-page, even-page
                try:
                    header_footer = collection.Item(header_footer_index)
                    if not header_footer.Exists:
                        continue
                    if section_index > 1:
                        try:
                            if bool(header_footer.LinkToPrevious):
                                continue
                        except Exception:
                            pass
                    # این سه مؤلفه در هر Section یکتا هستند؛ برای تشخیص هویت
                    # نیازی به خواندن Start/End از COM Range (که در بعضی نسخه‌ها
                    # برای Storyهای سربرگ/پابرگ خطاپذیر است) نداریم.
                    key = (section_index, collection_name, header_footer_index)
                    if key in seen:
                        continue
                    seen.add(key)
                    yield section_index, collection_name, header_footer_index, header_footer
                except Exception:
                    # Header/Footerهای اختیاری ممکن است در بعضی Sectionها وجود نداشته باشند.
                    continue


def _rebuild_page_fields_with_word(document, *, rebuild: bool = True) -> tuple[int, int]:
    """اصلاح/اعتبارسنجی کد PAGE و NUMPAGES مستقیماً روی Field.Code در Word.

    به‌جای حذف و درج مجدد فیلد (که به Field.Range.Start وابسته و در برخی
    Storyهای COM ناپایدار است)، متن دستور فیلد موجود درجا بازنویسی می‌شود.
    این دقیقاً معادل اصلاح Field name از پنجره Edit Field در Word است.
    """
    repaired = 0
    validated = 0
    type_codes = {"PAGE": 33, "NUMPAGES": 26}

    for section_index, collection_name, header_footer_index, header_footer in _iter_existing_header_footer_stories(document):
        story_range = header_footer.Range
        story_text = str(story_range.Text or "")
        page_label_context = ("صفحه" in story_text and "از" in story_text)
        fields = story_range.Fields
        field_count = int(fields.Count)

        if field_count == 0:
            if page_label_context:
                raise RuntimeError(
                    f"Section {section_index} {collection_name}[{header_footer_index}]: "
                    "عبارت شماره صفحه وجود دارد اما Word هیچ فیلدی در آن ناحیه تشخیص نداده است."
                )
            continue

        assignments: list[tuple[int, str]] = []
        if page_label_context:
            # در سربرگ استاندارد این مبدل، ترتیب منطقی فیلدها همان PAGE سپس NUMPAGES است.
            if field_count == 2:
                assignments = [(1, "PAGE"), (2, "NUMPAGES")]
            else:
                # در صورت وجود فیلدهای اضافی، فقط فیلدهایی که نوعشان قابل تشخیص
                # است انتخاب می‌شوند؛ از حدس‌زدن موقعیت/ترتیب سایر فیلدها پرهیز می‌کنیم.
                for field_index in range(1, field_count + 1):
                    identity = _word_field_identity(fields.Item(field_index))
                    if identity in type_codes:
                        assignments.append((field_index, identity))
                identities = {identity for _, identity in assignments}
                if identities != {"PAGE", "NUMPAGES"}:
                    raise RuntimeError(
                        f"Section {section_index} {collection_name}[{header_footer_index}]: "
                        f"فیلدهای صفحه ناقص/مبهم‌اند؛ تشخیص فعلی: {sorted(identities)}"
                    )
        else:
            # سایر Header/Footerها فقط در صورتی دست‌کاری می‌شوند که خود Word
            # فیلد را به‌عنوان PAGE یا NUMPAGES بشناسد.
            for field_index in range(1, field_count + 1):
                identity = _word_field_identity(fields.Item(field_index))
                if identity in type_codes:
                    assignments.append((field_index, identity))

        for field_index, identity in assignments:
            field = fields.Item(field_index)
            expected_type = type_codes[identity]

            if rebuild:
                # Field.Code یک Word Range مستقل و قابل‌ویرایش است. نوشتن
                # دستور ساده، حروف جابه‌جا/گم‌شده ناشی از BiDi (مثل "PA E")
                # را بدون خواندن Field.Range.Start اصلاح می‌کند.
                try:
                    field.Code.Text = f" {identity} "
                except Exception as exc:
                    raise RuntimeError(
                        f"Word نتوانست کد فیلد {identity} را در "
                        f"Section {section_index} {collection_name}[{header_footer_index}] اصلاح کند."
                    ) from exc
                try:
                    field.Update()
                except Exception as exc:
                    raise RuntimeError(
                        f"Word نتوانست فیلد {identity} را در Section {section_index} به‌روزرسانی کند."
                    ) from exc
                repaired += 1

            # پس از تغییر Code، مجموعه را دوباره می‌خوانیم؛ Reference قبلی ممکن
            # است پس از تغییر instruction توسط Word refresh شده باشد.
            try:
                refreshed_field = header_footer.Range.Fields.Item(field_index)
                actual_type = int(refreshed_field.Type)
                actual_identity = _word_field_identity(refreshed_field)
                actual_code = str(refreshed_field.Code.Text or "")
            except Exception as exc:
                raise RuntimeError(
                    f"Word نتوانست فیلد {identity} را پس از اصلاح در "
                    f"Section {section_index} {collection_name}[{header_footer_index}] اعتبارسنجی کند."
                ) from exc

            if actual_type != expected_type or actual_identity != identity:
                raise RuntimeError(
                    f"Word فیلد {identity} را صحیح تفسیر نکرد؛ "
                    f"Type={actual_type}, Code={actual_code!r}, Identity={actual_identity!r}"
                )
            validated += 1

        if page_label_context and {identity for _, identity in assignments} != {"PAGE", "NUMPAGES"}:
            raise RuntimeError(
                f"اعتبارسنجی PAGE/NUMPAGES در Section {section_index} "
                f"{collection_name}[{header_footer_index}] کامل نیست."
            )

    return repaired, validated


def _update_all_word_fields(document) -> tuple[int, int]:
    """به‌روزرسانی فیلدهای تمام Storyها؛ شامل سربرگ/پابرگ همه Sectionها."""
    updated = 0
    failures = 0

    for story_type in range(1, 18):
        try:
            current = document.StoryRanges.Item(story_type)
        except Exception:
            continue

        while current is not None:
            try:
                fields = current.Fields
                for field_index in range(1, fields.Count + 1):
                    try:
                        fields.Item(field_index).Update()
                        updated += 1
                    except Exception:
                        failures += 1
            except Exception:
                failures += 1

            try:
                current = current.NextStoryRange
            except Exception:
                current = None

    # پشتیبان صریح: بعضی نسخه‌های Word، StoryRange سربرگ‌های لینک‌شده را
    # از مسیر StoryRanges به‌طور کامل expose نمی‌کنند؛ از HeaderFooter.Range هم می‌خوانیم.
    try:
        for section_index in range(1, document.Sections.Count + 1):
            section = document.Sections.Item(section_index)
            for collection_name in ("Headers", "Footers"):
                collection = getattr(section, collection_name)
                for header_footer_index in (1, 2, 3):  # primary, first-page, even-page
                    try:
                        header_footer = collection.Item(header_footer_index)
                        if not header_footer.Exists:
                            continue
                        fields = header_footer.Range.Fields
                        for field_index in range(1, fields.Count + 1):
                            try:
                                fields.Item(field_index).Update()
                                updated += 1
                            except Exception:
                                failures += 1
                    except Exception:
                        # نبودن Header/Footer اختیاری در بعضی Sectionها خطا محسوب نمی‌شود.
                        continue
    except Exception:
        failures += 1

    return updated, failures


def _update_word_tables_of_contents(document) -> int:
    """به‌روزرسانی محتوای TOC و سپس شماره صفحات آن در Microsoft Word."""
    updated = 0
    try:
        toc_count = int(document.TablesOfContents.Count)
    except Exception:
        toc_count = 0
    for index in range(1, toc_count + 1):
        try:
            toc = document.TablesOfContents.Item(index)
            toc.Update()
            toc.UpdatePageNumbers()
            updated += 1
        except Exception:
            continue
    return updated


def _force_word_toc_rtl_alignment(document) -> int:
    """RTL واقعی برای TOC: ParagraphFormat، Style و Runها را بعد از هر Update تنظیم می‌کند.

    TOC در این مبدل به‌صورت field code درج می‌شود؛ در بعضی Wordها مجموعه
    Document.TablesOfContents آن را برنمی‌گرداند. بنابراین علاوه بر آن، پاراگراف‌های
    دارای استایل TOC 1..3 و فیلدهای wdFieldTOC نیز اسکن می‌شوند.
    """
    changed = 0

    def _paragraph_toc_level(paragraph) -> int:
        """استخراج سطح TOC از استایل واقعی پاراگراف Word."""
        candidates = []
        for attr in ("Style",):
            try:
                style_obj = getattr(paragraph, attr)
                candidates.append(str(getattr(style_obj, "NameLocal", style_obj) or ""))
            except Exception:
                pass
        try:
            candidates.append(str(paragraph.Range.Style or ""))
        except Exception:
            pass
        for candidate in candidates:
            match = re.search(r"(?:TOC|فهرست)\s*([1-3])", candidate, re.IGNORECASE)
            if match:
                return int(match.group(1))
        return 1

    def apply_to_paragraph(paragraph) -> None:
        nonlocal changed
        try:
            fmt = paragraph.Range.ParagraphFormat
            fmt.Alignment = 2  # wdAlignParagraphRight
            fmt.ReadingOrder = 0  # wdReadingOrderRtl (Microsoft Word: 0; 2 is contextual)
            # تورفتگی سطح‌های پایین‌تر باید حفظ شود؛ صفرکردن RightIndent
            # در نسخه قبلی تمام سطوح را از نظر بصری هم‌سطح می‌کرد.
            level = _paragraph_toc_level(paragraph)
            # COM فقط تراز و جهت را کنترل می‌کند. اعمال RightIndent در RTL
            # به w:right می‌رسد و Word در برخی نسخه‌ها آن را به‌عنوان تورفتگی
            # سمت شروع پاراگراف تفسیر نمی‌کند. تورفتگی w:start پس از ذخیره DOCX
            # مستقیماً در بسته OOXML تثبیت می‌شود.
            fmt.LeftIndent = 0
            fmt.RightIndent = 0
            font = paragraph.Range.Font
            try:
                font.NameBi = FONT_NAME
                font.NameAscii = LATIN_FONT_NAME
                font.NameFarEast = FONT_NAME
            except Exception:
                pass
            changed += 1
        except Exception:
            pass

    # نخست خود TOCهای شناسایی‌شده از طریق Word object model.
    try:
        toc_count = int(document.TablesOfContents.Count)
    except Exception:
        toc_count = 0
    for index in range(1, toc_count + 1):
        try:
            paragraphs = document.TablesOfContents.Item(index).Range.Paragraphs
            for paragraph_index in range(1, int(paragraphs.Count) + 1):
                apply_to_paragraph(paragraphs.Item(paragraph_index))
        except Exception:
            continue

    # سپس styleها، تا Update بعدی فهرست نیز راست‌به‌چپ باقی بماند.
    for level in range(1, 4):
        try:
            style = document.Styles(f"TOC {level}")
            style.ParagraphFormat.Alignment = 2
            style.ParagraphFormat.ReadingOrder = 0  # wdReadingOrderRtl
            style.ParagraphFormat.LeftIndent = 0
            style.ParagraphFormat.RightIndent = 0
            style.ParagraphFormat.FirstLineIndent = 0
            try:
                style.Font.NameBi = FONT_NAME
                style.Font.NameAscii = LATIN_FONT_NAME
                style.Font.NameFarEast = FONT_NAME
            except Exception:
                pass
        except Exception:
            pass

    # اسکن همه پاراگراف‌ها، حتی وقتی TablesOfContents.Count برابر صفر است.
    try:
        paragraphs = document.Paragraphs
        for paragraph_index in range(1, int(paragraphs.Count) + 1):
            paragraph = paragraphs.Item(paragraph_index)
            try:
                style_obj = paragraph.Style
                style_name = str(getattr(style_obj, "NameLocal", style_obj) or "")
            except Exception:
                style_name = ""
            compact_name = style_name.replace(" ", "").casefold()
            if compact_name.startswith("toc") or compact_name.startswith("فهرست"):
                apply_to_paragraph(paragraph)
    except Exception:
        pass

    # فیلد TOC دستی هم از روی Type=13 در Word قابل شناسایی است.
    try:
        fields = document.Fields
        for field_index in range(1, int(fields.Count) + 1):
            field = fields.Item(field_index)
            try:
                if int(field.Type) == 13:  # wdFieldTOC
                    result_paragraphs = field.Result.Paragraphs
                    for paragraph_index in range(1, int(result_paragraphs.Count) + 1):
                        apply_to_paragraph(result_paragraphs.Item(paragraph_index))
            except Exception:
                continue
    except Exception:
        pass

    return changed


def _force_word_footer_typography(document, font_size: float = 8.5) -> int:
    """یکسان‌سازی قطعی اندازه و فونت متن و فیلدهای PAGE/NUMPAGES در فوتر.

    Word هنگام Update فیلدهای PAGE/NUMPAGES ممکن است قالب Run نتیجه را به
    اندازه پیش‌فرض برگرداند. این تابع بعد از آخرین Update همه فیلدها اجرا می‌شود
    و هم متن عادی Footer.Range و هم Field.Result را صریحاً قالب‌بندی می‌کند.
    """
    changed = 0
    seen = set()
    try:
        section_count = int(document.Sections.Count)
    except Exception:
        return changed

    for section_index in range(1, section_count + 1):
        try:
            section = document.Sections.Item(section_index)
            footers = section.Footers
        except Exception:
            continue

        for footer_index in (1, 2, 3):  # primary, first-page, even-page
            try:
                footer = footers.Item(footer_index)
                if not footer.Exists:
                    continue
                # فوترهای لینک‌شده را فقط از Section اصلی قالب‌بندی می‌کنیم.
                if section_index > 1 and bool(footer.LinkToPrevious):
                    continue
                key = (section_index, footer_index)
                if key in seen:
                    continue
                seen.add(key)
                story = footer.Range

                try:
                    story.Font.Size = font_size
                    story.Font.NameBi = FONT_NAME
                    story.Font.NameAscii = LATIN_FONT_NAME
                    story.Font.NameFarEast = FONT_NAME
                    story.Font.Bold = False
                except Exception:
                    pass

                try:
                    paragraphs = story.Paragraphs
                    for paragraph_index in range(1, int(paragraphs.Count) + 1):
                        paragraph = paragraphs.Item(paragraph_index)
                        try:
                            fmt = paragraph.Range.ParagraphFormat
                            fmt.SpaceBefore = 0
                            fmt.SpaceAfter = 1.5
                            fmt.LineSpacingRule = 0  # wdLineSpaceSingle
                            fmt.LineSpacing = 10.5
                            fmt.KeepTogether = True
                            font = paragraph.Range.Font
                            font.Size = font_size
                            font.NameBi = FONT_NAME
                            font.NameAscii = LATIN_FONT_NAME
                            font.NameFarEast = FONT_NAME
                            font.Bold = False
                            changed += 1
                        except Exception:
                            continue
                except Exception:
                    pass

                # اولویت با نتیجه فیلد است؛ Word گاهی اندازه Run داخل fldSimple
                # را هنگام Update بازنویسی می‌کند.
                try:
                    fields = story.Fields
                    for field_index in range(1, int(fields.Count) + 1):
                        field = fields.Item(field_index)
                        try:
                            result = field.Result
                            result.Font.Size = font_size
                            result.Font.Name = LATIN_FONT_NAME
                            result.Font.NameAscii = LATIN_FONT_NAME
                            result.Font.NameBi = FONT_NAME
                            result.Font.NameFarEast = FONT_NAME
                            result.Font.Bold = False
                            changed += 1
                        except Exception:
                            continue
                except Exception:
                    pass
            except Exception:
                continue
    return changed


def _fix_diagrams_over_40pct_on_next_page(document, threshold: float = 0.40) -> int:
    """اگر حداقل ۴۰٪ ارتفاع نمودار از صفحه شروع به صفحات بعد منتقل شده باشد،
    شکست صفحه را پیش از لنگر نمودار قرار می‌دهد تا خود نمودار و preamble آن یکجا منتقل شوند.

    برای نمودارهای بیش از دو صفحه نیز سهم صفحه‌های بعد از روی ارتفاع قابل استفاده
    صفحه‌ها برآورد می‌شود؛ در نسخه قبل این موارد به‌طور کامل نادیده گرفته می‌شدند.
    """
    candidates = []
    try:
        bookmarks = document.Bookmarks
        for index in range(1, int(bookmarks.Count) + 1):
            bookmark = bookmarks.Item(index)
            name = str(bookmark.Name or "")
            if name.startswith("diag_"):
                candidates.append((int(bookmark.Range.Start), name))
    except Exception:
        return 0

    moved = 0
    for _, name in sorted(candidates, reverse=True):
        try:
            bookmark = document.Bookmarks.Item(name)
            rng = bookmark.Range
            start_pos = int(rng.Start)
            end_pos = int(rng.End)
            if end_pos <= start_pos:
                continue

            start_probe = document.Range(start_pos, min(start_pos + 1, end_pos))
            end_probe = document.Range(max(start_pos, end_pos - 1), end_pos)
            first_page = int(start_probe.Information(3))
            last_page = int(end_probe.Information(3))
            page_span = last_page - first_page + 1
            if page_span < 2:
                continue

            start_y = float(start_probe.Information(6))
            end_y = float(end_probe.Information(6))
            if start_y < 0 or end_y < 0:
                continue

            page_setup = start_probe.Sections.Item(1).PageSetup
            page_height = float(page_setup.PageHeight)
            top_margin = float(page_setup.TopMargin)
            bottom_margin = float(page_setup.BottomMargin)
            usable_height = page_height - top_margin - bottom_margin
            if usable_height <= 0:
                continue

            used_before_start = max(0.0, start_y - top_margin)
            used_on_last_page = max(0.0, min(usable_height, end_y - top_margin))
            first_page_remaining = max(0.0, usable_height - used_before_start)
            intermediate_pages = max(0, page_span - 2)
            following_pages_used = intermediate_pages * usable_height + used_on_last_page
            total_height = first_page_remaining + following_pages_used
            if total_height <= 0:
                continue

            following_share = following_pages_used / total_height
            if following_share + 1e-6 < threshold:
                continue

            anchor_paragraph = rng.Paragraphs.Item(1)
            if bool(anchor_paragraph.Range.ParagraphFormat.PageBreakBefore):
                continue
            anchor_paragraph.Range.ParagraphFormat.PageBreakBefore = True
            moved += 1
            try:
                document.Repaginate()
            except Exception:
                pass
        except Exception:
            continue
    return moved

def _fix_table_preambles_with_word(document) -> int:
    """پس از صفحه‌بندی واقعی Word، عنوان‌ها/کپشن/توضیح کوتاه را با جدول نگه می‌دارد.

    این کنترل عمداً پس از Repaginate اجرا می‌شود؛ چون Word گاهی کل جدول را به
    صفحه بعد منتقل می‌کند، درحالی‌که زنجیره Headingها و متن کوتاه معرفی جدول در
    صفحه قبل باقی می‌ماند. تا دو پاراگراف کوتاه میان عنوان و جدول نیز در زنجیره
    منظور می‌شوند.
    """
    moved = 0
    try:
        tables = document.Tables
        table_count = int(tables.Count)
        paragraphs = document.Paragraphs
        paragraph_count = int(paragraphs.Count)
    except Exception:
        return moved

    caption_re = re.compile(
        r"^\s*(?:جدول|table|شکل|نمودار|تصویر|figure|chart)\s*"
        r"(?:شماره\s*)?[0-9۰-۹٠-٩]+(?:[.٫-][0-9۰-۹٠-٩]+)*\s*[:：.)-]?",
        re.IGNORECASE,
    )

    for table_index in range(1, table_count + 1):
        try:
            table = tables.Item(table_index)
            try:
                if int(table.NestingLevel) > 1:
                    continue
            except Exception:
                pass

            table_range = table.Range
            table_start = int(table_range.Start)
            table_end = int(table_range.End)
            if table_end <= table_start:
                continue
            table_probe = document.Range(table_start, min(table_start + 1, table_end))
            table_page = int(table_probe.Information(3))

            chain: list = []  # newest -> oldest
            blanks: list = []
            blank_count = 0
            short_text_count = 0
            total_chars = 0
            found_anchor = False
            physical_count = 0
            heading_count = 0

            for paragraph_index in range(paragraph_count, 0, -1):
                paragraph = paragraphs.Item(paragraph_index)
                paragraph_range = paragraph.Range
                try:
                    if int(paragraph_range.End) > table_start:
                        continue
                except Exception:
                    continue

                try:
                    if bool(paragraph_range.Information(12)):  # wdWithInTable
                        break
                except Exception:
                    pass

                physical_count += 1
                if physical_count > 14:
                    break

                raw_text = str(paragraph_range.Text or "")
                text = raw_text.rstrip("\r\x07\x0c").strip()
                if not text:
                    blank_count += 1
                    if blank_count <= 2:
                        blanks.append(paragraph)
                        continue
                    break

                try:
                    style = paragraph_range.Style
                    style_name = str(getattr(style, "NameLocal", style) or "").strip().lower()
                except Exception:
                    style_name = ""

                is_heading = (
                    "heading" in style_name
                    or "عنوان" in style_name
                    or style_name.startswith("toc")
                )
                is_caption = (
                    bool(caption_re.match(text))
                    or "caption" in style_name
                    or "کپشن" in style_name
                )

                if is_heading or is_caption:
                    if is_heading:
                        heading_count += 1
                        if heading_count > 5:
                            break
                    found_anchor = True
                    chain.append(paragraph)
                    chain.extend(blanks)
                    blanks = []
                    blank_count = 0
                    total_chars += len(text)
                    if total_chars > 2200:
                        break
                    short_text_count = 0
                    continue

                # حداکثر دو پاراگراف توضیحی کوتاه بین عنوان/کپشن و جدول.
                # اگر Anchor پیدا نشود، این متن‌های موقت کنار گذاشته می‌شوند.
                if len(text) <= 520 and short_text_count < 2:
                    chain.append(paragraph)
                    chain.extend(blanks)
                    blanks = []
                    blank_count = 0
                    short_text_count += 1
                    total_chars += len(text)
                    if total_chars > 2200:
                        break
                    continue
                break

            if not found_anchor or not chain:
                continue

            chain = sorted(set(chain), key=lambda p: int(p.Range.Start))
            for paragraph in chain:
                try:
                    fmt = paragraph.Range.ParagraphFormat
                    fmt.KeepWithNext = True
                    fmt.KeepTogether = True
                except Exception:
                    pass

            earliest = chain[0]
            earliest_range = earliest.Range
            earliest_start = int(earliest_range.Start)
            earliest_end = int(earliest_range.End)
            if earliest_end <= earliest_start:
                continue
            earliest_probe = document.Range(earliest_start, min(earliest_start + 1, earliest_end))
            earliest_page = int(earliest_probe.Information(3))

            if earliest_page < table_page:
                fmt = earliest_range.ParagraphFormat
                if not bool(fmt.PageBreakBefore):
                    fmt.PageBreakBefore = True
                    moved += 1
        except Exception:
            # جداول تو‌در‌تو/ادغام‌شده نباید بازپردازش کل سند را متوقف کنند.
            continue

    if moved:
        try:
            document.Repaginate()
        except Exception:
            pass
    return moved


def _fix_orphaned_table_headers_with_word(document) -> int:
    """جدول‌هایی را که فقط ردیف عنوانشان در انتهای صفحه مانده به صفحه بعد منتقل می‌کند.

    برای جدول‌های کوتاه نیز اگر در انتهای صفحه آغاز شده و در صفحه بعد ادامه
    پیدا کرده باشند، کل جدول به صفحه بعد منتقل می‌شود. جدول‌های بلند آزادند
    در چند صفحه ادامه پیدا کنند و ردیف عنوانشان در صفحات بعد تکرار می‌شود.
    """
    moved = 0
    try:
        tables = document.Tables
        count = int(tables.Count)
    except Exception:
        return moved

    for table_index in range(1, count + 1):
        try:
            table = tables.Item(table_index)
            row_count = int(table.Rows.Count)
            if row_count < 2:
                continue

            first_row = table.Rows.Item(1)
            second_row = table.Rows.Item(2)
            first_page = int(first_row.Range.Information(3))  # wdActiveEndPageNumber
            second_page = int(second_row.Range.Information(3))
            last_page = int(table.Rows.Item(row_count).Range.Information(3))
            try:
                vertical_start = int(table.Cell(1, 1).Range.Information(6))  # wdVerticalPositionRelativeToPage
            except Exception:
                vertical_start = -1

            orphaned_header = first_page != second_page
            compact_table_spans_pages = row_count <= 8 and first_page != last_page
            starts_low_on_page = vertical_start < 0 or vertical_start > 115

            if not (orphaned_header or compact_table_spans_pages) or not starts_low_on_page:
                continue

            # تنها پاراگراف ابتدای اولین سلول PageBreakBefore می‌گیرد؛ keepNext
            # کپشن/Heading پیش از جدول را نیز همراه جدول به صفحه بعد می‌برد.
            first_cell_paragraph = table.Cell(1, 1).Range.Paragraphs.Item(1).Range
            if bool(first_cell_paragraph.ParagraphFormat.PageBreakBefore):
                continue
            first_cell_paragraph.ParagraphFormat.PageBreakBefore = True
            moved += 1
        except Exception:
            # جدول‌های تو‌در‌تو، سلول‌های ادغام‌شده یا ساختارهای غیرمعمول نباید
            # باعث توقف بازپردازش کل سند شوند.
            continue

    if moved:
        try:
            document.Repaginate()
        except Exception:
            pass
    return moved


def _apply_tender_grayscale_theme(path: Path) -> int:
    """رنگ‌های تزئینی OOXML را به خاکستری تبدیل می‌کند، بدون دست‌کاری متن/ساختار."""
    if not TENDER_GRAYSCALE_ENABLED:
        return 0

    color_re = re.compile(r"^[0-9A-Fa-f]{6}$")
    changed = 0

    def to_gray(value: str) -> str:
        if not color_re.fullmatch(value or ""):
            return value
        red, green, blue = (int(value[i:i + 2], 16) for i in (0, 2, 4))
        if red == green == blue:
            return value.upper()
        luminance = int(round(0.2126 * red + 0.7152 * green + 0.0722 * blue))
        return f"{luminance:02X}" * 3

    fd, temp_name = tempfile.mkstemp(prefix=f"{path.stem}_gray_", suffix=".docx", dir=str(path.parent))
    os.close(fd)
    temp_path = Path(temp_name)
    try:
        with zipfile.ZipFile(path, "r") as source, zipfile.ZipFile(temp_path, "w", zipfile.ZIP_DEFLATED) as target:
            for item in source.infolist():
                data = source.read(item.filename)
                if item.filename.startswith("word/") and item.filename.endswith(".xml"):
                    try:
                        root = etree.fromstring(data)
                        color_elements = {
                            "color", "shd", "top", "bottom", "left", "right",
                            "insideH", "insideV", "start", "end", "between", "bar",
                        }
                        for element in root.iter():
                            element_name = etree.QName(element).localname
                            if element_name not in color_elements:
                                continue
                            for attribute_name, attribute_value in list(element.attrib.items()):
                                local_name = etree.QName(attribute_name).localname
                                if local_name not in {"val", "fill", "color"}:
                                    continue
                                new_value = to_gray(attribute_value)
                                if new_value != attribute_value:
                                    element.set(attribute_name, new_value)
                                    changed += 1
                        data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
                    except Exception as exc:
                        warnings.warn(f"تبدیل رنگ خاکستری در {item.filename} انجام نشد: {exc}")
                target.writestr(item, data)
        os.replace(temp_path, path)
    finally:
        try:
            temp_path.unlink(missing_ok=True)
        except Exception:
            pass
    return changed


def _apply_page_borders_to_all_sections(doc) -> int:
    """قاب عمودی چپ و راست را برای همه Sectionها، از جمله Landscape، اعمال می‌کند."""
    if not PAGE_BORDERS_ENABLED:
        return 0
    count = 0
    for section in doc.sections:
        sect_pr = section._sectPr
        borders = _get_or_add_ordered(
            sect_pr,
            "w:pgBorders",
            tuple(qn(name) for name in (
                "w:headerReference", "w:footerReference", "w:footnotePr", "w:endnotePr",
                "w:type", "w:pgSz", "w:pgMar", "w:paperSrc", "w:pgBorders",
                "w:lnNumType", "w:pgNumType", "w:cols", "w:formProt", "w:vAlign",
                "w:noEndnote", "w:titlePg", "w:textDirection", "w:bidi", "w:rtlGutter",
                "w:docGrid", "w:printerSettings", "w:sectPrChange",
            )),
        )
        borders.set(qn("w:display"), "allPages")
        borders.set(qn("w:offsetFrom"), "page")
        borders.set(qn("w:zOrder"), "back")
        for edge in ("top", "bottom"):
            element = _get_or_add(borders, f"w:{edge}")
            element.set(qn("w:val"), "nil")
        for edge in ("left", "right"):
            element = _get_or_add(borders, f"w:{edge}")
            element.set(qn("w:val"), "single")
            element.set(qn("w:sz"), "8")
            element.set(qn("w:space"), "18")
            element.set(qn("w:color"), "000000")
        count += 1
    return count



def _patch_docx_toc_logical_indents(path: Path) -> int:
    """تورفتگی سطوح TOC را با w:ind/@w:start در بسته نهایی DOCX تثبیت می‌کند.

    در پاراگراف‌های bidi، w:start لبه آغاز نوشتار (سمت راست) را هدف می‌گیرد.
    استفاده صرف از ParagraphFormat.RightIndent / w:right در بعضی نسخه‌های Word
    باعث می‌شود تمام سطوح از نظر بصری هم‌تراز باقی بمانند. این Patch پس از بسته‌شدن
    Word اجرا می‌شود تا خروجی COM نتواند این ویژگی منطقی را بازنویسی کند.
    """
    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    q = lambda name: f"{{{w_ns}}}{name}"
    level_twips = {
        level: int(round(TOC_LEVEL_START_INDENT_CM[level] * 1440 / 2.54))
        for level in (1, 2, 3)
    }
    patched = 0
    fd, temp_name = tempfile.mkstemp(
        prefix=f"{path.stem}_tocindent_", suffix=".docx", dir=str(path.parent)
    )
    os.close(fd)
    temp_path = Path(temp_name)

    def set_logical_start(ppr, level: int) -> bool:
        before = etree.tostring(ppr)
        bidi = _get_or_add_ordered(ppr, "w:bidi", _PPR_ORDER)
        bidi.set(q("val"), "1")
        jc = _get_or_add_ordered(ppr, "w:jc", _PPR_ORDER)
        jc.set(q("val"), "right")
        ind = _get_or_add_ordered(ppr, "w:ind", _PPR_ORDER)
        for attr in ("left", "right", "firstLine", "hanging", "start", "end"):
            ind.attrib.pop(q(attr), None)
        ind.set(q("start"), str(level_twips[level]))
        ind.set(q("end"), "0")
        return before != etree.tostring(ppr)

    try:
        with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(temp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "word/styles.xml":
                    try:
                        root = etree.fromstring(data)
                        for style in root.iter(q("style")):
                            style_id = style.get(q("styleId"), "")
                            name_node = style.find(q("name"))
                            style_name = name_node.get(q("val"), "") if name_node is not None else ""
                            match = re.fullmatch(r"TOC\s*([1-3])", style_name, re.IGNORECASE)
                            if not match:
                                match = re.fullmatch(r"TOC([1-3])", style_id, re.IGNORECASE)
                            if not match:
                                continue
                            level = int(match.group(1))
                            ppr = style.find(q("pPr"))
                            if ppr is None:
                                ppr = etree.SubElement(style, q("pPr"))
                            if set_logical_start(ppr, level):
                                patched += 1
                        data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
                    except Exception as exc:
                        raise RuntimeError(f"Unable to patch TOC styles.xml: {exc}") from exc

                elif item.filename == "word/document.xml":
                    try:
                        root = etree.fromstring(data)
                        for paragraph in root.iter(q("p")):
                            ppr = paragraph.find(q("pPr"))
                            if ppr is None:
                                continue
                            pstyle = ppr.find(q("pStyle"))
                            if pstyle is None:
                                continue
                            style_id = pstyle.get(q("val"), "")
                            match = re.fullmatch(r"TOC([1-3])", style_id, re.IGNORECASE)
                            if not match:
                                # بعض نسخه‌های محلی Word نام سبک را با فاصله ذخیره می‌کنند.
                                match = re.fullmatch(r"TOC\s*([1-3])", style_id, re.IGNORECASE)
                            if not match:
                                continue
                            level = int(match.group(1))
                            if set_logical_start(ppr, level):
                                patched += 1
                        data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
                    except Exception as exc:
                        raise RuntimeError(f"Unable to patch document.xml TOC paragraphs: {exc}") from exc

                zout.writestr(item, data)
        os.replace(temp_path, path)
    finally:
        try:
            temp_path.unlink(missing_ok=True)
        except Exception:
            pass
    return patched


def _update_balanced_toc(document) -> int:
    """Update actual TOCs once; fallback to native TOC fields if collection is empty."""
    count = int(document.TablesOfContents.Count)
    updated = 0
    if count:
        for i in range(1, count + 1):
            _progress(f"Word: TOC {i}/{count}: Update")
            document.TablesOfContents.Item(i).Update()
            updated += 1
    else:
        fields = document.Fields
        for i in range(1, int(fields.Count) + 1):
            field = fields.Item(i)
            if int(field.Type) == 13:
                _progress(f"Word: TOC field {i}: Update")
                field.Update()
                updated += 1
    return updated


def _update_balanced_page_fields(document) -> int:
    """Refresh PAGE/NUMPAGES only; do not refresh every field in every story."""
    updated = 0
    for _, _, _, header_footer in _iter_existing_header_footer_stories(document):
        fields = header_footer.Range.Fields
        for i in range(1, int(fields.Count) + 1):
            field = fields.Item(i)
            if _word_field_identity(field) in {"PAGE", "NUMPAGES"}:
                field.Update()
                updated += 1
    return updated


def postprocess_with_microsoft_word(path: Path, *, mode="publication") -> dict[str, int]:
    """بازپردازش نهایی با Microsoft Word مخفی و COM؛ فاصله‌های داخل عبارات لاتین محافظت می‌شوند.

    روال اجرایی:
      1) بازکردن یک نمونه مستقل Word در پس‌زمینه.
      2) اصلاح مرزهای چسبیده فارسی/لاتین و دو سوی پرانتزها.
      3) Replace All دو مرحله‌ای فاصله: U+0020 -> PUA -> U+0020.
         فاصله نهایی عیناً همان فاصله اولیه است؛ متن انگلیسی، اعداد و کدها تغییر محتوایی نمی‌کنند.
      5) بازپردازش نقطه، دونقطه، پرانتزها و سایر نشانه‌ها با جایگزینی موقت و بازگرداندن همان نویسه.
      6) تبدیل کاما به ویرگول فارسی فقط در بافت فارسی و خارج از عبارت‌های کاملاً لاتین.
      7) تعیین صریح Times New Roman برای ASCII و B Nazanin برای Complex Script.
      8) محافظت از پاراگراف‌های دارای فیلد در برابر Find/Replace عمومی.
      9) اصلاح کد PAGE/NUMPAGES درجا و اعتبارسنجی نوع فیلد توسط خود Word.
      10) ذخیره، بستن Word و اعتبارسنجی فایل.

    در صورت هرگونه خطا، فایل DOCX پیش از COM از نسخه پشتیبان برگردانده می‌شود.
    """
    if mode not in {"balanced", "publication"}:
        raise ValueError(f"Invalid Word mode: {mode}")
    full_refresh = mode == "publication"
    _progress(f"Word: شروع پردازش {mode}")
    try:
        import win32com.client  # type: ignore
    except ImportError as exc:
        raise RuntimeError(
            "Microsoft Word post-processing requires pywin32. "
            "Install with: py -m pip install pywin32"
        ) from exc

    import shutil as _shutil

    path = Path(path).resolve()
    if not path.is_file():
        raise FileNotFoundError(path)

    fd, backup_name = tempfile.mkstemp(
        prefix=f"{path.stem}_pre_word_",
        suffix=".docx",
        dir=str(path.parent),
    )
    os.close(fd)
    backup_path = Path(backup_name)
    _shutil.copy2(path, backup_path)

    app = None
    document = None
    stats = {
        "stories": 0,
        "paragraphs": 0,
        "inserted_boundary_spaces": 0,
        "converted_persian_commas": 0,
        "space_refreshes": 0,  # تعداد فاصله‌های غیر-LTR که واقعاً بازپردازش شدند
        "punctuation_refreshes": 0,
        "converted_sentence_final_periods": 0,
        "font_stories": 0,
        "rebuilt_page_fields": 0,
        "validated_page_fields": 0,
        "updated_fields": 0,
        "updated_tocs": 0,
        "tables_moved_to_next_page": 0,
        "table_preambles_moved_with_tables": 0,
        "diagrams_moved_to_next_page": 0,
        "toc_paragraphs_right_aligned": 0,
        "field_update_failures": 0,
        "skipped_field_paragraphs": 0,
    }

    # Word WdStoryType values. Item(index) is a StoryType, not a 1..Count index.
    story_types = range(1, 18)

    # PUA sentinels are temporary only; select a set absent from all visible text.
    sentinels = [chr(codepoint) for codepoint in range(0xE000, 0xE020)]
    used_sentinels: set[str] = set()

    try:
        _progress("Word: راه‌اندازی نمونه مستقل")
        app = win32com.client.DispatchEx("Word.Application")
        app.Visible = False
        app.DisplayAlerts = 0
        app.ScreenUpdating = False
        app.Options.CheckSpellingAsYouType = False
        app.Options.CheckGrammarAsYouType = False

        _progress("Word: باز کردن سند")
        document = app.Documents.Open(
            FileName=str(path),
            ConfirmConversions=False,
            ReadOnly=False,
            AddToRecentFiles=False,
            Visible=False,
        )

        def get_sentinel() -> str:
            # یک نشانگر کافی است: هر عملیات آن را بلافاصله به نویسه اصلی برمی‌گرداند.
            # نشانگر باید در متن اصلی سند وجود نداشته باشد.
            document_text = str(document.Content.Text or "")
            for candidate in sentinels:
                if candidate not in document_text:
                    return candidate
            raise RuntimeError(
                "No safe temporary Unicode sentinel was found in the document."
            )

        # فقط یک نشانگر برای کل سند انتخاب می‌شود و در تمام عملیات به‌صورت ترتیبی
        # دوباره استفاده می‌شود؛ چون هر Replace بلافاصله Restore می‌شود.
        reusable_sentinel = get_sentinel() if full_refresh else None
        if full_refresh:
            _progress("Word: اصلاح پاراگراف‌ها")

            for story_type in story_types:
                try:
                    story = document.StoryRanges.Item(story_type)
                except Exception:
                    continue

                current = story
                while current is not None:
                    stats["stories"] += 1

                    paragraphs = current.Paragraphs
                    for paragraph_index in range(1, paragraphs.Count + 1):
                        if paragraph_index == 1 or paragraph_index % 50 == 0:
                            _progress(f"Word: story {story_type}, paragraph {paragraph_index}/{paragraphs.Count}")
                        paragraph = paragraphs.Item(paragraph_index)
                        paragraph_range = paragraph.Range
                        raw_text = str(paragraph_range.Text or "")
                        visible = raw_text.rstrip("\r\x07")

                        # فیلدهای Word (به‌ویژه PAGE/NUMPAGES در سربرگ RTL) نباید
                        # وارد Find/Replace عمومی فاصله و نشانه‌گذاری شوند؛ این عملیات
                        # می‌تواند instruction فیلد را به رشته‌ای مثل "PA E" تبدیل کند.
                        try:
                            paragraph_field_count = int(paragraph_range.Fields.Count)
                        except Exception:
                            paragraph_field_count = 0
                        if paragraph_field_count:
                            stats["skipped_field_paragraphs"] += 1
                            stats["paragraphs"] += 1
                            continue

                        if not visible or not re.search(r"[\u0600-\u06FF]", visible):
                            stats["paragraphs"] += 1
                            continue

                        stats["paragraphs"] += 1

                        # A) Add a real space where a Latin/Persian word or bracket group
                        # is directly glued to a word in the opposite direction.
                        stats["inserted_boundary_spaces"] += _word_add_bidi_boundary_spaces(
                            paragraph_range, raw_text
                        )

                        # Re-read after inserted spaces; Word ranges and positions may shift.
                        paragraph_range = paragraph.Range
                        raw_text = str(paragraph_range.Text or "")
                        visible = raw_text.rstrip("\r\x07")

                        # B) Convert ASCII commas only when the surrounding context is Persian.
                        stats["converted_persian_commas"] += _word_convert_persian_commas(
                            paragraph_range, raw_text
                        )

                        # C) Force Word to rebuild BiDi runs by replacing each character
                        # with a temporary PUA token and then restoring the exact character.
                        # The content is identical after each pair of Replace All operations.
                        paragraph_range = paragraph.Range

                        if full_refresh:
                            stats["space_refreshes"] += _word_refresh_non_english_spaces(paragraph_range, raw_text, reusable_sentinel)
                            visible = str(paragraph.Range.Text or "")
                            for punctuation in (".", ":", ";", "(", ")", "،", "؛", "؟"):
                                if punctuation not in visible:
                                    continue
                                # Do not let Word's generic ReplaceAll retype a
                                # heading delimiter with the numeric run's format.
                                if punctuation == "." and _HEADING_PERIOD_ANCHOR in visible:
                                    continue
                                _word_force_retype(app, paragraph.Range, punctuation, reusable_sentinel)
                                stats["punctuation_refreshes"] += 1
                            stats["converted_sentence_final_periods"] += _word_set_persian_sentence_final_periods(paragraph.Range, str(paragraph.Range.Text or ""))
                        # balanced relies on existing OOXML run direction and final period patch.

                    # E) Font assignment by script. Do not set Font.Name globally afterward,
                    # because that can overwrite the separate ASCII/Complex Script slots.
                    font = current.Font
                    font.NameAscii = LATIN_FONT_NAME
                    font.NameBi = FONT_NAME

                    # Optional slots differ across Word versions/language packs.
                    try:
                        font.NameOther = LATIN_FONT_NAME
                    except Exception:
                        pass
                    try:
                        font.NameFarEast = FONT_NAME
                    except Exception:
                        pass

                    stats["font_stories"] += 1

                    try:
                        current = current.NextStoryRange
                    except Exception:
                        current = None

        else:
            _progress("Word: حفظ قالب‌بندی OOXML؛ عبور از حلقه اصلاح پاراگراف‌ها")
            stats["paragraph_scan_skipped"] = 1

        _progress("Word: اعتبارسنجی/اصلاح فیلدهای شماره صفحه")
        rebuilt_page_fields, validated_page_fields = _rebuild_page_fields_with_word(document)
        stats["rebuilt_page_fields"] = rebuilt_page_fields
        stats["validated_page_fields"] = validated_page_fields

        _progress("Word: فهرست مطالب و صفحه‌بندی")
        if not full_refresh:
            # Balanced: trust renderer's explicit keepNext/cantSplit and direction.
            # Actual page-location probes and layout stabilization are Publication-only.
            _progress("Word: به‌روزرسانی محدود فهرست مطالب")
            stats["updated_tocs"] = _update_balanced_toc(document)
            if TOC_ENABLED and not stats["updated_tocs"]:
                raise RuntimeError("فهرست مطالب مورد انتظار در Word شناسایی نشد.")
            _progress("Word: صفحه‌بندی یک‌باره (Repaginate)")
            document.Repaginate()
            if stats["updated_tocs"]:
                _progress("Word: به‌روزرسانی شماره صفحات فهرست")
                tocs = document.TablesOfContents
                for i in range(1, int(tocs.Count) + 1):
                    tocs.Item(i).UpdatePageNumbers()
                if not int(tocs.Count):
                    _progress("هشدار: شماره صفحات TOC دستی پس از صفحه‌بندی مجدداً بررسی نشده‌اند.")
            _progress("Word: به‌روزرسانی فیلدهای PAGE/NUMPAGES")
            stats["updated_fields"] = _update_balanced_page_fields(document)
            stats["layout_probes_skipped"] = 1
        else:
            # ابتدا TOC به‌روزرسانی می‌شود تا صفحه‌بندی نهاییِ متن اصلی/پیوست‌ها دقیق باشد.
            try:
                document.Repaginate()
            except Exception:
                pass
            stats["updated_tocs"] = _update_word_tables_of_contents(document)
            stats["toc_paragraphs_right_aligned"] += _force_word_toc_rtl_alignment(document)
            try:
                document.Repaginate()
            except Exception:
                pass

            # اگر Word عنوان/کپشن را در صفحه قبل و خود جدول را در صفحه بعد گذاشته
            # باشد، کل زنجیره عنوان‌ها به صفحه جدول منتقل می‌شود.
            stats["table_preambles_moved_with_tables"] += _fix_table_preambles_with_word(document)
            try:
                document.Repaginate()
            except Exception:
                pass

            # نمودارها اکنون در wrapper یک‌ردیفی cantSplit محصورند؛ این کنترل ثانویه
            # برای مواردی است که ارتفاع نمودار به‌اندازه‌ای باشد که بیش از یک صفحه شود.
            stats["diagrams_moved_to_next_page"] += _fix_diagrams_over_40pct_on_next_page(document)
            try:
                document.Repaginate()
            except Exception:
                pass

            # کنترل ردیف عنوان تنها در انتهای صفحه و انتقال جدول‌های کوتاه.
            stats["tables_moved_to_next_page"] = _fix_orphaned_table_headers_with_word(document)
            stats["table_preambles_moved_with_tables"] += _fix_table_preambles_with_word(document)
            try:
                document.Repaginate()
            except Exception:
                pass
            # جابه‌جایی جدول ممکن است محل شروع بعضی نمودارها را تغییر دهد؛ یک بار دیگر بررسی می‌شوند.
            stats["diagrams_moved_to_next_page"] += _fix_diagrams_over_40pct_on_next_page(document)
            try:
                document.Repaginate()
            except Exception:
                pass

            updated_first, failures_first = _update_all_word_fields(document)
            try:
                document.Repaginate()
            except Exception:
                pass
            # شماره صفحات TOC پس از اصلاح شکست جدول‌ها دوباره به‌روزرسانی می‌شود.
            stats["updated_tocs"] += _update_word_tables_of_contents(document)
            stats["toc_paragraphs_right_aligned"] += _force_word_toc_rtl_alignment(document)
            try:
                document.Repaginate()
            except Exception:
                pass
            updated_second, failures_second = _update_all_word_fields(document)
            stats["updated_fields"] = updated_first + updated_second
            stats["field_update_failures"] = failures_first + failures_second

            # آخرین عملیات قالب‌بندی TOC پس از Update همه Fieldها انجام می‌شود تا Word
            # جهت و تراز فهرست را در مرحله ذخیره به حالت پیش‌فرض چپ‌چین برنگرداند.
            stats["toc_paragraphs_right_aligned"] += _force_word_toc_rtl_alignment(document)
            try:
                document.Repaginate()
            except Exception:
                pass

            # تثبیت نهایی: Update آخرین TOC/Field می‌تواند صفحه‌بندی را دوباره تغییر دهد.
            # بنابراین بعد از همه Refreshها، جدایی عنوان از جدول را دوباره کنترل می‌کنیم؛
            # اگر عنوان جابه‌جا شد، فهرست مطالب و شماره صفحات نیز مجدداً به‌روز می‌شوند.
            final_preamble_passes = 0
            for _stabilization_round in range(3):
                try:
                    document.Repaginate()
                except Exception:
                    pass
                moved_preambles = _fix_table_preambles_with_word(document)
                stats["table_preambles_moved_with_tables"] += moved_preambles
                final_preamble_passes += 1
                if not moved_preambles:
                    break
                try:
                    document.Repaginate()
                except Exception:
                    pass
                stats["updated_tocs"] += _update_word_tables_of_contents(document)
                stats["toc_paragraphs_right_aligned"] += _force_word_toc_rtl_alignment(document)
                try:
                    document.Repaginate()
                except Exception:
                    pass
                extra_updated, extra_failures = _update_all_word_fields(document)
                stats["updated_fields"] += extra_updated
                stats["field_update_failures"] += extra_failures
            stats["final_table_preamble_stabilization_passes"] = final_preamble_passes
            try:
                document.Repaginate()
            except Exception:
                pass

        # دوباره نوع فیلدهای صفحه را پس از Update کنترل می‌کنیم؛ وجود نتیجه ظاهری کافی نیست.
        _progress("Word: کنترل نهایی نوع فیلدهای صفحه")
        _rebuild_check, final_validated = _rebuild_page_fields_with_word(document, rebuild=False)
        if _rebuild_check:
            raise RuntimeError("اعتبارسنجی نهایی نشان داد Word فیلدهای صفحه را تغییر داده است.")
        if stats["validated_page_fields"] and final_validated < stats["validated_page_fields"]:
            raise RuntimeError(
                "اعتبارسنجی نهایی PAGE/NUMPAGES پس از به‌روزرسانی Word ناموفق بود."
            )

        # آخرین مرحله قالب‌بندی: فیلدهای صفحه نیز باید دقیقاً هم‌اندازه متن فوتر باشند.
        _progress("Word: قالب‌بندی فوتر")
        stats["footer_typography_runs_normalized"] = _force_word_footer_typography(document, font_size=8.5)

        _progress("Word: ذخیره و کنترل نهایی")
        document.Save()
        document.Close(SaveChanges=True)
        document = None

        app.ScreenUpdating = True
        app.Quit()
        app = None

        # مهم: LanguageID به‌تنهایی برای جهت‌دهی نقطه کافی نیست.
        # نقطه ASCII پایان جمله فارسی را در XML به Run مستقل با w:rtl تبدیل می‌کنیم.
        stats["converted_sentence_final_periods"] = (
            _patch_docx_persian_sentence_periods(path)
        )
        stats["toc_logical_indents_patched"] = _patch_docx_toc_logical_indents(path)

        # Reopen as ZIP to ensure Word saved a valid DOCX package.
        with zipfile.ZipFile(path, "r") as archive:
            corrupt_member = archive.testzip()
            if corrupt_member:
                raise RuntimeError(
                    f"Word created a corrupted DOCX package member: {corrupt_member}"
                )

        backup_path.unlink(missing_ok=True)
        return stats

    except Exception as exc:
        if document is not None:
            try:
                document.Close(SaveChanges=False)
            except Exception:
                pass
        if app is not None:
            try:
                app.Quit()
            except Exception:
                pass

        # Never leave a half-rewritten document after an automation failure.
        _shutil.copy2(backup_path, path)
        backup_path.unlink(missing_ok=True)
        raise RuntimeError(
            "Microsoft Word post-processing failed; the original DOCX was restored. "
            f"Details: {exc}"
        ) from exc


def _word_worker_main(argv):
    path, mode, config_path, profile, stats_file = argv
    set_document_profile(profile, config_path or None)
    stats = postprocess_with_microsoft_word(Path(path), mode=mode)
    Path(stats_file).write_text(json.dumps(stats), encoding="utf-8")
    return 0


def run_word_with_timeout(path, *, mode, timeout):
    if sys.platform != "win32":
        raise RuntimeError("Word automation requires Windows")
    path = Path(path).resolve()
    stage = Path(tempfile.mkdtemp(prefix="md2word-stage-", dir=path.parent))
    staged_path = stage / path.name
    stats_file = stage / "stats.json"
    log_path = stage / "worker.log"
    worker = None
    start = time.monotonic()
    try:
        shutil.copy2(path, staged_path)
        command = [sys.executable, "-u", str(Path(__file__).resolve()), "--internal-word-worker",
                   str(staged_path), mode, str(CURRENT_CONFIG_PATH or ""), ACTIVE_PROFILE_NAME, str(stats_file)]
        with log_path.open("wb") as log:
            worker = subprocess.Popen(command, stdout=log, stderr=subprocess.STDOUT, env=dict(os.environ, PYTHONIOENCODING="utf-8"))
            with log_path.open("r", encoding="utf-8", errors="replace") as reader:
                next_heartbeat = 10
                while worker.poll() is None:
                    chunk = reader.read()
                    if chunk:
                        print(chunk, end="", flush=True)
                    elapsed = time.monotonic() - start
                    if elapsed >= timeout:
                        raise TimeoutError(f"Word exceeded {timeout}s. فایل اولیه محفوظ است؛ ممکن است نمونه مخفی Word باقی مانده باشد.")
                    if elapsed >= next_heartbeat:
                        _progress(f"Word: {elapsed:.0f}/{timeout} ثانیه")
                        next_heartbeat += 10
                    time.sleep(0.25)
                print(reader.read(), end="", flush=True)
            if worker.returncode != 0:
                raise RuntimeError(f"Word worker failed ({worker.returncode}); فایل اولیه محفوظ است.")
        stats = json.loads(stats_file.read_text(encoding="utf-8"))
        with zipfile.ZipFile(staged_path) as archive:
            if archive.testzip():
                raise RuntimeError("Corrupt staged DOCX")
        before, after = validate_docx_structure(path), validate_docx_structure(staged_path)
        for key in ("omml_equations", "tables", "inline_images", "color_markers"):
            if before[key] != after[key]:
                raise RuntimeError(f"Word changed structural count: {key}: {before[key]} -> {after[key]}; فایل اولیه محفوظ است.")
        os.replace(staged_path, path)
        return stats
    finally:
        if worker is not None and worker.poll() is None:
            worker.kill()
            worker.wait()
        shutil.rmtree(stage, ignore_errors=True)
        if stage.exists():
            _progress(f"هشدار: پوشه موقت باقی مانده: {stage}")


def validate_docx_structure(path: Path) -> dict[str, int]:
    """تحلیل ساختار خروجی برای اطمینان از حفظ معادلات و جدول‌های واقعی."""
    with zipfile.ZipFile(path, "r") as archive:
        xml = etree.fromstring(archive.read("word/document.xml"))
    ns = {
        "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
        "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
        "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    }
    drawings = xml.xpath(".//w:drawing", namespaces=ns)
    color_markers = 0
    content_images = 0
    for drawing in drawings:
        descriptions = drawing.xpath(".//wp:docPr/@descr", namespaces=ns)
        if any(value.startswith("color-marker:") for value in descriptions):
            color_markers += 1
        else:
            content_images += 1
    return {
        "omml_equations": len(xml.xpath(".//m:oMath", namespaces=ns)),
        "tables": len(xml.xpath(".//w:tbl", namespaces=ns)),
        "rtl_paragraphs": len(xml.xpath(".//w:pPr/w:bidi[@w:val='1']", namespaces=ns)),
        "inline_images": content_images,
        "color_markers": color_markers,
    }


# =============================================================================
# 12. اجرای اسکریپت
# =============================================================================

def main() -> int:

    parser = argparse.ArgumentParser(
        description=(
            "تبدیل عمومی فایل Markdown فارسی/انگلیسی به Word (نسخه ۱۲.۲.۱) "
            "با پروفایل‌های سند، پشتیبانی RTL/BiDi، فرمول، جدول و نمودار معنایی"
        )
    )

    parser.add_argument(
        "input",
        nargs="?",
        default=None,
        help="مسیر فایل md (الزامی)",
    )

    parser.add_argument(
        "-o",
        "--output",
        default=None,
        help="مسیر فایل Word خروجی",
    )

    parser.add_argument(
        "--project-title",
        default=None,
        help="عنوان پروژه/سازمان در سربرگ؛ در صورت عدم تعیین از document_config.json خوانده می‌شود.",
    )

    parser.add_argument(
        "--profile",
        choices=("general", "technical", "formal", "academic", "tender", "standard"),
        default=None,
        help="پروفایل سند؛ پیش‌فرض از document_config.json خوانده می‌شود (general در پیکربندی همراه).",
    )
    parser.add_argument(
        "--config",
        default=None,
        help="مسیر فایل JSON تنظیمات سند؛ در صورت عدم تعیین، document_config.json کنار اسکریپت خوانده می‌شود.",
    )

    parser.add_argument(
        "--no-semantic-layout",
        action="store_true",
        help="غیرفعال‌کردن تشخیص معنایی خودکار بلوک‌های متنی؛ ساختارهای Markdown استاندارد همچنان فعال می‌مانند.",
    )

    parser.add_argument(
        "--preflight-only",
        action="store_true",
        help="فقط فایل Markdown را از نظر کنترل‌کاراکترها و خرابی‌های شناخته‌شده LaTeX بررسی می‌کند؛ DOCX تولید نمی‌شود.",
    )

    parser.add_argument(
        "--repair-corrupted-latex-escapes",
        dest="repair_corrupted_latex_escapes",
        action="store_true",
        help="بازیابی الگوهای کاملاً قابل‌تشخیص خرابی escapeهای LaTeX در حافظه؛ فایل منبع تغییر نمی‌کند (پیش‌فرض فعال است).",
    )
    parser.add_argument(
        "--no-repair-corrupted-latex-escapes",
        dest="repair_corrupted_latex_escapes",
        action="store_false",
        help="غیرفعال‌کردن بازیابی خودکار محدود escapeهای LaTeX.",
    )
    parser.set_defaults(repair_corrupted_latex_escapes=True)

    parser.add_argument(
        "--strict-math",
        action="store_true",
        help="در صورت شکست تبدیل هر فرمول به OMML، کل تبدیل سند متوقف شود. حالت پیش‌فرض: حفظ LaTeX به‌صورت متن و ادامه تبدیل.",
    )

    parser.add_argument(
        "--word-postprocess",
        dest="word_postprocess",
        action="store_true",
        help="بازپردازش خروجی با Microsoft Word مخفی؛ در صورت خطا، اجرای اسکریپت ناموفق اعلام می‌شود.",
    )
    parser.add_argument(
        "--no-word-postprocess",
        dest="word_postprocess",
        action="store_false",
        help="غیرفعال‌کردن بازپردازش خودکار Microsoft Word.",
    )
    parser.set_defaults(word_postprocess=None)
    parser.add_argument("--processing-mode", choices=("fast", "balanced", "publication"), default=None)
    parser.add_argument("--word-timeout", type=int, default=None)
    parser.add_argument("--no-math-cache", action="store_true")
    parser.add_argument("--strict-content", action="store_true", default=SPYDER_STRICT_CONTENT,
                        help="کنترل نشت محتوای داخلی و جای‌نگهدارها؛ موارد قطعی مانع انتشار می‌شوند.")
    parser.add_argument("--content-context", choices=("audience", "technical-documentation"), default="audience",
                        help="نوع بافت کنترل محتوا؛ technical-documentation فقط برای سندی که واقعاً درباره تولید سند است.")
    args = parser.parse_args()
    spyder_input = not args.input
    mode = args.processing_mode or SPYDER_PROCESSING_MODE
    if mode not in {"fast", "balanced", "publication"}:
        parser.error("Invalid processing mode")
    if args.word_postprocess is False:
        mode = "fast"
    elif args.word_postprocess is True and args.processing_mode is None:
        mode = "publication"
    elif args.word_postprocess is True and mode == "fast":
        parser.error("--word-postprocess conflicts with fast mode")
    if sys.platform != "win32" and mode != "fast":
        if args.word_postprocess is True or args.processing_mode in {"balanced", "publication"}:
            parser.error("Word processing requires Windows; use fast mode")
        mode = "fast"
    timeout = args.word_timeout if args.word_timeout is not None else SPYDER_WORD_TIMEOUT_SECONDS
    if timeout is None:
        timeout = 900 if mode == "publication" else 180
    if timeout <= 0:
        parser.error("Word timeout must be positive")
    global ENABLE_PERSISTENT_MATH_CACHE
    if args.no_math_cache:
        ENABLE_PERSISTENT_MATH_CACHE = False
    total_start = time.monotonic()
    _progress(f"حالت پردازش: {mode}")

    # در اجرای مستقیم از Spyder، آرگومان input معمولاً ارسال نمی‌شود.
    # در این حالت ابتدا مسیر تنظیم‌شده در ابتدای فایل و سپس پنجره انتخاب فایل بررسی می‌شود.
    if not args.input:
        configured_input = str(SPYDER_INPUT_MD_PATH or "").strip()
        if configured_input:
            args.input = configured_input
        elif SPYDER_USE_FILE_DIALOG:
            try:
                import tkinter as tk
                from tkinter import filedialog

                root = tk.Tk()
                root.withdraw()
                try:
                    root.attributes("-topmost", True)
                except Exception:
                    pass
                selected_file = filedialog.askopenfilename(
                    title="انتخاب فایل Markdown برای تبدیل به Word",
                    filetypes=[
                        ("Markdown files", "*.md *.markdown"),
                        ("All files", "*.*"),
                    ],
                )
                root.destroy()
                if not selected_file:
                    print("عملیات لغو شد؛ فایل Markdown انتخاب نشد.")
                    return 0
                args.input = selected_file
            except Exception as exc:
                print(
                    "انتخاب فایل از طریق پنجره ممکن نشد. "
                    "مسیر فایل را در متغیر SPYDER_INPUT_MD_PATH ابتدای کد وارد کن. "
                    f"جزئیات: {exc}",
                    file=sys.stderr,
                )
                return 2
        else:
            parser.error(
                "مسیر فایل ورودی Markdown الزامی است؛ آن را در SPYDER_INPUT_MD_PATH "
                "وارد کن یا آرگومان input را به برنامه بده."
            )

    # مقادیر تنظیم‌شده در ابتدای فایل فقط وقتی استفاده می‌شوند که CLI مقدار صریح نداده باشد.
    if args.output is None and SPYDER_OUTPUT_DOCX_PATH:
        args.output = SPYDER_OUTPUT_DOCX_PATH
    if args.profile is None and spyder_input and SPYDER_PROFILE:
        args.profile = SPYDER_PROFILE
    if args.config is None and SPYDER_CONFIG_PATH:
        args.config = SPYDER_CONFIG_PATH

    global MD_FILE
    MD_FILE = Path(args.input).expanduser().resolve()

    global STRICT_MATH_MODE
    STRICT_MATH_MODE = bool(args.strict_math)

    if not args.input:
        parser.error("مسیر فایل ورودی Markdown الزامی است.")

    try:
        set_document_profile(args.profile, args.config)
    except Exception as exc:
        print(f"خطا در بارگذاری پیکربندی سند: {exc}", file=sys.stderr)
        return 2

    input_path = MD_FILE

    output_path = (
        Path(args.output).expanduser().resolve()
        if args.output
        else input_path.with_suffix(".docx")
    )

    if not input_path.is_file():
        print(f"خطا: فایل Markdown پیدا نشد: {input_path}", file=sys.stderr)
        return 2

    try:
        markdown_source, preflight_repairs = read_markdown_with_preflight(
            input_path,
            repair_corrupted_latex_escapes=args.repair_corrupted_latex_escapes,
        )
        prepared_source, structured_metadata = prepare_document_source(markdown_source)
        if STRICT_MATH_MODE:
            _strict_math_source_spans(prepared_source)
    except (MarkdownPreflightError, ValueError) as exc:
        print(str(exc), file=sys.stderr)
        return 2

    content_findings = []
    if args.strict_content:
        import content_gate
        content_report_path = output_path.with_suffix(".content-qa.json")
        try:
            content_findings = content_gate.inspect_markdown(markdown_source, args.content_context)
            for key, value in structured_metadata.items():
                content_findings += content_gate.inspect_text(value, f"front matter.{key}", args.content_context)
            content_status = "BLOCKED" if content_gate.blocked(content_findings) else ("REVIEW_REQUIRED" if content_findings else "SCREEN_PASS")
            content_gate.write_report(content_report_path, content_findings, [], args.content_context, "source", content_status)
        except Exception as exc:
            print(f"Content screening failed: {exc}", file=sys.stderr)
            return 2
        _progress(f"Content screen (source): {content_status}; {len(content_findings)} findings | {content_report_path}")
        if content_gate.blocked(content_findings):
            print("Content integrity: source contains blocking publication findings; see separate QA report.", file=sys.stderr)
            return 2

    if args.preflight_only:
        print("اعتبارسنجی پیش‌پرواز موفق بود؛ مورد مسدودکننده در کنترل‌های انجام‌شده پیدا نشد.")
        if preflight_repairs:
            print(
                f"تعداد {preflight_repairs} الگوی LaTeX در حافظه بازیابی شد؛ "
                "فایل Markdown اصلی بدون تغییر باقی ماند."
            )
        return 0

    print("اعتبارسنجی پیش‌پرواز: موفق")
    if preflight_repairs:
        print(
            f"تعداد {preflight_repairs} الگوی LaTeX در حافظه بازیابی شد؛ "
            "فایل Markdown اصلی بدون تغییر باقی ماند."
        )

    for label, logo_path in (("کارفرما", LOGO_Employer), ("پیمانکار", LOGO_Contractor)):
        if logo_path is None:
            print(f"لوگوی {label}: مسیر تعریف نشده است.")
        elif not logo_path.is_file():
            print(f"هشدار: فایل لوگوی {label} پیدا نشد: {logo_path}")
        else:
            print(f"لوگوی {label}: {logo_path}")
    if not HEADER_ENABLED and not (COVER_ENABLED and TOC_ENABLED):
        print("هشدار: سربرگ و جلد فعال نیستند؛ لوگوها در سند درج نخواهند شد.")

    if FONT_FILE is not None:
        if FONT_FILE.exists():
            print(f"فایل فونت فارسی پیکربندی‌شده پیدا شد: {FONT_FILE}")
        else:
            print(f"هشدار: فایل فونت پیکربندی‌شده پیدا نشد: {FONT_FILE}")
    else:
        print(f"فونت فارسی خروجی: {FONT_NAME} (باید در سیستم مقصد نصب باشد).")

    if not shutil.which("pandoc"):
        print(
            "خطا: برای تولید فرمول‌های بومی و قابل ویرایش Word، "
            "Pandoc باید نصب و در PATH سیستم ثبت شده باشد.",
            file=sys.stderr,
        )
        return 2

    publication_stage = None
    try:
        final_output = output_path
        if STRICT_MATH_MODE or args.strict_content:
            final_output.parent.mkdir(parents=True, exist_ok=True)
            publication_stage = tempfile.TemporaryDirectory(prefix=".dpe-publication-", dir=final_output.parent)
            output_path = Path(publication_stage.name) / final_output.name

        render_start = time.monotonic()
        _progress("مرحله ۱: تولید DOCX اولیه")
        result = convert_markdown_to_docx(
            input_path,
            output_path,
            args.project_title,
            semantic_layout=not args.no_semantic_layout,
            markdown_source=markdown_source,
            profile=args.profile,
            config_path=args.config,
        )

        expected_math = _docx_math_signatures(result) if STRICT_MATH_MODE else ()
        _progress(f"زمان تولید اولیه: {time.monotonic() - render_start:.2f} ثانیه | {result}")
        # Always finish direct XML corrections before calling external Word.
        _progress("مرحله ۲: اصلاح مستقیم OOXML")
        _patch_docx_persian_sentence_periods(result)
        _patch_docx_toc_logical_indents(result)
        word_failed = False
        if mode != "fast":
            word_start = time.monotonic()
            _progress(f"مرحله ۳: Word ({mode})، سقف زمان {timeout} ثانیه")
            try:
                word_stats = run_word_with_timeout(result, mode=mode, timeout=timeout)
            except Exception as exc:
                word_failed = True
                _progress(f"هشدار: بازپردازش Word کامل نشد: {exc}")
                _progress(f"DOCX اولیه با اصلاحات OOXML محفوظ است: {result}")
                _progress("فهرست مطالب، شماره صفحات و صفحه‌بندی نهایی باید در Word بررسی شوند.")
            else:
                _progress(f"بازپردازش Word انجام شد: {time.monotonic() - word_start:.2f} ثانیه")
                if mode == "balanced":
                    _progress("Balanced: کنترل واقعی جدایی عنوان از جدول و شکست نمودار انجام نشده است؛ برای کنترل کامل Publication را انتخاب کنید.")
                print("گزارش عملیات Word:")
                for key, value in word_stats.items():
                    print(f"  {key}: {value}")
        else:
            _progress("Fast: بازپردازش Word غیرفعال است؛ فهرست مطالب، شماره صفحات و صفحه‌بندی در Word بررسی شوند.")

        if STRICT_MATH_MODE:
            _verify_saved_math(result, expected_math, "postprocess")
        if args.strict_content:
            output_findings = content_gate.inspect_docx(result, args.content_context)
            combined_findings = content_findings + output_findings
            content_status = "BLOCKED" if content_gate.blocked(combined_findings) else ("REVIEW_REQUIRED" if combined_findings else "SCREEN_PASS")
            content_gate.write_report(content_report_path, content_findings, output_findings, args.content_context, "postprocess", content_status)
            _progress(f"Content screen (postprocess): {content_status}; {len(output_findings)} output findings | {content_report_path}")
            if content_gate.blocked(combined_findings):
                raise RuntimeError("Content integrity: output contains blocking findings; publication blocked")
        if STRICT_MATH_MODE or args.strict_content:
            if word_failed:
                raise RuntimeError("Strict publication blocked: requested Word postprocessing failed")
            # Report metadata must identify the published path, not the staging directory.
            staged_report = result.with_suffix(".diagram-report.json")
            if staged_report.exists():
                report = json.loads(staged_report.read_text(encoding="utf-8"))
                report["output"] = str(final_output)
                staged_report.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
            os.replace(result, final_output)
            if staged_report.exists():
                os.replace(staged_report, final_output.with_suffix(".diagram-report.json"))
            result = final_output

        print(f"فایل Word ساخته شد: {result}")
        if XML_INVALID_CHARACTERS_REPLACED:
            print(
                "هشدار پاک‌سازی متن منبع: "
                f"{XML_INVALID_CHARACTERS_REPLACED} نویسه ناسازگار با XML "
                "با فاصله جایگزین شد تا تولید DOCX متوقف نشود."
            )
        stats = validate_docx_structure(result)
        print("گزارش ساختار DOCX:")
        if SEMANTIC_LAYOUT_REPORT:
            print("  بلوک‌های معنایی تشخیص‌داده‌شده:")
            for kind, count in SEMANTIC_LAYOUT_REPORT.items():
                print(f"    {kind}: {count}")
        else:
            print("  بلوک معنایی ویژه‌ای تشخیص داده نشد؛ محتوای بلوک‌ها با Renderer عمومی/کد حفظ شد.")
        if DIAGRAM_CONVERSION_REPORT:
            print("  گزارش نمودارهای دارای شناسه صریح:")
            for item in DIAGRAM_CONVERSION_REPORT:
                print(f"    {item.get('type')}: {item.get('status')} | {item.get('message', '')}")
                if item.get("nodes") is not None:
                    print(f"      nodes={item['nodes']} | edges={item['edges']} | cycle={item['cycle_detected']}")
                    if item.get("integrity"):
                        print(f"      integrity={item['integrity']} | mode={item['mode']} | nodes_rendered={item['nodes_rendered']} | edges_rendered={item['edges_rendered']} | labels_rendered={item['labels_rendered']} | pagination={item['pagination']}")
                        for warning in item.get("warnings",[]):
                            print(f"      WARNING: {warning}")
        print(f"  معادلات بومی OMML: {stats['omml_equations']}")
        print(f"  جدول‌های واقعی Word: {stats['tables']}")
        print(f"  پاراگراف‌های دارای جهت RTL: {stats['rtl_paragraphs']}")
        print(f"  تصاویر محتوایی درج‌شده: {stats['inline_images']}")
        print(f"  نشانگرهای رنگی: {stats['color_markers']}")

        if MARKDOWN_MATH_WARNINGS:
            print("هشدارهای ساختار فرمول Markdown:")
            for warning in MARKDOWN_MATH_WARNINGS:
                print(f"  - {warning}")

        if MATH_CONVERSION_REPORT:
            print(
                f"هشدار: {len(MATH_CONVERSION_REPORT)} فرمول به OMML تبدیل نشد؛ "
                "عبارت LaTeX در سند حفظ شده است."
            )
            for index, item in enumerate(MATH_CONVERSION_REPORT, start=1):
                kind = "Display" if item["display"] else "Inline"
                print(f"  [{index}] نوع: {kind} | فرمول: {item['latex']}")
                print(f"      علت: {item['error']}")
        else:
            print(f"وضعیت فرمول‌ها: {stats['omml_equations']} معادله OMML در سند ثبت شده است.")

        _progress(f"زمان کل: {time.monotonic() - total_start:.2f} ثانیه")
        if word_failed:
            _progress("وضعیت نهایی: DOCX اولیه تولید و کنترل ساختاری شد؛ مرحله Word ناموفق/ناقص است.")
            return 1
        return 0

    except Exception as exc:

        print(
            f"خطا در تبدیل پس از {time.monotonic() - total_start:.2f} ثانیه: {exc}",
            file=sys.stderr,
        )

        return 1
    finally:
        if publication_stage is not None:
            publication_stage.cleanup()


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "--internal-word-worker":
        raise SystemExit(_word_worker_main(sys.argv[2:]))
    raise SystemExit(main())
