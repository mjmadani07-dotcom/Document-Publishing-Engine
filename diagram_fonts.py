"""Offline font policy for diagram images; does not change Word typography."""
from __future__ import annotations

import shutil
import subprocess

PREFERRED_FONT = 'Vazirmatn'


def installed_family(name: str) -> str | None:
    """Check exact family availability, not the default substitute returned by fontconfig.

    On platforms without fontconfig use the existing matplotlib font manager.
    Availability is not proof of actual glyph shaping by a particular renderer.
    """
    if not name or any(ord(ch) < 32 for ch in name):
        return None
    fc_match = shutil.which('fc-match')
    if fc_match:
        try:
            result = subprocess.run([fc_match, '-f', '%{family}\n', '--', name],
                                    capture_output=True, encoding='utf-8',
                                    timeout=5, check=True)
            families = [part.strip() for line in result.stdout.splitlines()
                        for part in line.split(',')]
            return next((part for part in families if part.casefold() == name.casefold()), None)
        except (OSError, subprocess.SubprocessError, UnicodeError):
            pass
    try:
        from matplotlib import font_manager
        path = font_manager.findfont(font_manager.FontProperties(family=[name]),
                                     fallback_to_default=False)
        actual = font_manager.FontProperties(fname=path).get_name()
        return actual if actual.casefold() == name.casefold() else None
    except (ImportError, OSError, ValueError, RuntimeError):
        return None


def select_font(explicit: str | None, document_font: str) -> dict:
    """Explicit choice is binding; automatic choice prefers Vazirmatn.

    A missing explicit font is an error, rather than a silent substitute.
    An automatic fallback is allowed and disclosed in the diagram report.
    """
    requested = explicit if explicit is not None else PREFERRED_FONT
    candidates = [requested] if explicit is not None else [requested, 'Noto Sans Arabic', document_font, 'DejaVu Sans', 'Arial']
    for candidate in dict.fromkeys(candidates):
        if actual := installed_family(candidate):
            fallback = actual.casefold() != requested.casefold()
            return {'font_requested': requested, 'font_selected': actual,
                    'font_selection': 'automatic_fallback' if fallback else 'exact_family_available',
                    'font_warning': (f'Diagram font {requested!r} unavailable; selected installed family {actual!r}.' if fallback else '')}
    raise ValueError(f'No installed diagram font matches {requested!r}; install it or choose an available font.')
