"""Fail-closed portable regression runner. Word visual acceptance is separate."""
from pathlib import Path
import argparse
import json
import shutil
import sys
import time
import unittest

ROOT = Path(__file__).resolve().parents[1]
TESTS = ROOT / 'tests'
GROUPS = {
    'math': ('test_math_fidelity', 'test_math_gate', 'test_math_publication', 'test_math_text'),
    'graph': ('test_process_graphviz', 'test_svg_diagrams', 'test_diagram_fonts', 'test_general_directions'),
    'content-layout': ('test_content_gate', 'test_header', 'test_layout', 'test_wide_table_fit', 'test_text_integrity', 'test_word_typography', 'test_numbering_qa'),
    'settings': ('test_profiles', 'test_document_settings', 'test_templates', 'test_preflight', 'test_launcher'),
}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--group', choices=('all', *GROUPS), default='all')
    parser.add_argument('--report', type=Path)
    args = parser.parse_args()
    names = tuple(n for group in GROUPS.values() for n in group) if args.group == 'all' else GROUPS[args.group]
    missing = [n for n in names if not (TESTS / (n + '.py')).is_file()]
    binaries = ['pandoc'] + (['dot', 'inkscape'] if args.group in ('all', 'graph') else [])
    missing += [n for n in binaries if not shutil.which(n)]
    if missing:
        print('Regression prerequisites missing: ' + ', '.join(missing), file=sys.stderr)
        return 2
    sys.path[:0] = [str(ROOT), str(TESTS)]
    loader = unittest.TestLoader()
    suite = loader.discover(str(TESTS), pattern='test_*.py') if args.group == 'all' else loader.loadTestsFromNames(names)
    if loader.errors or not suite.countTestCases():
        print('Regression discovery failed: ' + '\n'.join(loader.errors), file=sys.stderr)
        return 2
    started = time.monotonic()
    result = unittest.TextTestRunner(verbosity=2).run(suite)
    passed = result.wasSuccessful() and not result.skipped and not result.expectedFailures and not result.unexpectedSuccesses
    report = {
        'group': args.group, 'tests_run': result.testsRun,
        'failures': len(result.failures), 'errors': len(result.errors),
        'skipped': len(result.skipped), 'expected_failures': len(result.expectedFailures),
        'unexpected_successes': len(result.unexpectedSuccesses),
        'elapsed_seconds': round(time.monotonic() - started, 3),
        'status': 'PASS' if passed else 'FAIL',
        'scope': 'portable regression only; visual and Windows/Word acceptance are separate',
    }
    if args.report:
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(json.dumps(report, indent=2) + '\n', encoding='utf-8')
    print(json.dumps(report, indent=2))
    return 0 if passed else 1


if __name__ == '__main__':
    raise SystemExit(main())
