# /// script
# requires-python = ">=3.12"
# dependencies = ["pandas>=2.2,<3", "openpyxl>=3.1,<4", "python-pptx>=1.0.2", "lxml>=5.3", "pillow", "xlrd>=2", "pdfplumber>=0.11", "pypdf>=5", "reportlab>=4"]
# ///
"""Run the synthetic regression tests, in parallel by default.

uv run tests/run_acceptance.py                    all tests, N parallel processes
uv run tests/run_acceptance.py --jobs 4           choose N (default min(8, CPUs))
uv run tests/run_acceptance.py --serial           one process, verbose, as before
uv run tests/run_acceptance.py -k PATTERN         only tests matching PATTERN
uv run tests/run_acceptance.py test_monday_date   only these modules (or module.Class)

A unit is one test module; the modules in SPLIT_MODULES are split by class
(discovered, not listed) so their slow classes can run side by side.
"""
import argparse
import os
import re
import subprocess
import sys
import time
import unittest
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

TESTS = Path(__file__).parent
SPLIT_MODULES = {'test_row_measurement', 'test_deck_integrity', 'test_summary_shared_look',
                 'test_weekly_digital_maturity', 'test_minister_messages'}
# Known slow units start first so the pool does not end waiting on one of them.
SLOW_FIRST = ['test_row_measurement', 'test_deck_integrity', 'test_weekly_digital_maturity',
              'test_summary_shared_look', 'test_minister_messages', 'test_weekly_production',
              'test_weekly_chain', 'test_template_acceptance']


def walk(suite):
    for item in suite:
        if isinstance(item, unittest.TestSuite):
            yield from walk(item)
        else:
            yield item


def discover_units():
    sys.path.insert(0, str(TESTS))
    suite = unittest.defaultTestLoader.discover(str(TESTS), top_level_dir=str(TESTS))
    units = set()
    for test in walk(suite):
        cls = type(test)
        if cls.__name__ == '_FailedTest':  # import error: running the module shows it
            units.add(test._testMethodName)
        elif cls.__module__ in SPLIT_MODULES:
            units.add(f'{cls.__module__}.{cls.__name__}')
        else:
            units.add(cls.__module__)
    def rank(unit):
        module = unit.split('.')[0]
        return (SLOW_FIRST.index(module) if module in SLOW_FIRST else len(SLOW_FIRST), unit)
    return sorted(units, key=rank)


def run_unit(unit, pattern):
    cmd = [sys.executable, '-m', 'unittest']
    if pattern:
        cmd += ['-k', pattern]
    start = time.time()
    proc = subprocess.run(cmd + [unit], cwd=TESTS, stdout=subprocess.PIPE,
                          stderr=subprocess.STDOUT, text=True, errors='replace')
    seconds = time.time() - start
    ran = re.search(r'^Ran (\d+) tests?', proc.stdout, re.M)
    skipped = re.search(r'skipped=(\d+)', proc.stdout)
    # Python 3.12 exits 5 when a unit runs no test (-k left none, or all skipped on 3.12.0); that is not a failure.
    ok = proc.returncode == 0 or (proc.returncode == 5 and ran is not None and 'FAILED' not in proc.stdout)
    return dict(unit=unit, ok=bool(ok), seconds=seconds, output=proc.stdout,
                ran=int(ran.group(1)) if ran else 0, skipped=int(skipped.group(1)) if skipped else 0,
                crashed=ran is None)


def run_serial(pattern, names):
    loader = unittest.defaultTestLoader
    if pattern:
        loader.testNamePatterns = [pattern if '*' in pattern else f'*{pattern}*']
    sys.path.insert(0, str(TESTS))
    if names:
        suite = loader.loadTestsFromNames(names)
    else:
        suite = loader.discover(str(TESTS))
    result = unittest.TextTestRunner(verbosity=2).run(suite)
    return result.wasSuccessful()


def run_parallel(jobs, pattern, names):
    units = discover_units()
    if names:
        units = [u for u in units if any(u == n or u.startswith(n + '.') or n.startswith(u + '.') for n in names)]
        if not units:
            raise SystemExit(f'No test unit matches {names}')
    print(f'{len(units)} units, {jobs} parallel processes', flush=True)
    start = time.time()
    results = []
    with ThreadPoolExecutor(jobs) as pool:
        for r in pool.map(lambda u: run_unit(u, pattern), units):
            results.append(r)
            print(f"{'ok  ' if r['ok'] else 'FAIL'} {r['unit']} ({r['ran']} tests, {r['seconds']:.0f}s)", flush=True)
    failed = [r for r in results if not r['ok']]
    for r in failed:
        print(f"\n===== {r['unit']}" + (' (process crashed)' if r['crashed'] else '') + f"\n{r['output']}")
    print('\nSlowest units:')
    for r in sorted(results, key=lambda r: -r['seconds'])[:10]:
        print(f"  {r['seconds']:6.1f}s  {r['unit']}")
    total = sum(r['ran'] for r in results)
    skipped = sum(r['skipped'] for r in results)
    print(f"\nRan {total} tests, {skipped} skipped, {len(failed)} failed units, {time.time() - start:.0f}s")
    return not failed


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument('names', nargs='*', help='only these modules or module.Class')
    parser.add_argument('-k', dest='pattern', help='only tests whose name matches (unittest -k)')
    parser.add_argument('--jobs', type=int, default=min(8, os.cpu_count() or 1))
    parser.add_argument('--serial', action='store_true', help='one process, verbose')
    args = parser.parse_args()
    ok = run_serial(args.pattern, args.names) if args.serial else run_parallel(max(1, args.jobs), args.pattern, args.names)
    raise SystemExit(0 if ok else 1)
