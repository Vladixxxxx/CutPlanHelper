"""Run all regressions with isolated storage and a protected-folder audit guard."""
import hashlib
import json
import os
from pathlib import Path
import sys
import unittest

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
QA = ROOT / 'qa'
QA.mkdir(exist_ok=True)
os.environ.setdefault('CUTPLAN_DATA_DIR', str(QA / 'isolated-test-storage' / 'data'))
os.environ.setdefault('CUTPLAN_TEMPLATES_DIR', str(QA / 'isolated-test-storage' / 'Templates'))
protected_dirs = [os.path.normcase(str(path)) for path in (ROOT / 'data', ROOT / 'dist' / 'data', ROOT.parent / '942')]
fixtures = [ROOT.parent / 'test' / ('LR 190.120.00.02512 %d.sym' % n) for n in range(1, 10)]
fixtures.append(ROOT.parent / 'test' / 'test.rns')
protected_files = {os.path.normcase(str(path)) for path in fixtures}
violations = []


def guard(event, args):
    if event not in ('open', 'os.listdir', 'os.scandir', 'os.chdir', 'os.remove', 'os.rename', 'os.rmdir'):
        return
    mutation = event in ('os.remove', 'os.rename', 'os.rmdir')
    values = args[:2] if event == 'os.rename' else args[:1]
    for value in values:
        if not isinstance(value, (str, bytes, os.PathLike)):
            continue
        raw = os.fsdecode(value)
        if '2 - lr' in [part.casefold() for part in raw.replace('/', '\\').split('\\')]:
            violations.append({'event': event, 'path': raw})
            raise PermissionError('Protected folder access is forbidden during tests.')
        write = mutation
        if event == 'open':
            mode = args[1] if len(args) > 1 else None
            flags = args[2] if len(args) > 2 else 0
            write = (isinstance(mode, str) and any(ch in mode for ch in 'wax+')) or (
                isinstance(flags, int) and bool(flags & (os.O_WRONLY | os.O_RDWR | os.O_CREAT | os.O_TRUNC | os.O_APPEND)))
        if not write:
            continue
        path = os.path.normcase(os.path.abspath(raw))
        if path in protected_files or any(path == parent or path.startswith(parent + os.sep) for parent in protected_dirs):
            violations.append({'event': event, 'path': raw})
            raise PermissionError('User data and original fixtures must not be modified by tests.')


sys.addaudithook(guard)


def snapshot():
    paths = list(fixtures)
    for parent in (ROOT / 'data', ROOT / 'dist' / 'data', ROOT.parent / '942'):
        if parent.is_dir():
            paths.extend(path for path in parent.iterdir() if path.is_file())
    return {str(path): hashlib.sha256(path.read_bytes()).hexdigest() for path in paths if path.is_file()}


def main():
    before = snapshot()
    suite = unittest.defaultTestLoader.discover(str(ROOT / 'tests'), pattern='test_*.py')
    result = unittest.TextTestRunner(verbosity=2).run(suite)
    after = snapshot()
    report = {'python': sys.version, 'tests_run': result.testsRun,
              'passed': result.wasSuccessful() and before == after and not violations,
              'failures': [(str(test), trace) for test, trace in result.failures],
              'errors': [(str(test), trace) for test, trace in result.errors],
              'skipped': [(str(test), reason) for test, reason in result.skipped],
              'protected_violations': violations, 'inputs_and_user_data_unchanged': before == after,
              'input_hashes': before}
    (QA / 'test_results.json').write_text(json.dumps(report, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    return 0 if report['passed'] else 1


if __name__ == '__main__':
    raise SystemExit(main())
