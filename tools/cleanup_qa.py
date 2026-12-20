"""Cleanup of generated QA isolates only. Never touches user projects."""
import os
import shutil
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
QA = (ROOT / 'qa').resolve()
if QA != (ROOT / 'qa').resolve() or QA.parent != ROOT.resolve():
    raise SystemExit('Unexpected QA path.')

PREFIXES = ('cutplan-ui-smoke-', 'project-ui-', 'cutplan-settings-smoke-', 'cross-tab-', 'diag-',
            'diag2-', 'report-diag-', 'cutplan-flat-tests-', 'cutplan-verify-', 'cph-pdf-',
            'cph-report-', 'cph-print-', 'cph-print-failure-', '_link_safety_', 'catalog-controller-',
            'agent_sym', 'agent_pdf', 'parent-', 'site-import', 'diagreport', 'isolated-test-storage',
            'parent-verify-tests', 'parent-pdf-tests', 'parent-sym-tests', 'parent-project-tests',
            'parent-first-legacy-tests')


def enabled():
    return '--apply' in sys.argv


def main():
    removed, skipped = [], []
    for entry in sorted(QA.iterdir()):
        if not entry.is_dir():
            continue
        name = entry.name
        if not any(name == prefix or name.startswith(prefix) for prefix in PREFIXES):
            skipped.append(name)
            continue
        target = entry.resolve()
        if target.parent != QA:
            skipped.append(name)
            continue
        if enabled():
            shutil.rmtree(target)
        removed.append(name)
    print(('Удалено' if enabled() else 'Будет удалено') + ': %d' % len(removed))
    for name in removed[:40]:
        print('  ' + name)
    if skipped:
        print('Сохранено (не распознано как временный тест): %d' % len(skipped))
        for name in skipped[:20]:
            print('  ' + name)
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
