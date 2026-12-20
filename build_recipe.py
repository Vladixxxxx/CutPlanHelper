"""One checked PyInstaller recipe for release and diagnostic entry specs.

The wrappers preserve their historical names and CLI commands. Only EXE name,
console and bootloader debug differ; Python, dependency and UCRT checks are shared.
"""
import os
from pathlib import Path
import struct
import sys

import PyInstaller


def create_build(root, constructors, diagnostic=False):
    if sys.version_info[:3] != (3, 8, 10) or struct.calcsize('P') != 8:
        raise SystemExit('Windows 7 build requires exactly Python 3.8.10 x64.')
    if PyInstaller.__version__ != '5.13.2':
        raise SystemExit('Windows 7 build requires PyInstaller 5.13.2.')
    root = Path(root).resolve()
    sys.path.insert(0, str(root / 'tools'))
    from check_build import official_ucrt
    runtime = official_ucrt()
    analysis = constructors['Analysis'](
        [str(root / 'main.py')],
        pathex=[str(root)],
        binaries=[(str(path), '.') for path in runtime.values()],
        datas=[(str(root / 'README.txt'), '.')],
        hiddenimports=['PIL._tkinter_finder', 'PIL.Image', 'PIL.ImageTk'],
        hookspath=[], hooksconfig={}, runtime_hooks=[],
        excludes=['win32com', 'win32api', 'win32wnet', 'pythoncom', 'pywintypes', 'win32ctypes'],
        win_no_prefer_redirects=False, win_private_assemblies=False,
        cipher=None, noarchive=False,
    )
    # Never bundle a build machine's automatically discovered modern OS UCRT.
    runtime_names = {name.lower() for name in runtime}
    analysis.binaries = [entry for entry in analysis.binaries
                         if os.path.basename(entry[0]).lower() not in runtime_names]
    analysis.binaries.extend((name, str(path), 'BINARY') for name, path in runtime.items())
    pyz = constructors['PYZ'](analysis.pure, analysis.zipped_data, cipher=None)
    exe = constructors['EXE'](
        pyz, analysis.scripts, analysis.binaries, analysis.zipfiles, analysis.datas, [],
        name='CutPlanHelperDiagnostic' if diagnostic else 'CutPlanHelper',
        debug=bool(diagnostic), console=bool(diagnostic),
        bootloader_ignore_signals=False, strip=False, upx=False,
        upx_exclude=[], runtime_tmpdir=None,
        disable_windowed_traceback=False, argv_emulation=False,
        target_arch=None, codesign_identity=None, entitlements_file=None,
    )
    return analysis, pyz, exe
