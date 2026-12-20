# -*- mode: python ; coding: utf-8 -*-
"""Diagnostic entry point; only name, console and debug differ from release."""
from pathlib import Path
import sys

ROOT = Path(SPECPATH).resolve()
sys.path.insert(0, str(ROOT))
from build_recipe import create_build

a, pyz, exe = create_build(ROOT, globals(), diagnostic=True)
