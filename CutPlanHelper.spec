# -*- mode: python ; coding: utf-8 -*-
"""Checked release entry point. Shared recipe is in build_recipe.py."""
from pathlib import Path
import sys

ROOT = Path(SPECPATH).resolve()
sys.path.insert(0, str(ROOT))
from build_recipe import create_build

a, pyz, exe = create_build(ROOT, globals(), diagnostic=False)
