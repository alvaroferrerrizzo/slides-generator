#!/usr/bin/env python3
"""Build the CDP Migration Sales Deck (backward-compatible wrapper)."""

import os
import sys

project_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, project_root)

from engine.builder import build_deck

if __name__ == "__main__":
    os.chdir(project_root)
    build_deck("briefs/cdp-migration.yaml")
