#!/usr/bin/env python3
"""Generate a presentation from a YAML brief.

Usage:
    python scripts/generate.py briefs/cdp-migration.yaml
    python scripts/generate.py briefs/cdp-migration.yaml -o output/my_deck.pptx
    python scripts/generate.py briefs/cdp-migration.yaml --brand brand/config.json
"""

import argparse
import os
import sys

# Add project root to path so engine can be imported
project_root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, project_root)

from engine.builder import build_deck


def main():
    parser = argparse.ArgumentParser(description="Generate a PPTX from a YAML brief")
    parser.add_argument("brief", help="Path to the YAML brief file")
    parser.add_argument("-o", "--output", help="Output PPTX path (optional)")
    parser.add_argument("--brand", default="brand/config.json",
                        help="Path to brand config JSON (default: brand/config.json)")
    args = parser.parse_args()

    # Resolve paths relative to project root
    os.chdir(project_root)

    output = build_deck(args.brief, args.brand, args.output)
    print(f"\nDone! Open with: open {output}")


if __name__ == "__main__":
    main()
