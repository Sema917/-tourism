"""Собрать доклад и презентацию для ученого совета."""

from __future__ import annotations

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from build_pptx import build as build_pptx
from build_report import build as build_report


def main():
    report = build_report()
    slides = build_pptx()
    print(report)
    print(slides)


if __name__ == "__main__":
    main()
