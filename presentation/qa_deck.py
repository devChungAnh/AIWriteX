#!/usr/bin/env python3
"""Inspect the generated deck for text, overflow, and placeholder issues."""

from __future__ import annotations

import re
import sys
from pathlib import Path

from pptx import Presentation
from pptx.util import Emu, Inches

ROOT = Path(__file__).resolve().parent
PPTX = ROOT / "AIWriteX-Nen-Tang-Sang-Tao.pptx"

FORBIDDEN = [
    "lorem ipsum",
    "insert text here",
    "insert text",
    "click to add",
    "your text here",
    "placeholder",
    "todo",
    "tbd",
    "xxx",
    "n/a",
]

# Generic leftover labels that look unfinished when they are the entire string.
BARE_LABELS = {"title", "subtitle", "heading", "caption", "body", "text"}


def emu_in(v) -> float:
    return float(v) / 914400.0


def main() -> int:
    if not PPTX.exists():
        print(f"Missing {PPTX}", file=sys.stderr)
        return 2
    prs = Presentation(str(PPTX))
    sw, sh = emu_in(prs.slide_width), emu_in(prs.slide_height)
    print(f"Slides: {len(prs.slides)}  size: {sw:.3f} x {sh:.3f} in")
    issues: list[str] = []
    all_text: list[str] = []

    for i, slide in enumerate(prs.slides, 1):
        print(f"\n===== SLIDE {i:02d} =====")
        for shape in slide.shapes:
            l, t, w, h = emu_in(shape.left), emu_in(shape.top), emu_in(shape.width), emu_in(shape.height)
            if l < -0.05 or t < -0.05 or l + w > sw + 0.08 or t + h > sh + 0.08:
                issues.append(f"S{i} overflow shape '{shape.shape_type}' @ ({l:.2f},{t:.2f},{w:.2f},{h:.2f})")
            if not shape.has_text_frame:
                continue
            chunks = []
            for p in shape.text_frame.paragraphs:
                line = "".join(run.text for run in p.runs).strip()
                if line:
                    chunks.append(line)
            text = " | ".join(chunks)
            if not text:
                continue
            print(f"  [{l:5.2f},{t:5.2f} {w:5.2f}x{h:5.2f}] {text}")
            all_text.append(text)
            low = text.lower().strip()
            for bad in FORBIDDEN:
                if bad in low:
                    issues.append(f"S{i} forbidden '{bad}': {text}")
            if low in BARE_LABELS:
                issues.append(f"S{i} bare label: {text}")
            # Very long unbroken strings in a narrow box
            if w < 1.6 and len(text) > 42 and " " not in text:
                issues.append(f"S{i} likely overflow text in narrow box: {text[:60]}")

    blob = "\n".join(all_text)
    if re.search(r"\[.*\]", blob) and re.search(r"\[(title|name|date|text)\]", blob, re.I):
        issues.append("Bracket placeholder detected")

    print("\n===== SUMMARY =====")
    if issues:
        print(f"{len(issues)} issue(s):")
        for item in issues:
            print(" -", item)
        return 1
    print("No placeholder, bare-label, or geometry overflow issues.")
    print(f"Text blocks: {len(all_text)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
