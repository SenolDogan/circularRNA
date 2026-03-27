#!/usr/bin/env python3
"""
Check whether manuscript references roughly follow target journal style.

Usage:
  python check_references_format.py --doc "/path/to/manuscript.docx"
"""

from __future__ import annotations

import argparse
import re
from typing import List, Tuple

from docx import Document


STOP_PREFIXES = (
    "funding:",
    "contributions:",
    "data availability",
    "ethics approval",
    "competing interests",
)


def extract_references(paragraphs: List[str]) -> List[Tuple[int, str]]:
    ref_idx = next((i for i, t in enumerate(paragraphs) if t.strip().lower() == "references"), None)
    if ref_idx is None:
        return []

    refs: List[Tuple[int, str]] = []
    for t in paragraphs[ref_idx + 1 :]:
        s = t.strip()
        if not s:
            continue
        if s.lower().startswith(STOP_PREFIXES):
            break
        m = re.match(r"^(\d+)\.\s*(.+)$", s)
        if m:
            refs.append((int(m.group(1)), m.group(2)))
    return refs


def check_style(ref_body: str) -> List[str]:
    issues: List[str] = []
    # Expected rough style:
    # Author list (Year) Title. Journal 123:45-67. https://doi.org/...
    if not re.search(r"\(\d{4}\)", ref_body):
        issues.append("missing '(Year)' after authors")
    if not re.search(r"\.\s+[A-Za-z].+\s+\d+:[0-9\-]+", ref_body):
        issues.append("missing/invalid 'Journal volume:pages' segment")
    if "doi.org/" not in ref_body.lower():
        issues.append("DOI URL missing")
    if re.search(r"\bFigure\b|\bTable\b", ref_body, re.I):
        issues.append("looks like non-reference content")
    return issues


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--doc", required=True, help="Path to manuscript .docx")
    args = parser.parse_args()

    doc = Document(args.doc)
    paragraphs = [p.text.strip() for p in doc.paragraphs]
    refs = extract_references(paragraphs)

    if not refs:
        print("No numbered references found.")
        return

    print(f"Found {len(refs)} references.")
    numbering_ok = [n for n, _ in refs] == list(range(1, len(refs) + 1))
    print(f"Reference numbering consecutive: {numbering_ok}")

    bad_count = 0
    for n, body in refs:
        issues = check_style(body)
        if issues:
            bad_count += 1
            print(f"[Ref {n}] " + "; ".join(issues))

    print(f"References with style warnings: {bad_count}/{len(refs)}")


if __name__ == "__main__":
    main()
