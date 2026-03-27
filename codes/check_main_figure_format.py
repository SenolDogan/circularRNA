#!/usr/bin/env python3
"""
Audit main Figure 1-5 numbering, in-text citation order, and caption formatting.

Usage:
  python check_main_figure_format.py --doc "/path/to/manuscript.docx"
"""

from __future__ import annotations

import argparse
import re
from docx import Document


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--doc", required=True, help="Path to manuscript .docx")
    args = parser.parse_args()

    doc = Document(args.doc)
    paras = [p.text.strip() for p in doc.paragraphs]

    cap_re = re.compile(r"^(Fig\.?|Figure)\s*(\d+)\b\s*([.:\-) ]?)\s*(.*)$", re.I)
    cite_re = re.compile(r"\b(Fig\.?|Figure)\s*(\d+)\b", re.I)

    captions = []
    for i, t in enumerate(paras):
        m = cap_re.match(t)
        if m:
            n = int(m.group(2))
            if 1 <= n <= 5:
                captions.append((i, n, t, m.group(1), m.group(3)))

    cap_para_idxs = {i for i, _, _, _, _ in captions}
    citations = []
    for i, t in enumerate(paras):
        if i in cap_para_idxs:
            continue
        for m in cite_re.finditer(t):
            n = int(m.group(2))
            if 1 <= n <= 5:
                citations.append((i, n, t))

    first_order = []
    seen = set()
    for _, n, _ in citations:
        if n not in seen:
            seen.add(n)
            first_order.append(n)

    print(f"Main figure captions found (1-5): {len(captions)}")
    for _, n, t, _, _ in sorted(captions, key=lambda x: x[1]):
        print(f"[Fig {n}] {t}")

    print(f"\nFirst in-text citation order (1-5 only): {first_order}")
    consecutive_ok = first_order == [1, 2, 3, 4, 5]
    print(f"Consecutive first-citation order ok: {consecutive_ok}")

    issues = []
    for _, n, t, label, punct in captions:
        if label.lower().startswith("figure"):
            issues.append((n, "uses 'Figure' instead of 'Fig.'"))
        if punct.strip() in {".", ":", "-", ")"}:
            issues.append((n, "has punctuation immediately after number"))
        if t.rstrip().endswith((".", ";", ":")):
            issues.append((n, "caption ends with punctuation"))

    print("\nCaption format issues:")
    if not issues:
        print("None")
    else:
        for n, msg in issues:
            print(f"[Fig {n}] {msg}")


if __name__ == "__main__":
    main()
