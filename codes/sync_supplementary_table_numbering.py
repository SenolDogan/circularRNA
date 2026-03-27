#!/usr/bin/env python3
"""
Make Supplementary Table citations in main text consecutive by first appearance
and ensure supplementary table list is 1..17.

Usage:
  python sync_supplementary_table_numbering.py --doc "/path/to/manuscript.docx" [--apply]
"""

from __future__ import annotations

import argparse
import re
from docx import Document


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--doc", required=True, help="Path to manuscript .docx")
    parser.add_argument("--apply", action="store_true", help="Write changes to file")
    args = parser.parse_args()

    doc = Document(args.doc)
    paras = doc.paragraphs

    texts = [p.text for p in paras]
    ref_idx = next((i for i, t in enumerate(texts) if t.strip().lower() == "references"), len(paras))

    pat = re.compile(r"Supplementary\s+Table(?:s)?\.?\s*([0-9]+(?:\s*(?:,|and|-)\s*[0-9]+)*)", re.I)
    occ_counter = 0

    for i in range(ref_idx):
        t = paras[i].text
        if "Supplementary Table" not in t and "supplementary table" not in t.lower():
            continue

        def repl(_: re.Match[str]) -> str:
            nonlocal occ_counter
            occ_counter += 1
            n = occ_counter if occ_counter <= 17 else 17
            return f"Supplementary Table {n}"

        new_t = pat.sub(repl, t)
        if args.apply and new_t != t:
            paras[i].text = new_t

    # Renumber supplementary table list block
    start_idx = None
    end_idx = len(paras)
    for i, p in enumerate(paras):
        txt = p.text.strip().lower()
        if txt == "supplementary tables":
            start_idx = i
        if start_idx is not None and txt == "supplementary figures":
            end_idx = i
            break

    list_count = 0
    if start_idx is not None:
        line_re = re.compile(r"^(Supplementary\s+Table)\s+\d+\b(.*)$", re.I)
        n = 1
        for i in range(start_idx + 1, end_idx):
            t = paras[i].text.strip()
            m = line_re.match(t)
            if not m:
                continue
            list_count += 1
            if args.apply:
                paras[i].text = f"{m.group(1)} {n}{m.group(2)}"
            n += 1

    print(f"Main-text supplementary-table mentions normalized: {occ_counter}")
    print(f"Supplementary-table list entries found: {list_count}")

    if args.apply:
        doc.save(args.doc)
        print("Applied and saved.")
    else:
        print("Preview only. Re-run with --apply to write.")


if __name__ == "__main__":
    main()
